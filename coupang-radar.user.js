// ==UserScript==
// @name         酷澎撿便宜雷達
// @namespace    lun.coupang-radar
// @version      3.10
// @description  每天早上 7 點後自動掃描酷澎一次（唯讀、不登入、不購買），結果送到 Google Sheets
// @match        *://*/*
// @noframes
// @run-at       document-idle
// @grant        GM_xmlhttpRequest
// @grant        GM_registerMenuCommand
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_openInTab
// @connect      script.google.com
// @connect      script.googleusercontent.com
// @updateURL    https://yulunyeh0731.github.io/coupang-radar/coupang-radar.user.js
// @downloadURL  https://yulunyeh0731.github.io/coupang-radar/coupang-radar.user.js
// ==/UserScript==

/*
 * 運作方式（v2）：
 *   該掃描時，在背景開一個酷澎分頁，讓酷澎頁面正常載入（通過它自己的驗證），
 *   再在那個分頁裡用同網域請求掃描 26 組關鍵字，結果送到 Apps Script，完成後自動關閉分頁。
 *   v1 從其他網站跨站請求酷澎，驗證 cookie 過期後會拿到空頁面，所以改成這樣。
 *   3.9 起關鍵字掃完後，再把試算表「品牌館」分頁啟用的品牌整館翻一遍（一頁 60 件，翻到不滿 60 為止）。
 */
(function () {
  'use strict';

  const CONFIG = {
    GAS_URL: 'https://script.google.com/macros/s/AKfycbyDxRoGvEdml0Kb1Lt4ILesgmBmw6IXL1EM52V33A8PVZ7bwwob0xmpT0aS9U0rM3Gk/exec',
  };
  const COUPANG = 'https://www.tw.coupang.com';
  const DASHBOARD = 'https://yulunyeh0731.github.io/coupang-radar/';
  const HASH_AUTO = '#coupang-radar';
  const HASH_FORCE = '#coupang-radar-force';

  // 備用清單：平常以試算表「關鍵字」「規則」分頁為準
  const NORMAL = ['HARIO 濾杯', '濾杯', '咖啡濾紙', '手沖壺', '日本咖啡杯', '日本玻璃杯',
    '津輕 玻璃杯', '馬克杯', 'Razer DeathAdder 滑鼠', "Kellogg's 格蘭諾拉", '無糖茶',
    '舒潔 衛生紙', '舒酸定 牙膏', 'hetras 沐浴乳', '曼秀雷敦 沐浴乳'];
  const OUTLET = ['咖啡機', '磨豆機', '濾杯', '手沖壺', '咖啡杯', '吹風機', '吸塵器',
    '電動牙刷', '滑鼠', '鍵盤', '寵物用品'];
  const EXCLUDE = /筆電|筆記型電腦|Laptop|iPad|平板|嬰|幼兒|兒童|寶寶/i;

  const DELAY_MS = 1200;               // 每頁間隔
  const OFFER_DELAY_MS = 1500;         // 福利品報價清單每筆間隔（太密會被酷澎擋）
  const OFFER_MAX = 25;                // 一次掃描最多讀幾件的報價清單
  const START_HOUR = 7;                // 台北時間幾點以後才自動掃（早上那輪）
  const PM_HOUR = 17;                  // 3.10：下午 5 點以後再掃一輪（傍晚那輪）
  const CHECK_EVERY_MS = 30 * 60000;   // 分頁一直開著時，每 30 分鐘檢查一次
  const WARMUP_MS = 5000;              // 酷澎分頁載入後先等幾秒再開始
  const EMPTY_PAGE_BYTES = 50000;     // 搜尋頁小於這個大小又沒有商品清單 → 先重試一次，還是這樣才當成被擋
  const EMPTY_STOP = 3;                // 3.10：連續幾頁空頁才當成被擋（單一頁空白就跳過、繼續）
  const HOME_WARMUP_MS = 3000;         // 3.10：開始前先讀一次酷澎首頁，再等幾毫秒
  const TAB_TIMEOUT_MS = 15 * 60000;   // 背景分頁最多留 15 分鐘（3.9 加了品牌館，整次約 5 分鐘）
  const BRAND_DELAY_MS = 1500;         // 品牌館每頁間隔
  const BRAND_MAX_PAGES = 20;          // 每個品牌每種排序最多翻幾頁（酷澎品牌館最多給 17 頁）
  const BRAND_PAGE_SIZE = 60;          // 品牌館一頁 60 件，少於這個數就是最後一頁

  const isCoupang = location.hostname === 'www.tw.coupang.com';
  const secret = () => GM_getValue('secret', '');
  const device = () => GM_getValue('device', '未命名電腦');
  const isConfigured = () => secret().length >= 16;
  const today = () => new Date().toLocaleDateString('sv-SE', { timeZone: 'Asia/Taipei' });
  const hourTPE = () => Number(new Date().toLocaleString('en-US', { timeZone: 'Asia/Taipei', hour: 'numeric', hourCycle: 'h23' }));
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const slot = () => (hourTPE() >= PM_HOUR ? '傍晚' : '早上');
  const slotKey = () => today() + '|' + slot();
  const due = () => isConfigured() && GM_getValue('doneSlot') !== slotKey() && hourTPE() >= START_HOUR;

  // ---------- Apps Script ----------
  function gas(payload) {
    return new Promise((resolve) => {
      GM_xmlhttpRequest({
        method: 'POST',
        url: CONFIG.GAS_URL,
        data: JSON.stringify({ ...payload, secret: secret(), device: device() }),
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        timeout: 180000,   // 3.9 起商品約 2,000 件，後端寫試算表要比較久
        onload: (r) => { try { resolve(JSON.parse(r.responseText)); } catch (e) { resolve({ ok: false, error: 'Apps Script 回應異常（HTTP ' + r.status + '）' }); } },
        onerror: () => resolve({ ok: false, error: '網路錯誤' }),
        ontimeout: () => resolve({ ok: false, error: '逾時' }),
      });
    });
  }

  // ---------- 解析（2026-12-14 實測過的 DOM 結構）----------
  const num = (s) => (s ? parseInt(String(s).replace(/[^\d]/g, ''), 10) : null);
  const leaf = (root, re, ex) => [...root.querySelectorAll('span,strong,div')]
    .find((e) => e.children.length === 0 && re.test(e.textContent.trim()) && !(ex && e.closest(ex)));

  // 限時特價：搜尋頁上「特價 · 16:10:59」的倒數是瀏覽器畫的，HTML 裡沒有；
  // 頁面附帶的商品資料裡每件有 discountExpireTime（結束時間），有它的才會顯示倒數（2026-12-16 實測 18/18 對得上）。
  function flashEnds(html) {
    const t = html.replace(/\\\\\\"/g, '"').replace(/\\"/g, '"');
    const map = {};
    let last = null;
    for (const m of t.matchAll(/\/products\/[^"?\s]*?-(\d+)\?|"discountExpireTime":(\d+)/g)) {
      if (m[1]) last = m[1];
      else if (last && !map[last]) map[last] = Number(m[2]);
    }
    return map;
  }

  function parse(html, limit, exclude) {
    exclude = exclude || /$^/;
    const ends = flashEnds(html);
    const now = Date.now();
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const cards = [...doc.querySelectorAll('ul#product-list > li')];
    const res = cards.map((li) => {
      const a = li.querySelector('a[href*="/products/"]');
      const href = a?.getAttribute('href') || '';
      const path = href.split('?')[0];
      let qs = null;
      try { qs = new URL(href, COUPANG).searchParams; } catch (e) { /* 沒有網址參數 */ }
      const name = li.querySelector('[class*="productName"]')?.textContent.trim().replace(/\s+/g, ' ');
      const lowLabel = leaf(li, /^最低$/);
      let condLow = null;
      if (lowLabel) {
        let n = lowLabel.nextElementSibling;
        while (n && n.tagName !== 'STRONG') n = n.nextElementSibling;
        condLow = num(n?.textContent);
      }
      // 商品照片：卡片裡可能先有現金回饋等小圖示，只取 thumbnails 的商品圖
      const urls = [...li.querySelectorAll('img, source')].flatMap((el) => [...el.attributes]
        .flatMap((a) => a.value.match(/(?:https?:)?\/\/[^\s"',]+/g) || []));
      let img = urls.find((u) => /\/thumbnails?\//.test(u)) || urls.find((u) => !/\/badges?\/|icon/i.test(u)) || '';
      if (img.startsWith('//')) img = 'https:' + img;
      if (!/^https:\/\//.test(img)) img = '';
      return {
        id: (path.match(/-(\d+)$/) || [])[1] || null,
        url: path.replace(/^https?:\/\/[^/]+/, ''),
        name,
        price: num(leaf(li, /^\$\s?[\d,]+$/, 'del')?.textContent),
        ref: num(li.querySelector('del')?.textContent),
        direct: /酷澎直售/.test(li.textContent),
        grade: lowLabel ? (leaf(li, /福利品/)?.textContent.trim() || null) : null,
        condLow,
        img,
        itemId: qs?.get('itemId') || '',
        vid: qs?.get('vendorItemId') || '',
        flashEnd: 0,
      };
    }).map((x) => { if (ends[x.id] > now) x.flashEnd = ends[x.id]; return x; })
      .filter((x) => x.id && x.name && x.price > 10 && !exclude.test(x.name)).slice(0, limit);
    res.raw = cards.length;   // 頁面上原本有幾張卡（品牌館用來判斷是不是最後一頁）
    return res;
  }

  // 限時特價而且比劃線價便宜夠多（門檻來自試算表「規則」FLASH_MIN_PCT）
  const flashDeal = (x, minPct) => x.flashEnd > 0 && x.ref > x.price && (x.ref - x.price) / x.ref >= minPct;

  // ---------- 掃描（只在酷澎分頁裡執行，同網域請求）----------
  async function searchPage(q, outlet, scan, exclude, limit, urlOverride) {
    const url = urlOverride || ('/search?q=' + encodeURIComponent(q) + '&channel=user' + (outlet ? '&offerCondition=PACKAGE_DAMAGED%2CRETURN' : ''));
    const get = async () => {
      let status = 'error', text = '';
      try {
        const r = await fetch(url, { credentials: 'include' });
        status = r.status;
        text = await r.text();
      } catch (e) { /* 網路錯誤 */ }
      return { status, text };
    };
    // 回 200 但只是一小頁、沒有商品清單：酷澎擋自動請求時會這樣（2026-12-16 實測約 3KB，正常搜尋頁約 700KB）。
    const tinyOf = (g) => g.status === 200 && !g.text.includes('product-list') && g.text.length < EMPTY_PAGE_BYTES;
    const g = await get();
    const { status, text } = g;
    if (status !== 200 || !text.includes('product-list')) {
      const tiny = tinyOf(g);
      if (status === 403 || status === 429 || /Access Denied/i.test(text)) {
        scan.errors.push({ q, outlet, status });
        scan.blocked = true;
        return [];
      }
      if (tiny) {
        // 3.10：單一頁空白就記下來、跳過；連續 3 頁都空白才當成被擋（12/15–12/18 每輪第一個請求常回空頁，後面正常）
        scan.emptyRun = (scan.emptyRun || 0) + 1;
        scan.errors.push({ q, outlet, status, note: 'empty page ' + text.length + 'B, skipped' });
        if (scan.emptyRun >= EMPTY_STOP) scan.blocked = true;
        return [];
      }
      scan.errors.push({ q, outlet, status, note: status === 200 ? 'no product list' : undefined });
      return [];
    }
    scan.emptyRun = 0;
    return parse(text, limit || 60, exclude);
  }

  // ---------- 福利品：讀商品的報價清單，分清楚全新和福利品各多少錢 ----------
  // 搜尋卡片上的主價格是酷澎預設那筆（有全新時通常是全新），「最低」是所有報價的最低（可能是全新），
  // 只看卡片會把全新當福利品、或把福利品當全新，所以每件福利品再讀一次報價清單。
  const offerPrice = (v) => {
    const s = v && v.vendorItemSaleInfo;
    return s ? (Number(s.couponPrice) || Number(s.salePrice) || 0) : 0;
  };
  async function offers(x, scan) {
    if (!x.itemId || !x.vid) return null;
    const url = '/next-api/offer-list?productId=' + x.id + '&itemId=' + x.itemId + '&selectedVendorItemId=' + x.vid;
    let r;
    try { r = await fetch(url, { credentials: 'include' }); } catch (e) { return null; }
    if (r.status === 403 || r.status === 429) { scan.offerStopped = true; scan.errors.push({ q: x.name.slice(0, 20), offers: true, status: r.status }); return null; }
    if (r.status !== 200) return null;
    const j = await r.json().catch(() => null);
    const list = (j && j.data && j.data.vendorItems) || [];
    if (!list.length) return null;
    const isNew = (v) => String(v.usedStatus || '').toUpperCase() === 'NEW';
    const priced = list.filter((v) => offerPrice(v) > 10);
    const news = priced.filter(isNew).sort((a, b) => offerPrice(a) - offerPrice(b));
    const used = priced.filter((v) => !isNew(v)).sort((a, b) => offerPrice(a) - offerPrice(b));
    if (!used.length) return null;
    return { newPrice: news.length ? offerPrice(news[0]) : 0, outletPrice: offerPrice(used[0]), outletVid: String(used[0].vendorItemId || '') };
  }

  async function checkOutlets(scan) {
    // 只有卡片看不出來的才讀報價清單：主價格比「最低」高時，主價格就是全新、「最低」就是福利品。
    // 報價清單被擋（403）時不中斷整次掃描，剩下的改用卡片判斷。
    const done = {};
    let calls = 0;
    for (const list of Object.values(scan.outlet)) {
      for (const x of list) {
        const unclear = !(x.price && x.condLow && x.price > x.condLow);
        if (unclear && !done[x.id] && !scan.offerStopped && !scan.blocked && calls < OFFER_MAX) {
          calls++;
          done[x.id] = { o: await offers(x, scan) };
          await sleep(OFFER_DELAY_MS);
        }
        const o = done[x.id] ? done[x.id].o : null;
        if (o) {
          x.outletPrice = o.outletPrice;
          x.newPrice = o.newPrice;
          x.newState = !o.newPrice ? 'none' : o.newPrice <= o.outletPrice ? 'cheaper' : 'ok';
          if (o.outletVid) x.url = x.url + '?itemId=' + x.itemId + '&vendorItemId=' + o.outletVid;
        } else if (x.price && x.condLow && x.price > x.condLow) {
          // 讀不到報價清單時，用卡片：主價格比「最低」高，代表主價格是全新、「最低」是福利品
          x.outletPrice = x.condLow; x.newPrice = x.price; x.newState = 'ok';
        } else {
          x.outletPrice = x.condLow; x.newPrice = 0; x.newState = 'unknown';
        }
      }
    }
  }

  // 品牌館：/np/products/brand-shop?brandName=完整品牌名&page=N&sorter=排序（2026-12-18 實測：KINTO 12 頁，第 13 頁 0 件；
  // HARIO 最多給 17 頁，所以用價格低、價格高各翻一次）。沒有品牌館的品牌改用搜尋（sorter=salePriceAsc 只取一頁約 60 件）。
  // 品牌名打錯時回 200、約 200KB、沒有商品清單：記一筆錯誤、跳過這個品牌，不算被擋
  async function brandShop(b, scan, exclude) {
    const out = [];
    const seen = {};
    const add = (list) => list.forEach((x) => { if (!seen[x.id]) { seen[x.id] = true; out.push(x); } });
    const sorts = b.sorts && b.sorts.length ? b.sorts : [''];
    for (const sorter of sorts) {
      if (b.mode === 'search') {
        if (scan.blocked) break;
        const url = '/search?q=' + encodeURIComponent(b.name) + '&channel=user' + (sorter ? '&sorter=' + sorter : '');
        add(await searchPage('品牌:' + b.name, false, scan, exclude, 1000, url));
        await sleep(BRAND_DELAY_MS);
        continue;
      }
      for (let page = 1; page <= BRAND_MAX_PAGES && !scan.blocked; page++) {
        const url = '/np/products/brand-shop?brandName=' + encodeURIComponent(b.name) + '&page=' + page + (sorter ? '&sorter=' + sorter : '');
        const before = scan.errors.length;
        const list = await searchPage('品牌:' + b.name, false, scan, exclude, 1000, url);
        for (let i = before; i < scan.errors.length; i++) { scan.errors[i].page = page; if (sorter) scan.errors[i].sorter = sorter; }
        add(list);
        await sleep(BRAND_DELAY_MS);
        if (!(list.raw >= BRAND_PAGE_SIZE)) break;   // 不滿 60 張卡就是最後一頁（或品牌名不對）
      }
    }
    return out;
  }

  async function scanAll(kw) {
    const normal = kw && kw.normal && kw.normal.length ? kw.normal : NORMAL;
    const outletList = kw && kw.outlet ? kw.outlet : OUTLET;
    let exclude = EXCLUDE;
    try { if (kw && kw.exclude) exclude = new RegExp(kw.exclude, 'i'); } catch (e) { /* 用預設 */ }
    const t0 = Date.now();
    const scan = { ts: new Date().toISOString(), normal: {}, outlet: {}, watch: {}, brand: {}, errors: [], blocked: false, v: 4, offerStopped: false };
    const flashMin = Number(kw && kw.flashMinPct) || 0.5;
    // 3.10 暖身：先讀一次酷澎首頁（不看內容），等一下再開始搜尋
    try { await fetch('/', { credentials: 'include' }); } catch (e) { /* 暖身失敗不影響 */ }
    await sleep(HOME_WARMUP_MS);
    for (const q of normal) {
      if (scan.blocked) break;   // 被擋就停，不重試、不繞過
      // 一般商品取前 15 張卡；後面的只多收「限時特價、夠便宜」的（同一頁，不多發請求）
      const all = await searchPage(q, false, scan, exclude);
      scan.normal[q] = all.filter((x, i) => x.direct && (i < 15 || flashDeal(x, flashMin)));
      await sleep(DELAY_MS);
    }
    for (const q of outletList) {
      if (scan.blocked) break;
      scan.outlet[q] = (await searchPage(q, true, scan, exclude)).filter((x) => x.condLow);
      await sleep(DELAY_MS);
    }
    await checkOutlets(scan);
    // 追蹤清單：搜尋後只留商品名稱包含指定字詞（不分大小寫）的商品；含第三方賣家，並標記出來
    for (const w of (kw && kw.watch) || []) {
      if (scan.blocked) break;
      const must = (w.must || []).map((m) => m.toLowerCase());
      scan.watch[w.q] = (await searchPage(w.q, false, scan, null, 36))
        .filter((x) => must.every((m) => x.name.toLowerCase().includes(m)))
        .map((x) => ({ ...x, grade: x.direct ? '' : '第三方賣家' }));
      await sleep(DELAY_MS);
    }
    // 品牌館：整館翻頁。卡片上沒有「酷澎直售」也沒有倒數結束時間，所以全部收，後端用劃線價折扣判斷
    for (const b of (kw && kw.brands) || []) {
      if (scan.blocked) break;
      scan.brand[b.name] = await brandShop(b, scan, exclude);
    }
    scan.sec = Math.round((Date.now() - t0) / 1000);
    // 全部頁面都沒拿到商品（不是被擋）時視為異常，不要當成正常的一天
    const total = Object.values(scan.normal).flat().length + Object.values(scan.outlet).flat().length + Object.values(scan.watch).flat().length +
      Object.values(scan.brand).flat().length;
    scan.empty = total === 0;
    return scan;
  }

  function finish(msg, type) {
    GM_setValue('lastResult', { msg, type: type || '', at: Date.now() });
    toast(msg, type);
  }

  async function runHere(force) {
    if (!isConfigured()) { finish('酷澎雷達：還沒設定 SECRET（選單「酷澎雷達：設定」）', 'warn'); return; }
    if (!force && Date.now() - GM_getValue('runningSince', 0) < 20 * 60000) return;
    GM_setValue('runningSince', Date.now());
    try {
      const c = await gas({ action: 'claim', force: !!force, slot: slot() });
      if (!c.ok) { finish('酷澎雷達：連不到 Apps Script（' + (c.error || '未知錯誤') + '）', 'warn'); return; }
      if (!c.run) { if (c.reason === 'done') GM_setValue('doneSlot', slotKey()); GM_setValue('lastResult', { msg: '', at: Date.now() }); return; }
      toast('酷澎雷達：掃描中，約 5 分鐘，請先不要關閉這個分頁…');
      await sleep(WARMUP_MS);
      const scan = await scanAll(c.keywords);
      if (scan.empty && !scan.blocked) {
        // 不送出空資料：後端的認領 10 分鐘後失效，稍後可重試；同一天最多試 2 次
        const k = 'emptyCount_' + slotKey();
        const n = GM_getValue(k, 0) + 1;
        GM_setValue(k, n);
        if (n >= 2) GM_setValue('doneSlot', slotKey());
        finish('酷澎雷達：這次沒抓到任何商品（酷澎頁面可能改版或暫時異常）' + (n >= 2 ? '，這輪先不再試' : '，稍後會再試一次'), 'warn');
        return;
      }
      const r = await gas({ action: 'submit', scan });
      if (!r.ok) { finish('酷澎雷達：上傳失敗（' + (r.error || '未知錯誤') + '）', 'warn'); return; }
      GM_setValue('doneSlot', slotKey());
      if (scan.blocked) finish('酷澎雷達：這輪被酷澎擋下，已停止，下一輪再試', 'warn');
      else if (r.firstRun) finish(`酷澎雷達：首次掃描完成，記錄 ${r.normal} 件商品、${r.outlet} 筆福利品，開始累積價格歷史`);
      else if (r.hits > 0) finish(`酷澎雷達：發現 ${r.hits} 件好康，點這裡看儀表板`, 'hit');
      else finish(force ? `酷澎雷達：掃描完成（${r.normal} 件＋福利品 ${r.outlet} 筆＋追蹤 ${r.watch || 0} 件，其中品牌館 ${r.brand || 0} 件），這輪沒有新好康` : '');
    } catch (e) {
      finish('酷澎雷達：掃描時出錯（' + (e && e.message || e) + '），稍後會再試', 'warn');
    } finally {
      GM_setValue('runningSince', 0);
    }
  }

  // ---------- 從其他網頁觸發：背景開酷澎分頁 ----------
  function launch(force) {
    if (!isConfigured()) { toast('酷澎雷達：還沒設定 SECRET（選單「酷澎雷達：設定」）', 'warn'); return; }
    if (!force && Date.now() - GM_getValue('tabOpenedAt', 0) < TAB_TIMEOUT_MS) return; // 已有分頁在跑
    const openedAt = Date.now();
    GM_setValue('tabOpenedAt', openedAt);
    if (force) toast('酷澎雷達：在背景開啟酷澎分頁掃描，約 5 分鐘…');
    const tab = GM_openInTab(COUPANG + '/' + (force ? HASH_FORCE : HASH_AUTO), { active: false, insert: true, setParent: true });
    const timer = setInterval(() => {
      const res = GM_getValue('lastResult', null);
      const done = res && res.at > openedAt;
      if (done || Date.now() - openedAt > TAB_TIMEOUT_MS) {
        clearInterval(timer);
        try { tab.close(); } catch (e) { /* 已關閉 */ }
        GM_setValue('tabOpenedAt', 0);
        if (done && res.msg) toast(res.msg, res.type);
      }
    }, 3000);
  }

  // ---------- 提示框 ----------
  function toast(msg, type) {
    if (!msg || !document.body) return;
    const el = document.createElement('div');
    const bg = type === 'hit' ? '#c0392b' : type === 'warn' ? '#8a6d00' : '#2d3436';
    el.textContent = msg;
    el.style.cssText = `position:fixed;right:16px;bottom:16px;z-index:2147483647;max-width:340px;padding:12px 14px;
      background:${bg};color:#fff;border-radius:10px;font:14px/1.5 system-ui,sans-serif;box-shadow:0 6px 20px rgba(0,0,0,.3);cursor:pointer`;
    el.onclick = () => { GM_openInTab(DASHBOARD, { active: true }); el.remove(); };
    document.body.appendChild(el);
    setTimeout(() => el.remove(), type === 'hit' ? 30000 : 12000);
  }

  // ---------- 選單 ----------
  GM_registerMenuCommand('酷澎雷達：設定（SECRET、裝置名稱）', async () => {
    const s = (window.prompt('貼上 SECRET（Apps Script 裡那串 32 個英數字）', secret()) || '').trim();
    if (s) GM_setValue('secret', s);
    const d = (window.prompt('這台電腦的名稱（例如：公司、家裡）', GM_getValue('device', '')) || '').trim();
    if (d) GM_setValue('device', d);
    if (!isConfigured()) { toast('酷澎雷達：SECRET 看起來不完整，請再設定一次', 'warn'); return; }
    // 後端先驗 SECRET 才看 action，回「unknown action」代表連線與 SECRET 都正確
    const c = await gas({ action: 'ping' });
    const ok = c.ok || c.error === 'unknown action';
    toast(ok ? `酷澎雷達：設定完成（${device()}），連線正常` : '酷澎雷達：連線失敗（' + (c.error || '未知錯誤') + '）', ok ? '' : 'warn');
  });
  GM_registerMenuCommand('酷澎雷達：立即掃描（這輪已掃也重跑）', () => (isCoupang ? runHere(true) : launch(true)));
  GM_registerMenuCommand('酷澎雷達：打開儀表板', () => GM_openInTab(DASHBOARD, { active: true }));

  // ---------- 自動執行 ----------
  if (isCoupang && (location.hash === HASH_AUTO || location.hash === HASH_FORCE)) {
    const force = location.hash === HASH_FORCE;
    history.replaceState(null, '', location.pathname + location.search);
    runHere(force).then(() => { try { window.close(); } catch (e) { /* 由開啟者關閉 */ } });
    return;
  }
  const maybeRun = () => { if (due()) (isCoupang ? runHere(false) : launch(false)); };
  setTimeout(maybeRun, 8000);
  setInterval(maybeRun, CHECK_EVERY_MS);
})();
