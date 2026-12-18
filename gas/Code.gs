/**
 * 酷澎撿便宜雷達 — Apps Script 後端
 * 綁在 Google 試算表上。接收 Tampermonkey 腳本送來的掃描結果、存價格歷史、
 * 判斷好康、寄 Gmail 通知，並提供手機版儀表板（網頁應用程式網址本身就是儀表板）。
 *
 * 第一次使用：選函式 setup → 執行 → 授權，到「執行記錄」複製 SECRET。
 */

const TZ = 'Asia/Taipei';
const DASHBOARD_URL = 'https://yulunyeh0731.github.io/coupang-radar/';

const CAT = {
  'HARIO 濾杯': '咖啡器具', '濾杯': '咖啡器具', '咖啡濾紙': '咖啡器具', '手沖壺': '咖啡器具',
  '日本咖啡杯': '杯子', '日本玻璃杯': '杯子', '津輕 玻璃杯': '杯子', '馬克杯': '杯子',
  'Razer DeathAdder 滑鼠': '滑鼠',
  "Kellogg's 格蘭諾拉": '日常消耗', '無糖茶': '日常消耗', '舒潔 衛生紙': '日常消耗',
  '舒酸定 牙膏': '日常消耗', 'hetras 沐浴乳': '日常消耗', '曼秀雷敦 沐浴乳': '日常消耗',
};

// 好康判斷規則
const RULES = {
  MIN_DAYS: 7,            // 一般商品累積滿 7 天才判斷降價
  DROP_VS_MIN: 0.85,      // 比歷史最低再低 15%
  DROP_VS_LAST: 0.70,     // 或比上次記錄跌 30%
  OUTLET_DROP: 0.90,      // 福利品價比上次再低 10%
  OUTLET_GONE_SCANS: 2,   // 福利品連續 2 次掃描都沒出現、之後又出現，視為重新上架（以掃描次數算，電腦幾天沒開不會誤判）
  OUTLET_MIN_PCT: 0.15,   // 福利品比全新便宜至少 15%…
  OUTLET_MIN_SAVE: 1500,  // …或至少省 NT$1,500，才通知
  EMAIL: 0,               // 1 = 有好康時寄 Gmail，0 = 不寄（只在儀表板看）
  MISSED_ALERT: 1,        // 1 = 早上 8 點、傍晚 6 點檢查那輪有沒有掃完，沒有就寄信；0 = 不寄
  CLAIM_MINUTES: 20,      // 掃描認領逾時（分頁被關掉時，20 分鐘後可由別台重跑；3.9 加品牌館後整次約 5 分鐘）
  HISTORY_MAX_ROWS: 150000,
  FLASH_MIN_PCT: 0.5,     // 限時特價（搜尋結果上有倒數計時）比劃線價便宜至少 50%，不用等 7 天就列出
  BRAND_SALE_PCT: 0.5,    // 品牌館商品比劃線價便宜至少 50% 就列出（品牌館卡片沒有倒數結束時間，分不出是不是限時）
};

const H = {
  items: ['key', 'id', 'kind', 'cat', 'keyword', 'name', 'url', 'firstSeen', 'lastSeen', 'days',
    'lastPrice', 'minPrice', 'maxPrice', 'newPrice', 'ref', 'grade', 'hitDate', 'hitReason', 'notifiedPrice', 'img',
    'newState', 'seenAt', 'flashEnd'],
  history: ['date', 'key', 'price', 'newPrice', 'ref'],
  runs: ['date', 'status', 'startedAt', 'finishedAt', 'device', 'sec', 'normal', 'outlet', 'hits', 'errors', 'slot'],
};
const C = H.items.reduce((o, h, i) => { o[h] = i; return o; }, {});

// ---------------- 設定 ----------------

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(H).forEach(getSheet_);
  setupConfig_();
  ['工作表1', 'Sheet1'].forEach((n) => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0) ss.deleteSheet(s);
  });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid().replace(/-/g, ''));
  MailApp.getRemainingDailyQuota(); // 觸發寄信授權
  Logger.log('SECRET（複製到 Tampermonkey 腳本）： ' + props.getProperty('SECRET'));
  Logger.log('通知信會寄到： ' + Session.getEffectiveUser().getEmail());
}

// ---------------- 網頁進入點 ----------------

function doGet(e) {
  if (e && e.parameter && e.parameter.format === 'json') {
    let s = e.parameter.fresh ? '' : readDash_();
    if (!s) s = saveDash_();
    // 快取是掃描當下做的，today 換成今天
    return ContentService.createTextOutput(s.replace(/^\{"today":"[^"]*"/, '{"today":"' + today_() + '"'))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('酷澎撿便宜雷達')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad json' }); }
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  if (!secret || body.secret !== secret) return json_({ ok: false, error: 'SECRET 不符' });
  try {
    const cfg = loadConfig_();
    if (body.action === 'claim') return json_(Object.assign(claim_(body.device, body.force), { keywords: cfg }));
    if (body.action === 'submit') return json_(submit_(body.scan, body.device));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// ---------------- 認領：兩台電腦一天只跑一次 ----------------

const PM_HOUR = 17;   // 3.10：17 點以後算「傍晚」那輪，之前算「早上」那輪
function slotOfTime_(t) {
  const d = isDate_(t) ? t : new Date(t);
  if (isNaN(d)) return '早上';
  return Number(Utilities.formatDate(d, TZ, 'H')) >= PM_HOUR ? '傍晚' : '早上';
}
// runs 某一列屬於哪一輪：有 slot 欄就用，舊資料（3.9 以前）照開始時間算
function slotOfRow_(r) { return String(r[10] || '') || slotOfTime_(r[2]); }

function claim_(device, force) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_('runs');
    ensureRunsHeader_(sh);
    const date = today_();
    const now = new Date();
    const slot = slotOfTime_(now);
    if (!force) {
      // 同一天同一輪只掃一次：哪台電腦先認領就由它掃，另一台跳過（公司、家裡都裝也不會重複）
      const rows = sh.getDataRange().getValues().slice(1);
      for (const r of rows) {
        if (fmtDate_(r[0]) !== date || slotOfRow_(r) !== slot) continue;
        if (r[1] === 'done' || r[1] === 'blocked') return { ok: true, run: false, reason: 'done', slot };
        if (r[1] === 'running' && now - new Date(r[2]) < RULES.CLAIM_MINUTES * 60000) {
          return { ok: true, run: false, reason: 'running', slot };
        }
      }
    }
    appendRows_(sh, [[date, 'running', now.toISOString(), '', device || '', '', '', '', '', '', slot]]);
    return { ok: true, run: true, slot };
  } finally {
    lock.releaseLock();
  }
}

function ensureRunsHeader_(sh) {
  if (sh.getLastColumn() < H.runs.length) sh.getRange(1, 1, 1, H.runs.length).setValues([H.runs]).setFontWeight('bold');
}

// ---------------- 漏掃提醒（3.10）----------------
// 在 Apps Script「觸發條件」設兩個每天的時間觸發：上午 8–9 點、下午 6–7 點，都執行 checkMissed。
// 檢查剛過去那一輪（早上／傍晚）今天有沒有掃完；沒有就寄一封信。同一輪只寄一次。
function checkMissed() {
  if (!Number(loadRulesOnly_().MISSED_ALERT)) return;
  const now = new Date();
  const date = today_();
  const slot = Number(Utilities.formatDate(now, TZ, 'H')) >= 18 ? '傍晚' : '早上';
  const props = PropertiesService.getScriptProperties();
  const key = 'missedAlert_' + date + '_' + slot;
  if (props.getProperty(key)) return;
  const rows = getSheet_('runs').getDataRange().getValues().slice(1).filter((r) => fmtDate_(r[0]) === date && slotOfRow_(r) === slot);
  if (rows.some((r) => r[1] === 'done')) return;
  const blocked = rows.find((r) => r[1] === 'blocked');
  const running = rows.find((r) => r[1] === 'running');
  const why = blocked ? '這輪被酷澎擋下（' + (blocked[4] || '') + '）' :
    running ? '這輪開始了但沒有跑完（' + (running[4] || '') + '，可能分頁被關掉或電腦睡著）' :
    '這輪完全沒有開始（裝了腳本的電腦可能沒開、睡著，或 Chrome 沒開）';
  MailApp.sendEmail(me_(), '酷澎雷達：今天' + slot + '的掃描沒有完成',
    why + '。\n\n要補掃：在裝了腳本的電腦打開 https://www.tw.coupang.com/#coupang-radar-force\n' +
    '不想收這封信：試算表「規則」分頁的 MISSED_ALERT 改成 0。\n\n儀表板：' + DASHBOARD_URL);
  props.setProperty(key, '1');
}

function loadRulesOnly_() { try { loadConfig_(); } catch (e) { /* 用預設 */ } return RULES; }

// ---------------- 收掃描結果 ----------------

function submit_(scan, device) {
  if (!scan || typeof scan !== 'object') return { ok: false, error: 'no scan' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const date = today_();
    const itemsSh = getSheet_('items');
    const rows = itemsSh.getDataRange().getValues().slice(1).filter((r) => r[0]);
    const idx = {};
    rows.forEach((r, i) => { idx[r[C.key]] = i; });
    const firstRun = rows.length === 0;
    // 今天以前成功掃描過的日期，用來判斷福利品「消失過幾次掃描」
    const scanDates = {};
    getSheet_('runs').getDataRange().getValues().slice(1).forEach((rr) => {
      const d = fmtDate_(rr[0]);
      if (rr[1] === 'done' && d < date) scanDates[d] = true;
    });
    const missedScans = (lastSeen) => Object.keys(scanDates).filter((d) => d > lastSeen).length;
    const hist = [];
    const hits = [];
    const scanAt = new Date().toISOString();
    const seen = {};
    let nNormal = 0, nOutlet = 0, nWatch = 0, nBrand = 0;

    // always：新福利品、重新上架一律通知（代表有新的一件可買）
    const markHit = (r, reason, price, always) => {
      r[C.hitDate] = date;
      r[C.hitReason] = reason;
      const notified = Number(r[C.notifiedPrice]) || 0;
      if (always || !notified || price < notified) {
        r[C.notifiedPrice] = price;
        hits.push({
          cat: r[C.cat], name: r[C.name], url: r[C.url], kind: r[C.kind], price,
          newPrice: r[C.newPrice], ref: r[C.ref], grade: r[C.grade], reason,
        });
      }
    };

    const handle = (kind, kw, x) => {
      if (!x || !x.id) return;
      const key = kind + ':' + x.id;
      if (seen[key]) return;
      seen[key] = true;
      // 福利品：v4 腳本會讀報價清單，送 outletPrice／newPrice／newState；舊版腳本只有卡片上的數字
      const v4 = kind === 'outlet' && x.newState;
      const price = Number(kind === 'outlet' ? (v4 ? x.outletPrice : x.condLow) : x.price);
      if (!(price > 10)) return;
      if (kind === 'outlet') nOutlet++; else if (kind === 'normal') nNormal++; else nWatch++;
      const isBrand = String(kw).indexOf(BRAND_PREFIX) === 0;
      if (isBrand) nBrand++;
      const newPrice = kind === 'outlet' ? (v4 ? Number(x.newPrice) || '' : Number(x.price) || '') : '';
      const newState = kind === 'outlet' ? (v4 ? String(x.newState) : '') : '';
      const ref = kind === 'outlet' ? '' : (x.ref || '');   // 福利品卡片上的劃線價是預設那筆的原價，不記
      // history 只在價格（或全新價、劃線價）跟上次不同時才寫；儀表板會把沒寫的日子補成上一次的價格
      const old = idx[key] === undefined ? null : rows[idx[key]];
      if (!old || Number(old[C.lastPrice]) !== price || String(old[C.newPrice]) !== String(newPrice) || String(old[C.ref]) !== String(ref)) {
        hist.push([date, key, price, newPrice, ref]);
      }

      let r;
      let reason = '';
      let always = false;
      if (idx[key] === undefined) {
        r = new Array(H.items.length).fill('');
        r[C.key] = key;
        r[C.id] = "'" + x.id;
        r[C.kind] = kind;
        r[C.cat] = kind === 'outlet' ? '福利品' : kind === 'watch' ? '追蹤清單' : (CAT[kw] || '其他');
        r[C.keyword] = kw;
        r[C.firstSeen] = date;
        r[C.days] = 1;
        r[C.minPrice] = price;
        r[C.maxPrice] = price;
        rows.push(r);
        idx[key] = rows.length - 1;
        if (kind === 'outlet' && !firstRun) { reason = '新福利品'; always = true; }
        if (kind === 'watch' && targetOf_(kw) && price <= targetOf_(kw)) reason = '到目標價 $' + targetOf_(kw) + ' 以下';
      } else {
        r = rows[idx[key]];
        const lastSeen = fmtDate_(r[C.lastSeen]);
        const sameDay = lastSeen === date;
        const prevLast = Number(r[C.lastPrice]);
        const prevMin = Number(r[C.minPrice]);
        r[C.days] = Number(r[C.days]) + (sameDay ? 0 : 1);
        if (kind === 'outlet') {
          if (!sameDay && missedScans(lastSeen) >= RULES.OUTLET_GONE_SCANS) { reason = '福利品重新上架'; always = true; }
          else if (price <= prevLast * RULES.OUTLET_DROP) reason = '福利品降價 $' + prevLast + ' → $' + price;
        } else if (kind === 'watch' && targetOf_(kw) && price <= targetOf_(kw)) {
          reason = '到目標價 $' + targetOf_(kw) + ' 以下';
        } else if (Number(r[C.days]) >= RULES.MIN_DAYS) {
          if (price <= prevMin * RULES.DROP_VS_MIN) {
            reason = '比歷史最低 $' + prevMin + ' 再低 ' + Math.round((1 - price / prevMin) * 100) + '%';
          } else if (price <= prevLast * RULES.DROP_VS_LAST) {
            reason = '比上次 $' + prevLast + ' 跌 ' + Math.round((1 - price / prevLast) * 100) + '%';
          }
        }
        r[C.minPrice] = Math.min(prevMin, price);
        r[C.maxPrice] = Math.max(Number(r[C.maxPrice]) || 0, price);
        const notified = Number(r[C.notifiedPrice]) || 0;
        if (notified && price > notified * 1.1) r[C.notifiedPrice] = ''; // 回漲後重置，下次再跌會再通知
      }
      r[C.name] = x.name;
      r[C.url] = x.url || r[C.url];
      r[C.lastSeen] = date;
      r[C.lastPrice] = price;
      r[C.newPrice] = newPrice;
      r[C.ref] = ref;
      r[C.grade] = x.grade || '';
      r[C.img] = x.img || r[C.img] || '';
      r[C.newState] = newState;
      r[C.seenAt] = scanAt;
      // 限時特價：卡片有倒數、而且比劃線價便宜夠多，不用等 7 天
      const flashEnd = kind !== 'outlet' && Number(x.flashEnd) > Date.now() ? Number(x.flashEnd) : '';
      r[C.flashEnd] = flashEnd;
      const fp = flashEnd && Number(ref) > price ? (Number(ref) - price) / Number(ref) : 0;
      if (!reason && fp >= RULES.FLASH_MIN_PCT) reason = '限時特價 −' + Math.round(fp * 100) + '%';
      // 品牌館：卡片沒有倒數結束時間，比劃線價便宜夠多就列出
      const bp = isBrand && Number(ref) > price ? (Number(ref) - price) / Number(ref) : 0;
      if (!reason && bp >= RULES.BRAND_SALE_PCT) reason = '品牌館特價 −' + Math.round(bp * 100) + '%';
      if (reason && kind === 'outlet' && !outletWorth_(price, newPrice, newState)) reason = '';
      if (reason) markHit(r, reason, price, always);
    };

    Object.keys(scan.normal || {}).forEach((kw) => (scan.normal[kw] || []).forEach((x) => handle('normal', kw, x)));
    Object.keys(scan.outlet || {}).forEach((kw) => (scan.outlet[kw] || []).forEach((x) => handle('outlet', kw, x)));
    Object.keys(scan.watch || {}).forEach((kw) => (scan.watch[kw] || []).forEach((x) => handle('watch', kw, x)));
    // 品牌館的商品算一般商品（同一件在關鍵字掃描已出現過就不重複），keyword 記成「品牌:品牌名」
    let offBrand = 0;
    Object.keys(scan.brand || {}).forEach((b) => (scan.brand[b] || []).forEach((x) => {
      if (!brandNameOk_(b, x.name)) { offBrand++; return; }   // 搜尋撈到的別牌商品不收
      handle('normal', BRAND_PREFIX + b, x);
    }));

    // 寫回 items
    const W = H.items.length;
    if (String(itemsSh.getRange(1, W).getValue()) !== H.items[W - 1]) {
      itemsSh.getRange(1, 1, 1, W).setValues([H.items]).setFontWeight('bold'); // 舊表補上新欄位（照片）
    }
    if (itemsSh.getLastRow() > 1) itemsSh.getRange(2, 1, itemsSh.getLastRow() - 1, W).clearContent();
    if (rows.length) {
      rows.forEach((r) => {
        while (r.length < W) r.push('');                                  // 舊資料列補齊新欄位
        r[C.id] = "'" + String(r[C.id]).replace(/^'/, '');            // 商品 ID 保持文字，避免變成科學記號
        if (/^[=+\-@]/.test(String(r[C.name]))) r[C.name] = "'" + String(r[C.name]).replace(/^'/, '');
      });
      ensureRows_(itemsSh, rows.length + 1);
      itemsSh.getRange(2, 1, rows.length, W).setValues(rows);
    }

    // 寫入 history
    const histSh = getSheet_('history');
    if (hist.length) writeTodayHistory_(histSh, date, hist);
    const extra = histSh.getLastRow() - 1 - RULES.HISTORY_MAX_ROWS;
    if (extra > 0) histSh.deleteRows(2, extra);

    // 更新 runs
    const status = scan.blocked ? 'blocked' : 'done';
    const runsSh = getSheet_('runs');
    const runRows = runsSh.getDataRange().getValues();
    let runRow = -1;
    for (let i = runRows.length - 1; i >= 1; i--) {
      if (fmtDate_(runRows[i][0]) === date && runRows[i][1] === 'running' && String(runRows[i][4]) === String(device || '')) {
        runRow = i + 1;
        break;
      }
    }
    const runVals = [date, status, runRow > 0 ? runRows[runRow - 1][2] : '', new Date().toISOString(), device || '',
      scan.sec || '', nNormal + nWatch, nOutlet, hits.length, (scan.errors || []).length ? JSON.stringify(scan.errors) : '',
      runRow > 0 ? (runRows[runRow - 1][10] || slotOfTime_(runRows[runRow - 1][2])) : slotOfTime_(new Date())];
    if (runRow > 0) runsSh.getRange(runRow, 1, 1, runVals.length).setValues([runVals]);
    else appendRows_(runsSh, [runVals]);

    // 通知
    if (hits.length && RULES.EMAIL) sendHits_(hits, date);
    if (scan.blocked && RULES.EMAIL) {
      MailApp.sendEmail(me_(), '酷澎雷達：今天的掃描被酷澎擋下',
        '今天的掃描在中途被酷澎擋下（' + JSON.stringify(scan.errors || []) + '），已停止、不會重試。\n' +
        '偶爾發生是正常的；如果連續好幾天都這樣，再回來調整。\n\n儀表板：' + DASHBOARD_URL);
    }
    try { saveDash_(); } catch (err) { clearDash_(); }
    return { ok: true, firstRun, hits: hits.length, normal: nNormal, outlet: nOutlet, watch: nWatch, brand: nBrand, offBrand };
  } finally {
    lock.releaseLock();
  }
}

// ---------------- 通知信 ----------------

function sendHits_(hits, date) {
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const money = (n) => '$' + Number(n).toLocaleString('en-US');
  const rows = hits.map((h) => {
    const url = 'https://www.tw.coupang.com' + h.url;
    let price;
    if (h.kind === 'outlet') {
      const save = h.newPrice ? Number(h.newPrice) - h.price : 0;
      price = '福利品 <b>' + money(h.price) + '</b>' + (h.newPrice ? '（全新 ' + money(h.newPrice) + '，省 ' + money(save) + '）' : '') +
        (h.grade ? '<br><span style="color:#8a6d00">' + esc(h.grade) + '・非全新品</span>' : '');
    } else {
      price = '<b>' + money(h.price) + '</b>';
    }
    return '<tr><td style="padding:10px 0;border-bottom:1px solid #eee">' +
      '<span style="color:#888;font-size:12px">' + esc(h.cat) + '・' + esc(h.reason) + '</span><br>' +
      '<a href="' + esc(url) + '" style="color:#222;text-decoration:none">' + esc(h.name) + '</a><br>' +
      '<span style="color:#c0392b">' + price + '</span></td></tr>';
  }).join('');
  const html = '<div style="font-family:system-ui,sans-serif;max-width:560px">' +
    '<h3 style="margin:0 0 8px">酷澎撿便宜雷達：' + hits.length + ' 件</h3>' +
    '<table style="width:100%;border-collapse:collapse">' + rows + '</table>' +
    '<p style="color:#888;font-size:12px">價格是掃描當下的數字，福利品數量少、可能已售完；購買前請以酷澎頁面為準。<br>' +
    '<a href="' + DASHBOARD_URL + '">打開儀表板</a></p></div>';
  MailApp.sendEmail({
    to: me_(),
    subject: '酷澎撿便宜：' + hits.slice(0, 2).map((h) => h.name.slice(0, 16)).join('、') + (hits.length > 2 ? ' 等 ' + hits.length + ' 件' : ''),
    htmlBody: html,
  });
}

// ---------------- 儀表板資料 ----------------

function getDashboardData() {
  const cfg = loadConfig_();
  // 福利品搜尋常順帶出現不相關的商品：名稱不含任何福利品關鍵字的主詞時標出來（不藏）
  const cores = cfg.outlet.map((k) => k.trim().split(/\s+/).pop().toLowerCase()).filter((k) => k.length >= 2);
  const date = today_();
  const items = getSheet_('items').getDataRange().getValues().slice(1).filter((r) => r[0]);
  const latestSeen = items.reduce((m, r) => { const d = fmtDate_(r[C.lastSeen]); return d > m ? d : m; }, '');
  const cutoff = addDays_(date, -45);
  // history 從 3.9 起只在變價時寫一筆，這裡把沒寫的日子補成上一次的價格（每天一個點），
  // 45 天前的最後一筆當起點，補到這件商品最後一次出現的那天
  const dayNo = (d) => Math.round(Date.parse(d + 'T00:00:00Z') / 86400000);
  const dayStr = (n) => new Date(n * 86400000).toISOString().slice(0, 10);
  const pts = {};
  getSheet_('history').getDataRange().getValues().slice(1).forEach((h) => {
    const d = fmtDate_(h[0]);
    if (!d || !h[1]) return;
    (pts[h[1]] = pts[h[1]] || {})[d] = Number(h[2]);
  });
  const cutNo = dayNo(cutoff);
  const fill = (key, until) => {
    const p = pts[key];
    if (!p) return {};
    const ds = Object.keys(p).sort();
    let i = 0, val = null;
    while (i < ds.length && ds[i] < cutoff) { val = p[ds[i]]; i++; }
    const start = val !== null ? cutNo : dayNo(ds[i] || cutoff);
    const end = Math.min(dayNo(until || date), dayNo(date));
    const out = {};
    for (let n = start; n <= end; n++) {
      const d = dayStr(n);
      if (d in p) val = p[d];
      if (val !== null) out[d] = val;
    }
    return out;
  };
  const cut30 = addDays_(date, -30);
  const median = (v) => { if (!v.length) return 0; const a = v.slice().sort((x, y) => x - y); const m = Math.floor(a.length / 2); return a.length % 2 ? a[m] : Math.round((a[m - 1] + a[m]) / 2); };
  const latestAt = items.reduce((m, r) => { const t = String(r[C.seenAt] || ''); return t > m ? t : m; }, '');
  const runs = getSheet_('runs').getDataRange().getValues().slice(1).filter((r) => r[0]);
  let last = null;
  for (let i = runs.length - 1; i >= 0; i--) {
    if (runs[i][1] === 'done' || runs[i][1] === 'blocked') { last = runs[i]; break; }
  }
  return {
    today: date,
    minDays: RULES.MIN_DAYS,
    outletMinPct: RULES.OUTLET_MIN_PCT,
    outletMinSave: RULES.OUTLET_MIN_SAVE,
    flashMinPct: RULES.FLASH_MIN_PCT,
    brandSalePct: RULES.BRAND_SALE_PCT,
    watch: Object.keys(WATCH).map((q) => ({ q, must: WATCH[q].must.join(' '), target: WATCH[q].target, note: WATCH[q].note })),
    lastRun: last ? {
      date: fmtDate_(last[0]), status: String(last[1]), finishedAt: fmtTime_(last[3]), device: String(last[4]),
      sec: Number(last[5]) || 0, normal: Number(last[6]) || 0, outlet: Number(last[7]) || 0, hits: Number(last[8]) || 0,
    } : null,
    items: items
      .filter((r) => latestSeen && daysBetween_(fmtDate_(r[C.lastSeen]), latestSeen) <= 1)
      .map((r) => {
        const sp = fill(String(r[C.key]), fmtDate_(r[C.lastSeen]));
        const days30 = Object.keys(sp).filter((d) => d >= cut30).map((d) => sp[d]);
        const seenAt = String(r[C.seenAt] || '');
        const kind = String(r[C.kind]);
        const nm = String(r[C.name]).toLowerCase();
        return {
          key: String(r[C.key]), kind: String(r[C.kind]), cat: String(r[C.cat]), name: String(r[C.name]),
          url: 'https://www.tw.coupang.com' + String(r[C.url]),
          days: Number(r[C.days]) || 0, lastPrice: Number(r[C.lastPrice]) || 0,
          minPrice: Number(r[C.minPrice]) || 0, maxPrice: Number(r[C.maxPrice]) || 0,
          newPrice: Number(r[C.newPrice]) || 0, ref: Number(r[C.ref]) || 0, grade: String(r[C.grade] || ''),
          hitDate: fmtDate_(r[C.hitDate]), hitReason: String(r[C.hitReason] || ''), img: String(r[C.img] || ''),
          keyword: String(r[C.keyword] || ''), target: r[C.kind] === 'watch' ? targetOf_(String(r[C.keyword])) : 0,
          spark: Object.keys(sp).sort().map((d) => sp[d]),
          typPrice: kind === 'outlet' ? 0 : median(days30),
          newState: String(r[C.newState] || ''),
          flashEnd: Number(r[C.flashEnd]) || 0,
          stale: latestAt ? seenAt !== latestAt : false,
          lastSeen: seenAt ? fmtTime_(seenAt) : fmtDate_(r[C.lastSeen]),
          offTopic: kind === 'outlet' && cores.length > 0 && !cores.some((c) => nm.indexOf(c) >= 0),
        };
      }),
  };
}

// ---------------- 儀表板快取：掃描完先做好，打開時直接給 ----------------
// 先放 CacheService（最多 6 小時），再放隱藏的「_dash」分頁（不會過期）。改設定分頁時自動清掉。

const DASH_CHUNK = 30000; // CacheService 每格最多 100KB，中文一字 3 bytes

function saveDash_() {
  const s = JSON.stringify(getDashboardData());
  const parts = [];
  for (let i = 0; i < s.length; i += DASH_CHUNK) parts.push(s.slice(i, i + DASH_CHUNK));
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('_dash');
  if (!sh) { sh = ss.insertSheet('_dash'); sh.hideSheet(); }
  sh.clearContents();
  ensureRows_(sh, parts.length);
  sh.getRange(1, 1, parts.length, 1).setNumberFormat('@').setValues(parts.map((p) => [p]));
  try {
    const c = CacheService.getScriptCache();
    const kv = { dash_n: String(parts.length) };
    parts.forEach((p, i) => { kv['dash_' + i] = p; });
    c.putAll(kv, 21600);
  } catch (e) { /* 快取放不下就只用分頁 */ }
  return s;
}

function readDash_() {
  try {
    const c = CacheService.getScriptCache();
    const n = Number(c.get('dash_n')) || 0;
    if (n) {
      const keys = []; for (let i = 0; i < n; i++) keys.push('dash_' + i);
      const got = c.getAll(keys);
      if (keys.every((k) => got[k])) return keys.map((k) => got[k]).join('');
    }
  } catch (e) { /* 改讀分頁 */ }
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('_dash');
  if (!sh || sh.getLastRow() < 1) return '';
  const s = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map((r) => String(r[0])).join('');
  return /^\{"today"/.test(s) ? s : '';
}

function clearDash_() {
  try { CacheService.getScriptCache().removeAll(['dash_n']); } catch (e) { /* 沒有快取 */ }
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('_dash');
  if (sh) sh.clearContents();
}

// 在「關鍵字」「規則」「追蹤清單」分頁改設定時，清掉快取，下次打開儀表板重算
function onEdit(e) {
  const n = e && e.range && e.range.getSheet().getName();
  if (n === '關鍵字' || n === '規則' || n === '追蹤清單' || n === '品牌館') clearDash_();
}

// history 同一天同一件只留一筆（同一天重掃時用新價格蓋掉舊的）
function writeTodayHistory_(sh, date, hist) {
  const last = sh.getLastRow();
  let first = last + 1;
  // 今天的資料都在最後面，往上找到今天的第一列
  const STEP = 1000;
  for (let end = last; end >= 2; end -= STEP) {
    const start = Math.max(2, end - STEP + 1);
    const dates = sh.getRange(start, 1, end - start + 1, 1).getValues();
    let i = dates.length - 1;
    while (i >= 0 && fmtDate_(dates[i][0]) === date) i--;
    first = start + i + 1;
    if (i >= 0) break;
  }
  const old = first <= last ? sh.getRange(first, 1, last - first + 1, H.history.length).getValues() : [];
  const merged = {};
  const order = [];
  old.concat(hist).forEach((r) => {
    if (!(r[1] in merged)) order.push(r[1]);
    merged[r[1]] = [date, r[1], r[2], r[3], r[4]];
  });
  const rows = order.map((k) => merged[k]);
  ensureRows_(sh, first + rows.length - 1);
  if (old.length > rows.length) sh.getRange(first + rows.length, 1, old.length - rows.length, H.history.length).clearContent();
  sh.getRange(first, 1, rows.length, H.history.length).setValues(rows);
}

// ---------------- 工具 ----------------

function getSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, H[name].length).setValues([H[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function ensureRows_(sh, n) {
  const max = sh.getMaxRows();
  if (n > max) sh.insertRowsAfter(max, n - max);
}

function appendRows_(sh, values) {
  const start = sh.getLastRow() + 1;
  ensureRows_(sh, start + values.length - 1);
  sh.getRange(start, 1, values.length, values[0].length).setValues(values);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function me_() { return Session.getEffectiveUser().getEmail(); }

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

const isDate_ = (v) => Object.prototype.toString.call(v) === '[object Date]';

function fmtDate_(v) {
  if (isDate_(v)) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v || '').slice(0, 10);
}

function fmtTime_(v) {
  if (!v) return '';
  const d = isDate_(v) ? v : new Date(v);
  return isNaN(d) ? String(v) : Utilities.formatDate(d, TZ, 'MM/dd HH:mm');
}

function daysBetween_(a, b) {
  if (!a || !b) return 9999;
  return Math.round((Date.parse(b) - Date.parse(a)) / 86400000);
}

function addDays_(d, n) {
  return Utilities.formatDate(new Date(Date.parse(d + 'T00:00:00+08:00') + n * 86400000), TZ, 'yyyy-MM-dd');
}

// ---------------- 可在試算表調整的設定（「關鍵字」「規則」分頁）----------------

const DEFAULT_OUTLET = ['咖啡機', '磨豆機', '濾杯', '手沖壺', '日本 咖啡杯', '日本 馬克杯', '日本 玻璃杯', '吹風機', '電動牙刷', '吸塵器', '滑鼠', '鍵盤'];
const DEFAULT_EXCLUDE = '筆電|筆記型電腦|Laptop|iPad|平板|嬰|幼兒|兒童|寶寶';
const WATCH = {};   // 追蹤清單：關鍵字 → { must: [...], target, note }
const BRAND_PREFIX = '品牌:';
// 搜尋方式的品牌：商品名要含品牌名或任一別名才收（12/18 搜 ORIGAMI 撈到一堆摺紙）。品牌館方式不套用（HARIO 館有 Zebrang 等子品牌）
const BRAND_MATCH = {};
const BRAND_ALIAS_HEADER = '別名（搜尋方式用：商品名要含品牌名或這裡任一個名字才收，多個用 | 分隔）';
const normName_ = (t) => String(t || '').toLowerCase().replace(/[\s\u3000]+/g, '');
function brandNameOk_(brand, name) {
  const keys = BRAND_MATCH[brand];
  if (!keys) return true;
  const n = normName_(name);
  return keys.some((k) => k && n.indexOf(k) >= 0);
}   // 品牌館商品的 keyword 欄寫成「品牌:KINTO」
const SORTS = { '價格低': 'salePriceAsc', '價格高': 'salePriceDesc', '熱銷': 'saleCountDesc', '最新': 'latestAsc' };
// 品牌名、分類、啟用、方式（品牌館／搜尋）、排序、備註（2026-12-18 實測：只有 HARIO、KINTO 有品牌館）
const DEFAULT_BRANDS = [
  ['HARIO 好璃奧', '咖啡器具', 1, '品牌館', '價格低 價格高', '酷澎品牌館最多給 17 頁（約 1,020 件），用兩種排序各翻一次'],
  ['KINTO', '杯子', 1, '品牌館', '', '整館約 12 頁'],
  ['Kalita', '咖啡器具', 1, '搜尋', '價格低', '酷澎沒有這個品牌館，搜尋最便宜的一頁（約 60 件）'],
  ['ORIGAMI', '咖啡器具', 1, '搜尋', '價格低', '酷澎沒有這個品牌館，搜尋最便宜的一頁（約 60 件）'],
  ['CAFEC', '咖啡器具', 1, '搜尋', '價格低', '酷澎沒有這個品牌館，搜尋最便宜的一頁（約 60 件）'],
];
const DEFAULT_WATCH = [
  ['Razer DeathAdder V3', 'DeathAdder V3', '', '想買，等降價'],
  ['Razer DeathAdder V4', 'DeathAdder V4', '', '想買，等降價'],
  ['家樂氏 醇粹巧莓', '醇粹巧莓', '', '纖穀脆 黑巧野莓（酷澎上的品名是「麥纖脆 醇粹巧莓」）'],
];
const RULE_NOTES = {
  MIN_DAYS: '一般商品累積幾天的價格後，才開始判斷降價',
  DROP_VS_MIN: '現價 ≤ 歷史最低 × 這個數字就通知（0.85 = 再低 15%）',
  DROP_VS_LAST: '現價 ≤ 上次價格 × 這個數字就通知（0.7 = 跌 30%）',
  OUTLET_DROP: '福利品價 ≤ 上次 × 這個數字就通知（0.9 = 再低 10%）',
  OUTLET_GONE_SCANS: '福利品缺席幾次掃描後又出現，算「重新上架」並通知',
  OUTLET_MIN_PCT: '福利品比全新便宜至少這個比例才通知（0.15 = 15%）',
  OUTLET_MIN_SAVE: '或比全新至少省這麼多錢（NT$）也通知；兩個條件任一達到即可',
  FLASH_MIN_PCT: '限時特價（有倒數計時）比劃線價便宜至少這個比例，就立刻列出（0.5 = 5 折以下）',
  BRAND_SALE_PCT: '品牌館商品比劃線價便宜至少這個比例，就立刻列出（0.5 = 5 折以下；品牌館看不出是不是限時）',
  EMAIL: '有好康時寄 Gmail 通知：1 = 寄，0 = 不寄（只在儀表板看）',
  MISSED_ALERT: '早上 8 點、傍晚 6 點那輪沒掃完就寄信提醒：1 = 寄，0 = 不寄（跟好康通知分開）',
  EXCLUDE: '商品名含這些字就不記錄，用 | 分隔',
};

function setupConfig_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName('關鍵字')) {
    const sh = ss.insertSheet('關鍵字', 0);
    const rows = [['關鍵字', '分類', '類型（一般／福利品）']];
    Object.keys(CAT).forEach((k) => rows.push([k, CAT[k], '一般']));
    DEFAULT_OUTLET.forEach((k) => rows.push([k, '福利品', '福利品']));
    sh.getRange(1, 1, rows.length, 3).setValues(rows);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 220);
  }
  if (!ss.getSheetByName('規則')) {
    const sh = ss.insertSheet('規則', 1);
    sh.getRange(1, 1, 1, 3).setValues([['設定', '數值', '說明']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(2, 260);
    sh.setColumnWidth(3, 420);
  }
  // 規則分頁缺的設定自動補上（新版加了新規則時用）
  const ruleSh = ss.getSheetByName('規則');
  const have = ruleSh.getDataRange().getValues().map((r) => String(r[0]));
  const add = Object.keys(RULE_NOTES).filter((k) => have.indexOf(k) < 0)
    .map((k) => [k, k === 'EXCLUDE' ? DEFAULT_EXCLUDE : RULES[k], RULE_NOTES[k]]);
  if (add.length) appendRows_(ruleSh, add);
  const oldB = ss.getSheetByName('品牌館');
  if (oldB && String(oldB.getRange(1, 7).getValue()) !== BRAND_ALIAS_HEADER) {
    oldB.getRange(1, 7).setValue(BRAND_ALIAS_HEADER).setFontWeight('bold'); // 3.10 之後補上別名欄
  }
  if (!ss.getSheetByName('品牌館')) {
    const sh = ss.insertSheet('品牌館');
    const rows = [['品牌名（品牌館要跟酷澎商品頁藍字一模一樣）', '分類', '啟用（1／0）', '方式（品牌館／搜尋）',
      '排序（價格低、價格高、熱銷、最新，可寫多個，空白＝預設）', '備註']].concat(DEFAULT_BRANDS);
    sh.getRange(1, 1, rows.length, 6).setValues(rows);
    sh.getRange(1, 7).setValue(BRAND_ALIAS_HEADER);
    sh.getRange(1, 1, 1, 7).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 220);
    sh.setColumnWidth(5, 300);
    sh.setColumnWidth(6, 380);
  }
  if (!ss.getSheetByName('追蹤清單')) {
    const sh = ss.insertSheet('追蹤清單', 0);
    const rows = [['搜尋關鍵字', '商品名稱要包含（空白分隔，可留空）', '目標價（到這個價以下就通知，可留空）', '備註']];
    DEFAULT_WATCH.forEach((w) => rows.push(w));
    sh.getRange(1, 1, rows.length, 4).setValues(rows);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 220);
    sh.setColumnWidth(2, 240);
    sh.setColumnWidth(3, 240);
  }
}

function targetOf_(q) { return (WATCH[q] && WATCH[q].target) || 0; }

function outletWorth_(price, newPrice, newState) {
  if (newState === 'cheaper') return false; // 全新反而比較便宜
  const np = Number(newPrice) || 0;
  if (!np) return true; // 不知道全新價時不擋
  const save = np - price;
  return save / np >= RULES.OUTLET_MIN_PCT || save >= RULES.OUTLET_MIN_SAVE;
}

// 讀兩個設定分頁：更新 CAT 與 RULES，並回傳給掃描腳本用的關鍵字清單
function loadConfig_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  setupConfig_(); // 舊試算表自動補上新分頁、新規則
  const cfg = { normal: [], outlet: [], watch: [], brands: [], exclude: DEFAULT_EXCLUDE };
  const kwSh = ss.getSheetByName('關鍵字');
  if (kwSh) {
    Object.keys(CAT).forEach((k) => delete CAT[k]);
    kwSh.getDataRange().getValues().slice(1).forEach((r) => {
      const kw = String(r[0] || '').trim();
      if (!kw) return;
      if (/福利/.test(String(r[2]))) cfg.outlet.push(kw);
      else { cfg.normal.push(kw); CAT[kw] = String(r[1] || '其他').trim() || '其他'; }
    });
  } else {
    cfg.normal = Object.keys(CAT);
    cfg.outlet = DEFAULT_OUTLET.slice();
  }
  Object.keys(WATCH).forEach((k) => delete WATCH[k]);
  const wSh = ss.getSheetByName('追蹤清單');
  if (wSh) {
    wSh.getDataRange().getValues().slice(1).forEach((r) => {
      const q = String(r[0] || '').trim();
      if (!q) return;
      const must = String(r[1] || '').trim().split(/\s+/).filter(Boolean);
      const target = Number(String(r[2] || '').replace(/[^\d.]/g, '')) || 0;
      WATCH[q] = { must, target, note: String(r[3] || '') };
      cfg.watch.push({ q, must });
    });
  }
  const bSh = ss.getSheetByName('品牌館');
  Object.keys(BRAND_MATCH).forEach((k) => delete BRAND_MATCH[k]);
  if (bSh) {
    bSh.getDataRange().getValues().slice(1).forEach((r) => {
      const name = String(r[0] || '').trim();
      if (!name || String(r[2]).trim() === '0') return;   // 啟用欄寫 0 就不掃
      const cat = String(r[1] || '').trim() || '其他';
      const mode = /搜尋/.test(String(r[3])) ? 'search' : 'brandshop';
      const sorts = String(r[4] || '').split(/[\s,，、／/]+/).map((t) => SORTS[t.trim()]).filter(Boolean);
      cfg.brands.push({ name, cat, mode, sorts: sorts.length ? sorts : (mode === 'search' ? ['salePriceAsc'] : ['']) });
      if (mode === 'search') {
        BRAND_MATCH[name] = [name].concat(String(r[6] || '').split(/[|｜]/)).map(normName_).filter(Boolean);
      }
      CAT[BRAND_PREFIX + name] = cat;
    });
  }
  const ruleSh = ss.getSheetByName('規則');
  if (ruleSh) {
    ruleSh.getDataRange().getValues().slice(1).forEach((r) => {
      const k = String(r[0] || '').trim();
      if (k === 'EXCLUDE') cfg.exclude = String(r[1] || '');
      else if (k in RULES && r[1] !== '' && !isNaN(Number(r[1]))) RULES[k] = Number(r[1]);
    });
  }
  cfg.flashMinPct = RULES.FLASH_MIN_PCT;
  return cfg;
}
