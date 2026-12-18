// 用法：node tests/mock_test.js gas/Code.gs  （模擬 Apps Script 與 Sheets，跑多天掃描驗證判斷與通知邏輯）
// 模擬 Apps Script 環境，跑多天掃描驗證 Code.gs 邏輯
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');

const toCell = (v) => {
  if (typeof v === 'string') {
    if (v.startsWith("'")) return v.slice(1);
    if (/^\d{4}-\d{2}-\d{2}$/.test(v)) return new Date(Date.parse(v + 'T00:00:00+08:00'));
    if (/^-?\d+(\.\d+)?$/.test(v) && v.length < 16) return Number(v);
  }
  return v;
};

class Sheet {
  constructor(name) { this.name = name; this.data = []; this.maxRows = 1000; }
  getLastRow() { return this.data.length; }
  getLastColumn() { return this.data.reduce((m, r) => Math.max(m, r.length), 0); }
  getMaxRows() { return this.maxRows; }
  insertRowsAfter(after, n) { this.maxRows += n; }
  setFrozenRows() {}
  setColumnWidth() {}
  clearContents() { this.data = []; return this; }
  clear() { this.data = []; return this; }
  getName() { return this.name; }
  deleteRows(start, n) { this.data.splice(start - 1, n); }
  width() { return this.data.reduce((m, r) => Math.max(m, r.length), 0); }
  getDataRange() { return this.getRange(1, 1, Math.max(this.data.length, 1), Math.max(this.width(), 1)); }
  getRange(r, c, nr = 1, nc = 1) {
    const sh = this;
    if (r + nr - 1 > sh.maxRows) throw new Error(`range out of bounds: ${sh.name} row ${r + nr - 1} > ${sh.maxRows}`);
    return {
      getValues() {
        const out = [];
        for (let i = 0; i < nr; i++) {
          const row = sh.data[r - 1 + i] || [];
          const o = [];
          for (let j = 0; j < nc; j++) o.push(row[c - 1 + j] === undefined ? '' : row[c - 1 + j]);
          out.push(o);
        }
        return out;
      },
      setValues(vals) {
        assert.strictEqual(vals.length, nr, 'row count mismatch');
        vals.forEach((row, i) => {
          assert.strictEqual(row.length, nc, 'col count mismatch');
          sh.data[r - 1 + i] = sh.data[r - 1 + i] || [];
          row.forEach((v, j) => { sh.data[r - 1 + i][c - 1 + j] = toCell(v); });
        });
        return this;
      },
      clearContent() {
        for (let i = 0; i < nr; i++) {
          const row = sh.data[r - 1 + i];
          if (row) for (let j = 0; j < nc; j++) row[c - 1 + j] = '';
        }
        // 去掉尾端空列，模擬 getLastRow
        while (sh.data.length && sh.data[sh.data.length - 1].every((v) => v === '' || v === undefined)) sh.data.pop();
        return this;
      },
      setFontWeight() { return this; },
      getValue() { return this.getValues()[0][0]; },
      setValue(v) { return this.setValues([[v]]); },
      setNumberFormat() { return this; },
    };
  }
}

const sheets = {};
const ss = {
  getSheetByName: (n) => sheets[n] || null,
  insertSheet: (n) => (sheets[n] = new Sheet(n)),
  deleteSheet: (s) => { delete sheets[s.name]; },
  setSpreadsheetTimeZone() {},
};
const props = {};
const mails = [];
const pad = (n) => String(n).padStart(2, '0');

const ctx = {
  console,
  SpreadsheetApp: { getActiveSpreadsheet: () => ss },
  PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  Utilities: {
    getUuid: () => '12345678-aaaa-bbbb-cccc-1234567890ab',
    formatDate(d, tz, fmt) {
      const t = new Date(d.getTime() + 8 * 3600000);
      const Y = t.getUTCFullYear(), M = pad(t.getUTCMonth() + 1), D = pad(t.getUTCDate());
      if (fmt === 'yyyy-MM-dd') return `${Y}-${M}-${D}`;
      if (fmt === 'MM/dd HH:mm') return `${M}/${D} ${pad(t.getUTCHours())}:${pad(t.getUTCMinutes())}`;
      throw new Error('fmt ' + fmt);
    },
  },
  MailApp: { sendEmail: (a, b, c) => mails.push(typeof a === 'object' ? a : { to: a, subject: b, body: c }), getRemainingDailyQuota: () => 100 },
  Session: { getEffectiveUser: () => ({ getEmail: () => 'lun@example.com' }) },
  ScriptApp: { getService: () => ({ getUrl: () => 'https://script.google.com/macros/s/X/exec' }) },
  ContentService: { createTextOutput: (s) => ({ s, setMimeType() { return this; } }), MimeType: { JSON: 'json' } },
  HtmlService: {},
  Logger: { log: (m) => console.log('[Logger]', m) },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(process.argv[2], 'utf8'), ctx, { filename: 'Code.gs' });

let FAKE = '2026-12-14';
vm.runInContext('today_ = () => __FAKE()', Object.assign(ctx, { __FAKE: () => FAKE }));
// 3.10：哪一輪由測試指定（不看真實時間），舊資料沒有 slot 欄時也用這個
let SLOT = '早上';
vm.runInContext('slotOfTime_ = () => __SLOT()', Object.assign(ctx, { __SLOT: () => SLOT }));

const post = (body) => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify({ secret: props.SECRET, ...body }) } }).s);

// --- setup ---
ctx.setup();
sheets['規則'].data.find((x) => x[0] === 'EMAIL')[1] = 1; // 既有測試都在寄信開啟下跑
assert.ok(props.SECRET && props.SECRET.length >= 16);
assert.deepStrictEqual(Object.keys(sheets).sort(), ['history', 'items', 'runs', '規則', '關鍵字', '追蹤清單', '品牌館'].sort());
assert.ok(sheets['規則'].data.some((r) => r[0] === 'OUTLET_MIN_SAVE'));
assert.strictEqual(sheets['關鍵字'].data.length, 1 + 15 + 12);
// claim 會回傳關鍵字清單
FAKE = '2026-12-01';
let kc = post({ action: 'claim', device: 'x' });
assert.strictEqual(kc.keywords.normal.length, 15); assert.strictEqual(kc.keywords.outlet.length, 12);
assert.deepStrictEqual(kc.keywords.watch.map((w) => w.q), ['Razer DeathAdder V3', 'Razer DeathAdder V4', '家樂氏 醇粹巧莓']);
assert.deepStrictEqual(kc.keywords.watch[0].must, ['DeathAdder', 'V3']);
assert.match(kc.keywords.exclude, /筆電/);
sheets.runs.data.splice(1);

// 錯誤 secret
assert.strictEqual(JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify({ secret: 'x', action: 'claim' }) } }).s).ok, false);

const mk = (id, price, extra = {}) => ({ id: String(id), url: `/products/p-${id}`, name: `商品${id}`, price, ref: null, direct: true, grade: null, condLow: null, ...extra });
const scanFor = (prices, outlet) => ({
  ts: 'x', sec: 60, errors: [], blocked: false,
  normal: { 'HARIO 濾杯': [mk(111111111111111, prices.a), mk(222222222222222, prices.b, { ref: 999 })], '舒潔 衛生紙': [mk(333333333333333, prices.c)] },
  outlet: { '咖啡機': outlet.map(([id, np, low]) => mk(id, np, { condLow: low, grade: '盒損福利品 – 全新未開封' })) },
});

function day(date, prices, outlet, device = '公司') {
  FAKE = date;
  const c = post({ action: 'claim', device });
  assert.ok(c.ok && c.run, `claim should run on ${date}: ${JSON.stringify(c)}`);
  const c2 = post({ action: 'claim', device: '家裡' });
  assert.ok(c2.ok && !c2.run && c2.reason === 'running', 'second device blocked while running');
  const r = post({ action: 'submit', device, scan: scanFor(prices, outlet) });
  assert.ok(r.ok, JSON.stringify(r));
  const c3 = post({ action: 'claim', device: '家裡' });
  assert.ok(c3.ok && !c3.run && c3.reason === 'done', 'done for the day');
  return r;
}

const base = { a: 500, b: 300, c: 400 };
const O1 = [[900000000000001, 40000, 36000]];

// Day 1：首輪，不通知
let r = day('2026-12-14', base, O1);
assert.strictEqual(r.firstRun, true); assert.strictEqual(r.hits, 0); assert.strictEqual(mails.length, 0);
// 同一商品出現在兩個關鍵字時要去重
FAKE = '2026-12-14';

// Day 2–7：價格不變；Day 3 出現新福利品 → 通知
for (let d = 15; d <= 20; d++) {
  const outlet = d >= 16 ? [...O1, [900000000000002, 20000, 18000]] : O1;
  r = day(`2026-12-${d}`, base, outlet);
  if (d === 16) { assert.strictEqual(r.hits, 1, 'new outlet hit'); assert.match(mails.at(-1).htmlBody, /商品900000000000002/); assert.match(mails.at(-1).htmlBody, /新福利品/); }
  else assert.strictEqual(r.hits, 0, `no hits day ${d}`);
}
// Day 6 (12/19) 一般商品未滿 7 天時即使跌 40% 也不通知 —— 另外驗證
// Day 8 (12/21)：A 跌 20%（比歷史最低再低）→ 通知；福利品1 再降 15% → 通知
mails.length = 0;
r = day('2026-12-21', { ...base, a: 400 }, [[900000000000001, 40000, 30600], [900000000000002, 20000, 18000]]);
assert.strictEqual(r.hits, 2, JSON.stringify(r));
assert.strictEqual(mails.length, 1);
assert.match(mails[0].htmlBody, /比歷史最低 \$500 再低 20%/);
assert.match(mails[0].htmlBody, /福利品降價 \$36000 → \$30600/);
assert.match(mails[0].htmlBody, /https:\/\/www\.tw\.coupang\.com\/products\/p-111111111111111/);

// Day 9：價格維持 → 不重複通知
mails.length = 0;
r = day('2026-12-22', { ...base, a: 400 }, [[900000000000001, 40000, 30600], [900000000000002, 20000, 18000]]);
assert.strictEqual(r.hits, 0); assert.strictEqual(mails.length, 0);

// Day 10：再跌 → 但未達「比歷史最低 400 再低 15%」(380 > 340)，也未達比上次跌 30% → 不通知
r = day('2026-12-23', { ...base, a: 380 }, [[900000000000002, 20000, 18000]]);
assert.strictEqual(r.hits, 0);

// Day 11：衛生紙比上次跌 35% → 通知
mails.length = 0;
r = day('2026-12-24', { ...base, a: 380, c: 260 }, [[900000000000002, 20000, 18000]]);
assert.strictEqual(r.hits, 1); assert.match(mails[0].htmlBody, /比歷史最低 \$400 再低 35%/);

// Day 15：福利品1 在 12/23、12/24 兩次掃描都缺席後重新上架 → 通知；
// 福利品2 只是 12/25–27 沒開電腦（沒掃描）→ 不應誤判為重新上架
mails.length = 0;
r = day('2026-12-28', { ...base, a: 380, c: 260 }, [[900000000000001, 40000, 30600], [900000000000002, 20000, 18000]]);
assert.strictEqual(r.hits, 1); assert.match(mails[0].htmlBody, /福利品重新上架/);

// 被擋：狀態 blocked、寄警告信、當天不再跑
mails.length = 0;
FAKE = '2026-12-29';
assert.ok(post({ action: 'claim', device: '家裡' }).run);
const blockedScan = { ...scanFor(base, []), blocked: true, errors: [{ q: '濾杯', status: 403 }], normal: { 'HARIO 濾杯': [mk(111111111111111, 380)] } };
r = post({ action: 'submit', device: '家裡', scan: blockedScan });
assert.ok(r.ok); assert.ok(mails.some((m) => /擋下/.test(m.subject)));
assert.strictEqual(post({ action: 'claim', device: '公司' }).run, false);

// force 重跑
assert.strictEqual(post({ action: 'claim', device: '公司', force: true }).run, true);

// 認領逾時：claim 後 21 分鐘沒交 → 別台可接手（3.9 起逾時 20 分鐘）
FAKE = '2026-12-30';
assert.ok(post({ action: 'claim', device: '公司' }).run);
const rr = sheets.runs.data.at(-1); rr[2] = new Date(Date.now() - 21 * 60000).toISOString();
assert.ok(post({ action: 'claim', device: '家裡' }).run, 'stale claim can be taken over');

// 儀表板資料
const d = ctx.getDashboardData();
JSON.stringify(d); // 必須可序列化
assert.ok(d.lastRun && d.lastRun.status === 'blocked');
const a = d.items.find((x) => x.key === 'normal:111111111111111');
assert.ok(a, 'item a in dashboard');
assert.strictEqual(a.lastPrice, 380); assert.strictEqual(a.minPrice, 380); assert.strictEqual(a.maxPrice, 500);
assert.ok(a.spark.length >= 10, 'spark history ' + a.spark.length);
assert.ok(!d.items.some((x) => x.lastPrice instanceof Date));
const idCell = sheets.items.data[1][1];
assert.strictEqual(typeof idCell, 'string', 'id kept as text');
// 改設定：新增關鍵字、改門檻，不用動程式
sheets['關鍵字'].data.push(['Fellow 手沖壺', '咖啡器具', '一般'], ['空氣清淨機', '福利品', '福利品']);
sheets['規則'].data.find((r) => r[0] === 'MIN_DAYS')[1] = 3;
FAKE = '2027-01-05';
kc = post({ action: 'claim', device: '公司' });
assert.ok(kc.keywords.normal.includes('Fellow 手沖壺') && kc.keywords.outlet.includes('空氣清淨機'));
assert.strictEqual(kc.keywords.outlet.includes('Fellow 手沖壺'), false);
const sc = { ts: 'x', sec: 1, errors: [], blocked: false, normal: { 'Fellow 手沖壺': [mk(555555555555555, 3000)] }, outlet: {} };
post({ action: 'submit', device: '公司', scan: sc });
assert.strictEqual(sheets.items.data.find((r) => r[0] === 'normal:555555555555555')[3], '咖啡器具');
assert.strictEqual(ctx.getDashboardData().minDays, 3);
// 福利品門檻：省 10% 且 < $1,500 → 只記錄不通知；省 20% → 通知
mails.length = 0;
FAKE = '2027-01-06';
assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: { ts: 'x', sec: 1, errors: [], blocked: false, normal: {},
  outlet: { '吹風機': [mk(700000000000001, 5000, { condLow: 4500, grade: 'g' }), mk(700000000000002, 5000, { condLow: 3900, grade: 'g' })] } } });
assert.strictEqual(r.hits, 1, 'only the 22% outlet item notifies'); assert.match(mails[0].htmlBody, /商品700000000000002/);
assert.doesNotMatch(mails[0].htmlBody, /商品700000000000001/);
// 規則改門檻後生效
sheets['規則'].data.find((x) => x[0] === 'OUTLET_MIN_PCT')[1] = 0.05;

// 追蹤清單：設目標價 1500；1600 不通知，1490 通知，隔天同價不重複
sheets['追蹤清單'].data.find((x) => x[0] === 'Razer DeathAdder V3')[2] = 'NT$1,500';
const wscan = (p) => ({ ts: 'x', sec: 1, errors: [], blocked: false, normal: {}, outlet: {}, watch: { 'Razer DeathAdder V3': [mk(800000000000001, p, { name: 'RAZER DeathAdder V3 滑鼠' })] } });
mails.length = 0;
FAKE = '2027-01-07'; assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: wscan(1600) }); assert.strictEqual(r.hits, 0); assert.strictEqual(r.watch, 1);
FAKE = '2027-01-08'; assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: wscan(1490) }); assert.strictEqual(r.hits, 1); assert.match(mails[0].htmlBody, /到目標價 \$1500 以下/);
FAKE = '2027-01-09'; assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: wscan(1490) }); assert.strictEqual(r.hits, 0, 'no repeat at same price');
const dd = ctx.getDashboardData();
assert.strictEqual(dd.outletMinPct, 0.05);
const wi = dd.items.find((x) => x.key === 'watch:800000000000001');
assert.ok(wi && wi.cat === '追蹤清單' && wi.target === 1500, JSON.stringify(wi));
assert.strictEqual(dd.watch.length, 3);
// 寄信關閉：有好康也不寄
sheets['規則'].data.find((x) => x[0] === 'EMAIL')[1] = 0;
mails.length = 0;
FAKE = '2027-01-10'; assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: wscan(1200) });
assert.strictEqual(r.hits, 1); assert.strictEqual(mails.length, 0, 'email off');

// 限時特價：有倒數、比劃線價便宜 ≥ 50% → 第一天就算好康；不到 50%、倒數已過 → 不算；同價不重複
sheets['規則'].data.find((x) => x[0] === 'EMAIL')[1] = 1;
assert.ok(sheets['規則'].data.some((x) => x[0] === 'FLASH_MIN_PCT' && x[1] === 0.5), 'FLASH_MIN_PCT added to 規則');
// 舊資料列比較短（還沒有 flashEnd 欄）也要能寫回
sheets.items.data.forEach((row, i) => { if (i > 0) row.length = 22; });
sheets.items.data[0].length = 22;
const later = Date.now() + 5 * 3600000;
const fscan = (extra) => ({ ts: 'x', sec: 1, errors: [], blocked: false, outlet: {}, normal: { 'HARIO 濾杯': [
  mk(610000000000001, 112, { ref: 324, flashEnd: later, name: '睡蓮肋骨組' }),   // −65% 限時
  mk(610000000000002, 427, { ref: 475, flashEnd: later }),                      // −10% 限時，不算
  mk(610000000000003, 100, { ref: 400, flashEnd: Date.now() - 1000 }),          // 倒數已過，不算
  ...(extra || []),
] } });
mails.length = 0;
FAKE = '2027-01-11'; assert.ok(post({ action: 'claim', device: '公司' }).run);
kc = post({ action: 'claim', device: '公司', force: true });
assert.strictEqual(kc.keywords.flashMinPct, 0.5, 'claim returns flashMinPct');
r = post({ action: 'submit', device: '公司', scan: fscan() });
assert.strictEqual(r.hits, 1, 'only the −65% flash item: ' + JSON.stringify(r));
assert.match(mails[0].htmlBody, /限時特價 −65%/);
assert.strictEqual(sheets.items.data[0].at(-1), 'flashEnd', 'header has flashEnd');
assert.ok(sheets.items.data.every((row) => row.length === sheets.items.data[0].length), 'all rows same width');
let fd = ctx.getDashboardData();
let fi = fd.items.find((x) => x.key === 'normal:610000000000001');
assert.strictEqual(fd.flashMinPct, 0.5);
assert.strictEqual(fi.flashEnd, later); assert.strictEqual(fi.ref, 324); assert.strictEqual(fi.hitReason, '限時特價 −65%');
assert.strictEqual(fd.items.find((x) => x.key === 'normal:610000000000003').flashEnd, 0, 'expired countdown not kept');
// 隔天同價還在限時 → 不重複通知；限時結束後 flashEnd 清掉
mails.length = 0;
FAKE = '2027-01-12'; assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: fscan() });
assert.strictEqual(r.hits, 0, 'no repeat at same flash price'); assert.strictEqual(mails.length, 0);
FAKE = '2027-01-13'; assert.ok(post({ action: 'claim', device: '公司' }).run);
const ended = fscan(); ended.normal['HARIO 濾杯'][0] = mk(610000000000001, 324, { ref: null, name: '睡蓮肋骨組' });
r = post({ action: 'submit', device: '公司', scan: ended });
fi = ctx.getDashboardData().items.find((x) => x.key === 'normal:610000000000001');
assert.strictEqual(fi.flashEnd, 0, 'flash cleared after sale ends');
// 舊版腳本（沒有 flashEnd）照常運作
FAKE = '2027-01-14'; assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: { ts: 'x', sec: 1, errors: [], blocked: false, outlet: {}, normal: { 'HARIO 濾杯': [mk(610000000000001, 300, { ref: 900 })] } } });
assert.ok(r.ok); assert.strictEqual(r.hits, 0, 'no flashEnd → no flash hit');
// ---------- 3.9 品牌館 ----------
// 品牌館分頁：預設 5 個品牌，claim 回傳方式和排序；啟用寫 0 的不掃
assert.ok(sheets['品牌館'], '品牌館 tab created');
kc = post({ action: 'claim', device: '公司', force: true });
const bh = kc.keywords.brands.find((b) => b.name === 'HARIO 好璃奧');
assert.deepStrictEqual(JSON.parse(JSON.stringify(bh)), { name: 'HARIO 好璃奧', cat: '咖啡器具', mode: 'brandshop', sorts: ['salePriceAsc', 'salePriceDesc'] });
assert.deepStrictEqual(kc.keywords.brands.find((b) => b.name === 'KINTO').sorts, ['']);
assert.deepStrictEqual(JSON.parse(JSON.stringify(kc.keywords.brands.find((b) => b.name === 'Kalita'))), { name: 'Kalita', cat: '咖啡器具', mode: 'search', sorts: ['salePriceAsc'] });
sheets['品牌館'].data.find((x) => x[0] === 'CAFEC')[2] = 0;
kc = post({ action: 'claim', device: '公司', force: true });
assert.strictEqual(kc.keywords.brands.some((b) => b.name === 'CAFEC'), false, 'disabled brand skipped');
assert.ok(sheets['規則'].data.some((x) => x[0] === 'BRAND_SALE_PCT' && x[1] === 0.5), 'BRAND_SALE_PCT added to 規則');
// 品牌館：比劃線價便宜 ≥ 50% 第一天就列出；40% 不算；關鍵字掃描已有的同一件不重複
const bscan = (mui) => ({ ts: 'x', sec: 1, errors: [], blocked: false, outlet: {},
  normal: { 'HARIO 濾杯': [mk(610000000000001, 300, { ref: 900 })] },
  brand: { KINTO: [mk(720000000000001, mui, { ref: 905, name: 'KINTO MUI 杯盤組 咖啡棕', direct: false }),
                   mk(720000000000002, 600, { ref: 1000 }),
                   mk(610000000000001, 300, { ref: 900 })] } });
mails.length = 0;
FAKE = '2027-01-15'; assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: bscan(362) });
assert.strictEqual(r.hits, 1, 'MUI −60% only: ' + JSON.stringify(r));
assert.strictEqual(r.brand, 2, 'brand count excludes item already seen in keyword scan');
assert.match(mails[0].htmlBody, /品牌館特價 −60%/);
const muiRow = sheets.items.data.find((x) => x[0] === 'normal:720000000000001');
assert.strictEqual(muiRow[3], '杯子'); assert.strictEqual(muiRow[4], '品牌:KINTO');
let bd = ctx.getDashboardData();
assert.strictEqual(bd.brandSalePct, 0.5);
assert.strictEqual(bd.items.find((x) => x.key === 'normal:720000000000001').hitReason, '品牌館特價 −60%');
// history 只在變價時寫：隔兩天同價 → 不新增；第四天變價 → 加一筆；儀表板補成每天一個點
const hcount = (k) => sheets.history.data.filter((x) => x[1] === k).length;
assert.strictEqual(hcount('normal:720000000000001'), 1);
for (const dd of ['2027-01-16', '2027-01-17']) {
  FAKE = dd; assert.ok(post({ action: 'claim', device: '公司' }).run);
  r = post({ action: 'submit', device: '公司', scan: bscan(362) });
  assert.strictEqual(r.hits, 0, 'no repeat at same price');
}
assert.strictEqual(hcount('normal:720000000000001'), 1, 'unchanged price writes no history');
FAKE = '2027-01-18'; assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: bscan(905) });
assert.strictEqual(hcount('normal:720000000000001'), 2, 'price change writes history');
bd = ctx.getDashboardData();
const mi = bd.items.find((x) => x.key === 'normal:720000000000001');
assert.strictEqual(JSON.stringify(mi.spark), '[362,362,362,905]', 'spark filled daily');
assert.strictEqual(mi.typPrice, 362, 'median of filled days (3 days at 362, 1 at 905)');
// 同一天重掃同價不會多寫
r = post({ action: 'submit', device: '公司', scan: bscan(905) });
assert.strictEqual(hcount('normal:720000000000001'), 2);
// ---------- 3.10：一天兩輪、哪台先認領就由哪台掃 ----------
FAKE = '2027-02-01'; SLOT = '早上';
assert.ok(post({ action: 'claim', device: '公司' }).run, 'morning claim');
assert.strictEqual(sheets.runs.data[0].length, 11, 'runs header gets slot column');
assert.strictEqual(sheets.runs.data[0][10], 'slot');
assert.strictEqual(post({ action: 'claim', device: '家裡' }).reason, 'running', 'home skips while office scans');
assert.ok(post({ action: 'submit', device: '公司', scan: scanFor(base, []) }).ok);
assert.strictEqual(sheets.runs.data.at(-1)[10], '早上'); assert.strictEqual(sheets.runs.data.at(-1)[1], 'done');
assert.strictEqual(post({ action: 'claim', device: '家裡' }).reason, 'done', 'morning done for both devices');
SLOT = '傍晚';
let pc = post({ action: 'claim', device: '家裡' });
assert.ok(pc.run && pc.slot === '傍晚', 'evening slot runs after morning done');
assert.strictEqual(post({ action: 'claim', device: '公司' }).reason, 'running');
assert.ok(post({ action: 'submit', device: '家裡', scan: scanFor(base, []) }).ok);
assert.strictEqual(sheets.runs.data.at(-1)[10], '傍晚');
assert.strictEqual(post({ action: 'claim', device: '公司' }).reason, 'done', 'evening done');

// 漏掃提醒：那輪沒有 done 才寄，同一輪只寄一次；MISSED_ALERT=0 不寄
const H8 = (h) => { ctx.__HOUR = h; };
vm.runInContext('(() => { const f = Utilities.formatDate; Utilities.formatDate = (d, tz, fmt) => fmt === "H" && globalThis.__HOUR != null ? String(globalThis.__HOUR) : f(d, tz, fmt); })()', ctx);
mails.length = 0;
H8(8); ctx.checkMissed(); assert.strictEqual(mails.length, 0, 'morning done → no mail');
H8(18); ctx.checkMissed(); assert.strictEqual(mails.length, 0, 'evening done → no mail');
FAKE = '2027-02-02';
H8(8); ctx.checkMissed();
assert.strictEqual(mails.length, 1); assert.ok(/早上的掃描沒有完成/.test(mails[0].subject)); assert.ok(/完全沒有開始/.test(mails[0].body));
ctx.checkMissed(); assert.strictEqual(mails.length, 1, 'only once per slot');
SLOT = '傍晚'; assert.ok(post({ action: 'claim', device: '公司' }).run);
H8(18); ctx.checkMissed();
assert.strictEqual(mails.length, 2); assert.ok(/傍晚/.test(mails[1].subject)); assert.ok(/沒有跑完/.test(mails[1].body));
const ruleRows = sheets['規則'].data; const ma = ruleRows.findIndex((r) => r[0] === 'MISSED_ALERT');
assert.ok(ma > 0, 'MISSED_ALERT in 規則'); ruleRows[ma][1] = 0;
FAKE = '2027-02-03'; H8(8); ctx.checkMissed(); assert.strictEqual(mails.length, 2, 'MISSED_ALERT 0 → no mail');
ruleRows[ma][1] = 1; ctx.__HOUR = null; SLOT = '早上';

// ---------- 搜尋方式的品牌：商品名要含品牌名或別名才收（品牌館方式不套用） ----------
const kal = sheets['品牌館'].data.find((x) => x[0] === 'Kalita');
assert.ok(String(sheets['品牌館'].data[0][6]).startsWith('別名'), 'alias header added');
kal[6] = 'カリタ｜卡莉塔';
FAKE = '2027-03-01'; SLOT = '早上';
assert.ok(post({ action: 'claim', device: '公司' }).run);
r = post({ action: 'submit', device: '公司', scan: { ts: 'x', sec: 1, errors: [], blocked: false, outlet: {}, normal: {},
  brand: { Kalita: [mk(730000000000001, 500, { ref: 600, name: 'KALITA 手沖濾杯 102' }),
                    mk(730000000000002, 50, { ref: 100, name: '星星摺紙 100張' }),
                    mk(730000000000003, 800, { ref: 900, name: 'カリタ 細口壺' }),
                    mk(730000000000004, 700, { ref: 900, name: '卡 莉塔 磨豆機' })],
           KINTO: [mk(730000000000005, 300, { ref: 400, name: 'Zebrang 杯子' })] } } });
assert.ok(r.ok);
assert.strictEqual(r.offBrand, 1, 'only the origami-paper item dropped: ' + JSON.stringify(r));
const has = (id) => sheets.items.data.some((x) => x[0] === 'normal:' + id);
assert.ok(has(730000000000001), 'brand name, case-insensitive');
assert.ok(!has(730000000000002), 'off-brand dropped');
assert.ok(has(730000000000003), 'alias match');
assert.ok(has(730000000000004), 'spaces ignored');
assert.ok(has(730000000000005), 'brand-shop mode not filtered');

console.log('items rows:', sheets.items.data.length - 1, '| history rows:', sheets.history.data.length - 1, '| runs:', sheets.runs.data.length - 1);
console.log('dashboard items:', d.items.length, '| sample:', JSON.stringify(a).slice(0, 200));
console.log('ALL TESTS PASSED');
