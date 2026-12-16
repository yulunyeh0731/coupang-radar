// 用 node 跑：node tests/userscript_test.js
// 測腳本 searchPage 怎麼判斷「被擋」。不連酷澎，fetch 是假的。
const fs = require('fs');
const assert = require('assert');
const src = fs.readFileSync(__dirname + '/../coupang-radar.user.js', 'utf8');
const pick = (start, end) => { const i = src.indexOf(start); const j = src.indexOf(end, i); assert.ok(i >= 0 && j > i, 'find ' + start); return src.slice(i, j); };
const version = (src.match(/@version\s+(\S+)/) || [])[1];
const code = [
  src.match(/  const EMPTY_PAGE_BYTES = .*\n/)[0],
  pick('  async function searchPage', '  // ---------- 福利品'),
  'return searchPage;',
].join('\n');
let next;
const fakeFetch = async () => ({ status: next.status, text: async () => next.body });
const parse = () => [{ id: '1' }];
const searchPage = new Function('fetch', 'parse', code)(fakeFetch, parse);
const run = async (status, body) => { next = { status, body }; const scan = { errors: [], blocked: false }; const r = await searchPage('濾杯', false, scan, null); return { r, scan }; };

(async () => {
  assert.strictEqual(version, '3.7');
  // 正常搜尋頁：有商品清單，不算被擋
  let t = await run(200, '<ul id="product-list">' + 'x'.repeat(700000) + '</ul>');
  assert.strictEqual(t.r.length, 1); assert.strictEqual(t.scan.blocked, false); assert.strictEqual(t.scan.errors.length, 0);
  // 12/16 實測：200 但只有約 3KB、沒有商品清單 → 被擋
  t = await run(200, '<html>' + 'x'.repeat(3080) + '</html>');
  assert.strictEqual(t.r.length, 0); assert.strictEqual(t.scan.blocked, true);
  assert.ok(/empty page/.test(t.scan.errors[0].note), 'note says empty page');
  // 大頁面但沒有商品清單（例如查無結果）→ 記錯誤、不算被擋
  t = await run(200, '<html>' + 'x'.repeat(400000) + '</html>');
  assert.strictEqual(t.scan.blocked, false); assert.strictEqual(t.scan.errors[0].note, 'no product list');
  // 403 / 429 照舊算被擋
  t = await run(403, ''); assert.strictEqual(t.scan.blocked, true);
  t = await run(429, ''); assert.strictEqual(t.scan.blocked, true);
  // 網路錯誤（fetch 丟例外）→ 記錯誤、不算被擋
  const se = new Function('fetch', 'parse', code)(async () => { throw new Error('net'); }, parse);
  const scan = { errors: [], blocked: false }; await se('x', false, scan, null);
  assert.strictEqual(scan.blocked, false); assert.strictEqual(scan.errors[0].status, 'error');
  console.log('USERSCRIPT TESTS PASSED');
})().catch((e) => { console.error(e); process.exit(1); });
