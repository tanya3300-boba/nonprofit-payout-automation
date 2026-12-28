const test = require('node:test'), assert = require('node:assert/strict');
const { createApp } = require('./gas-mock');
const { INBOX_HEADERS, settings, payees, forward, messages } = require('./fixtures');
const H = Object.fromEntries(INBOX_HEADERS.map((h, i) => [h, i]));
const NOW = '2026-12-24T04:00:00Z';
const app = (o = {}) => createApp({ now: NOW, ...o, sheets: { 請款收件匣: [INBOX_HEADERS], 受款人名單: payees, 設定: settings(o.cfg), 系統紀錄: [['時間']], ...o.sheets } });
const RUN = Date.UTC(2027, 0, 11);
const ymd = d => `${d.getFullYear()}-${d.getMonth() + 1}-${d.getDate()}`;

test('receipts: amount, currency, payee and project', () => {
  const a = app({ messages });
  const r = a.ctx.readReceipts_();
  assert.equal(r.written, 4); assert.equal(r.skipped, 2);
  const got = a.rows('請款收件匣').slice(1).map(x => [x[H.受款人], x[H.金額], x[H.幣別], x[H['專案／組別']], x[H.自動檢查]]);
  assert.deepEqual(got, [
    ['林小安', 331, 'TWD', '專案A', 'OK'],
    ['陳大文', 303, 'TWD', '專案A', 'OK'],
    ['陳大文', 693, 'TWD', '營運', 'OK'],
    ['林小安', 21, 'USD', '營運', '外幣需換算台幣'],
  ]);
});

test('receipts: reading twice never writes the same email twice', () => {
  const a = app({ messages });
  a.ctx.readReceipts_();
  assert.equal(a.ctx.readReceipts_().written, 0);
  assert.equal(a.rows('請款收件匣').length, 5);
});

test('receipts: the same receipt forwarded in two emails is flagged', () => {
  const a = app({ messages: ['a0000001', 'a0000002'].map(id => forward(id, 'ann@example.org', 'ann@example.org', '車資', 'Total NT$100')) });
  a.ctx.readReceipts_();
  assert.deepEqual(a.rows('請款收件匣').slice(1).map(x => x[H.自動檢查]), ['OK', '疑似重複']);
});

test('schedule: cutoff, weekend rollover and holidays', () => {
  const a = app(), cfg = a.ctx.cfg_(), h = a.ctx.holidays_();
  const on = (iso, urgent) => ymd(a.ctx.scheduleDate_(new Date(iso), urgent, h, cfg));
  assert.equal(on('2026-12-03T04:00:00Z', false), '2026-12-10');
  assert.equal(on('2026-12-04T04:00:00Z', false), '2027-1-11'); // Jan 10 is a Sunday
  assert.equal(on('2026-12-11T04:00:00Z', true), '2026-12-28'); // Dec 25 is a holiday, then a weekend
});

const item = (id, payee, amount, over = {}) => { const r = INBOX_HEADERS.map(() => ''); Object.entries({ 編號: id, 受款人: payee, 金額: amount, 幣別: 'TWD',
  '專案／組別': '營運', 項目說明: id, 自動檢查: 'OK', 狀態: '已核', ...over }).forEach(([k, v]) => { r[H[k]] = v; }); return r; };

test('payout: merges per account, holds back risky rows, reports anomalies', () => {
  const a = app();
  const due = new a.ctx.Date(2027, 0, 11, 12), D = { 預計出帳日: due };
  a.rows('請款收件匣').push(item('A1', '林小安', 100, D), item('A2', '林小安', 250, D), item('A3', '陳大文', 80, D),
    item('A4', '陳大文', '', { ...D, 自動檢查: '需人工確認金額' }), item('A5', '林小安', 21, { ...D, 幣別: 'USD' }),
    item('A6', '無帳號者', 500, D), item('A7', '林小安', 999, { ...D, 狀態: '退件' }));
  a.ctx.buildPayoutRun_(RUN);
  const bank = a.files.find(f => /永豐上傳/.test(f.name)).content.slice(1).map(r => [r[0], r[3]]);
  assert.deepEqual(bank, [['林小安', 350], ['陳大文', 80]]);
  assert.ok(!a.rows('系統紀錄').some(r => r[1] === 'ERROR'));
  const text = JSON.stringify(a.rows('20270111'));
  assert.match(text, /沒有金額，未放進匯款表/); assert.match(text, /國外／外幣/); assert.match(text, /缺匯款資訊/);
  const status = Object.fromEntries(a.rows('請款收件匣').slice(1).map(r => [r[H.編號], r[H.狀態]]));
  assert.equal(status.A1, '已排入出帳單'); assert.equal(status.A4, '已核'); assert.equal(status.A7, '退件');
});

test('payout: refuses to build a bank file without a paying account', () => {
  const a = app({ cfg: { 付款帳號: '' } });
  assert.throws(() => a.ctx.buildSinopacFile_('20270111', [], RUN, a.ctx.cfg_()), /付款帳號/);
});

test('setup: creates every sheet on an empty spreadsheet', () => {
  const a = createApp({ now: NOW });
  a.ctx.setup();
  ['請款收件匣', '受款人名單', '設定', '系統紀錄', '人事配置', '快速請款'].forEach(n => assert.ok(a.hasSheet(n), n));
});
