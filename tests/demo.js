// Runs the real parser on fictional receipts and prints what lands in the inbox sheet.
const { createApp } = require('./gas-mock');
const f = require('./fixtures');
const a = createApp({ now: '2026-12-24T04:00:00Z', messages: f.messages,
  sheets: { 請款收件匣: [f.INBOX_HEADERS], 受款人名單: f.payees, 設定: f.settings(), 系統紀錄: [['時間']] } });
const r = a.ctx.readReceipts_();
console.table(a.rows('請款收件匣').slice(1).map(x => ({ payee: x[5], project: x[6], item: x[7], amount: x[8], currency: x[9], check: x[13] })));
console.log(`written ${r.written}, skipped ${r.skipped}, needs review ${r.manual}`);
