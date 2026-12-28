// All names, addresses, account numbers and amounts below are fictional.
const INBOX_HEADERS = ['編號', '收到時間', '來源', '申請人', '申請人Email', '受款人', '專案／組別', '項目說明', '金額', '幣別', '單據連結',
  '急件', '受款人狀態', '自動檢查', '狀態', '預計出帳日', '出帳單', '原始資料列', '備註'];
const settings = (extra = {}) => Object.entries({
  設定項目: '值', 機構名稱: '範例協會', 出帳人: '林小安', 覆核人: '陳大文', 付款帳號: '00000000000000',
  請款截止日: '3', 主出帳日: '10', 急件出帳日: '25', 出帳準備提前工作日: '2', 手續費扣法: '0',
  收據轉寄名單: 'ann@example.org, ben@example.org', 轉寄人對照: 'ann@example.org=林小安, ben@example.org=陳大文',
  收據排除關鍵字: 'ExcludedSaaS', 專案關鍵字: '營運=【營運】, 專案A=【專案A】|工作坊', '2026/12/25': '', ...extra,
}).map(([k, v]) => [k, v, '']);
const payees = [
  ['戶名', '銀行代號', '帳號', '銀行／分行', '預設帳戶', '身分', 'Email', '資料狀態', '最近出帳', '累計出帳次數', '備註'],
  ['林小安', '0000001', '11111111111111', '範例銀行', '是', '成員', '', '完整', '', '', ''],
  ['陳大文', '0000002', '22222222222222', '範例銀行', '是', '成員', '', '完整', '', '', ''],
];
const forward = (id, by, to, note, body, date = '2026-12-10T03:00:00Z') => ({ id, date, from: `Someone <${by}>`, subject: 'Fwd: receipt',
  body: `${note}\n\n---------- Forwarded message ---------\nFrom: Vendor <noreply@vendor.example>\nDate: Thu, Dec 10, 2026 at 09:00\nSubject: receipt\nTo: <${to}>\n\n${body}` });
const messages = [
  forward('m00000001', 'ann@example.org', 'ann@example.org', '【專案A】場勘車資', 'Thanks for riding with Uber\nTotal NT$331.00\nTrip fare NT$321.00'),
  forward('m00000002', 'ann@example.org', 'ben@example.org', '工作坊移動', 'Bolt ride\nPrice NT$356.00\nDiscount -NT$53.00\nTotal charged NT$303.00'),
  forward('m00000003', 'ben@example.org', 'ben@example.org', '【營運】軟體訂閱', 'Subtotal NT$660\nTax NT$33\nTotal NT$693'),
  forward('m00000004', 'ann@example.org', 'ann@example.org', '【營運】AI 工具', 'Subtotal\n$20.00\nTax\n$1.00\nTotal\n$21.00\nAmount paid\n$21.00'),
  forward('m00000005', 'ann@example.org', 'ann@example.org', '設計工具', 'ExcludedSaaS receipt\nTotal NT$390'),
  { id: 'm00000006', date: '2026-12-10T03:00:00Z', from: 'ann@example.org', subject: 'Accepted: weekly sync', body: 'Total 3 guests' },
];
module.exports = { INBOX_HEADERS, settings, payees, forward, messages };
