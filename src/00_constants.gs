/**
 * Shared constants: sheet names, column maps and form routes.
 */

const TZ = 'Asia/Taipei';
const SHEET_INBOX = '請款收件匣';
const SHEET_PAYEE = '受款人名單';
const SHEET_CFG = '設定';
const SHEET_LOG = '系統紀錄';
const SHEET_PAYROLL = '人事配置';
const SHEET_QUICK = '快速請款';
const QUICK_HEADERS = ['日期', '受款人', '專案', '項目', '金額', '單據連結（選填）', '備註', '匯入狀態（自動）'];
const PROJECTS = ['營運', '專案A', '專案B', '其他'];

const INBOX_HEADERS = ['編號', '收到時間', '來源', '申請人', '申請人Email', '受款人', '專案／組別', '項目說明',
  '金額', '幣別', '單據連結', '急件', '受款人狀態', '自動檢查', '狀態', '預計出帳日', '出帳單', '原始資料列', '備註'];
const COL = Object.fromEntries(INBOX_HEADERS.map((h, i) => [h, i + 1]));
const STATUS_LIST = ['待審', '已核', '退件', '已排入出帳單', '已付'];

// 表單三條付款路線：欄位名稱（同名欄位用第幾次出現區分）
const ROUTES = {
  內部代墊: { match: /代墊/, payee: ['代墊人 - 中文名稱'], desc: ['憑證項目說明'], amount: ['請款金額'],
    doc: ['憑證文件 - 上傳'], note: ['其他備註', 1] },
  勞報單: { match: /（勞報單/, payee: ['領款人 - 中文名稱'], desc: ['勞務內容'], amount: ['領款金額'],
    doc: ['勞報單 - 上傳'], note: ['其他備註', 2] },
  廠商發票: { match: /廠商請款|國外出帳/, payee: ['廠商 / 公司 / 單位名稱'], desc: ['請款項目說明'],
    amount: ['請款金額（僅能輸入數字'], doc: ['請款 - 憑證'], note: ['其他備註', 3] },
};
