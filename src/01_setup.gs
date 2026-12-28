/* ---------------- 選單與安裝 ---------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('付款系統')
    .addItem('立即同步請款表單', 'sweep')
    .addItem('讀取轉寄收據', 'readReceiptsNow')
    .addItem('匯入快速請款', 'importQuickNow')
    .addItem('產生轉寄單據 PDF（列印用）', 'receiptPdfNow')
    .addItem('重新安裝自動觸發', 'installTriggers')
    .addSeparator()
    .addItem('人事配置：複製上個月', 'copyPrevMonth')
    .addSeparator()
    .addItem('立即產生下一次匯款表', 'buildNextPayoutNow')
    .addItem('重新產生匯款表（套用收件匣修改）', 'rebuildPayoutRun')
    .addItem('刪除匯款表並還原', 'undoPayoutRun')
    .addItem('寄提醒信給自己（測試用）', 'testReminder')
    .addSeparator()
    .addItem('停用全部自動化', 'uninstall')
    .addToUi();
}

// 停用：刪除所有自動觸發。資料完全保留，之後執行「重新安裝自動觸發」即可恢復。
function uninstall() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  SpreadsheetApp.getActive().toast('已停用全部自動觸發，資料都保留。要恢復請按「重新安裝自動觸發」。', '付款系統', 8);
}

// 手動把「急件」改成「是／否」時，自動重算預計出帳日（急件只會提早、不會延後）
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SHEET_INBOX || e.range.getColumn() !== COL['急件'] || e.range.getRow() < 2) return;
  const row = e.range.getRow();
  const cfg = cfg_();
  const holidays = holidays_();
  const received = sh.getRange(row, COL['收到時間']).getValue();
  const base = received instanceof Date ? received : new Date();
  let date = scheduleDate_(base, false, holidays, cfg);
  if (String(e.range.getValue()).trim() === '是') {
    const urgentDate = scheduleDate_(new Date(), true, holidays, cfg);
    if (urgentDate < date) date = urgentDate;
  }
  sh.getRange(row, COL['預計出帳日']).setValue(date);
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  const blank = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);

  ensureBaseSheets_(ss);
  const inbox = ss.getSheetByName(SHEET_INBOX);
  inbox.getRange(1, 1, 1, INBOX_HEADERS.length).setValues([INBOX_HEADERS])
    .setFontWeight('bold').setBackground('#e8eaed');
  inbox.setFrozenRows(1);
  const n = inbox.getMaxRows() - 1;
  inbox.getRange(2, COL['狀態'], n).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUS_LIST, true).build());
  inbox.getRange(2, COL['急件'], n).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['是', '否'], true).build());
  inbox.getRange(2, COL['自動檢查'], n).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['OK', '已確認', '疑似重複', '金額異常', '單據待補', '缺單據', '需人工確認金額', '受款人待確認', '國外匯款需手動處理'], true)
    .setAllowInvalid(true).build());
  inbox.getRange(2, COL['金額'], n).setNumberFormat('#,##0');
  inbox.getRange(2, COL['收到時間'], n).setNumberFormat('yyyy/mm/dd hh:mm');
  inbox.getRange(2, COL['預計出帳日'], n).setNumberFormat('yyyy/mm/dd');

  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($N2<>"",$N2<>"OK",$N2<>"已確認")')
      .setBackground('#fce8e6').setRanges([inbox.getRange(2, COL['自動檢查'], n)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($M2<>"",$M2<>"已在名單")')
      .setBackground('#fef7e0').setRanges([inbox.getRange(2, COL['受款人狀態'], n)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$O2="已付"')
      .setFontColor('#9aa0a6').setRanges([inbox.getRange(2, 1, n, INBOX_HEADERS.length)]).build(),
  ];
  inbox.setConditionalFormatRules(rules);

  const payee = ss.getSheetByName(SHEET_PAYEE);
  payee.setFrozenRows(1);
  payee.getRange(1, 1, 1, payee.getLastColumn()).setFontWeight('bold').setBackground('#e8eaed');
  payee.getRange('B:C').setNumberFormat('@');
  const pn = payee.getMaxRows() - 1;
  payee.getRange(2, 5, pn).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['是', '否', '待確認'], true).build());
  payee.getRange(2, 6, pn).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['員工', '成員', '廠商', '業師', '其他'], true)
      .setAllowInvalid(true).build());

  ss.getSheetByName(SHEET_CFG).getRange('A1:C1').setFontWeight('bold').setBackground('#e8eaed');
  setupQuickSheet_(ss);
  const pr = ss.getSheetByName(SHEET_PAYROLL);
  if (pr && pr.getLastRow() > 1) {
    const rng = pr.getRange(2, 1, pr.getLastRow() - 1, 1);
    const fixed = rng.getValues().map(r => [r[0] ? monthKey_(r[0]) : '']);
    pr.getRange(2, 1, pr.getMaxRows() - 1, 1).setNumberFormat('@');
    rng.setValues(fixed);
  }
  let log = ss.getSheetByName(SHEET_LOG);
  if (!log) log = ss.insertSheet(SHEET_LOG);
  log.getRange(1, 1, 1, 4).setValues([['時間', '等級', '動作', '內容']]).setFontWeight('bold').setBackground('#e8eaed');
  log.setFrozenRows(1);
  log_('INFO', 'setup', '安裝完成');

  applyFormRules();
  installTriggers();
  sweep();
}

// 請款表單的填寫限制（Forms API 不支援，所以由這裡設定）：銀行代碼必須 7 位數字、金額只能填數字
function applyFormRules() {
  if (!cfg_()['來源表單回覆試算表ID']) return;
  try {
    const url = SpreadsheetApp.openById(cfg_()['來源表單回覆試算表ID']).getFormUrl();
    const form = FormApp.openByUrl(url);
    let n = 0;
    form.getItems(FormApp.ItemType.TEXT).forEach(it => {
      const t = it.getTitle().trim();
      const ti = it.asTextItem();
      if (t.startsWith('銀行代碼')) {
        ti.setValidation(FormApp.createTextValidation().requireTextMatchesPattern('^[0-9]{7}$')
          .setHelpText('請填 7 位數字（銀行 3 碼＋分行 4 碼），例：8071273').build()); n++;
      } else if (t.startsWith('請款金額') || t.startsWith('領款金額')) {
        ti.setValidation(FormApp.createTextValidation().requireNumber()
          .setHelpText('只能填數字，不要加「元」「NT$」或逗號').build()); n++;
      }
    });
    log_('INFO', 'applyFormRules', '已設定 ' + n + ' 題填寫限制');
  } catch (err) {
    log_('ERROR', 'applyFormRules', String(err && err.stack || err));
  }
}

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  const formSheetId = cfg_()['來源表單回覆試算表ID'];
  if (formSheetId) ScriptApp.newTrigger('onRequestSubmit').forSpreadsheet(formSheetId).onFormSubmit().create();
  ScriptApp.newTrigger('sweep').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('dailyJob').timeBased().everyDays(1).atHour(8).inTimezone(TZ).create();
}


const DEFAULT_SETTINGS = [
  ['設定項目', '值', '說明'],
  ['機構名稱', '範例協會', '用於信件主旨、匯款附言'],
  ['出帳人', '', '顯示在匯款表'],
  ['覆核人', '', '顯示在匯款表'],
  ['付款帳號', '', '批次匯款檔的付款帳號'],
  ['請款截止日', '3', '每月幾號前送出，排入當月主出帳'],
  ['主出帳日', '10', '遇假日順延'],
  ['急件出帳日', '25', '遇假日順延'],
  ['出帳準備提前工作日', '2', '出帳日前幾個工作日產生匯款表'],
  ['來源表單回覆試算表ID', '', '留空則不同步表單'],
  ['來源分頁', '表單回應 1', ''],
  ['已處理到第幾列', '1', '系統自動更新'],
  ['請款提醒名單', '', '逗號分隔'],
  ['錯誤通知信箱', '', ''],
  ['報帳收件信箱', '', ''],
  ['手續費扣法', '0', '批次匯款檔第 6 欄'],
  ['收據轉寄名單', '', '只處理這些寄件人'],
  ['收據排除關鍵字', '', '逗號分隔'],
  ['轉寄人對照', '', 'email=姓名，逗號分隔'],
  ['簽名檔略過', '', '不當作用途的簽名檔文字，逗號分隔'],
  ['專案關鍵字', '營運=【營運】, 專案A=【專案A】, 專案B=【專案B】', '專案=關鍵字|關鍵字，由左到右比對'],
  ['理事長信箱', '', '收到提醒信_理事長版'],
  ['提醒信_理事長版', '', '可用 {截止日}{星期}{月}{表單連結}{報帳信箱}'],
  ['提醒信_一般版', '', '同上'],
  ['勞報單試算表ID', '', '留空則不產生勞報單'],
];
const PAYEE_HEADERS = ['戶名', '銀行代號', '帳號', '銀行／分行', '預設帳戶', '身分', 'Email', '資料狀態', '最近出帳', '累計出帳次數', '備註'];
const PAYROLL_HEADERS = ['月份', '姓名', '職務／專案', '金額', '支付日期', '理事長核定', '備註'];

// 第一次安裝時建立缺少的分頁；已存在的分頁不會更動
function ensureBaseSheets_(ss) {
  [[SHEET_INBOX, [INBOX_HEADERS]], [SHEET_PAYROLL, [PAYROLL_HEADERS]], [SHEET_CFG, DEFAULT_SETTINGS], [SHEET_PAYEE, [PAYEE_HEADERS]]]
    .forEach(([name, rows]) => {
      if (ss.getSheetByName(name)) return;
      ss.insertSheet(name).getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    });
}
