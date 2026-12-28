/* ---------------- 快速請款：直接在試算表輸入代墊款 ---------------- */

function setupQuickSheet_(ss) {
  let sh = ss.getSheetByName(SHEET_QUICK);
  if (!sh) sh = ss.insertSheet(SHEET_QUICK, 1);
  sh.getRange(1, 1, 1, QUICK_HEADERS.length).setValues([QUICK_HEADERS]).setFontWeight('bold').setBackground('#e8eaed');
  sh.setFrozenRows(1);
  const n = sh.getMaxRows() - 1;
  sh.getRange(2, 1, n).setNumberFormat('yyyy/mm/dd').setDataValidation(
    SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
  sh.getRange(2, 2, n).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(ss.getSheetByName(SHEET_PAYEE).getRange('A2:A1000'), true).setAllowInvalid(true).build());
  sh.getRange(2, 3, n).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(PROJECTS, true).setAllowInvalid(true).build());
  sh.getRange(2, 5, n).setNumberFormat('#,##0');
  sh.getRange(2, 8, n).setFontColor('#80868b');
  [[1, 100], [2, 100], [3, 110], [4, 260], [5, 90], [6, 220], [7, 200], [8, 180]].forEach(([c, w]) => sh.setColumnWidth(c, w));
}

function importQuickNow() {
  const n = importQuick_();
  SpreadsheetApp.getUi().alert(n ? '已匯入 ' + n + ' 筆到請款收件匣。' : '沒有新的快速請款。');
}

// 把「快速請款」中填了項目與金額、尚未匯入的列，寫進請款收件匣
function importQuick_() {
  const ss = SpreadsheetApp.getActive();
  const q = ss.getSheetByName(SHEET_QUICK);
  if (!q || q.getLastRow() < 2) return 0;
  const cfg = cfg_(), holidays = holidays_();
  const v = q.getRange(2, 1, q.getLastRow() - 1, QUICK_HEADERS.length).getValues();
  const inbox = ss.getSheetByName(SHEET_INBOX);
  const existing = inbox.getLastRow() > 1 ? inbox.getRange(2, 1, inbox.getLastRow() - 1, INBOX_HEADERS.length).getValues() : [];
  const payees = payeeAccounts_();
  const out = [], marks = [];
  const today = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
  v.forEach((r, i) => {
    const [d, payeeIn, project, item, amtIn, link, note, status] = r;
    if (status || !item || amtIn === '') return;
    const amount = Number(String(amtIn).replace(/[,\s元NT$]/g, ''));
    const payee = String(payeeIn || '').trim();
    const dateStr = d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy/MM/dd') : Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd');
    const id = 'M' + today + '-' + Utilities.formatDate(new Date(), TZ, 'HHmmss') + '-' + (i + 2);
    const desc = dateStr + ' ' + String(item).trim();
    const checks = [];
    if (!(amount > 0)) checks.push('金額異常');
    if (!payee) checks.push('受款人待確認');
    if (!link) checks.push('單據待補');
    const dup = existing.concat(out).find(x => x[COL['受款人'] - 1] === payee && Number(x[COL['金額'] - 1]) === amount &&
      String(x[COL['項目說明'] - 1]) === desc && x[COL['狀態'] - 1] !== '退件');
    if (dup) checks.push('疑似重複');
    out.push([id, new Date(), '快速請款', payee, '', payee, project || '待確認', desc, isNaN(amount) ? amtIn : amount, 'TWD',
      link || '', '否', payees[payee] ? '已在名單' : '缺匯款資訊', checks.length ? checks.join('、') : 'OK', '待審',
      scheduleDate_(new Date(), false, holidays, cfg), '', '快速請款第' + (i + 2) + '列', note || '']);
    marks.push([i + 2, '已匯入 ' + id]);
  });
  if (!out.length) return 0;
  inbox.getRange(inbox.getLastRow() + 1, 1, out.length, INBOX_HEADERS.length).setValues(out);
  marks.forEach(([row, txt]) => q.getRange(row, QUICK_HEADERS.length).setValue(txt));
  log_('INFO', 'quick', '匯入快速請款 ' + out.length + ' 筆');
  return out.length;
}
