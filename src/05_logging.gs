/* ---------------- 紀錄與錯誤通知 ---------------- */

function log_(level, action, message) {
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_LOG);
    if (sh) sh.appendRow([new Date(), level, action, String(message).slice(0, 2000)]);
  } catch (e) { console.error(e); }
}

function notifyError_(title, err) {
  try {
    const to = cfg_()['錯誤通知信箱'] || Session.getEffectiveUser().getEmail();
    MailApp.sendEmail(to, '【付款系統】' + title,
      String(err && err.stack || err) + '\n\n試算表：' + SpreadsheetApp.getActive().getUrl() + '\n請到「系統紀錄」分頁查看。');
  } catch (e) { console.error(e); }
}
