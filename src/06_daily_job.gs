/* ---------------- 每日排程：1 號提醒、出帳準備日產生匯款表 ---------------- */

const PAYOUT_HEADER = ['已匯款', '序號', '戶名', '銀行代號', '帳號', '金額', '專案', '說明（給覆核人）', '收件匣編號'];
const SINOPAC_HEADER = ['*(1)收款人戶名 1~65', '*(2)收款帳號 2~16', '*(3)收款銀行代號 7', '*(4)交易金額 1~18',
  '(5)收款人統編 6~12', '*(6)手續費扣法 1=內扣', '(7)收款人傳真 02-12345678', '(8)收款人email 1~100',
  '(9)匯款附言 1~72', '*(10)付款帳號 6~17', '*(11)交易日期 YYYYMMDD', '(12)付款備註'];

function dailyJob() {
  try {
    const today = todayUtc_();
    const d = new Date(today);
    if (d.getUTCDate() === 1) sendMonthlyReminder_();
    if (d.getUTCDate() === 4) readReceipts_();
    const run = upcomingRuns_(today).find(r => workdaysBefore_(r.date, leadDays_(), holidays_()) === today);
    if (run && (run.main || itemsForRun_(run.date).length)) buildPayoutRun_(run.date);
  } catch (err) {
    log_('ERROR', 'dailyJob', String(err && err.stack || err));
    notifyError_('每日排程失敗', err);
  }
}

/* ---------- 1 號請款提醒 ---------- */

function sendMonthlyReminder_(onlyTo) {
  const cfg = cfg_();
  const t = new Date(todayUtc_());
  const cutoff = Date.UTC(t.getUTCFullYear(), t.getUTCMonth(), Number(cfg['請款截止日']) || 3);
  const formUrl = SpreadsheetApp.openById(cfg['來源表單回覆試算表ID']).getFormUrl().replace(/\/edit.*$/, '/viewform');
  const fill = tpl => String(tpl || '')
    .replace(/\{截止日\}/g, md_(cutoff)).replace(/\{星期\}/g, '日一二三四五六'[new Date(cutoff).getUTCDay()])
    .replace(/\{月\}/g, t.getUTCMonth() + 1).replace(/\{表單連結\}/g, formUrl)
    .replace(/\{報帳信箱\}/g, cfg['報帳收件信箱'] || '');
  const subject = '【' + orgName_(cfg) + '】' + (t.getUTCMonth() + 1) + ' 月請款提醒｜請於 ' + md_(cutoff) + ' 前送出';
  const chair = String(cfg['理事長信箱'] || '').trim().toLowerCase();
  const list = String(cfg['請款提醒名單'] || '').split(/[,，\s]+/).map(x => x.trim()).filter(Boolean);
  const send = (to, tpl) => MailApp.sendEmail({ to: to, subject: subject, body: fill(tpl), name: orgName_(cfg) });

  if (onlyTo) {  // 測試：兩個版本都寄給自己
    send(onlyTo, cfg['提醒信_理事長版']);
    send(onlyTo, cfg['提醒信_一般版']);
    log_('INFO', 'reminder', '測試：兩個版本已寄給 ' + onlyTo);
    return;
  }
  list.forEach(to => send(to, to.toLowerCase() === chair ? cfg['提醒信_理事長版'] : cfg['提醒信_一般版']));
  log_('INFO', 'reminder', '已寄出請款提醒（逐一寄送）：' + list.join(', '));
}

function testReminder() {
  const me = Session.getEffectiveUser().getEmail();
  sendMonthlyReminder_(me);
  SpreadsheetApp.getActive().toast('已把理事長版與一般版各寄一封到 ' + me, '付款系統', 6);
}
