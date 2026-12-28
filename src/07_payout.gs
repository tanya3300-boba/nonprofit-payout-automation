/* ---------- 匯款表 ---------- */

function buildNextPayoutNow() {
  const today = todayUtc_();
  const run = upcomingRuns_(today).find(r => r.date >= today && (r.main || itemsForRun_(r.date).length));
  const ui = SpreadsheetApp.getUi();
  const name = ymd_(run.date);
  if (ui.alert('要產生 ' + name + ' 的匯款表嗎？\n收件匣中排在這天（含之前未付）的請款，以及人事配置中支付日期為這天且已核定的薪資，都會放進去。',
      ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  buildPayoutRun_(run.date);
}

function buildPayoutRun_(runDate) {
  const ss = SpreadsheetApp.getActive();
  const cfg = cfg_();
  const name = ymd_(runDate);
  if (ss.getSheetByName(name)) {
    log_('INFO', 'payout', name + ' 匯款表已存在，略過（要重做請先用「刪除匯款表並還原」）');
    try { SpreadsheetApp.getUi().alert(name + ' 匯款表已經存在。要重做，請先按「刪除匯款表並還原（測試用）」。'); } catch (e) {}
    return;
  }
  try { importQuick_(); } catch (e) { log_('ERROR', 'quick', String(e)); }
  const payees = payeeAccounts_();
  const issues = { 缺匯款資訊: [], 銀行代號非7碼: [], 疑似重複: [], 金額異常: [], 待審: [], 國外或外幣: [], 人事未核定: [] };
  const lines = [];

  // 1) 收件匣
  const inbox = ss.getSheetByName(SHEET_INBOX);
  const items = itemsForRun_(runDate);
  items.forEach(it => {
    const r = it.row;
    const payee = r[COL['受款人'] - 1];
    const amt = Number(r[COL['金額'] - 1]);
    const check = String(r[COL['自動檢查'] - 1]);
    const tag = r[COL['編號'] - 1] + ' ' + payee + ' ' + fmt_(amt) + ' ' + r[COL['項目說明'] - 1];
    if (/疑似重複/.test(check)) issues.疑似重複.push(tag);
    const noAmount = !(amt > 0);
    if (/金額異常/.test(check) || noAmount) issues.金額異常.push(tag + (noAmount ? '（沒有金額，未放進匯款表）' : ''));
    if (noAmount) return;
    if (/國外/.test(check) || r[COL['幣別'] - 1] !== 'TWD') { issues.國外或外幣.push(tag); return; }
    if (r[COL['狀態'] - 1] === '待審') issues.待審.push(tag);
    lines.push({ payee, amount: amt, project: r[COL['專案／組別'] - 1],
      note: r[COL['項目說明'] - 1] + (r[COL['備註'] - 1] ? '（' + r[COL['備註'] - 1] + '）' : ''),
      id: r[COL['編號'] - 1], rowIndex: it.rowIndex });
  });

  // 2) 人事配置
  let people = [];
  const pr = ss.getSheetByName(SHEET_PAYROLL);
  if (pr && pr.getLastRow() > 1) {
    const rows = pr.getRange(2, 1, pr.getLastRow() - 1, 7).getValues();
    const byPerson = {};
    rows.forEach(r => {
      if (!r[0] || !(r[4] instanceof Date)) return;
      if (dateUtc_(r[4]) !== runDate) return;
      r[0] = monthKey_(r[0]);
      const tag = r[0] + ' ' + r[1] + ' ' + r[2] + ' ' + fmt_(r[3]);
      if (r[5] !== true) { issues.人事未核定.push(tag); return; }
      const k = r[0] + '|' + r[1];
      (byPerson[k] = byPerson[k] || { month: String(r[0]), name: r[1], parts: [], total: 0 });
      byPerson[k].parts.push(r[2] + fmt_(r[3]));
      byPerson[k].total += Number(r[3]) || 0;
    });
    people = Object.values(byPerson);
    people.forEach(p => lines.push({ payee: p.name, amount: p.total, project: '人事費用',
      note: p.month.replace('/', '') + ' 薪資', id: '人事配置', rowIndex: null }));
  }

  // 3) 帳戶比對
  lines.forEach(l => {
    const acc = payees[l.payee];
    l.code = acc ? acc.code : ''; l.acct = acc ? acc.acct : '';
    if (!acc || !acc.acct) issues.缺匯款資訊.push(l.id + ' ' + l.payee + ' ' + fmt_(l.amount));
    else if (!/^\d{7}$/.test(acc.code)) issues.銀行代號非7碼.push(l.payee + '（目前：' + (acc.code || '空白') + '）');
  });

  // 4) 寫匯款表分頁（格式比照既有出帳表）
  const sh = ss.insertSheet(name, 1);
  const total = lines.reduce((a, l) => a + (l.amount || 0), 0);
  sh.getRange('B2:H6').setValues([
    ['出帳人', cfg['出帳人'] || '', '', '', '', '覆核：', cfg['覆核人'] || ''],
    ['匯款明細表', '', '', '', '', '', ''],
    ['總出帳銀行', '永豐銀行', '', '', '', '', ''],
    ['總出帳日期', ymdSlash_(runDate), '出帳金額', total, '', '', ''],
    ['總出帳金額', total, '', '手續費', 0, '', ''],
  ]);
  sh.getRange(7, 1, 1, PAYOUT_HEADER.length).setValues([PAYOUT_HEADER]).setFontWeight('bold').setBackground('#e8eaed');
  if (lines.length) {
    sh.getRange(8, 4, lines.length, 2).setNumberFormat('@');
    sh.getRange(8, 1, lines.length, PAYOUT_HEADER.length).setValues(lines.map((l, i) =>
      [false, i + 1, l.payee, l.code, l.acct, l.amount, l.project, l.note, l.id]));
    sh.getRange(8, 1, lines.length, 1).insertCheckboxes();
    sh.getRange(8, 6, lines.length, 1).setNumberFormat('#,##0');
  }
  sh.getRange('E5').setNumberFormat('#,##0'); sh.getRange('C6').setNumberFormat('#,##0');
  sh.setFrozenRows(7);
  [[1, 60], [2, 50], [3, 170], [4, 90], [5, 150], [6, 90], [7, 110], [8, 380], [9, 90]].forEach(([c, w]) => sh.setColumnWidth(c, w));
  sh.getRange(1, 1, Math.max(sh.getLastRow(), 7), PAYOUT_HEADER.length).setWrap(true).setVerticalAlignment('top');

  // 5) 永豐批次上傳檔（同一帳戶合併成一筆）
  const fileUrl = buildSinopacFile_(name, lines, runDate, cfg);

  // 6) 收件匣標記
  lines.filter(l => l.rowIndex).forEach(l => {
    inbox.getRange(l.rowIndex, COL['狀態']).setValue('已排入出帳單');
    inbox.getRange(l.rowIndex, COL['出帳單']).setValue(name);
  });

  // 7) 勞務報酬單（每位核定的人一份 PDF）
  let slips = { ok: [], missing: [], folderUrl: '' };
  try { slips = generateLaborSlips_(people, runDate); }
  catch (err) { log_('ERROR', 'laborSlip', String(err && err.stack || err)); issues.勞報單 = ['勞報單產生失敗：' + err]; }
  if (slips.missing.length) issues.勞報單 = (issues.勞報單 || []).concat(slips.missing);

  // 8) 轉寄單據列印 PDF
  let pdfUrl = '';
  try { pdfUrl = buildReceiptPdf_(name, runDate); }
  catch (err) { log_('ERROR', 'receiptPdf', String(err && err.stack || err)); issues.勞報單 = (issues.勞報單 || []).concat(['轉寄單據 PDF 產生失敗：' + err]); }
  if (pdfUrl) slips.receiptPdf = pdfUrl;

  // 9) 異常報告
  writeAnomalies_(sh, issues, slips, fileUrl);
  log_('INFO', 'payout', name + ' 匯款表完成：' + lines.length + ' 筆，共 ' + fmt_(total));
}

function buildSinopacFile_(name, lines, runDate, cfg) {
  if (!cfg['付款帳號']) throw new Error('請先在「設定」分頁填寫「付款帳號」');
  const merged = {};
  lines.filter(l => l.acct && /^\d{7}$/.test(l.code)).forEach(l => {
    const k = l.code + '|' + l.acct;
    (merged[k] = merged[k] || { payee: l.payee, code: l.code, acct: l.acct, amount: 0 }).amount += l.amount;
  });
  const rows = Object.values(merged).map(m => [m.payee, m.acct, m.code, m.amount, '', cfg['手續費扣法'] || '0', '', '',
    orgName_(cfg) + ' ' + name + ' 款項', cfg['付款帳號'], name, orgName_(cfg)]);
  const tmp = SpreadsheetApp.create('永豐上傳_' + name);
  const s = tmp.getSheets()[0];
  s.getRange(1, 1, 1, SINOPAC_HEADER.length).setValues([SINOPAC_HEADER]);
  if (rows.length) {
    s.getRange(2, 1, rows.length, 12).setNumberFormat('@');
    s.getRange(2, 4, rows.length, 1).setNumberFormat('0');
    s.getRange(2, 1, rows.length, 12).setValues(rows.map(r => r.map((v, i) => i === 3 ? v : String(v))));
  }
  SpreadsheetApp.flush();
  const blob = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob().setName('永豐上傳_' + name + '.xlsx');
  const folder = outputFolder_();
  const file = folder.createFile(blob);
  DriveApp.getFileById(tmp.getId()).setTrashed(true);
  return file.getUrl();
}

function outputFolder_() {
  const parent = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents().next();
  const it = parent.getFoldersByName('永豐上傳檔');
  return it.hasNext() ? it.next() : parent.createFolder('永豐上傳檔');
}

// 收件匣或人事配置有修改時：刪掉該次匯款表與上傳檔，用最新資料重新產生（同一個出帳日）
function rebuildPayoutRun() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('要重新產生哪一張匯款表？請輸入分頁名稱（例：20261210）\n會用收件匣與人事配置的最新內容重做。', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const name = res.getResponseText().trim();
  if (!/^\d{8}$/.test(name)) { ui.alert('請輸入 8 碼日期，例如 20261210'); return; }
  removePayoutRun_(name);
  buildPayoutRun_(Date.UTC(+name.slice(0, 4), +name.slice(4, 6) - 1, +name.slice(6, 8)));
  ui.alert(name + ' 匯款表已重新產生，異常提醒在分頁最下方。');
}

// 刪除匯款表分頁、永豐上傳檔，並把收件匣中對應項目還原為「待審」
function removePayoutRun_(name) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(name);
  if (sh) ss.deleteSheet(sh);
  const inbox = ss.getSheetByName(SHEET_INBOX);
  if (inbox.getLastRow() > 1) {
    const v = inbox.getRange(2, 1, inbox.getLastRow() - 1, INBOX_HEADERS.length).getValues();
    v.forEach((r, i) => {
      if (String(r[COL['出帳單'] - 1]) === name && r[COL['狀態'] - 1] !== '已付') {
        inbox.getRange(i + 2, COL['狀態']).setValue('待審');
        inbox.getRange(i + 2, COL['出帳單']).setValue('');
      }
    });
  }
  const files = outputFolder_().getFilesByName('永豐上傳_' + name + '.xlsx');
  while (files.hasNext()) files.next().setTrashed(true);
  const pdfs = receiptFolder_().getFilesByName('轉寄單據_' + name + '.pdf');
  while (pdfs.hasNext()) pdfs.next().setTrashed(true);
  log_('INFO', 'payout', '已移除匯款表 ' + name + '（分頁、永豐上傳檔），收件匣已還原');
}

function undoPayoutRun() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('要刪除哪一張匯款表？請輸入分頁名稱（例：20261210）', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const name = res.getResponseText().trim();
  if (!SpreadsheetApp.getActive().getSheetByName(name)) { ui.alert('找不到分頁 ' + name); return; }
  removePayoutRun_(name);
  ui.alert('已刪除 ' + name + ' 的匯款表與永豐上傳檔，收件匣已還原為「待審」。');
}
