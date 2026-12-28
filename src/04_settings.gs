/* ---------------- 設定與名單 ---------------- */

function cfg_() {
  const v = SpreadsheetApp.getActive().getSheetByName(SHEET_CFG).getDataRange().getDisplayValues();
  const o = {};
  v.forEach(r => { if (r[0]) o[String(r[0]).trim()] = String(r[1]).trim(); });
  return o;
}

function setCfg_(key, value) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_CFG);
  const v = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  const i = v.findIndex(r => String(r[0]).trim() === key);
  if (i >= 0) sh.getRange(i + 1, 2).setValue(value);
}

function holidays_() {
  const v = SpreadsheetApp.getActive().getSheetByName(SHEET_CFG).getDataRange().getDisplayValues();
  const s = new Set();
  v.forEach(r => {
    const m = String(r[0]).match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})$/);
    if (m) s.add(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  });
  return s;
}

function loadPayees_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_PAYEE);
  const v = sh.getDataRange().getDisplayValues();
  const o = {};
  v.slice(1).forEach(r => {
    const name = String(r[0]).trim();
    if (!name) return;
    (o[name] = o[name] || []).push({ isDefault: r[4] === '是', complete: r[7] === '完整' || /^同名多帳戶/.test(r[7]) });
  });
  return o;
}

function addPayee_(name, bank, rowNo) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_PAYEE);
  const missing = [!bank.acct && '缺帳號', !bank.code && '缺銀行代號'].filter(Boolean).join('、');
  sh.appendRow([name, bank.code, bank.acct, bank.bank, '待確認', '', '',
    '新受款人（表單提供）' + (missing ? '、' + missing : ''), '', '',
    '來源：表單第' + rowNo + '列' + (bank.name && bank.name !== name ? '；表單填寫戶名：' + bank.name : '')]);
}


function orgName_(cfg) { return cfg['機構名稱'] || ''; }

// 依「設定」的專案關鍵字判斷專案，例：專案A=【專案A】|工作坊, 營運=【營運】
function classifyProject_(purpose, cfg) {
  const text = String(purpose).toLowerCase();
  for (const rule of String(cfg['專案關鍵字'] || '').split(/[,，\n]+/)) {
    const [project, keys] = rule.split('=').map(x => (x || '').trim());
    if (project && keys && keys.split('|').some(k => k.trim() && text.includes(k.trim().toLowerCase()))) return project;
  }
  return '待確認';
}
