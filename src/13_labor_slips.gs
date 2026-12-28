/* ---------------- 勞務報酬單 ---------------- */
// 個資（電話、身分證、地址）只留在「薪資勞報單」試算表的個人分頁，付款系統不複製。
// 每次出帳時：依人事配置加總每人金額 → 從此人的個人分頁複製一份「YYYYMM 姓名」→ 填入當月資料 → 匯出 PDF 到「勞報單/YYYYMM」。

function generateLaborSlips_(people, runDate) {
  const cfg = cfg_();
  const wbId = cfg['勞報單試算表ID'];
  if (!wbId || !people.length) return { ok: [], missing: [], folderUrl: '' };
  const wb = SpreadsheetApp.openById(wbId);
  const tabs = personTabs_(wb);
  const payees = payeeBank_();
  const today = new Date(todayUtc_());
  const rocDate = '填表日期：  ' + (today.getUTCFullYear() - 1911) + '  年  ' + (today.getUTCMonth() + 1) + '  月  ' + today.getUTCDate() + '  日';
  const folder = subFolder_(subFolder_(outputFolder_().getParents().next(), '勞報單'), String(people[0].month).replace('/', ''));
  const ok = [], missing = [];

  people.forEach(p => {
    const ym = String(p.month).replace('/', '');
    const base = tabs[p.name] || wb.getSheetByName('勞報單_範本');
    if (!tabs[p.name]) missing.push(p.name + '（找不到個人分頁，已用空白範本產生，請補身分證、電話、地址）');
    const title = ym + ' ' + p.name;
    const old = wb.getSheetByName(title);
    if (old) wb.deleteSheet(old);
    const sh = base.copyTo(wb).setName(title);
    const v = sh.getRange(1, 1, Math.min(sh.getLastRow(), 30), 9).getDisplayValues();
    const rowOf = (c, re) => { for (let i = 0; i < v.length; i++) if (re.test(String(v[i][c]))) return i + 1; return 0; };

    sh.getRange('A3').setValue(rocDate);
    if (!tabs[p.name]) { const r = rowOf(3, /^姓名/); if (r) sh.getRange(r + 1, 4).setValue(p.name); }
    let r = rowOf(0, /勞務內容/); if (r) sh.getRange(r, 2).setValue(ym + ' 薪資');
    r = rowOf(1, /應付金額/);
    if (r) { sh.getRange(r + 1, 2).setValue(p.total).setNumberFormat('#,##0'); sh.getRange(r + 1, 8).setValue(p.total).setNumberFormat('#,##0'); }
    r = rowOf(0, /付款方式/); if (r) sh.getRange(r, 2).setValue('□現金  ■匯款');
    const bank = payees[p.name];
    if (bank) {
      r = rowOf(1, /^銀行/); if (r) { sh.getRange(r, 3).setValue(bank.bank || ''); sh.getRange(r, 9).setNumberFormat('@').setValue(bank.code); }
      r = rowOf(1, /^帳號/); if (r) sh.getRange(r, 3).setNumberFormat('@').setValue(bank.acct);
      r = rowOf(1, /^戶名/); if (r) sh.getRange(r, 3).setValue(p.name);
    }
    SpreadsheetApp.flush();
    const url = 'https://docs.google.com/spreadsheets/d/' + wbId + '/export?format=pdf&gid=' + sh.getSheetId()
      + '&size=A4&portrait=true&fitw=true&gridlines=false&printtitle=false&sheetnames=false&pagenum=false';
    const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
      .getBlob().setName(ym + '_勞報單_' + p.name + '.pdf');
    folder.getFilesByName(blob.getName()).hasNext() && folder.getFilesByName(blob.getName()).next().setTrashed(true);
    folder.createFile(blob);
    ok.push(p.name);
  });
  log_('INFO', 'laborSlip', '已產生勞報單 ' + ok.length + ' 份' + (missing.length ? '；缺個人分頁：' + missing.length : ''));
  return { ok, missing, folderUrl: folder.getUrl() };
}

// 以個人分頁裡「姓名」下方那一格的名字對應分頁（分頁名稱用暱稱也沒關係）
function personTabs_(wb) {
  const o = {};
  wb.getSheets().forEach(sh => {
    const n = sh.getName();
    if (n === '勞報單_範本' || /^\d{6} /.test(n)) return;
    const v = sh.getRange(1, 1, 8, 9).getDisplayValues();
    for (let i = 0; i < v.length - 1; i++) {
      const c = v[i].findIndex(x => String(x).trim() === '姓名');
      if (c >= 0) { const name = String(v[i + 1][c]).trim(); if (name && !o[name]) o[name] = sh; break; }
    }
  });
  return o;
}

function payeeBank_() {
  const v = SpreadsheetApp.getActive().getSheetByName(SHEET_PAYEE).getDataRange().getDisplayValues().slice(1);
  const o = {};
  v.forEach(r => {
    const name = String(r[0]).trim();
    if (!name || !r[2]) return;
    const rec = { code: String(r[1]).trim(), acct: String(r[2]).replace(/\D/g, ''), bank: String(r[3]).trim(), isDefault: r[4] === '是' };
    if (!o[name] || (rec.isDefault && !o[name].isDefault)) o[name] = rec;
  });
  return o;
}

function subFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
