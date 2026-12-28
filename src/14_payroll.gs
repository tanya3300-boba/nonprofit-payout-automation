/* ---------------- 人事配置：複製上個月 ---------------- */

// 找出「人事配置」裡最新的月份，整批複製成下一個月；金額沿用、核定取消勾選、支付日期帶入次月出帳日
function copyPrevMonth() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_PAYROLL);
  const last = sh.getLastRow();
  if (last < 2) { ui.alert('人事配置還沒有任何資料，請先手動填一個月。'); return; }
  const rows = sh.getRange(2, 1, last - 1, 7).getDisplayValues().filter(r => r[0]);
  const raw = sh.getRange(2, 1, last - 1, 1).getValues();
  rows.forEach((r, i) => { r[0] = monthKey_(raw[i] ? raw[i][0] : r[0]); });
  const months = [...new Set(rows.map(r => r[0]))].sort();
  const from = months[months.length - 1];
  const [y, m] = from.split('/').map(Number);
  const ny = m === 12 ? y + 1 : y, nm = m === 12 ? 1 : m + 1;
  const to = ny + '/' + String(nm).padStart(2, '0');
  if (months.includes(to)) { ui.alert(to + ' 已經有資料了，沒有重複複製。'); return; }
  if (ui.alert('把 ' + from + ' 的 ' + rows.filter(r => r[0] === from).length + ' 行複製成 ' + to + '？',
      ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;

  // 該月薪資在次月主出帳日支付
  const cfg = cfg_();
  const pay = nextWorkday_(Date.UTC(nm === 12 ? ny + 1 : ny, nm === 12 ? 0 : nm, Number(cfg['主出帳日']) || 10), holidays_());
  const pd = new Date(pay);
  const payDate = new Date(pd.getUTCFullYear(), pd.getUTCMonth(), pd.getUTCDate(), 12);

  const out = rows.filter(r => r[0] === from).map(r =>
    [to, r[1], r[2], Number(String(r[3]).replace(/,/g, '')) || '', payDate, false, '']);
  sh.getRange(last + 1, 1, out.length, 1).setNumberFormat('@');
  sh.getRange(last + 1, 1, out.length, 7).setValues(out);
  sh.getRange(last + 1, 6, out.length, 1).insertCheckboxes();
  log_('INFO', 'copyPrevMonth', from + ' → ' + to + '，' + out.length + ' 行');
  ui.alert('已建立 ' + to + '。請修改有變動的金額，再請理事長勾選核定。');
}
