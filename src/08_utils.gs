/* ---------- 共用 ---------- */

function itemsForRun_(runDate) {
  const inbox = SpreadsheetApp.getActive().getSheetByName(SHEET_INBOX);
  if (inbox.getLastRow() < 2) return [];
  const v = inbox.getRange(2, 1, inbox.getLastRow() - 1, INBOX_HEADERS.length).getValues();
  const out = [];
  v.forEach((r, i) => {
    const st = r[COL['狀態'] - 1];
    const d = r[COL['預計出帳日'] - 1];
    if (!r[0] || st === '已付' || st === '退件' || r[COL['出帳單'] - 1]) return;
    if (d instanceof Date && dateUtc_(d) <= runDate) out.push({ row: r, rowIndex: i + 2 });
  });
  return out;
}

function upcomingRuns_(from) {
  const cfg = cfg_(), h = holidays_();
  const t = new Date(from), runs = [];
  for (let k = 0; k < 3; k++) {
    const y = t.getUTCFullYear(), m = t.getUTCMonth() + k;
    runs.push({ date: nextWorkday_(Date.UTC(y, m, Number(cfg['主出帳日']) || 10), h), main: true });
    runs.push({ date: nextWorkday_(Date.UTC(y, m, Number(cfg['急件出帳日']) || 25), h), main: false });
  }
  return runs.filter(r => r.date >= from).sort((a, b) => a.date - b.date);
}

function payeeAccounts_() {
  const v = SpreadsheetApp.getActive().getSheetByName(SHEET_PAYEE).getDataRange().getDisplayValues().slice(1);
  const o = {};
  v.forEach(r => {
    const name = String(r[0]).trim();
    if (!name || !r[2]) return;
    const rec = { code: String(r[1]).trim(), acct: String(r[2]).replace(/\D/g, ''), isDefault: r[4] === '是' };
    if (!o[name] || (rec.isDefault && !o[name].isDefault)) o[name] = rec;
  });
  return o;
}

// 人事配置的月份可能被試算表轉成日期，統一轉回 'YYYY/MM'
function monthKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy/MM');
  const m = String(v).trim().match(/^(\d{4})[\/\-.](\d{1,2})/);
  return m ? m[1] + '/' + m[2].padStart(2, '0') : String(v).trim();
}

function leadDays_() { return Number(cfg_()['出帳準備提前工作日']) || 2; }
function todayUtc_() { const p = Utilities.formatDate(new Date(), TZ, 'yyyy-M-d').split('-').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]); }
function dateUtc_(d) { const p = Utilities.formatDate(d, TZ, 'yyyy-M-d').split('-').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]); }
function ymd_(t) { const d = new Date(t); return '' + d.getUTCFullYear() + String(d.getUTCMonth() + 1).padStart(2, '0') + String(d.getUTCDate()).padStart(2, '0'); }
function ymdSlash_(t) { const d = new Date(t); return d.getUTCFullYear() + '/' + (d.getUTCMonth() + 1) + '/' + d.getUTCDate(); }
function md_(t) { const d = new Date(t); return (d.getUTCMonth() + 1) + '/' + d.getUTCDate(); }
function dow_(t) { return '週' + '日一二三四五六'[new Date(t).getUTCDay()]; }
function fmt_(n) { return Number(n || 0).toLocaleString('en-US'); }
