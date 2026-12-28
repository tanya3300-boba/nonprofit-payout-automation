/* ---------------- 出帳日計算 ---------------- */

// 回傳此筆請款應排入的出帳日（Date）
function scheduleDate_(submitted, urgent, holidays, cfg) {
  const p = Utilities.formatDate(submitted, TZ, 'yyyy-M-d').split('-').map(Number);
  const today = Date.UTC(p[0], p[1] - 1, p[2]);
  const cutoffDay = Number(cfg['請款截止日']) || 3;
  const mainDay = Number(cfg['主出帳日']) || 10;
  const urgentDay = Number(cfg['急件出帳日']) || 25;
  const lead = Number(cfg['出帳準備提前工作日']) || 2;

  const runs = [];
  for (let k = 0; k < 3; k++) {
    const y = p[0], m = p[1] - 1 + k;
    const main = nextWorkday_(Date.UTC(y, m, mainDay), holidays);
    const main2 = nextWorkday_(Date.UTC(y, m, urgentDay), holidays);
    // 一般件：每月固定截止日；急件：出帳日前 N 個工作日
    runs.push({ date: main, cutoff: urgent ? workdaysBefore_(main, lead, holidays) : Date.UTC(y, m, cutoffDay) });
    if (urgent) runs.push({ date: main2, cutoff: workdaysBefore_(main2, lead, holidays) });
  }
  runs.sort((a, b) => a.date - b.date);
  const hit = runs.find(r => today <= r.cutoff) || runs[runs.length - 1];
  const d = new Date(hit.date);
  return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), 12);
}

function isWorkday_(t, holidays) {
  const dow = new Date(t).getUTCDay();
  return dow !== 0 && dow !== 6 && !holidays.has(t);
}
function nextWorkday_(t, holidays) {
  while (!isWorkday_(t, holidays)) t += 86400000;
  return t;
}
function workdaysBefore_(t, n, holidays) {
  while (n > 0) { t -= 86400000; if (isWorkday_(t, holidays)) n--; }
  return t;
}
