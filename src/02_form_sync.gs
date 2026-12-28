/* ---------------- 主流程 ---------------- */

function onRequestSubmit(e) {
  sweep(); // 以「已處理到第幾列」為準，送出觸發與每小時補掃共用同一套邏輯，不會重複寫入
}

function sweep() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const ss = SpreadsheetApp.getActive();
    const cfg = cfg_();
    try { importQuick_(); } catch (e) { log_('ERROR', 'quick', String(e)); }
    if (!cfg['來源表單回覆試算表ID']) return;
    const src = SpreadsheetApp.openById(cfg['來源表單回覆試算表ID']).getSheetByName(cfg['來源分頁']);
    const done = Number(cfg['已處理到第幾列']) || 1;
    const last = src.getLastRow();
    if (last <= done) return;

    const headers = src.getRange(1, 1, 1, src.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const rows = src.getRange(done + 1, 1, last - done, headers.length).getValues();
    const inbox = ss.getSheetByName(SHEET_INBOX);
    const existing = inbox.getLastRow() > 1
      ? inbox.getRange(2, 1, inbox.getLastRow() - 1, INBOX_HEADERS.length).getValues() : [];
    const seenRows = new Set(existing.map(r => String(r[COL['原始資料列'] - 1])));
    const payees = loadPayees_();
    const holidays = holidays_();

    const out = [];
    rows.forEach((row, i) => {
      const rowNo = done + 1 + i;
      if (seenRows.has('表單第' + rowNo + '列')) return;
      const rec = buildRecord_(row, headers, rowNo, payees, holidays, cfg, existing.concat(out));
      if (rec) out.push(rec);
    });
    if (out.length) inbox.getRange(inbox.getLastRow() + 1, 1, out.length, INBOX_HEADERS.length).setValues(out);
    setCfg_('已處理到第幾列', last);
    log_('INFO', 'sweep', '處理表單第 ' + (done + 1) + '–' + last + ' 列，寫入 ' + out.length + ' 筆');
  } catch (err) {
    log_('ERROR', 'sweep', String(err && err.stack || err));
    notifyError_('表單同步失敗', err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

function buildRecord_(row, headers, rowNo, payees, holidays, cfg, existing) {
  const get = (name, nth) => {
    let count = 0;
    for (let i = 0; i < headers.length; i++) {
      if (headers[i].startsWith(name) && ++count === (nth || 1)) return row[i];
    }
    return '';
  };
  const type = String(get('辦理業務 費用'));
  const routeName = ['內部代墊', '勞報單', '廠商發票'].find(k => ROUTES[k].match.test(type));
  if (!routeName || /^收入/.test(type)) return null; // 開立發票、用印不是付款

  const R = ROUTES[routeName];
  const f = spec => String(get(spec[0], spec[1]) || '').trim();
  const ts = get('時間戳記');
  const payeeName = f(R.payee);
  const amountRaw = f(R.amount).replace(/[,\s元]/g, '');
  const amount = Number(amountRaw);
  const docs = f(R.doc);
  // 表單目前不設急件題目，預設「否」；若之後表單加入含「急件」的題目會自動讀取
  const urgentHeader = headers.find(h => h.includes('急件'));
  const urgent = urgentHeader && /^是/.test(String(get(urgentHeader)).trim()) ? '是' : '否';
  const foreign = /國外出帳/.test(type);
  const currency = foreign || /USD|US\$|美金|美元|外幣|EUR|歐元|JPY|日圓|日幣/i.test(f(R.note) + f(R.desc)) ? '待確認' : 'TWD';

  // 受款人狀態
  let payeeStatus;
  const known = payees[payeeName];
  if (known && known.some(p => p.isDefault && p.complete)) payeeStatus = '已在名單';
  else if (known) payeeStatus = '名單需確認';
  else {
    const bank = { name: f(['戶名']), code: f(['銀行代碼']), acct: f(['帳號']),
      bank: [f(['銀行名稱']), f(['分行名稱'])].filter(Boolean).join(' ') };
    if (bank.acct) {
      addPayee_(payeeName, bank, rowNo);
      payees[payeeName] = [{ isDefault: false, complete: false }];
      payeeStatus = '新受款人（已從表單建檔）';
    }
    else payeeStatus = '缺匯款資訊';
  }

  // 自動檢查
  const checks = [];
  if (!amountRaw || isNaN(amount) || amount <= 0) checks.push('金額異常');
  if (!docs) checks.push('缺單據');
  const desc = f(R.desc);
  const dup = existing.some(r => r[COL['受款人'] - 1] === payeeName && Number(r[COL['金額'] - 1]) === amount &&
    r[COL['項目說明'] - 1] === desc && r[COL['狀態'] - 1] !== '退件');
  if (dup) checks.push('疑似重複');
  if (foreign) checks.push('國外匯款需手動處理');

  const payDate = scheduleDate_(ts instanceof Date ? ts : new Date(), urgent === '是', holidays, cfg);

  return [
    'F' + rowNo, ts, '表單-' + routeName, f(['填表人 - 中文名稱']), f(['電子郵件地址']), payeeName,
    f(['專案 / 組別']), desc, isNaN(amount) ? amountRaw : amount, currency, docs, urgent,
    payeeStatus, checks.length ? checks.join('、') : 'OK', '待審', payDate, '', '表單第' + rowNo + '列', f(R.note),
  ];
}
