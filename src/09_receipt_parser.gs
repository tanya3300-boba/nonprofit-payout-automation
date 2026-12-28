/* ---------------- 讀取轉寄收據（每月 4 號自動，或選單手動） ---------------- */

const GMAIL_DONE_LABEL = '付款系統/已讀取';

function readReceiptsNow() {
  const r = readReceipts_();
  SpreadsheetApp.getUi().alert('讀取完成：寫入 ' + r.written + ' 筆，略過 ' + r.skipped + ' 封' +
    (r.manual ? '，其中 ' + r.manual + ' 筆需要人工確認金額或日期' : '') + '。');
}

// 與表單同步共用同一把鎖，避免兩邊同時寫收件匣、互相蓋掉
function readReceipts_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try { return readReceiptsLocked_(); } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}

function readReceiptsLocked_() {
  const cfg = cfg_();
  const holidays = holidays_();
  const whitelist = String(cfg['收據轉寄名單'] || '').toLowerCase().split(/[,，\s]+/).filter(Boolean);
  const exclude = String(cfg['收據排除關鍵字'] || '').split(/[,，]+/).map(s => s.trim()).filter(Boolean);
  const names = {};
  String(cfg['轉寄人對照'] || '').split(/[,，\n]+/).forEach(p => {
    const m = p.split('='); if (m.length === 2) names[m[0].trim().toLowerCase()] = m[1].trim();
  });
  const signatures = String(cfg['簽名檔略過'] || '').toLowerCase().split(/[,，]+/).map(x => x.trim()).filter(Boolean);
  if (!whitelist.length) return { written: 0, skipped: 0, manual: 0 };

  const label = GmailApp.getUserLabelByName(GMAIL_DONE_LABEL) || GmailApp.createLabel(GMAIL_DONE_LABEL);
  // 不用「-已讀取標籤」過濾：同主旨的新轉寄信會併進舊的對話串，用標籤過濾會漏掉；改以收件匣的 Gmail:messageId 去重
  const query = '(' + whitelist.map(e => 'from:' + e).join(' OR ') + ') newer_than:60d';
  const threads = GmailApp.search(query, 0, 100);

  const ss = SpreadsheetApp.getActive();
  const inbox = ss.getSheetByName(SHEET_INBOX);
  const existing = inbox.getLastRow() > 1 ? inbox.getRange(2, 1, inbox.getLastRow() - 1, INBOX_HEADERS.length).getValues() : [];
  const seen = new Set(existing.map(r => String(r[COL['原始資料列'] - 1])));
  const payees = payeeAccounts_();
  const out = [];
  let skipped = 0, manual = 0;

  threads.forEach(th => {
    th.getMessages().forEach(msg => {
      const from = (msg.getFrom().match(/<([^>]+)>/) || [, msg.getFrom()])[1].trim().toLowerCase();
      if (!whitelist.includes(from)) return;
      const id = msg.getId();
      if (seen.has('Gmail:' + id)) return;
      const body = msg.getPlainBody() || '';
      const subject = msg.getSubject() || '';
      const all = subject + '\n' + body;

      // 排除：軟體訂閱等關鍵字、日曆回覆、沒有金額的一般信件
      if (exclude.some(k => all.toLowerCase().includes(k.toLowerCase())) ||
          /^(已接受|已拒絕|暫時接受|已建議新時間|Accepted|Declined|Invitation)/.test(subject) ||
          !/(NT\$|NTD|TWD|新台幣|US\$|USD|€|£|總計|合計|金額|Total|Receipt|Invoice|收據|發票|付款|Payment)/i.test(all)) { skipped++; return; }

      // 金額：先找台幣，再找外幣（軟體訂閱常見 US$）
      const ntd = (body.match(/Total charged[\s*:：]*NT\$\s*([\d,]+(?:\.\d+)?)/i) ||
                   body.match(/(?<![A-Za-z])(?:Amount paid|Amount charged|Grand total|Total)[\s*:：]*(?:NT\$|NTD|TWD)\s*([\d,]+(?:\.\d+)?)/i) ||
                   body.match(/(?:總計|合計|實付金額|實付|總金額|應付金額|付款金額)\s*[:：]?\s*(?:NT\$|NTD|TWD|新台幣)?\s*\$?\s*([\d,]+(?:\.\d+)?)/) ||
                   body.match(/(?<![未含免]稅)金額\s*[:：]?\s*(?:NT\$|NTD|TWD|新台幣)?\s*\$?\s*([\d,]+(?:\.\d+)?)/) ||
                   body.match(/(?:NT\$|NTD|TWD)\s*([\d,]+(?:\.\d+)?)/i) || [])[1];
      let currency = 'TWD', amount = ntd ? Math.round(Number(ntd.replace(/,/g, ''))) : '';
      if (!ntd) {
        const fx = body.match(/(?<![A-Za-z])(?:Amount paid|Amount charged|Grand total|Total)[\s*:：]*(US\$|USD|\$|€|EUR|£|GBP|JP¥|JPY|¥)\s*([\d,]+(?:\.\d+)?)/i) ||
                   body.match(/(?<![A-Za-z])(?:Total|Amount paid|Amount charged|Amount due|Grand total|Paid)[^\n\d]{0,20}?(US\$|USD|\$|€|EUR|£|GBP|JP¥|JPY|¥)\s*([\d,]+(?:\.\d+)?)/i) ||
                   body.match(/(US\$|USD|€|EUR|£|GBP)\s*([\d,]+(?:\.\d+)?)/i);
        if (fx) {
          currency = /€|EUR/i.test(fx[1]) ? 'EUR' : /£|GBP/i.test(fx[1]) ? 'GBP' : /¥|JPY/i.test(fx[1]) ? 'JPY' : 'USD';
          amount = Number(fx[2].replace(/,/g, ''));
        }
      }
      const innerFrom = body.split(/-{5,}\s*(?:Forwarded message|轉寄的郵件|原始郵件)\s*-{5,}/i).slice(-1)[0]
        .match(/^\s*\*?From\*?\s*[:：]\s*\*?([^<\n*]+)/mi);
      const platform = /uber/i.test(all) ? 'Uber' : /bolt/i.test(all) ? 'Bolt' : /LINE\s*TAXI/i.test(all) ? 'LINE TAXI'
        : /高鐵|THSR/i.test(all) ? '高鐵' : /台鐵|臺鐵/.test(all) ? '台鐵' : /55688|大車隊/.test(all) ? '台灣大車隊'
        : innerFrom ? innerFrom[1].replace(/["']/g, '').trim().slice(0, 30) : '收據';

      // 轉寄鏈：最外層備註 → 逐層往內；最內層的 To: 是原始收件人（代墊人）
      const parts = body.split(/-{5,}\s*(?:Forwarded message|轉寄的郵件|原始郵件)\s*-{5,}/i);
      const headerVal = (seg, key) => { const m = seg.match(new RegExp('^\\s*\\*?' + key + '\\*?\\s*[:：]\\s*(.+)$', 'mi')); return m ? m[1].trim() : ''; };
      const inner = parts[parts.length - 1];
      const toLine = parts.length > 1 ? headerVal(inner, 'To') : '';
      const riderEmail = ((toLine.match(/[\w.+-]+@[\w.-]+/) || [from])[0]).toLowerCase();
      const payee = names[riderEmail] || names[from] || '';
      const receiptDate = parseReceiptDate_(parts.length > 1 ? headerVal(inner, 'Date') : '') || parseReceiptDate_(inner) ||
        Utilities.formatDate(msg.getDate(), TZ, 'yyyy/MM/dd');
      let purpose = '';
      for (const seg of parts.slice(0, -1).concat(parts.length > 1 ? [] : [body])) {
        const lines = seg.split(/\r?\n/).map(s => s.trim()).filter(s => s &&
          !/^\*?(From|Date|Subject|To|Cc|寄件者|日期|主旨|收件者)\*?\s*[:：]/i.test(s) && !signatures.includes(s.toLowerCase()) && !/^>/.test(s));
        if (lines.length) { purpose = lines[0]; break; }
      }
      purpose = purpose.replace(/都要報帳|報帳用?|謝謝|🙏/g, '').trim().replace(/[！!，,。、\s]+$/, '');
      const project = classifyProject_(purpose, cfg);

      const checks = [];
      if (!amount) { checks.push('需人工確認金額'); manual++; }
      else if (currency !== 'TWD') { checks.push('外幣需換算台幣'); manual++; }
      if (!payee) checks.push('受款人待確認');
      const dup = existing.concat(out).find(r => r[COL['受款人'] - 1] === payee && Number(r[COL['金額'] - 1]) === amount &&
        String(r[COL['項目說明'] - 1]).includes(receiptDate) && r[COL['狀態'] - 1] !== '退件');
      if (dup) checks.push('疑似重複');

      let pay = scheduleDate_(msg.getDate(), false, holidays, cfg);
      if (dateUtc_(pay) < todayUtc_()) pay = scheduleDate_(new Date(), false, holidays, cfg);
      const note = [from !== riderEmail && names[from] ? '由' + names[from] + '轉寄' : '', dup ? '與 ' + dup[0] + ' 為同一張收據' : ''].filter(Boolean).join('；');

      out.push(['G' + id.slice(-6), msg.getDate(), 'Gmail 轉寄', payee || from, riderEmail, payee, project,
        platform + ' ' + receiptDate + ' ' + purpose, amount, currency, 'https://mail.google.com/mail/u/0/#all/' + id, '否',
        payee && payees[payee] ? '已在名單' : '缺匯款資訊', checks.length ? checks.join('、') : 'OK', '待審', pay, '',
        'Gmail:' + id, note]);
      seen.add('Gmail:' + id);
    });
    th.addLabel(label);
  });

  if (out.length) inbox.getRange(inbox.getLastRow() + 1, 1, out.length, INBOX_HEADERS.length).setValues(out);
  log_('INFO', 'gmailReceipts', '寫入 ' + out.length + ' 筆、略過 ' + skipped + ' 封' + (manual ? '、需人工確認 ' + manual + ' 筆' : ''));
  return { written: out.length, skipped, manual };
}

function parseReceiptDate_(s) {
  if (!s) return '';
  const mon = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
  let m = s.match(/(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
  if (m) return m[1] + '/' + m[2].padStart(2, '0') + '/' + m[3].padStart(2, '0');
  m = s.match(/\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})/i);
  if (m) return m[3] + '/' + String(mon[m[1].toLowerCase()]).padStart(2, '0') + '/' + m[2].padStart(2, '0');
  m = s.match(/\b(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+(\d{4})/i);
  if (m) return m[3] + '/' + String(mon[m[2].toLowerCase()]).padStart(2, '0') + '/' + m[1].padStart(2, '0');
  m = s.match(/(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
  if (m) return m[1] + '/' + m[2].padStart(2, '0') + '/' + m[3].padStart(2, '0');
  return '';
}
