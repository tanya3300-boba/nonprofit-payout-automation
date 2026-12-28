/* ---------------- 轉寄單據列印 PDF ---------------- */
// 把「Gmail 轉寄」的請款，依收件匣順序整理成一份 PDF：每筆一頁，頁首是請款人／時間／金額，下面是原始收據內容。

function receiptPdfNow() {
  const ui = SpreadsheetApp.getUi();
  const today = todayUtc_();
  const next = upcomingRuns_(today).find(r => r.date >= today && (r.main || itemsForRun_(r.date).length));
  const res = ui.prompt('要產生哪一次出帳的轉寄單據 PDF？請輸入出帳日（8 碼），直接按確定 = ' + ymd_(next.date), ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const name = (res.getResponseText().trim() || ymd_(next.date));
  if (!/^\d{8}$/.test(name)) { ui.alert('請輸入 8 碼日期，例如 20261210'); return; }
  const url = buildReceiptPdf_(name, Date.UTC(+name.slice(0, 4), +name.slice(4, 6) - 1, +name.slice(6, 8)));
  ui.alert(url ? '已產生「轉寄單據_' + name + '.pdf」，在「單據列印」資料夾：\n' + url : '這次出帳沒有 Gmail 轉寄的請款。');
}

function receiptFolder_() { return subFolder_(outputFolder_().getParents().next(), '單據列印'); }

function buildReceiptPdf_(name, runDate) {
  const inbox = SpreadsheetApp.getActive().getSheetByName(SHEET_INBOX);
  if (inbox.getLastRow() < 2) return '';
  const v = inbox.getRange(2, 1, inbox.getLastRow() - 1, INBOX_HEADERS.length).getValues();
  const items = v.filter(r => String(r[COL['原始資料列'] - 1]).startsWith('Gmail:') && r[COL['狀態'] - 1] !== '退件' && (
    String(r[COL['出帳單'] - 1]) === name ||
    (!r[COL['出帳單'] - 1] && r[COL['狀態'] - 1] !== '已付' && r[COL['預計出帳日'] - 1] instanceof Date && dateUtc_(r[COL['預計出帳日'] - 1]) <= runDate)));
  if (!items.length) return '';

  const esc = t => String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const fmtD = d => d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy/MM/dd HH:mm') : esc(d);
  let total = 0;
  const pages = items.map((r, i) => {
    const id = String(r[COL['原始資料列'] - 1]).slice(6);
    total += Number(r[COL['金額'] - 1]) || 0;
    let body = '', atts = '';
    try {
      const msg = GmailApp.getMessageById(id);
      body = msg.getBody()
        .replace(/<(script|style|head)[\s\S]*?<\/\1>/gi, '')
        .replace(/<img[^>]*src=["']https?:[^>]*>/gi, '')
        .replace(/(width|height)=["']?\d{3,}(px)?["']?/gi, '');
      msg.getAttachments({ includeInlineImages: false }).forEach(a => {
        const ct = a.getContentType();
        if (/^image\//.test(ct)) atts += '<div style="margin-top:8px"><img style="max-width:100%;max-height:600px" src="data:' + ct + ';base64,' + Utilities.base64Encode(a.getBytes()) + '"></div>';
        else {
          const f = subFolder_(receiptFolder_(), '轉寄單據_' + name + '_附件').createFile(a.copyBlob().setName(r[0] + '_' + a.getName()));
          atts += '<p style="border:1px dashed #999;padding:6px">附件：' + esc(a.getName()) + '（PDF 等非圖片附件已另存，請一併列印）<br>' + esc(f.getUrl()) + '</p>';
        }
      });
    } catch (e) { body = '<p style="color:#c00">讀不到原始信件（' + esc(e) + '），請到報帳信箱查看：' + esc(r[COL['單據連結'] - 1]) + '</p>'; }
    const row = (k, val) => '<tr><th style="text-align:left;background:#f1f3f4;padding:4px 8px;width:90px;border:1px solid #ccc">' + k + '</th><td style="padding:4px 8px;border:1px solid #ccc">' + val + '</td></tr>';
    return '<div style="' + (i < items.length - 1 ? 'page-break-after:always;' : '') + 'font-family:Arial,\'Noto Sans TC\',sans-serif;font-size:11px">'
      + '<h2 style="margin:0 0 6px">請款單據 ' + esc(r[0]) + '　<span style="font-size:12px;color:#555">（' + (i + 1) + ' / ' + items.length + '）</span></h2>'
      + '<table style="border-collapse:collapse;width:100%;margin-bottom:8px">'
      + row('請款人', '<b>' + esc(r[COL['受款人'] - 1]) + '</b>')
      + row('金額', '<b>' + (r[COL['幣別'] - 1] && r[COL['幣別'] - 1] !== 'TWD' ? esc(r[COL['幣別'] - 1]) + ' ' : 'NT$ ') + fmt_(r[COL['金額'] - 1]) + '</b>')
      + row('收據內容', esc(r[COL['項目說明'] - 1]))
      + row('專案', esc(r[COL['專案／組別'] - 1]))
      + row('轉寄時間', fmtD(r[COL['收到時間'] - 1]))
      + row('出帳', esc(name) + (r[COL['備註'] - 1] ? '　備註：' + esc(r[COL['備註'] - 1]) : ''))
      + '</table><div style="border-top:2px solid #333;padding-top:6px;font-size:10px;overflow:hidden">' + body + atts + '</div></div>';
  });
  const cover = '<div style="page-break-after:always;font-family:Arial,\'Noto Sans TC\',sans-serif">'
    + '<h1>轉寄單據列印｜出帳 ' + esc(name) + '</h1><p>共 ' + items.length + ' 筆，合計 NT$ ' + fmt_(total) + '　（產生時間：' + Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm') + '）</p>'
    + '<table style="border-collapse:collapse;width:100%;font-size:11px"><tr>' + ['編號', '請款人', '收據內容', '金額'].map(h => '<th style="border:1px solid #999;padding:4px;background:#eee">' + h + '</th>').join('') + '</tr>'
    + items.map(r => '<tr><td style="border:1px solid #999;padding:4px">' + esc(r[0]) + '</td><td style="border:1px solid #999;padding:4px">' + esc(r[COL['受款人'] - 1]) + '</td><td style="border:1px solid #999;padding:4px">' + esc(r[COL['項目說明'] - 1]) + '</td><td style="border:1px solid #999;padding:4px;text-align:right">' + fmt_(r[COL['金額'] - 1]) + '</td></tr>').join('')
    + '</table></div>';
  const html = '<html><head><meta charset="utf-8"></head><body>' + cover + pages.join('') + '</body></html>';
  const pdf = Utilities.newBlob(html, MimeType.HTML, 'r.html').getAs(MimeType.PDF).setName('轉寄單據_' + name + '.pdf');
  const folder = receiptFolder_();
  const old = folder.getFilesByName(pdf.getName());
  while (old.hasNext()) old.next().setTrashed(true);
  const file = folder.createFile(pdf);
  log_('INFO', 'receiptPdf', '轉寄單據_' + name + '.pdf：' + items.length + ' 筆，合計 ' + fmt_(total));
  return file.getUrl();
}
