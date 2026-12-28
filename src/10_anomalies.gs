/* ---------- 異常提醒：寫在匯款表下方（不寄信） ---------- */

function writeAnomalies_(sh, issues, slips, fileUrl) {
  const labels = { 缺匯款資訊: '缺匯款資訊（未放進永豐上傳檔）', 銀行代號非7碼: '銀行代號不是 7 碼（未放進永豐上傳檔）',
    疑似重複: '疑似重複', 金額異常: '金額異常', 待審: '仍為「待審」（已放進匯款表，請確認）',
    國外或外幣: '國外／外幣（未放進匯款表，需手動匯款）', 人事未核定: '人事配置尚未核定（未放進匯款表）', 勞報單: '勞報單需處理' };
  const rows = [['異常提醒', ''], ['永豐上傳檔', fileUrl]];
  if (slips && slips.ok.length) rows.push(['勞報單 PDF（' + slips.ok.length + ' 份）', slips.folderUrl]);
  if (slips && slips.receiptPdf) rows.push(['轉寄單據列印 PDF', slips.receiptPdf]);
  let n = 0;
  Object.keys(labels).forEach(k => (issues[k] || []).forEach(x => { rows.push(['■ ' + labels[k], x]); n++; }));
  if (!n) rows.push(['沒有發現異常', '']);
  const start = sh.getLastRow() + 3;
  sh.getRange(start, 2, rows.length, 2).setValues(rows).setWrap(true);
  sh.getRange(start, 3, rows.length, 6).mergeAcross();
  sh.getRange(start, 2, 1, 2).setFontWeight('bold').setBackground('#fce8e6');
  return n;
}
