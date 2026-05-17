/**
 * ====================================================================
 * export.gs : 確定申告用CSVエクスポート
 *
 * 「日次売上」シート全件を、確定申告/会計ソフト取り込みを想定した
 * UTF-8 (BOM付き) CSV としてダウンロード可能なURLで出力する。
 * 「失注」は除外。日付昇順で出力する。
 * BOM付きにすることで Excel での文字化けを防ぐ。
 * ====================================================================
 */

function exportTaxCsv() {
  const rows = readDailyRows_().filter(function(x) { return x.status !== '失注'; });
  if (rows.length === 0) {
    SpreadsheetApp.getUi().alert('出力対象の売上データがありません。');
    return;
  }
  rows.sort(function(a, b) {
    return (a.date ? a.date.getTime() : 0) - (b.date ? b.date.getTime() : 0);
  });

  const settings = readSettings_();
  const taxRate  = settings.tax || 0.10;

  const header = ['取引日', '勘定科目', '取得元', '取引先', '案件名', 'カテゴリ', '税込金額', '税抜金額', '消費税額', 'ステータス', '入金予定日', '備考'];
  const lines  = [header];

  rows.forEach(function(r) {
    const exclTax = Math.round(r.amount / (1 + taxRate));
    const tax     = r.amount - exclTax;
    lines.push([
      r.date ? Utilities.formatDate(r.date, 'Asia/Tokyo', 'yyyy/MM/dd') : '',
      '売上高',
      r.source,
      r.client,
      r.title,
      r.category,
      r.amount,
      exclTax,
      tax,
      r.status,
      r.dueDate ? Utilities.formatDate(r.dueDate, 'Asia/Tokyo', 'yyyy/MM/dd') : '',
      r.memo
    ]);
  });

  const csv = '\uFEFF' + lines.map(function(row) {
    return row.map(toCsvCell_).join(',');
  }).join('\r\n');

  // Drive に保存して共有可能なリンクを返す
  const folder = getOrCreateExportFolder_();
  const fileName = '売上CSV_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss') + '.csv';
  const file = folder.createFile(fileName, csv, MimeType.CSV);

  SpreadsheetApp.getUi().alert(
    'CSVエクスポート完了',
    '出力先: マイドライブ > 売上CSV > ' + fileName + '\n\nファイルURL:\n' + file.getUrl(),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
  logInfo_('exportTaxCsv', rows.length + '行を ' + fileName + ' に出力');
}

function getOrCreateExportFolder_() {
  const name = '売上CSV';
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function toCsvCell_(v) {
  if (v === null || v === undefined) return '';
  let s = String(v);
  // CSVインジェクション対策: =, +, -, @ で始まる値はシングルクォートで無効化
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  if (/[",\r\n]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
  return s;
}
