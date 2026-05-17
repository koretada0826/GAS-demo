/**
 * ====================================================================
 * utils.gs : 共通ユーティリティ
 *
 * - readSettings_()   : 設定シートを { goal, email, name, tax } に変換
 * - readDailyRows_()  : 日次売上シートを構造化配列に変換
 * - logInfo_/logError_: 実行ログシートへの書き込み
 * ====================================================================
 */

/**
 * 設定シートを読み取り、キー→値オブジェクトで返す。
 * 設定項目が増えてもこの関数だけ更新すれば良いように、
 * 「設定項目名」をキーにした柔軟な読み取り方式にしている。
 */
function readSettings_() {
  const ss    = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!sheet) throw new Error('「設定」シートが存在しません。先に初回セットアップを実行してください。');

  const values = sheet.getRange(2, 1, Math.max(1, sheet.getLastRow() - 1), 2).getValues();
  const map = {};
  values.forEach(function(row) {
    if (row[0]) map[String(row[0]).trim()] = row[1];
  });

  return {
    goal:  Number(map[SETTING_KEY_GOAL])  || 0,
    email: String(map[SETTING_KEY_EMAIL] || '').trim(),
    name:  String(map[SETTING_KEY_NAME]  || '').trim(),
    tax:   Number(map[SETTING_KEY_TAX])   || 0
  };
}

/**
 * 日次売上シートを構造化配列に変換する。
 * 受注日が空の行はスキップ (=未入力行)。
 * 金額は数値として保証 (文字列が混入していたら除外)。
 */
function readDailyRows_() {
  const ss    = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(SHEET_DAILY);
  if (!sheet) return [];
  const last = sheet.getLastRow();
  if (last < 2) return [];

  const values = sheet.getRange(2, 1, last - 1, 10).getValues();
  const out = [];
  values.forEach(function(row) {
    const date = row[0];
    if (!(date instanceof Date)) return;
    const amount = Number(row[5]);
    if (!isFinite(amount) || amount <= 0) return;

    out.push({
      date:     date,
      ym:       Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy-MM'),
      source:   String(row[1] || '').trim(),
      title:    String(row[2] || '').trim(),
      client:   String(row[3] || '').trim(),
      category: String(row[4] || 'その他').trim(),
      amount:   amount,
      status:   String(row[6] || '').trim(),
      dueDate:  row[7] instanceof Date ? row[7] : null,
      memo:     String(row[8] || '').trim()
    });
  });
  return out;
}

// ---- ログ ----------------------------------------------------------

function logInfo_(fn, msg)  { writeLog_('INFO',  fn, msg); }
function logError_(fn, err) { writeLog_('ERROR', fn, err && err.stack ? err.stack : String(err)); }

function writeLog_(level, fn, msg) {
  try {
    const ss    = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName(SHEET_LOG);
    if (!sheet) return;
    sheet.appendRow([new Date(), level, fn, String(msg).substring(0, 1000)]);

    // ログ肥大化防止: 5000行を超えたら古い方を削る
    const last = sheet.getLastRow();
    if (last > 5000) {
      sheet.deleteRows(2, last - 4000);
    }
  } catch (_) { /* ログ書き込み失敗は本処理を止めない */ }
}
