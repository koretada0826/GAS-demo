/**
 * ====================================================================
 * 副業売上自動集計&月次レポート送信ツール
 * --------------------------------------------------------------------
 * main.gs : エントリポイント／カスタムメニュー／トリガー登録
 *
 * このファイルの責務:
 *  - スプレッドシートを開いたときのカスタムメニュー追加
 *  - onEdit (シート編集時) のフック
 *  - 時間トリガー (月初メール・週次入金アラート) の登録
 *  - 月初メール送信のエントリ関数 sendMonthlyReport()
 *
 * セキュリティ方針:
 *  - 送信先メールアドレスはコード直書きせず「設定」シートから読み取る
 *  - 失敗した場合は「実行ログ」シートにエラーを必ず記録し、
 *    管理者にもメール通知する (サイレント失敗を作らない)
 *  - 必要最小限の OAuth スコープのみ要求 (appsscript.json 参照)
 * ====================================================================
 */

// ---- グローバル定数 (シート名) ----
const SHEET_DAILY    = '日次売上';
const SHEET_SUMMARY  = '月次サマリー';
const SHEET_SETTINGS = '設定';
const SHEET_LOG      = '実行ログ';

// ---- 設定キー (設定シートで参照する行ラベル) ----
const SETTING_KEY_GOAL  = '月間売上目標';
const SETTING_KEY_EMAIL = '通知先メールアドレス';
const SETTING_KEY_NAME  = '差出人表示名';
const SETTING_KEY_TAX   = '税率(消費税)';

/**
 * スプレッドシートを開いたときにカスタムメニューを追加する。
 * これにより、手動操作も全部メニューから完結できる。
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📊 売上ツール')
    .addItem('① 初回セットアップ実行', 'runInitialSetup')
    .addItem('② 月次サマリーを今すぐ更新', 'updateSummary')
    .addSeparator()
    .addItem('③ テストメール送信 (今月分)',  'sendTestReport')
    .addItem('④ 月初レポートを今すぐ送信 (前月分)', 'sendMonthlyReport')
    .addSeparator()
    .addItem('⑤ 入金遅延アラート 手動実行', 'runPaymentAlerts')
    .addItem('⑥ 確定申告用CSVをエクスポート', 'exportTaxCsv')
    .addSeparator()
    .addItem('🔁 トリガーを再登録',   'reinstallTriggers')
    .addItem('🩺 動作確認 (ヘルスチェック)', 'runHealthCheck')
    .addToUi();
}

/**
 * シート編集時に自動で月次サマリーを更新する。
 * 連打で重くならないよう、対象シート以外の編集は無視する。
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    if (sheet.getName() !== SHEET_DAILY) return;

    // 入力日時を自動で埋める (10列目)
    const row = e.range.getRow();
    if (row >= 2) {
      const ts = sheet.getRange(row, 10);
      if (!ts.getValue()) {
        ts.setValue(new Date());
      }
    }

    updateSummary();
  } catch (err) {
    logError_('onEdit', err);
  }
}

/**
 * 既存トリガーを全て削除し、必要なトリガーを登録し直す。
 * 二重登録による多重実行を防ぐ。
 */
function reinstallTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) { ScriptApp.deleteTrigger(t); });

  // 編集トリガー (onEditは単純トリガーだが、フル権限が必要な場合は
  // インストール版が必要になるため明示的に登録する)
  ScriptApp.newTrigger('onEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  // 毎月1日 07:00 (Asia/Tokyo) に月次レポート送信
  ScriptApp.newTrigger('sendMonthlyReport')
    .timeBased()
    .onMonthDay(1)
    .atHour(7)
    .inTimezone('Asia/Tokyo')
    .create();

  // 毎週金曜 09:00 に入金遅延アラート
  ScriptApp.newTrigger('runPaymentAlerts')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.FRIDAY)
    .atHour(9)
    .inTimezone('Asia/Tokyo')
    .create();

  SpreadsheetApp.getActive().toast('トリガーを再登録しました', '✅ 完了', 5);
  logInfo_('reinstallTriggers', '全トリガーを再登録');
}

/**
 * 月初に呼び出されるメイン関数。
 * 「前月」のデータを集計し、HTMLメールで通知先に送信する。
 *
 * 冪等性: 送信履歴を スクリプトプロパティ に保持し、
 *         同じ月に二重送信されないようガードする。
 */
function sendMonthlyReport() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10 * 1000)) {
    logError_('sendMonthlyReport', '他の実行と競合したためスキップ');
    return;
  }
  try {
    const now    = new Date();
    const target = new Date(now.getFullYear(), now.getMonth() - 1, 1); // 前月1日
    const yyyymm = Utilities.formatDate(target, 'Asia/Tokyo', 'yyyy-MM');

    // 二重送信ガード
    const props = PropertiesService.getScriptProperties();
    const lastSent = props.getProperty('LAST_REPORT_SENT');
    if (lastSent === yyyymm) {
      logInfo_('sendMonthlyReport', yyyymm + ' は既に送信済みのためスキップ');
      return;
    }

    const report = buildMonthlyReport_(target);   // summary.gs
    const result = sendMonthlyMail_(report);      // mail.gs

    props.setProperty('LAST_REPORT_SENT', yyyymm);
    logInfo_('sendMonthlyReport', yyyymm + ' 分を送信: ' + result.to);
  } catch (err) {
    logError_('sendMonthlyReport', err);
    notifyAdminError_('月次レポート送信失敗', err);  // mail.gs
  } finally {
    lock.releaseLock();
  }
}

/**
 * テスト用: 今月分の途中経過レポートをメール送信する。
 * 二重送信ガードはかからないので、何度でも検証可能。
 */
function sendTestReport() {
  try {
    const now    = new Date();
    const target = new Date(now.getFullYear(), now.getMonth(), 1); // 今月1日
    const report = buildMonthlyReport_(target);
    report.isTest = true;
    const result = sendMonthlyMail_(report);
    SpreadsheetApp.getActive().toast('テストメール送信完了: ' + result.to, '✉️', 7);
    logInfo_('sendTestReport', 'テストメール送信: ' + result.to);
  } catch (err) {
    logError_('sendTestReport', err);
    SpreadsheetApp.getUi().alert('テストメール送信失敗:\n' + err);
  }
}

/**
 * 各種設定が揃っているか、トリガーが正しく登録されているかを確認する。
 * セットアップ漏れを早期発見するためのヘルスチェック。
 */
function runHealthCheck() {
  const issues = [];
  const ss = SpreadsheetApp.getActive();

  [SHEET_DAILY, SHEET_SUMMARY, SHEET_SETTINGS, SHEET_LOG].forEach(function(name) {
    if (!ss.getSheetByName(name)) issues.push('シート「' + name + '」が存在しません');
  });

  try {
    const settings = readSettings_(); // utils.gs
    if (!settings.email)       issues.push('通知先メールアドレスが未設定です');
    if (!settings.goal || settings.goal <= 0) issues.push('月間売上目標が未設定です');
  } catch (e) {
    issues.push('設定シート読み取りエラー: ' + e);
  }

  const triggers = ScriptApp.getProjectTriggers().map(function(t) { return t.getHandlerFunction(); });
  ['sendMonthlyReport', 'runPaymentAlerts', 'onEdit'].forEach(function(fn) {
    if (triggers.indexOf(fn) < 0) issues.push('トリガー未登録: ' + fn);
  });

  const msg = issues.length === 0
    ? '✅ すべて正常です。月初メールも金曜アラートも自動で動きます。'
    : '⚠ 以下の問題があります:\n\n・' + issues.join('\n・');
  SpreadsheetApp.getUi().alert('ヘルスチェック結果', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}
