/**
 * ====================================================================
 * setup.gs : 初回セットアップ (シート4枚を一括生成)
 *
 * 想定運用:
 *   新規スプレッドシートに本コードを貼り付け → 保存 → リロード
 *   → 売上ツールメニュー → ①初回セットアップ実行 を1回押すだけで完了
 * ====================================================================
 */

// マスターデータ (ドロップダウン用) ---------------------------------
const MASTER_SOURCES    = ['クラウドワークス', 'ランサーズ', 'ココナラ', '直案件'];
const MASTER_CATEGORIES = ['LP制作', 'スクレイピング', '自動化', 'WordPress', 'その他'];
const MASTER_STATUSES   = ['契約', '作業中', '納品済み', '入金済み', '失注'];

/** メニューから呼ばれる初回セットアップのエントリ */
function runInitialSetup() {
  const ss = SpreadsheetApp.getActive();
  createSettingsSheet_(ss);
  createDailySheet_(ss);
  createSummarySheet_(ss);
  createLogSheet_(ss);
  removeDefaultSheetIfEmpty_(ss);

  reinstallTriggers();
  updateSummary();

  SpreadsheetApp.getUi().alert(
    'セットアップ完了 🎉',
    [
      '4枚のシートを作成し、トリガーも登録しました。',
      '',
      '次のステップ:',
      '1. 「設定」シートで通知先メールアドレスと月間目標を入力',
      '2. 「日次売上」シートに案件を入力 (ドロップダウンが出ます)',
      '3. メニュー → ③ テストメール送信 で動作確認',
    ].join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/** 「設定」シートを作成 */
function createSettingsSheet_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEET_SETTINGS);
  sheet.clear();
  const data = [
    ['設定項目', '値', '説明'],
    [SETTING_KEY_GOAL,  500000,              '月間売上目標額 (円)。達成率の計算に使用'],
    [SETTING_KEY_EMAIL, safeGetActiveEmail_(),
                                              '月次レポート/アラートの送信先メールアドレス'],
    [SETTING_KEY_NAME,  '副業売上自動集計',    'メールの差出人表示名 (任意)'],
    [SETTING_KEY_TAX,   0.10,                '消費税率。税抜算出と概算納税額に使用'],
  ];
  sheet.getRange(1, 1, data.length, 3).setValues(data);

  // ヘッダ装飾
  sheet.getRange(1, 1, 1, 3)
    .setFontWeight('bold')
    .setBackground('#1a73e8')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');
  sheet.getRange(2, 1, data.length - 1, 1).setFontWeight('bold').setBackground('#f1f3f4');

  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 280);
  sheet.setColumnWidth(3, 420);
  sheet.setFrozenRows(1);

  // メールアドレス列にバリデーション (簡易)
  const emailRow = data.findIndex(function(r) { return r[0] === SETTING_KEY_EMAIL; }) + 1;
  const emailRule = SpreadsheetApp.newDataValidation()
    .requireTextContains('@')
    .setAllowInvalid(false)
    .setHelpText('正しいメールアドレスを入力してください')
    .build();
  sheet.getRange(emailRow, 2).setDataValidation(emailRule);
}

/** 「日次売上」入力シートを作成 */
function createDailySheet_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEET_DAILY);
  sheet.clear();

  const headers = [
    '受注日', '取得元', '案件名', 'クライアント名', 'カテゴリ',
    '金額(税込)', 'ステータス', '入金予定日', '備考', '入力日時'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // ヘッダ装飾
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#1a73e8')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);

  // 列幅
  const widths = [100, 130, 260, 160, 130, 110, 110, 110, 220, 140];
  widths.forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });

  // データ範囲 (1000行)
  const dataRows = 1000;
  const lastCol  = headers.length;

  // ドロップダウン
  applyDropdown_(sheet, 2, dataRows, 2, MASTER_SOURCES);    // 取得元
  applyDropdown_(sheet, 5, dataRows, 1, MASTER_CATEGORIES); // カテゴリ
  applyDropdown_(sheet, 7, dataRows, 1, MASTER_STATUSES);   // ステータス

  // 数値・日付フォーマット
  sheet.getRange(2, 1, dataRows, 1).setNumberFormat('yyyy/MM/dd');     // 受注日
  sheet.getRange(2, 6, dataRows, 1).setNumberFormat('¥#,##0');         // 金額
  sheet.getRange(2, 8, dataRows, 1).setNumberFormat('yyyy/MM/dd');     // 入金予定日
  sheet.getRange(2, 10, dataRows, 1).setNumberFormat('yyyy/MM/dd HH:mm'); // 入力日時

  // 条件付き書式: ステータス別の色付け + 入金遅延ハイライト
  const range = sheet.getRange(2, 1, dataRows, lastCol);
  const rules = [];
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$G2="入金済み"')
    .setBackground('#e6f4ea')
    .setRanges([range]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$G2="失注"')
    .setBackground('#fce8e6').setFontColor('#9e9e9e')
    .setRanges([range]).build());
  // 入金予定日を過ぎているのに「入金済み」になっていない → 黄色警告
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($H2<>"",$H2<TODAY(),$G2<>"入金済み",$G2<>"失注")')
    .setBackground('#fef7e0')
    .setRanges([range]).build());
  sheet.setConditionalFormatRules(rules);

  // 行ストライプ (見やすさ)
  const banding = range.getBandings();
  banding.forEach(function(b) { b.remove(); });
  range.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false);
}

/** 「月次サマリー」自動更新シートを作成 (中身は summary.gs が埋める) */
function createSummarySheet_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEET_SUMMARY);
  sheet.clear();
  sheet.getRange('A1').setValue('月次サマリー (自動更新)')
    .setFontSize(16).setFontWeight('bold').setFontColor('#1a73e8');
  sheet.getRange('A2').setValue('「日次売上」を編集すると自動で更新されます。手動更新は メニュー → ② から。')
    .setFontColor('#666666').setFontStyle('italic');
}

/** 「実行ログ」シートを作成 (運用監査用) */
function createLogSheet_(ss) {
  const sheet = getOrCreateSheet_(ss, SHEET_LOG);
  if (sheet.getLastRow() > 0) return; // 既存ログは保持
  sheet.getRange(1, 1, 1, 4)
    .setValues([['日時', 'レベル', '関数', 'メッセージ']])
    .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  sheet.setColumnWidths(1, 1, 160);
  sheet.setColumnWidths(2, 1, 80);
  sheet.setColumnWidths(3, 1, 180);
  sheet.setColumnWidths(4, 1, 600);
  sheet.setFrozenRows(1);
}

// ---- ヘルパー ------------------------------------------------------

function getOrCreateSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  return sheet ? sheet : ss.insertSheet(name);
}

function applyDropdown_(sheet, col, rows, _ignore, list) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(list, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, col, rows, 1).setDataValidation(rule);
}

function removeDefaultSheetIfEmpty_(ss) {
  const sheet = ss.getSheetByName('シート1');
  if (sheet && sheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(sheet);
  }
}

/**
 * 現在ログイン中ユーザーのメールアドレスを安全に取得する。
 * spreadsheets.currentonly スコープのみだと Session.getActiveUser() は
 * Exception を投げるため、try-catch で握りつぶして空文字を返す。
 * (設定シートで後から手動入力すれば問題ない)
 */
function safeGetActiveEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}
