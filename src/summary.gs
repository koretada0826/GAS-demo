/**
 * ====================================================================
 * summary.gs : 集計ロジック
 *
 * - updateSummary()           : 「月次サマリー」シートを描画 (onEdit/メニューから)
 * - buildMonthlyReport_(date) : 指定月のレポートデータを構築 (mail.gs から呼ばれる)
 *
 * 「失注」と空行は集計から完全に除外する。
 * 金額は税込ベースで計算し、税抜・概算消費税は別途算出して表示する。
 * ====================================================================
 */

/**
 * 「月次サマリー」シートを構築/再描画する。
 * 既存のグラフは差し替え、レイアウトは毎回フルリビルドする
 * (オフセットずれや古い数式の残骸を避けるため)。
 */
function updateSummary() {
  const ss     = SpreadsheetApp.getActive();
  const sheet  = ss.getSheetByName(SHEET_SUMMARY);
  if (!sheet) return;

  // 一旦リセット (タイトル行は維持)
  sheet.clearContents();
  sheet.clearFormats();
  sheet.getCharts().forEach(function(c) { sheet.removeChart(c); });

  sheet.getRange('A1').setValue('月次サマリー (自動更新)')
    .setFontSize(16).setFontWeight('bold').setFontColor('#1a73e8');
  sheet.getRange('A2').setValue('最終更新: ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'))
    .setFontColor('#666666').setFontStyle('italic');

  const rows = readDailyRows_();
  if (rows.length === 0) {
    sheet.getRange('A4').setValue('まだ日次売上の入力がありません。')
      .setFontColor('#999999');
    return;
  }

  const settings = readSettings_();
  const goal     = settings.goal || 500000;

  // ---- 月別 × カテゴリ別 売上合計表 -----------------------------
  const pivot = buildMonthCategoryPivot_(rows); // { months: [...], categories: [...], data: {month: {cat: total}} }
  let r = 4;
  sheet.getRange(r, 1).setValue('■ 月別 × カテゴリ別 売上 (税込)')
    .setFontWeight('bold').setFontSize(12);
  r += 1;

  const headerRow = ['月'].concat(pivot.categories).concat(['月合計', '目標(' + goal.toLocaleString() + '円)達成率']);
  sheet.getRange(r, 1, 1, headerRow.length).setValues([headerRow])
    .setFontWeight('bold').setBackground('#e8f0fe');

  const pivotRows = [];
  pivot.months.forEach(function(m) {
    const row = [m];
    let monthTotal = 0;
    pivot.categories.forEach(function(c) {
      const v = (pivot.data[m] && pivot.data[m][c]) || 0;
      row.push(v);
      monthTotal += v;
    });
    row.push(monthTotal);
    row.push(monthTotal / goal);
    pivotRows.push(row);
  });
  if (pivotRows.length > 0) {
    sheet.getRange(r + 1, 1, pivotRows.length, headerRow.length).setValues(pivotRows);
    // 金額列
    sheet.getRange(r + 1, 2, pivotRows.length, pivot.categories.length + 1).setNumberFormat('¥#,##0');
    // 達成率列
    sheet.getRange(r + 1, headerRow.length, pivotRows.length, 1).setNumberFormat('0.0%');
  }
  const pivotStart = r;
  const pivotEnd   = r + pivotRows.length;
  r = pivotEnd + 2;

  // ---- 取得元別 売上構成比 --------------------------------------
  const bySource = aggregateByKey_(rows, function(x) { return x.source; });
  const totalAll = Object.keys(bySource).reduce(function(s, k) { return s + bySource[k]; }, 0);
  sheet.getRange(r, 1).setValue('■ 取得元別 売上構成比 (全期間)').setFontWeight('bold').setFontSize(12);
  r += 1;
  sheet.getRange(r, 1, 1, 3).setValues([['取得元', '売上(税込)', '構成比']])
    .setFontWeight('bold').setBackground('#e8f0fe');
  const sourceRows = Object.keys(bySource)
    .sort(function(a, b) { return bySource[b] - bySource[a]; })
    .map(function(k) { return [k, bySource[k], totalAll ? bySource[k] / totalAll : 0]; });
  if (sourceRows.length > 0) {
    sheet.getRange(r + 1, 1, sourceRows.length, 3).setValues(sourceRows);
    sheet.getRange(r + 1, 2, sourceRows.length, 1).setNumberFormat('¥#,##0');
    sheet.getRange(r + 1, 3, sourceRows.length, 1).setNumberFormat('0.0%');
  }
  const sourceStart = r;
  const sourceEnd   = r + sourceRows.length;
  r = sourceEnd + 2;

  // ---- カテゴリ別 売上構成比 ------------------------------------
  const byCategory = aggregateByKey_(rows, function(x) { return x.category; });
  sheet.getRange(r, 1).setValue('■ カテゴリ別 売上構成比 (全期間)').setFontWeight('bold').setFontSize(12);
  r += 1;
  sheet.getRange(r, 1, 1, 3).setValues([['カテゴリ', '売上(税込)', '構成比']])
    .setFontWeight('bold').setBackground('#e8f0fe');
  const categoryRows = Object.keys(byCategory)
    .sort(function(a, b) { return byCategory[b] - byCategory[a]; })
    .map(function(k) { return [k, byCategory[k], totalAll ? byCategory[k] / totalAll : 0]; });
  if (categoryRows.length > 0) {
    sheet.getRange(r + 1, 1, categoryRows.length, 3).setValues(categoryRows);
    sheet.getRange(r + 1, 2, categoryRows.length, 1).setNumberFormat('¥#,##0');
    sheet.getRange(r + 1, 3, categoryRows.length, 1).setNumberFormat('0.0%');
  }
  const categoryStart = r;
  const categoryEnd   = r + categoryRows.length;
  r = categoryEnd + 2;

  // ---- 入金状況 -------------------------------------------------
  const paid    = sum_(rows.filter(function(x) { return x.status === '入金済み'; }).map(function(x) { return x.amount; }));
  const waiting = sum_(rows.filter(function(x) { return x.status !== '入金済み' && x.status !== '失注'; }).map(function(x) { return x.amount; }));
  sheet.getRange(r, 1).setValue('■ 入金状況 (全期間)').setFontWeight('bold').setFontSize(12);
  r += 1;
  sheet.getRange(r, 1, 2, 2).setValues([
    ['入金済み合計', paid],
    ['入金待ち合計', waiting]
  ]);
  sheet.getRange(r, 2, 2, 1).setNumberFormat('¥#,##0');
  r += 3;

  // ---- グラフ ---------------------------------------------------
  if (pivotRows.length > 0) {
    const monthlyTotalCol = pivot.categories.length + 2; // 月合計列
    const chartBar = sheet.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(sheet.getRange(pivotStart, 1, pivotRows.length + 1, 1))                       // 月ラベル
      .addRange(sheet.getRange(pivotStart, monthlyTotalCol, pivotRows.length + 1, 1))         // 月合計
      .setPosition(r, 1, 0, 0)
      .setOption('title', '月別売上推移 (税込)')
      .setOption('legend', { position: 'none' })
      .setOption('colors', ['#1a73e8'])
      .setOption('height', 320)
      .setOption('width', 640)
      .build();
    sheet.insertChart(chartBar);
  }
  if (categoryRows.length > 0) {
    const chartPie = sheet.newChart()
      .setChartType(Charts.ChartType.PIE)
      .addRange(sheet.getRange(categoryStart, 1, categoryRows.length + 1, 2))
      .setPosition(r, 8, 0, 0)
      .setOption('title', 'カテゴリ構成比')
      .setOption('pieSliceText', 'percentage')
      .setOption('height', 320)
      .setOption('width', 480)
      .build();
    sheet.insertChart(chartPie);
  }

  // ---- 列幅 ---------------------------------------------------
  sheet.setColumnWidth(1, 180);
  for (let c = 2; c <= headerRow.length; c++) sheet.setColumnWidth(c, 130);
}

/**
 * 指定月のレポートデータを構築する (mail.gs に渡す純粋なデータ)。
 * 「失注」は完全除外。前月比 (MoM) も同時に算出する。
 */
function buildMonthlyReport_(targetDate) {
  const ymTarget = Utilities.formatDate(targetDate, 'Asia/Tokyo', 'yyyy-MM');
  const prevDate = new Date(targetDate.getFullYear(), targetDate.getMonth() - 1, 1);
  const ymPrev   = Utilities.formatDate(prevDate, 'Asia/Tokyo', 'yyyy-MM');

  const all = readDailyRows_();
  const month = all.filter(function(x) { return x.ym === ymTarget && x.status !== '失注'; });
  const prev  = all.filter(function(x) { return x.ym === ymPrev   && x.status !== '失注'; });

  const settings = readSettings_();
  const goal = settings.goal || 500000;

  const total       = sum_(month.map(function(x) { return x.amount; }));
  const count       = month.length;
  const paid        = sum_(month.filter(function(x) { return x.status === '入金済み'; }).map(function(x) { return x.amount; }));
  const waiting     = sum_(month.filter(function(x) { return x.status !== '入金済み'; }).map(function(x) { return x.amount; }));
  const prevTotal   = sum_(prev.map(function(x) { return x.amount; }));
  const momRate     = prevTotal > 0 ? (total - prevTotal) / prevTotal : null;
  const achievement = total / goal;

  // カテゴリ別
  const byCategory = {};
  month.forEach(function(x) {
    if (!byCategory[x.category]) byCategory[x.category] = { amount: 0, count: 0 };
    byCategory[x.category].amount += x.amount;
    byCategory[x.category].count  += 1;
  });

  // 取得元別 (件数も)
  const bySource = {};
  month.forEach(function(x) {
    if (!bySource[x.source]) bySource[x.source] = { amount: 0, count: 0 };
    bySource[x.source].amount += x.amount;
    bySource[x.source].count  += 1;
  });

  // トップ案件 TOP3 (金額順)
  const top3 = month.slice()
    .sort(function(a, b) { return b.amount - a.amount; })
    .slice(0, 3);

  // 入金遅延 (今月対象の中で、入金予定日が今日より過去かつ未入金)
  const today = new Date();
  const overdue = month.filter(function(x) {
    return x.status !== '入金済み' && x.dueDate && x.dueDate < today;
  });

  return {
    targetDate:  targetDate,
    yearLabel:   targetDate.getFullYear(),
    monthLabel:  targetDate.getMonth() + 1,
    goal:        goal,
    total:       total,
    count:       count,
    paid:        paid,
    waiting:     waiting,
    prevTotal:   prevTotal,
    momRate:     momRate,
    achievement: achievement,
    byCategory:  byCategory,
    bySource:    bySource,
    top3:        top3,
    overdue:     overdue,
    taxEstimate: estimateTax_(total, settings.tax || 0.10),
    isTest:      false
  };
}

// ---- 集計ヘルパー ----------------------------------------------------

function buildMonthCategoryPivot_(rows) {
  const monthsSet     = {};
  const categoriesSet = {};
  const data          = {};
  rows.forEach(function(x) {
    if (x.status === '失注') return;
    monthsSet[x.ym]           = true;
    categoriesSet[x.category] = true;
    if (!data[x.ym]) data[x.ym] = {};
    if (!data[x.ym][x.category]) data[x.ym][x.category] = 0;
    data[x.ym][x.category] += x.amount;
  });
  return {
    months:     Object.keys(monthsSet).sort(),
    categories: Object.keys(categoriesSet).sort(),
    data:       data
  };
}

function aggregateByKey_(rows, keyFn) {
  const out = {};
  rows.forEach(function(x) {
    if (x.status === '失注') return;
    const k = keyFn(x);
    if (!k) return;
    out[k] = (out[k] || 0) + x.amount;
  });
  return out;
}

function sum_(arr) { return arr.reduce(function(s, v) { return s + (v || 0); }, 0); }

/** 概算消費税 (税込→税抜分離) */
function estimateTax_(totalIncTax, taxRate) {
  if (!totalIncTax || !taxRate) return { excl: 0, tax: 0 };
  const excl = Math.round(totalIncTax / (1 + taxRate));
  return { excl: excl, tax: totalIncTax - excl };
}
