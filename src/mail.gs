/**
 * ====================================================================
 * mail.gs : HTMLメール生成 & 送信
 *
 * - sendMonthlyMail_(report) : main.gs から呼ばれる送信本体
 * - notifyAdminError_(...)   : 失敗時の管理者通知
 *
 * 配信先はコード直書きせず、必ず設定シートから読む。
 * メール本文はインラインCSSのみ (Gmail/iOS Mail/Outlook で崩れにくい)。
 * ====================================================================
 */

function sendMonthlyMail_(report) {
  const settings = readSettings_();
  if (!settings.email) throw new Error('通知先メールアドレスが設定シートに未入力です');

  const subject = buildSubject_(report);
  const html    = buildMailHtml_(report);
  const plain   = buildMailPlain_(report);

  GmailApp.sendEmail(settings.email, subject, plain, {
    htmlBody: html,
    name:     settings.name || '副業売上自動集計',
    noReply:  true
  });
  return { to: settings.email, subject: subject };
}

function notifyAdminError_(subject, err) {
  try {
    const settings = readSettings_();
    if (!settings.email) return;
    const body = '自動処理でエラーが発生しました。\n\n' + (err && err.stack ? err.stack : err);
    GmailApp.sendEmail(settings.email, '【エラー】' + subject, body, {
      name: settings.name || '副業売上自動集計'
    });
  } catch (_) { /* 二重失敗は握りつぶす */ }
}

// ---- 件名 ----------------------------------------------------------

function buildSubject_(r) {
  const prefix    = r.isTest ? '【テスト】' : '【月次レポート】';
  const totalFmt  = '¥' + Math.round(r.total).toLocaleString();
  const achiveFmt = Math.round(r.achievement * 100) + '%';
  return prefix + r.yearLabel + '年' + r.monthLabel + '月の売上 ' + totalFmt + '（目標達成率' + achiveFmt + '）';
}

// ---- HTML本文 ------------------------------------------------------

function buildMailHtml_(r) {
  const total  = '¥' + Math.round(r.total).toLocaleString();
  const goal   = '¥' + Math.round(r.goal).toLocaleString();
  const paid   = '¥' + Math.round(r.paid).toLocaleString();
  const wait   = '¥' + Math.round(r.waiting).toLocaleString();
  const ach    = (r.achievement * 100).toFixed(1) + '%';
  const achBar = Math.min(100, r.achievement * 100).toFixed(1);
  const mom    = r.momRate === null
    ? '前月データなし'
    : (r.momRate >= 0 ? '+' : '') + (r.momRate * 100).toFixed(1) + '%';
  const momColor = r.momRate === null ? '#666' : (r.momRate >= 0 ? '#0b8043' : '#c5221f');

  const categoryRows = Object.keys(r.byCategory)
    .sort(function(a, b) { return r.byCategory[b].amount - r.byCategory[a].amount; })
    .map(function(k) {
      const v   = r.byCategory[k];
      const pct = r.total ? (v.amount / r.total * 100).toFixed(1) : '0.0';
      return tr_([
        td_(k),
        tdRight_('¥' + v.amount.toLocaleString()),
        tdCenter_(v.count + ' 件'),
        td_(barCell_(pct, '#1a73e8'))
      ]);
    }).join('');

  const sourceRows = Object.keys(r.bySource)
    .sort(function(a, b) { return r.bySource[b].amount - r.bySource[a].amount; })
    .map(function(k) {
      const v   = r.bySource[k];
      const pct = r.total ? (v.amount / r.total * 100).toFixed(1) : '0.0';
      return tr_([
        td_(k),
        tdRight_('¥' + v.amount.toLocaleString()),
        tdCenter_(v.count + ' 件'),
        tdRight_(pct + ' %')
      ]);
    }).join('');

  const topRows = r.top3.map(function(t, i) {
    const medal = ['🥇', '🥈', '🥉'][i] || '';
    return tr_([
      tdCenter_(medal),
      td_(escapeHtml_(t.title || '(無題)')),
      td_(escapeHtml_(t.client || '')),
      td_(escapeHtml_(t.category)),
      tdRight_('¥' + t.amount.toLocaleString())
    ]);
  }).join('');

  const overdueBlock = r.overdue.length === 0
    ? '<p style="color:#0b8043;margin:8px 0;">✅ 入金遅延案件はありません。</p>'
    : '<p style="color:#c5221f;margin:8px 0 4px 0;font-weight:bold;">⚠ 入金予定日を過ぎている案件: '
      + r.overdue.length + '件</p>'
      + '<ul style="margin:0 0 8px 1.2em;color:#c5221f;">'
      + r.overdue.map(function(o) {
          return '<li>' + escapeHtml_(o.client) + ' / ' + escapeHtml_(o.title)
               + ' / ¥' + o.amount.toLocaleString()
               + ' (予定日: ' + Utilities.formatDate(o.dueDate, 'Asia/Tokyo', 'yyyy/MM/dd') + ')</li>';
        }).join('')
      + '</ul>';

  const taxBlock = r.taxEstimate && r.taxEstimate.tax > 0
    ? '<p style="margin:4px 0;color:#555;font-size:12px;">'
      + '※ 概算: 税抜売上 ¥' + r.taxEstimate.excl.toLocaleString()
      + ' / 消費税相当 ¥' + r.taxEstimate.tax.toLocaleString()
      + ' (税率は設定シートで変更可)</p>'
    : '';

  const testBanner = r.isTest
    ? '<div style="background:#fef7e0;border:1px solid #f9ab00;padding:8px 12px;border-radius:6px;margin-bottom:12px;color:#7e5700;">'
      + 'これはテスト送信です。期間: 今月の途中経過。本番の月初送信ではありません。'
      + '</div>'
    : '';

  return [
    '<!doctype html><html><body style="margin:0;padding:0;background:#f5f7fa;">',
    '<div style="max-width:680px;margin:0 auto;padding:24px;font-family:-apple-system,BlinkMacSystemFont,\'Hiragino Sans\',\'Yu Gothic\',sans-serif;color:#202124;">',
    testBanner,
    '<h1 style="font-size:22px;margin:0 0 4px 0;color:#1a73e8;">📊 ' + r.yearLabel + '年' + r.monthLabel + '月 売上レポート</h1>',
    '<p style="margin:0 0 16px 0;color:#5f6368;">前月比 <span style="color:' + momColor + ';font-weight:bold;">' + mom + '</span>　/　目標: ' + goal + '</p>',

    // KPIカード
    '<table cellpadding="0" cellspacing="0" width="100%" style="border-collapse:separate;border-spacing:8px 0;margin-bottom:16px;">',
    '<tr>',
    kpiCard_('合計売上', total, '#1a73e8'),
    kpiCard_('受注件数', r.count + ' 件', '#0b8043'),
    kpiCard_('入金済み', paid, '#34a853'),
    kpiCard_('入金待ち', wait, '#f9ab00'),
    '</tr></table>',

    // 目標バー
    '<div style="background:#fff;border:1px solid #e0e0e0;border-radius:8px;padding:14px 16px;margin-bottom:16px;">',
    '<div style="display:flex;justify-content:space-between;font-size:13px;color:#5f6368;margin-bottom:6px;">',
    '<span>月間目標達成率</span><span style="font-weight:bold;color:#202124;">' + ach + '</span>',
    '</div>',
    '<div style="background:#e8eaed;border-radius:6px;height:12px;overflow:hidden;">',
    '<div style="background:linear-gradient(90deg,#1a73e8,#34a853);width:' + achBar + '%;height:100%;"></div>',
    '</div>',
    taxBlock,
    '</div>',

    // カテゴリ別
    sectionTitle_('カテゴリ別 売上'),
    table_(['カテゴリ', '金額', '件数', '構成比'], categoryRows),

    // 取得元別
    sectionTitle_('取得元別 構成比'),
    table_(['取得元', '金額', '件数', '構成比'], sourceRows),

    // TOP3
    sectionTitle_('🏆 トップ案件 TOP3'),
    table_(['順位', '案件名', 'クライアント', 'カテゴリ', '金額'], topRows || tr_([td_('対象案件がありません')])),

    // 入金遅延
    sectionTitle_('入金遅延チェック'),
    overdueBlock,

    '<p style="font-size:11px;color:#9aa0a6;margin-top:24px;text-align:center;border-top:1px solid #e0e0e0;padding-top:12px;">',
    '副業売上自動集計ツール - 設定シートで送信先と目標を変更できます。',
    '</p>',
    '</div></body></html>'
  ].join('');
}

// ---- プレーンテキスト本文 (HTML非対応クライアント向け) -------------

function buildMailPlain_(r) {
  const lines = [];
  lines.push((r.isTest ? '[テスト送信] ' : '') + r.yearLabel + '年' + r.monthLabel + '月 売上レポート');
  lines.push('-------------------------------------------');
  lines.push('合計売上     : ¥' + Math.round(r.total).toLocaleString());
  lines.push('受注件数     : ' + r.count + ' 件');
  lines.push('入金済み     : ¥' + Math.round(r.paid).toLocaleString());
  lines.push('入金待ち     : ¥' + Math.round(r.waiting).toLocaleString());
  lines.push('目標達成率   : ' + (r.achievement * 100).toFixed(1) + '% (目標 ¥' + r.goal.toLocaleString() + ')');
  lines.push('前月比       : ' + (r.momRate === null ? '前月データなし' :
    (r.momRate >= 0 ? '+' : '') + (r.momRate * 100).toFixed(1) + '%'));
  lines.push('');
  lines.push('■ カテゴリ別');
  Object.keys(r.byCategory).forEach(function(k) {
    lines.push('  ' + k + ' : ¥' + r.byCategory[k].amount.toLocaleString() + ' (' + r.byCategory[k].count + '件)');
  });
  lines.push('');
  lines.push('■ 取得元別');
  Object.keys(r.bySource).forEach(function(k) {
    const pct = r.total ? (r.bySource[k].amount / r.total * 100).toFixed(1) : '0.0';
    lines.push('  ' + k + ' : ¥' + r.bySource[k].amount.toLocaleString() + ' (' + pct + '%)');
  });
  lines.push('');
  lines.push('■ TOP3');
  r.top3.forEach(function(t, i) {
    lines.push('  ' + (i + 1) + '. ' + (t.title || '(無題)') + ' / ¥' + t.amount.toLocaleString());
  });
  if (r.overdue.length > 0) {
    lines.push('');
    lines.push('⚠ 入金遅延 ' + r.overdue.length + '件');
    r.overdue.forEach(function(o) {
      lines.push('  - ' + o.client + ' / ¥' + o.amount.toLocaleString());
    });
  }
  return lines.join('\n');
}

// ---- HTMLヘルパー --------------------------------------------------

function sectionTitle_(s) {
  return '<h2 style="font-size:15px;color:#202124;margin:20px 0 8px 0;border-left:4px solid #1a73e8;padding-left:8px;">' + s + '</h2>';
}
function table_(headers, bodyHtml) {
  return '<table cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;background:#fff;border:1px solid #e0e0e0;border-radius:6px;overflow:hidden;font-size:13px;">'
       + '<thead><tr>' + headers.map(function(h) {
           return '<th style="background:#f1f3f4;padding:8px 10px;text-align:left;font-weight:600;border-bottom:1px solid #e0e0e0;">' + h + '</th>';
         }).join('') + '</tr></thead>'
       + '<tbody>' + bodyHtml + '</tbody></table>';
}
function tr_(cells)      { return '<tr>' + cells.join('') + '</tr>'; }
function td_(s)          { return '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;">' + s + '</td>'; }
function tdRight_(s)     { return '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;text-align:right;">' + s + '</td>'; }
function tdCenter_(s)    { return '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;text-align:center;">' + s + '</td>'; }
function kpiCard_(label, value, color) {
  return '<td style="background:#fff;border:1px solid #e0e0e0;border-radius:8px;padding:12px;width:25%;text-align:center;">'
       + '<div style="font-size:11px;color:#5f6368;margin-bottom:4px;">' + label + '</div>'
       + '<div style="font-size:18px;font-weight:bold;color:' + color + ';">' + value + '</div>'
       + '</td>';
}
function barCell_(pct, color) {
  return '<div style="background:#e8eaed;border-radius:4px;height:8px;width:120px;display:inline-block;vertical-align:middle;">'
       + '<div style="background:' + color + ';width:' + pct + '%;height:100%;border-radius:4px;"></div>'
       + '</div> <span style="font-size:11px;color:#5f6368;">' + pct + '%</span>';
}
function escapeHtml_(s) {
  if (s === null || s === undefined) return '';
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
