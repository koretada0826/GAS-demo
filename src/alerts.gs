/**
 * ====================================================================
 * alerts.gs : 入金遅延アラート (毎週金曜 09:00)
 *
 * 入金予定日が今日より過去かつ「入金済み/失注」以外の案件を
 * リストアップし、設定シートで指定された通知先にメールで送る。
 * 1件もなければ送信しない (ノイズ削減)。
 * ====================================================================
 */

function runPaymentAlerts() {
  try {
    const settings = readSettings_();
    if (!settings.email) throw new Error('通知先メールアドレスが未設定です');

    const today = stripTime_(new Date());
    const all   = readDailyRows_();
    const overdue = all.filter(function(x) {
      if (!x.dueDate) return false;
      if (x.status === '入金済み' || x.status === '失注') return false;
      return stripTime_(x.dueDate) < today;
    }).sort(function(a, b) { return a.dueDate - b.dueDate; });

    if (overdue.length === 0) {
      logInfo_('runPaymentAlerts', '遅延なし、送信スキップ');
      return;
    }

    const totalOverdue = overdue.reduce(function(s, x) { return s + x.amount; }, 0);
    const subject = '【入金アラート】' + overdue.length + '件 / ¥' + totalOverdue.toLocaleString() + ' の入金が遅延しています';

    const rows = overdue.map(function(o) {
      const days = Math.floor((today - stripTime_(o.dueDate)) / (1000 * 60 * 60 * 24));
      return [
        '<tr>',
        '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;">' + Utilities.formatDate(o.dueDate, 'Asia/Tokyo', 'yyyy/MM/dd') + '</td>',
        '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;color:#c5221f;font-weight:bold;">' + days + '日超過</td>',
        '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;">' + escapeHtml_(o.client) + '</td>',
        '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;">' + escapeHtml_(o.title) + '</td>',
        '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;text-align:right;">¥' + o.amount.toLocaleString() + '</td>',
        '<td style="padding:8px 10px;border-bottom:1px solid #f1f3f4;">' + escapeHtml_(o.status) + '</td>',
        '</tr>'
      ].join('');
    }).join('');

    const html = [
      '<!doctype html><html><body style="margin:0;padding:0;background:#f5f7fa;">',
      '<div style="max-width:680px;margin:0 auto;padding:24px;font-family:-apple-system,BlinkMacSystemFont,sans-serif;color:#202124;">',
      '<h1 style="color:#c5221f;font-size:20px;margin:0 0 4px 0;">⚠ 入金遅延アラート</h1>',
      '<p style="color:#5f6368;margin:0 0 16px 0;">入金予定日を過ぎている案件: ' + overdue.length + '件 / 合計 ¥' + totalOverdue.toLocaleString() + '</p>',
      '<table cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;background:#fff;border:1px solid #e0e0e0;border-radius:6px;overflow:hidden;font-size:13px;">',
      '<thead><tr>',
      '<th style="background:#f1f3f4;padding:8px 10px;text-align:left;">予定日</th>',
      '<th style="background:#f1f3f4;padding:8px 10px;text-align:left;">超過</th>',
      '<th style="background:#f1f3f4;padding:8px 10px;text-align:left;">クライアント</th>',
      '<th style="background:#f1f3f4;padding:8px 10px;text-align:left;">案件名</th>',
      '<th style="background:#f1f3f4;padding:8px 10px;text-align:right;">金額</th>',
      '<th style="background:#f1f3f4;padding:8px 10px;text-align:left;">ステータス</th>',
      '</tr></thead><tbody>',
      rows,
      '</tbody></table>',
      '<p style="margin-top:16px;color:#5f6368;font-size:12px;">入金が確認できた案件は「日次売上」シートで「入金済み」に更新してください。</p>',
      '</div></body></html>'
    ].join('');

    GmailApp.sendEmail(settings.email, subject, '入金遅延あり: ' + overdue.length + '件', {
      htmlBody: html,
      name: settings.name || '副業売上自動集計',
      noReply: true
    });

    logInfo_('runPaymentAlerts', overdue.length + '件の遅延を通知');
  } catch (err) {
    logError_('runPaymentAlerts', err);
    notifyAdminError_('入金遅延アラート失敗', err);
  }
}

function stripTime_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}
