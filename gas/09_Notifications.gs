/* ══════════ 09_Notifications (v97) · утренние и вечерние дайджесты Telegram / Email ══════════
   Настройка ТОЛЬКО через PropertiesService (Project Settings → Script Properties):
   • TELEGRAM_BOT_TOKEN  — токен бота Telegram (не хранить в коде!)
   • TELEGRAM_CHAT_ID    — ID чата или канала
   • DIGEST_EMAILS       — список email через запятую
   • DIGEST_ENABLED      — true / false (по умолчанию false)
   ══════════════════════════════════════════════════════════════════════════ */
const Notifications = {
  buildDigest_: function (kind) {
    const sys = sysAuth_();
    const td = today_();
    const rep = Report.get(sys, td);
    const sum = Registry.summary(sys);
    const active = (sum.rows || []).filter(r => !r.archive);
    const cards = rep.cards || [];
    const missing = rep.missingContractors || [];
    const delayed = cards.filter(c => c.hasReport && !c.onSchedule);
    const silent = rep.silent || [];
    const expiring = rep.expiring || [];
    let outOfDsToday = [];
    try {
      outOfDsToday = (VOR.deviations(sys).items || []).filter(d => d.date === td && d.type === 'Вне ДС');
    } catch (e) { if (typeof Log !== 'undefined' && Log.act) Log.act(null, 'DIGEST_DEV_ERROR', e.message); }

    const title = kind === 'morning'
      ? '🌅 Утренняя сводка ВБИ — RWB (' + td + ')'
      : '🌆 Вечерний контроль ВБИ — RWB (' + td + ')';
    const lines = [
      title,
      'Сдано отчётов: ' + (rep.submittedCount || 0) + ' из ' + active.length,
      'Не сдали сегодня (' + missing.length + '): ' + (missing.length ? missing.slice(0, 12).join(', ') : 'все сдали'),
      'Сдвиг графика (' + delayed.length + '): ' + (delayed.length ? delayed.slice(0, 8).map(c => c.contractor + (c.delayReason ? ' (' + c.delayReason.slice(0, 50) + ')' : '')).join('; ') : 'нет'),
      'Молчат ≥' + CONFIG.SILENT + ' дн. (' + silent.length + '): ' + (silent.length ? silent.slice(0, 8).map(s => s.contractor + ' (' + s.days + ' дн.)').join(', ') : 'нет'),
      'Истекают <' + CONFIG.EXPIRE + ' дн. (' + expiring.length + '): ' + (expiring.length ? expiring.slice(0, 8).map(e => e.contractor + ' (' + e.daysLeft + ' дн.)').join(', ') : 'нет'),
      'Работы «Вне ДС» сегодня: ' + outOfDsToday.length
    ];
    return { title: title, text: lines.join('\n') };
  },
  sendTelegram_: function (text) {
    const token = prop_('TELEGRAM_BOT_TOKEN', '');
    const chatId = prop_('TELEGRAM_CHAT_ID', '');
    if (!token || !chatId) return { skipped: true, reason: 'Не заданы TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID' };
    if (!/^\d+:[A-Za-z0-9_-]{20,}$/.test(token)) return { skipped: true, reason: 'Некорректный формат TELEGRAM_BOT_TOKEN' };
    const url = 'https://api.telegram.org/bot' + token + '/sendMessage';
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ chat_id: chatId, text: text, disable_web_page_preview: true }),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    return { ok: code >= 200 && code < 300, status: code };
  },
  sendEmail_: function (subject, text) {
    const raw = prop_('DIGEST_EMAILS', '');
    const list = raw.split(/[,;\s]+/).map(x => x.trim()).filter(x => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(x));
    if (!list.length) return { skipped: true, reason: 'Не задан DIGEST_EMAILS' };
    MailApp.sendEmail({ to: list.join(','), subject: subject, body: text });
    return { ok: true, recipients: list.length };
  },
  sendIfEnabled: function (kind) {
    if (!propBool_('DIGEST_ENABLED', false)) return { skipped: true, reason: 'DIGEST_ENABLED != true' };
    const d = this.buildDigest_(kind || 'evening');
    const tg = this.sendTelegram_(d.text);
    const em = this.sendEmail_(d.title, d.text);
    Log.act(null, 'DIGEST_' + String(kind || 'evening').toUpperCase(), JSON.stringify({ tg: tg.ok || tg.skipped, em: em.ok || em.skipped }));
    return { telegram: tg, email: em };
  }
};

function eveningDigestTrigger() {
  return Notifications.sendIfEnabled('evening');
}

function sendDigestMenu() {
  const d = Notifications.buildDigest_('evening');
  const tg = Notifications.sendTelegram_(d.text);
  const em = Notifications.sendEmail_(d.title, d.text);
  SpreadsheetApp.getUi().alert(
    'Сводка сформирована:\n\n' + d.text + '\n\n' +
    'Telegram: ' + (tg.ok ? 'отправлено' : (tg.reason || 'ошибка HTTP ' + tg.status)) + '\n' +
    'Email: ' + (em.ok ? 'отправлено (' + em.recipients + ')' : em.reason)
  );
}
