/* ══════════ 09_Notifications (v99.0) · Email-напоминания по МСК, карта и прогресс ══════════
   1. Ежедневные напоминания в 20:00 МСК (если сегодня не загружен ежедневный отчёт)
   2. Еженедельные напоминания по понедельникам в 10:30 МСК (если не заполнен недельный отчёт)
   3. Хранилище email подрядчиков («Контакты_подрядчиков») и журнал карты («Карта_уведомлений»)
   4. Матрица дисциплины отчётности подрядчиков и ролевая фильтрация доступа
   5. Утренние и вечерние дайджесты руководству (ScriptProperties: DIGEST_EMAILS / DIGEST_ENABLED)
   ═══════════════════════════════════════════════════════════════════════════════════════════════ */
const MSK_TZ_ = 'Europe/Moscow';
const NOTIF_SETTINGS_PROP_ = 'NOTIF_SETTINGS_JSON';
const DEFAULT_NOTIF_SETTINGS_ = {
  dailyEnabled: true,
  weeklyEnabled: true,
  digestEnabled: false,
  digestEmails: '',
  dailySubject: '⏰ Напоминание ВБИ — RWB: загрузите ежедневный отчёт за {date} ({contractor})',
  dailyBody: 'Здравствуйте!\n\nНапоминаем, что на {time} (МСК) {date} в системе ВБИ — RWB не загружен ежедневный отчёт (срок — до 20:00 МСК):\nПодрядчик: {contractor}\nНе сданы объекты / виды работ:\n{missingBullets}\n\nПожалуйста, загрузите ежедневный отчёт и фотофиксацию в портале ВБИ — RWB по вашей персональной ссылке доступа.',
  weeklySubject: '📅 Напоминание ВБИ — RWB: не предоставлен еженедельный отчёт на {monday} ({contractor})',
  weeklyBody: 'Здравствуйте!\n\nНапоминаем, что на {date} {time} (МСК) не предоставлен еженедельный отчёт (регламент: каждый понедельник до 10:30 МСК).\nПодрядчик: {contractor}\nНеделя отчёта (понедельник): {monday}\nАктивные объекты ({contracts} дог.): {objects}\n\nПожалуйста, заполните еженедельный отчёт (и/или зафиксируйте недельный слепок в форме ВОР) в портале ВБИ — RWB.'
};

const Notifications = {
  loadSettings_: function () {
    const d = DEFAULT_NOTIF_SETTINGS_;
    let saved = {};
    try {
      const raw = PropertiesService.getScriptProperties().getProperty(NOTIF_SETTINGS_PROP_);
      if (raw) saved = JSON.parse(raw) || {};
    } catch (e) { saved = {}; }
    return {
      dailyEnabled: saved.dailyEnabled === undefined ? d.dailyEnabled : Boolean(saved.dailyEnabled),
      weeklyEnabled: saved.weeklyEnabled === undefined ? d.weeklyEnabled : Boolean(saved.weeklyEnabled),
      digestEnabled: propBool_('DIGEST_ENABLED', false),
      digestEmails: clean_(String(prop_('DIGEST_EMAILS', '') || '').trim(), 600),
      dailySubject: clean_(String(saved.dailySubject || '').trim() || d.dailySubject, 300),
      dailyBody: clean_(String(saved.dailyBody || '').trim() || d.dailyBody, 4000),
      weeklySubject: clean_(String(saved.weeklySubject || '').trim() || d.weeklySubject, 300),
      weeklyBody: clean_(String(saved.weeklyBody || '').trim() || d.weeklyBody, 4000)
    };
  },
  saveSettings: function (a, p) {
    devOnly_(a);
    p = p || {};
    return lock_(function () {
      const cur = Notifications.loadSettings_();
      const d = DEFAULT_NOTIF_SETTINGS_;
      const props = PropertiesService.getScriptProperties();
      let nextDigestEn = cur.digestEnabled;
      let nextDigestEmails = cur.digestEmails;
      if (p.digestEnabled !== undefined) nextDigestEn = Boolean(p.digestEnabled);
      if (p.digestEmails !== undefined) {
        const parsedDig = Notifications.parseEmails_(p.digestEmails, 10);
        if (parsedDig.invalid.length) {
          throw new Error('Некорректный email в списке дайджеста: ' + parsedDig.invalid.slice(0, 3).join(', '));
        }
        nextDigestEmails = parsedDig.list.join(', ');
      }
      if (p.digestEnabled === true && !Notifications.parseEmails_(nextDigestEmails, 10).list.length) {
        throw new Error('Укажите хотя бы один email руководства для включения дайджеста.');
      }
      let nextTpl;
      if (p.reset === true) {
        nextTpl = {
          dailyEnabled: d.dailyEnabled,
          weeklyEnabled: d.weeklyEnabled,
          dailySubject: d.dailySubject,
          dailyBody: d.dailyBody,
          weeklySubject: d.weeklySubject,
          weeklyBody: d.weeklyBody
        };
      } else {
        nextTpl = {
          dailyEnabled: p.dailyEnabled === undefined ? cur.dailyEnabled : Boolean(p.dailyEnabled),
          weeklyEnabled: p.weeklyEnabled === undefined ? cur.weeklyEnabled : Boolean(p.weeklyEnabled),
          dailySubject: clean_(String(p.dailySubject !== undefined ? p.dailySubject : cur.dailySubject).trim() || d.dailySubject, 300),
          dailyBody: clean_(String(p.dailyBody !== undefined ? p.dailyBody : cur.dailyBody).trim() || d.dailyBody, 4000),
          weeklySubject: clean_(String(p.weeklySubject !== undefined ? p.weeklySubject : cur.weeklySubject).trim() || d.weeklySubject, 300),
          weeklyBody: clean_(String(p.weeklyBody !== undefined ? p.weeklyBody : cur.weeklyBody).trim() || d.weeklyBody, 4000)
        };
      }
      props.setProperty(NOTIF_SETTINGS_PROP_, JSON.stringify(nextTpl));
      if (p.digestEnabled !== undefined) props.setProperty('DIGEST_ENABLED', nextDigestEn ? 'true' : 'false');
      if (p.digestEmails !== undefined) props.setProperty('DIGEST_EMAILS', nextDigestEmails);
      const next = Object.assign({}, nextTpl, { digestEnabled: nextDigestEn, digestEmails: nextDigestEmails });
      bumpData_();
      try {
        Audit.log(a, 'Настройки уведомлений', 'NOTIF_SETTINGS', 'режим/шаблоны',
          'D:' + cur.dailyEnabled + ',W:' + cur.weeklyEnabled + ',Dig:' + cur.digestEnabled,
          'D:' + next.dailyEnabled + ',W:' + next.weeklyEnabled + ',Dig:' + next.digestEnabled);
      } catch (e) {}
      Log.act(a, 'NOTIF_SETTINGS_SAVE', (p.reset ? 'reset ' : '') + 'daily=' + next.dailyEnabled + ', weekly=' + next.weeklyEnabled + ', digest=' + next.digestEnabled);
      return {
        success: true,
        settings: next,
        defaultSettings: d,
        ecosystem: Notifications.ecosystem(a, { nocache: true })
      };
    });
  },
  renderTemplate_: function (tpl, vars, asHtml) {
    const src = String(tpl || '');
    const map = vars || {};
    const keys = ['contractor', 'date', 'time', 'missing', 'missingBullets', 'monday', 'contracts', 'objects'];
    let out = '';
    let i = 0;
    while (i < src.length) {
      let matched = '';
      if (src.charAt(i) === '{') {
        for (let k = 0; k < keys.length; k++) {
          const tok = '{' + keys[k] + '}';
          if (src.slice(i, i + tok.length) === tok) { matched = keys[k]; break; }
        }
      }
      if (matched) {
        const val = String(map[matched] == null ? '' : map[matched]);
        out += asHtml ? this.escHtml_(val).replace(/\r?\n/g, '<br>') : val;
        i += matched.length + 2;
      } else {
        const ch = src.charAt(i);
        if (asHtml) {
          out += ch === '\n' ? '<br>' : (ch === '\r' ? '' : this.escHtml_(ch));
        } else {
          out += ch;
        }
        i++;
      }
    }
    return out;
  },
  /* ─── Вспомогательные функции времени (строго Europe/Moscow) и Email ─── */
  mskParts_: function (optDate) {
    const d = optDate instanceof Date ? optDate : new Date();
    const dateStr = Utilities.formatDate(d, MSK_TZ_, 'dd.MM.yyyy');
    const timeStr = Utilities.formatDate(d, MSK_TZ_, 'HH:mm:ss');
    const hhmm = timeStr.slice(0, 5);
    const dt = ruDate_(dateStr);
    const isoDow = dt ? (dt.getDay() || 7) : 1; // 1 = Пн .. 7 = Вс
    return { now: d, dateStr: dateStr, timeStr: timeStr, hhmm: hhmm, isoDow: isoDow };
  },
  lastMonday_: function (dateStr) {
    const d = ruDate_(dateStr);
    if (!d) return dateStr;
    const dow = d.getDay() || 7;
    d.setDate(d.getDate() - (dow - 1));
    return Utilities.formatDate(d, MSK_TZ_, 'dd.MM.yyyy');
  },
  mskInstant_: function (dateStr, hh, mm) {
    const h2 = ('0' + String(hh)).slice(-2);
    const m2 = ('0' + String(mm)).slice(-2);
    try {
      return Utilities.parseDate(dateStr + ' ' + h2 + ':' + m2, MSK_TZ_, 'dd.MM.yyyy HH:mm');
    } catch (e) {
      const p = String(dateStr || '').split('.');
      if (p.length !== 3) return null;
      return new Date(Date.UTC(Number(p[2]), Number(p[1]) - 1, Number(p[0]), Number(hh) - 3, Number(mm), 0, 0));
    }
  },
  isValidEmail_: function (s) {
    return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/i.test(String(s || '').trim());
  },
  parseEmails_: function (raw, maxCount) {
    const cap = Math.max(1, Number(maxCount) || 5);
    const tokens = String(raw || '')
      .split(/[,;\n\r\s]+/)
      .map(x => x.trim())
      .filter(Boolean);
    const seen = {}, list = [], invalid = [];
    tokens.forEach(t => {
      if (!this.isValidEmail_(t)) { invalid.push(t); return; }
      const low = t.toLowerCase();
      if (seen[low]) return;
      seen[low] = 1;
      if (list.length < cap) list.push(low);
    });
    return { list: list, invalid: invalid };
  },
  maskEmail_: function (email) {
    const parts = String(email || '').trim().split('@');
    if (parts.length !== 2) return '';
    const loc = parts[0], dom = parts[1];
    const head = loc.length <= 2 ? loc.slice(0, 1) : loc.slice(0, 2);
    return head + '***@' + dom;
  },
  maskEmails_: function (raw) {
    return this.parseEmails_(raw).list.map(e => this.maskEmail_(e)).join(', ');
  },

  /* ─── Листы хранения ─── */
  emailSheet_: function () {
    return DAL.sheet(CONFIG.SHEETS.CTR_EMAILS, [
      'Подрядчик', 'Email для уведомлений', 'Запасной контакт',
      'Уведомления', 'Обновлено', 'Кто обновил', 'Роль'
    ], '#4A154B');
  },
  logSheet_: function () {
    return DAL.sheet(CONFIG.SHEETS.NOTIF_LOG, [
      'Время (МСК)', 'Тип', 'Подрядчик', 'Получатель',
      'Статус', 'Ключ дедупликации', 'Детали', 'Источник'
    ], '#4A154B');
  },
  hasEmailFast_: function (ctr) {
    try {
      const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.CTR_EMAILS);
      if (!sh || sh.getLastRow() < 2) return false;
      const E = SC.EMAIL, nc = norm_(ctr);
      if (!nc) return false;
      const vals = sh.getRange(2, 1, sh.getLastRow() - 1, E.MAX).getDisplayValues();
      return vals.some(r => norm_(r[E.CTR - 1]) === nc && this.parseEmails_(r[E.EMAILS - 1]).list.length > 0);
    } catch (e) { return false; }
  },
  loadEmailsMap_: function () {
    const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.CTR_EMAILS);
    const map = {}, rows = [];
    if (!sh || sh.getLastRow() < 2) return { map: map, rows: rows };
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, SC.EMAIL.MAX).getDisplayValues();
    const E = SC.EMAIL;
    vals.forEach((r, idx) => {
      const ctr = String(r[E.CTR - 1] || '').trim();
      if (!ctr) return;
      const rawEmails = String(r[E.EMAILS - 1] || '').trim();
      const parsed = this.parseEmails_(rawEmails).list;
      const enabledStr = String(r[E.ENABLED - 1] || 'Вкл').trim().toLowerCase();
      const enabled = enabledStr !== 'откл' && enabledStr !== 'false' && enabledStr !== 'нет' && enabledStr !== '0';
      const rec = {
        rowNumber: idx + 2,
        contractor: ctr,
        emails: parsed,
        emailsStr: parsed.join(', '),
        backupContact: String(r[E.BACKUP - 1] || '').trim(),
        enabled: enabled,
        updatedAt: String(r[E.UPDATED_AT - 1] || '').trim(),
        updatedBy: String(r[E.UPDATED_BY - 1] || '').trim(),
        role: String(r[E.ROLE - 1] || '').trim()
      };
      map[norm_(ctr)] = rec;
      rows.push(rec);
    });
    return { map: map, rows: rows };
  },
  saveContractorEmail: function (a, p) {
    p = p || {};
    const role = normRole_(a && a.role);
    if (role !== 'DEV_ROOT' && role !== 'CONTRACTOR') {
      throw new Error('Изменять email подрядчика могут только сам подрядчик или DEV_ROOT.');
    }
    return lock_(function () {
      let targetCtr = '';
      if (role === 'CONTRACTOR') {
        targetCtr = scopeName_(a);
        if (!targetCtr) throw new Error('Для учётной записи не указан подрядчик.');
        if (p.contractor && !inScope_(p.contractor, a)) {
          throw new Error('Нет доступа к настройкам другого подрядчика.');
        }
      } else {
        targetCtr = clean_(p.contractor || '', 200).trim();
        if (!targetCtr) throw new Error('Укажите подрядчика.');
      }
      const sh = Notifications.emailSheet_();
      const E = SC.EMAIL;
      const lr = sh.getLastRow();
      const msk = Notifications.mskParts_();
      const ts = msk.dateStr + ' ' + msk.hhmm;
      let hitRow = -1, beforeEmails = '', existingEmails = '', existingBackup = '', existingEnabled = true;
      if (lr >= 2) {
        const vals = sh.getRange(2, 1, lr - 1, E.MAX).getDisplayValues();
        for (let i = 0; i < vals.length; i++) {
          if (norm_(vals[i][E.CTR - 1]) === norm_(targetCtr)) {
            hitRow = i + 2;
            beforeEmails = String(vals[i][E.EMAILS - 1] || '').trim();
            existingEmails = beforeEmails;
            existingBackup = String(vals[i][E.BACKUP - 1] || '').trim();
            const es = String(vals[i][E.ENABLED - 1] || 'Вкл').trim().toLowerCase();
            existingEnabled = es !== 'откл' && es !== 'false' && es !== 'нет' && es !== '0';
            break;
          }
        }
      }
      const toggleOnly = p.toggleOnly === true;
      if (toggleOnly && hitRow < 0) {
        throw new Error('Сначала укажите Email для подрядчика «' + targetCtr + '».');
      }
      const parsed = Notifications.parseEmails_(toggleOnly ? existingEmails : (p.emails || ''));
      if (parsed.invalid.length) {
        throw new Error('Некорректный формат email: ' + parsed.invalid.slice(0, 3).join(', '));
      }
      const enabled = toggleOnly
        ? (p.enabled === undefined ? !existingEnabled : Boolean(p.enabled))
        : (p.enabled === undefined ? true : Boolean(p.enabled));
      if (enabled && !parsed.list.length) {
        throw new Error('Введите хотя бы один корректный email или отключите авто-уведомления.');
      }
      const backup = toggleOnly ? existingBackup : clean_(p.backupContact || '', 240).trim();
      const rowData = [
        guard_(targetCtr),
        guard_(parsed.list.join(', ')),
        guard_(backup),
        enabled ? 'Вкл' : 'Откл',
        ts,
        guard_(a.label || role),
        role
      ];
      if (hitRow > 0) {
        sh.getRange(hitRow, 1, 1, E.MAX).setNumberFormat('@').setValues([rowData]);
      } else {
        const nr = Math.max(2, lr + 1);
        DAL.rows(sh, nr);
        sh.getRange(nr, 1, 1, E.MAX).setNumberFormat('@').setValues([rowData]);
      }
      SpreadsheetApp.flush();
      bumpData_();
      try {
        Audit.log(a, 'Email подрядчика', targetCtr, 'адреса', beforeEmails, parsed.list.join(', '),
          enabled ? 'Уведомления включены' : 'Уведомления отключены');
      } catch (e) {}
      Log.act(a, 'CTR_EMAIL_SAVE', targetCtr + ' (' + parsed.list.length + ' addr, ' + (enabled ? 'on' : 'off') + ')');
      return {
        success: true,
        contractor: targetCtr,
        emails: parsed.list,
        emailsStr: parsed.list.join(', '),
        enabled: enabled,
        ecosystem: Notifications.ecosystem(a)
      };
    });
  },
  appendLog_: function (entry) {
    try {
      const sh = this.logSheet_();
      const N = SC.NLOG;
      const msk = this.mskParts_();
      const ts = msk.dateStr + ' ' + msk.timeStr;
      const row = [
        ts,
        guard_(clean_(entry.kind || '', 60)),
        guard_(clean_(entry.contractor || '', 200)),
        guard_(clean_(entry.email || '', 300)),
        guard_(clean_(entry.status || '', 80)),
        guard_(clean_(entry.key || '', 140)),
        guard_(clean_(entry.details || '', 600)),
        guard_(clean_(entry.source || '', 120))
      ];
      const lr = sh.getLastRow();
      if (lr > 1500) {
        sh.deleteRows(2, lr - 1200);
      }
      const nextR = Math.max(2, sh.getLastRow() + 1);
      DAL.rows(sh, nextR);
      sh.getRange(nextR, 1, 1, N.MAX).setNumberFormat('@').setValues([row]);
      return true;
    } catch (e) {
      try { Log.act(null, 'NLOG_WRITE_ERROR', e.message); } catch (_) {}
      return false;
    }
  },
  readLogKeysSent_: function () {
    const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.NOTIF_LOG);
    const sent = {};
    if (!sh || sh.getLastRow() < 2) return sent;
    const N = SC.NLOG;
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, N.MAX).getDisplayValues();
    rows.forEach(r => {
      const st = String(r[N.STATUS - 1] || '').trim();
      const key = String(r[N.KEY - 1] || '').trim();
      if (key && st === 'Отправлено') sent[key] = 1;
    });
    return sent;
  },

  /* ─── Анализ сдачи недельных отчётов (Недельные_отчеты + Формы_ВОР) ─── */
  weeklySubmissionMap_: function (sys, dueMonStr, noCache) {
    const ck = 'wk_eco_v1_' + dueMonStr + '_' + dataVer_();
    const cache = CacheService.getScriptCache();
    if (!noCache) {
      const hit = cache.get(ck);
      if (hit) { try { return JSON.parse(hit); } catch (e) {} }
    }
    const winStart = shift_(dueMonStr, -6); // прошлый ВТ
    const winEnd = shift_(dueMonStr, 6);    // текущее ВС
    const map = {};
    const ensureCtr = ctr => {
      const k = norm_(ctr);
      if (!k) return null;
      if (!map[k]) map[k] = { submitted: false, onTime: false, lastAt: '', source: '', lateAfter1030: false };
      return map[k];
    };
    const isBetweenDates = (dStr, fromStr, toStr) => {
      if (!ruOk_(dStr) || !ruOk_(fromStr) || !ruOk_(toStr)) return false;
      return days_(fromStr, dStr) >= 0 && days_(dStr, toStr) >= 0;
    };

    // 1. Лист «Недельные_отчеты»
    try {
      const wsh = DAL.ss().getSheetByName(CONFIG.SHEETS.WEEKLY);
      if (wsh && wsh.getLastRow() >= 2) {
        const W = SC.WEEK;
        const wRows = wsh.getRange(2, 1, wsh.getLastRow() - 1, W.MAX).getDisplayValues();
        wRows.forEach(r => {
          const ctr = String(r[W.CTR - 1] || '').trim();
          const rec = ensureCtr(ctr);
          if (!rec) return;
          const atRaw = String(r[W.AT - 1] || '').trim();
          const atDate = atRaw.slice(0, 10);
          const tm = (atRaw.slice(10) + ' ' + String(r[W.TIME - 1] || '')).match(/(\d{1,2}):(\d{2})/);
          const atTime = tm ? (('0' + tm[1]).slice(-2) + ':' + tm[2]) : '';
          const toDate = String(r[W.TO - 1] || '').trim();
          const labelAt = atDate + (atTime ? ' ' + atTime : '');
          if (atDate && (!rec.lastAt || (ruOk_(atDate) && ruOk_(rec.lastAt.slice(0, 10)) && days_(rec.lastAt.slice(0, 10), atDate) >= 0))) {
            rec.lastAt = labelAt;
            if (!rec.source) rec.source = 'Недельный отчёт';
          }
          const inAt = isBetweenDates(atDate, winStart, winEnd);
          const inPeriod = isBetweenDates(toDate, shift_(dueMonStr, -2), winEnd);
          if (inAt || inPeriod) {
            rec.submitted = true;
            rec.source = 'Недельный отчёт';
            rec.lastAt = labelAt || toDate;
            // Если сдан в сам понедельник: сравниваем с 10:30 МСК
            if (atDate === dueMonStr && /^\d{2}:\d{2}/.test(atTime) && atTime > '10:30') {
              if (!rec.onTime) rec.lateAfter1030 = true;
            } else if (!atDate || days_(atDate, dueMonStr) > 0 || (atDate === dueMonStr && (!atTime || atTime <= '10:30'))) {
              rec.onTime = true;
              rec.lateAfter1030 = false;
            } else {
              if (!rec.onTime) rec.lateAfter1030 = true;
            }
          }
        });
      }
    } catch (e) {}

    // 2. Лист «Формы_ВОР» (недельные слепки в таблицах ВОР)
    try {
      const fsh = DAL.ss().getSheetByName(CONFIG.SHEETS.FORMS);
      if (fsh && fsh.getLastRow() >= 2) {
        const fRows = fsh.getRange(2, 1, fsh.getLastRow() - 1, 7).getDisplayValues();
        const perBook = {};
        fRows.forEach(r => {
          const ctr = String(r[0] || '').trim();
          const bookId = String(r[1] || '').trim();
          const sheetName = String(r[2] || '').trim();
          const status = String(r[4] || '').trim() || 'Активна';
          if (!ctr || !bookId || !sheetName || status !== 'Активна') return;
          const k = norm_(ctr);
          if (!perBook[k]) perBook[k] = [];
          if (perBook[k].length < 4) perBook[k].push({ ctr: ctr, spreadsheetId: bookId, sheetName: sheetName });
        });
        Object.keys(perBook).forEach(k => {
          perBook[k].forEach(item => {
            try {
              const v = VOR.load(sys, { spreadsheetId: item.spreadsheetId, sheetName: item.sheetName, nocache: !!noCache });
              const wks = v && v.weeks ? v.weeks : [];
              const hitWk = wks.some(w => String(w.date || '').trim() === dueMonStr);
              const lastWk = wks.length ? wks[wks.length - 1] : null;
              const rec = ensureCtr(item.ctr);
              if (!rec) return;
              if (lastWk && lastWk.date && !rec.lastAt) rec.lastAt = lastWk.date + ' (ВОР)';
              if (hitWk) {
                rec.submitted = true;
                rec.onTime = true;
                rec.lateAfter1030 = false;
                rec.source = rec.source === 'Недельный отчёт' ? 'Отчёт + ВОР' : ('ВОР: ' + item.sheetName);
                rec.lastAt = dueMonStr + ' (слепок ВОР)';
              }
            } catch (e) {}
          });
        });
      }
    } catch (e) {}

    try { cache.put(ck, JSON.stringify(map), 180); } catch (e) {}
    return map;
  },

  /* ─── Полная аналитика прогресса подрядчиков (с учётом ролевой области) ─── */
  buildProgress_: function (sys, a, msk, noCache) {
    const sum = Registry.summary(sys);
    const activeRows = (sum.rows || []).filter(r => !r.archive);
    const groups = {};
    activeRows.forEach(r => {
      const ctr = String(r.contractor || '').trim();
      if (!ctr || !inScope_(ctr, a)) return;
      const k = norm_(ctr);
      if (!groups[k]) {
        groups[k] = {
          contractor: ctr,
          contracts: [],
          objectsMap: {}
        };
      }
      groups[k].contracts.push({
        objectName: String(r.objectName || '').trim(),
        workType: String(r.workType || '').trim()
      });
      if (r.objectName) groups[k].objectsMap[String(r.objectName).trim()] = 1;
    });

    const emailsData = this.loadEmailsMap_();
    // Также добавим подрядчиков из Контакты_подрядчиков, если у них уже настроен email
    emailsData.rows.forEach(er => {
      if (!inScope_(er.contractor, a)) return;
      const k = norm_(er.contractor);
      if (!groups[k]) groups[k] = { contractor: er.contractor, contracts: [], objectsMap: {} };
    });

    const repSh = DAL.ss().getSheetByName(CONFIG.SHEETS.REPORT);
    const snap = repSh ? snapshot_(repSh) : { byDate: {}, dates: [] };
    const td = msk.dateStr;
    const dueMonStr = this.lastMonday_(td);
    const wkMap = this.weeklySubmissionMap_(sys, dueMonStr, noCache);

    // Журнал отправленных уведомлений для счётчиков по каждому подрядчику
    const notifStats = {};
    try {
      const lsh = DAL.ss().getSheetByName(CONFIG.SHEETS.NOTIF_LOG);
      if (lsh && lsh.getLastRow() >= 2) {
        const N = SC.NLOG;
        const lr = lsh.getLastRow();
        const startRow = Math.max(2, lr - 499);
        const lRows = shRangeVals_(lsh, startRow, N.MAX);
        lRows.forEach(r => {
          const nk = norm_(r[N.CTR - 1]);
          if (!nk) return;
          if (!notifStats[nk]) notifStats[nk] = { sent: 0, skipped: 0, errors: 0, lastAt: '', lastKind: '' };
          const st = String(r[N.STATUS - 1] || '').trim();
          if (st === 'Отправлено') notifStats[nk].sent++;
          else if (/Пропущено/i.test(st)) notifStats[nk].skipped++;
          else if (/Ошибка/i.test(st)) notifStats[nk].errors++;
          notifStats[nk].lastAt = String(r[N.AT - 1] || '').trim();
          notifStats[nk].lastKind = String(r[N.KIND - 1] || '').trim();
        });
      }
    } catch (e) {}

    const days14 = [];
    for (let i = 13; i >= 0; i--) days14.push(shift_(td, -i));

    const matchContractOnDay = (dayRows, ctr, cObj) => {
      if (!dayRows || !dayRows.length) return { exists: false, filled: false };
      const nc = norm_(ctr), no = norm_(cObj.objectName), nw = norm_(cObj.workType);
      const hit = (x, y) => !!x && !!y && (x === y || x.indexOf(y) >= 0 || y.indexOf(x) >= 0);
      const matched = dayRows.filter(r => {
        if (!hit(r.c, nc)) return false;
        if (no && r.o && !hit(r.o, no)) return false;
        if (nw && r.w && !hit(r.w, nw)) return false;
        return true;
      });
      if (!matched.length) return { exists: false, filled: false };
      return { exists: true, filled: matched.some(r => r.filled) };
    };

    const viewerRole = normRole_(a && a.role);
    const out = Object.keys(groups).map(k => {
      const g = groups[k];
      const emRec = emailsData.map[k] || null;
      const canSeeRaw = viewerRole === 'DEV_ROOT' || (viewerRole === 'CONTRACTOR' && inScope_(g.contractor, a));

      // Сегодняшнее состояние
      const todayBlock = snap.byDate[td];
      const todayRows = todayBlock ? todayBlock.rows : [];
      const missingToday = [];
      let doneTodayCount = 0;
      g.contracts.forEach(c => {
        const res = matchContractOnDay(todayRows, g.contractor, c);
        if (res.filled) doneTodayCount++;
        else missingToday.push([c.objectName, c.workType].filter(Boolean).join(' · ') || 'Договор');
      });
      const totalC = g.contracts.length;
      let dailyToday = 'pending';
      if (totalC === 0) {
        dailyToday = 'no_contracts';
      } else if (doneTodayCount >= totalC) {
        dailyToday = 'done';
      } else if (doneTodayCount > 0) {
        dailyToday = msk.hhmm >= '20:00' ? 'partial_missed' : 'partial';
      } else {
        dailyToday = msk.hhmm >= '20:00' ? 'missed' : 'pending';
      }

      // 14-дневная лента дисциплины
      let blockDaysWithRows = 0, filledDaysCount = 0, silentDays = 0, breakingSilent = false;
      const strip14 = days14.map(ds => {
        const blk = snap.byDate[ds];
        if (!blk || !totalC) return { date: ds, status: 'none', done: 0, total: totalC };
        let exCnt = 0, flCnt = 0;
        g.contracts.forEach(c => {
          const res = matchContractOnDay(blk.rows, g.contractor, c);
          if (res.exists) exCnt++;
          if (res.filled) flCnt++;
        });
        if (exCnt === 0) return { date: ds, status: 'none', done: 0, total: totalC };
        blockDaysWithRows++;
        if (flCnt >= exCnt) {
          filledDaysCount++;
          return { date: ds, status: 'ok', done: flCnt, total: exCnt };
        }
        if (flCnt > 0) {
          filledDaysCount += 0.5;
          return { date: ds, status: 'partial', done: flCnt, total: exCnt };
        }
        return { date: ds, status: 'miss', done: 0, total: exCnt };
      });
      for (let i = strip14.length - 1; i >= 0; i--) {
        const st = strip14[i].status;
        if (st === 'none') continue;
        if (st === 'ok' || st === 'partial') { breakingSilent = true; break; }
        if (!breakingSilent && st === 'miss') {
          if (strip14[i].date === td && msk.hhmm < '20:00') continue;
          silentDays++;
        }
      }
      const dailyRate14 = blockDaysWithRows > 0 ? Math.round((filledDaysCount / blockDaysWithRows) * 100) : null;

      // Недельный отчёт (Понедельник 10:30 МСК)
      const wInfo = wkMap[k] || { submitted: false, onTime: false, lastAt: '', source: '', lateAfter1030: false };
      let weeklyStatus = 'pending';
      if (wInfo.submitted) {
        weeklyStatus = wInfo.lateAfter1030 ? 'done_late' : 'done';
      } else if (msk.isoDow === 1 && msk.hhmm < '10:30') {
        weeklyStatus = 'pending';
      } else {
        weeklyStatus = 'missed';
      }

      const ns = notifStats[k] || { sent: 0, skipped: 0, errors: 0, lastAt: '', lastKind: '' };
      return {
        contractor: g.contractor,
        contractsCount: totalC,
        objects: Object.keys(g.objectsMap),
        emailConfigured: !!(emRec && emRec.emails.length),
        emailCount: emRec ? emRec.emails.length : 0,
        emailRaw: canSeeRaw && emRec ? emRec.emailsStr : '',
        emailMasked: emRec && emRec.emailsStr ? this.maskEmails_(emRec.emailsStr) : '',
        backupContact: canSeeRaw && emRec ? emRec.backupContact : '',
        enabled: emRec ? emRec.enabled : true,
        emailUpdatedAt: emRec ? emRec.updatedAt : '',
        dailyToday: dailyToday,
        doneTodayCount: doneTodayCount,
        missingTodayWorks: missingToday,
        dailyRate14: dailyRate14,
        dailyStrip14: strip14,
        silentDays: silentDays,
        weeklyStatus: weeklyStatus,
        weeklyDueMonday: dueMonStr,
        weeklyLastAt: wInfo.lastAt || '',
        weeklySource: wInfo.source || '',
        remindersSent: ns.sent,
        remindersSkipped: ns.skipped,
        remindersErrors: ns.errors,
        lastReminderAt: ns.lastAt,
        lastReminderKind: ns.lastKind
      };
    });

    out.sort((x, y) => {
      const score = r => (r.emailConfigured ? 0 : -100) + (r.dailyToday === 'missed' ? -20 : 0) + (r.weeklyStatus === 'missed' ? -15 : 0);
      const ds = score(x) - score(y);
      return ds !== 0 ? ds : x.contractor.localeCompare(y.contractor, 'ru');
    });
    return out;
  },

  /* ─── Карта направленных уведомлений ─── */
  notificationMap: function (a, limit) {
    const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.NOTIF_LOG);
    if (!sh || sh.getLastRow() < 2) return [];
    const N = SC.NLOG;
    const lr = sh.getLastRow();
    const maxN = Math.min(Number(limit) || 350, lr - 1);
    const startRow = Math.max(2, lr - maxN + 1);
    const vals = shRangeVals_(sh, startRow, N.MAX);
    const viewerRole = normRole_(a && a.role);
    const logs = [];
    for (let i = vals.length - 1; i >= 0; i--) {
      const r = vals[i];
      const ctr = String(r[N.CTR - 1] || '').trim();
      if (!ctr) continue;
      if (!inScope_(ctr, a)) continue;
      const rawEmail = String(r[N.EMAIL - 1] || '').trim();
      const canRaw = viewerRole === 'DEV_ROOT' || (viewerRole === 'CONTRACTOR' && inScope_(ctr, a));
      logs.push({
        at: String(r[N.AT - 1] || '').trim(),
        kind: String(r[N.KIND - 1] || '').trim(),
        contractor: ctr,
        email: canRaw ? rawEmail : (rawEmail ? this.maskEmails_(rawEmail) : ''),
        status: String(r[N.STATUS - 1] || '').trim(),
        key: String(r[N.KEY - 1] || '').trim(),
        details: String(r[N.DETAILS - 1] || '').trim(),
        source: String(r[N.SOURCE - 1] || '').trim()
      });
    }
    return logs;
  },

  triggerHealth_: function () {
    const core = [
      'dailyMorningRoutine',
      'rebuildVorTotalsNow',
      'eveningDigestTrigger',
      'dailyDeadlineTrigger',
      'weeklyDeadlineTrigger',
      'onEditTrigger',
      'onChangeTrigger'
    ];
    const exact = ['dailyDeadlineExactTrigger', 'weeklyDeadlineExactTrigger'];
    try {
      const fns = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
      const has = fn => fns.indexOf(fn) >= 0;
      const dailyInstalled = has('dailyDeadlineTrigger');
      const weeklyInstalled = has('weeklyDeadlineTrigger');
      const morningInstalled = has('dailyMorningRoutine');
      const eveningDigestInstalled = has('eveningDigestTrigger');
      const vorInstalled = has('rebuildVorTotalsNow');
      const onEditInstalled = has('onEditTrigger');
      const onChangeInstalled = has('onChangeTrigger');
      const handlers = {
        dailyMorningRoutine: morningInstalled,
        rebuildVorTotalsNow: vorInstalled,
        eveningDigestTrigger: eveningDigestInstalled,
        dailyDeadlineTrigger: dailyInstalled,
        weeklyDeadlineTrigger: weeklyInstalled,
        onEditTrigger: onEditInstalled,
        onChangeTrigger: onChangeInstalled
      };
      const totalManaged = core.filter(has).length;
      const pendingExact = exact.filter(has);
      const customCount = fns.filter(fn => core.indexOf(fn) < 0 && exact.indexOf(fn) < 0).length;
      return {
        dailyInstalled: dailyInstalled,
        weeklyInstalled: weeklyInstalled,
        morningInstalled: morningInstalled,
        eveningDigestInstalled: eveningDigestInstalled,
        vorInstalled: vorInstalled,
        onEditInstalled: onEditInstalled,
        onChangeInstalled: onChangeInstalled,
        handlers: handlers,
        totalManaged: totalManaged,
        pendingExact: pendingExact,
        customCount: customCount
      };
    } catch (e) {
      return {
        dailyInstalled: false,
        weeklyInstalled: false,
        morningInstalled: false,
        eveningDigestInstalled: false,
        vorInstalled: false,
        onEditInstalled: false,
        onChangeInstalled: false,
        handlers: {},
        totalManaged: 0,
        pendingExact: [],
        customCount: 0
      };
    }
  },
  purgeLogs: function (a, p) {
    devOnly_(a);
    p = p || {};
    return lock_(function () {
      const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.NOTIF_LOG);
      if (!sh || sh.getLastRow() < 2) {
        return { success: true, removed: 0, ecosystem: Notifications.ecosystem(a, { nocache: true }) };
      }
      const mode = String(p.mode || 'all');
      let removed = 0;
      if (mode === 'all') {
        removed = sh.getLastRow() - 1;
        sh.deleteRows(2, removed);
      } else {
        const days = Math.max(1, parseInt(p.olderThanDays, 10) || 30);
        const cut = shift_(Notifications.mskParts_().dateStr, -days);
        const lastRow = sh.getLastRow();
        const width = Math.max(1, sh.getLastColumn());
        const rows = sh.getRange(2, 1, lastRow - 1, width).getValues();
        const keep = [];
        rows.forEach(row => {
          const raw = row[0];
          const dStr = raw instanceof Date
            ? Utilities.formatDate(raw, 'Europe/Moscow', CONFIG.DF)
            : String(raw || '').slice(0, 10);
          const d = ruDate_(dStr);
          // Удаляем только записи, чья дата достоверно старше порога (cut)
          if (d && days_(d, cut) > 0) removed++;
          else keep.push(row);
        });
        if (removed > 0) {
          sh.getRange(2, 1, lastRow - 1, width).clearContent();
          if (keep.length) sh.getRange(2, 1, keep.length, width).setValues(keep);
        }
      }
      SpreadsheetApp.flush();
      bumpData_();
      try { Audit.log(a, 'Карта уведомлений', mode, 'очистка', '', 'удалено записей: ' + removed); } catch (e) {}
      Log.act(a, 'NOTIF_LOG_PURGE', 'mode=' + mode + ', removed=' + removed);
      return { success: true, removed: removed, ecosystem: Notifications.ecosystem(a, { nocache: true }) };
    });
  },

  /* ─── Единая экосистема для всех ролей ─── */
  ecosystem: function (a, opts) {
    opts = opts || {};
    const msk = this.mskParts_();
    const sys = sysAuth_();
    const role = normRole_(a && a.role);
    const progress = this.buildProgress_(sys, a, msk, !!opts.nocache);
    const logs = this.notificationMap(a, 350);
    const mskTd = msk.dateStr;
    const dueMon = this.lastMonday_(mskTd);

    const stats = {
      contractorsTotal: progress.length,
      emailsConfigured: progress.filter(x => x.emailConfigured).length,
      emailsMissing: progress.filter(x => !x.emailConfigured && x.contractsCount > 0).length,
      dailyDoneToday: progress.filter(x => x.dailyToday === 'done').length,
      dailyMissingToday: progress.filter(x => x.dailyToday === 'missed' || x.dailyToday === 'pending' || x.dailyToday === 'partial' || x.dailyToday === 'partial_missed').length,
      weeklyDone: progress.filter(x => x.weeklyStatus === 'done' || x.weeklyStatus === 'done_late').length,
      weeklyMissing: progress.filter(x => x.weeklyStatus === 'missed' || x.weeklyStatus === 'pending').length,
      sentToday: logs.filter(l => l.status === 'Отправлено' && l.at.slice(0, 10) === mskTd).length,
      sentTotal: logs.filter(l => l.status === 'Отправлено').length,
      skippedNoEmail: logs.filter(l => /нет email/i.test(l.status)).length,
      errorsTotal: logs.filter(l => /Ошибка/i.test(l.status)).length
    };

    let quotaLeft = null, quotaError = '';
    if (role === 'DEV_ROOT') {
      try { quotaLeft = MailApp.getRemainingDailyQuota(); }
      catch (e) {
        const m = String(e && e.message || e);
        quotaError = /send_mail|MailApp|разрешени/i.test(m) ? 'Требуется подтвердить права в меню Google Таблицы' : m;
      }
    }

    return {
      schedule: {
        tz: MSK_TZ_,
        mskDate: mskTd,
        mskTime: msk.hhmm,
        mskFull: mskTd + ' ' + msk.timeStr,
        isoDow: msk.isoDow,
        dailyRule: 'Ежедневно до 20:00 МСК',
        dailyTime: '20:00',
        weeklyRule: 'Каждый понедельник до 10:30 МСК',
        weeklyDay: 'Понедельник',
        weeklyTime: '10:30',
        dueMonday: dueMon
      },
      progress: progress,
      logs: logs,
      stats: stats,
      quotaLeft: quotaLeft,
      quotaError: quotaError,
      triggers: role === 'DEV_ROOT' ? this.triggerHealth_() : null,
      settings: role === 'DEV_ROOT' ? this.loadSettings_() : null,
      defaultSettings: role === 'DEV_ROOT' ? DEFAULT_NOTIF_SETTINGS_ : null,
      myContractor: role === 'CONTRACTOR' ? (progress[0] || null) : null,
      canEditAnyEmail: role === 'DEV_ROOT',
      canEditOwnEmail: role === 'CONTRACTOR' || role === 'DEV_ROOT',
      canRunManual: role === 'DEV_ROOT'
    };
  },

  /* ─── Автоматические рассылки подрядчикам ─── */
  escHtml_: function (s) {
    return String(s || '').replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
  },

  runDailyDeadline: function (force, sourceLabel, opts) {
    opts = opts || {};
    return lock_(function () {
      const msk = Notifications.mskParts_();
      const src = sourceLabel || (force ? 'Ручной запуск' : 'Авто-триггер 20:00 МСК');
      const settings = Notifications.loadSettings_();
      if (!settings.dailyEnabled && opts.ignoreGlobalDisable !== true) {
        return { skipped: true, disabledByDev: true, checked: 0, sent: 0, skippedCount: 0, errors: 0, date: msk.dateStr, mskTime: msk.hhmm, reason: 'Ежедневная рассылка отключена разработчиком (DEV_ROOT).' };
      }
      if (!force && msk.hhmm < '20:00') {
        return { skipped: true, reason: 'Ещё не наступило 20:00 МСК (' + msk.hhmm + ')' };
      }
      const sys = sysAuth_();
      const progress = Notifications.buildProgress_(sys, sys, msk, true);
      const sentKeys = Notifications.readLogKeysSent_();
      const dueMon = Notifications.lastMonday_(msk.dateStr);
      const res = { checked: 0, sent: 0, skipped: 0, errors: 0, date: msk.dateStr, mskTime: msk.hhmm };

      progress.forEach(item => {
        if (!item.contractsCount) return;
        if (item.dailyToday === 'done') return; // Всё сдано сегодня
        res.checked++;
        const key = 'DAILY|' + msk.dateStr + '|' + norm_(item.contractor);
        if (!force && sentKeys[key]) {
          res.skipped++;
          return;
        }
        const missingList = item.missingTodayWorks && item.missingTodayWorks.length
          ? item.missingTodayWorks
          : ['Ежедневный отчёт по активным договорам'];

        if (!item.emailConfigured || !item.emailRaw) {
          res.skipped++;
          Notifications.appendLog_({
            kind: 'Ежедневный (20:00 МСК)',
            contractor: item.contractor,
            email: '',
            status: 'Пропущено (нет email)',
            key: key,
            details: 'Не сдан дневной отчёт (' + missingList.slice(0, 3).join('; ') + '), но email подрядчика не указан',
            source: src
          });
          return;
        }
        if (!item.enabled) {
          res.skipped++;
          Notifications.appendLog_({
            kind: 'Ежедневный (20:00 МСК)',
            contractor: item.contractor,
            email: item.emailRaw,
            status: 'Пропущено (отключено)',
            key: key,
            details: 'Уведомления поставлены на паузу для этого подрядчика',
            source: src
          });
          return;
        }

        const tplVars = {
          contractor: item.contractor,
          date: msk.dateStr,
          time: msk.hhmm,
          missing: missingList.join('; '),
          missingBullets: missingList.map((w, i) => '  ' + (i + 1) + '. ' + w).join('\n'),
          monday: dueMon,
          contracts: String(item.contractsCount || 0),
          objects: (item.objects || []).join(', ') || 'по реестру'
        };
        const subject = Notifications.renderTemplate_(settings.dailySubject, tplVars, false);
        const plain = Notifications.renderTemplate_(settings.dailyBody, tplVars, false);
        const bodyHtml = Notifications.renderTemplate_(settings.dailyBody, tplVars, true);
        const html = [
          '<div style="font-family:Inter,Arial,sans-serif;max-width:600px;margin:0 auto;color:#1F1624;background:#FFFFFF;border:1px solid #E5DDF0;border-radius:14px;overflow:hidden">',
          '<div style="background:linear-gradient(120deg,#2A0B31,#6B1D7B,#CB11AB);color:#fff;padding:18px 22px">',
          '<div style="font-size:12px;opacity:.85;letter-spacing:.06em;text-transform:uppercase">ВБИ — RWB · Контроль отчётности (МСК)</div>',
          '<div style="font-size:19px;font-weight:700;margin-top:4px">Требуется ежедневный отчёт за ' + Notifications.escHtml_(msk.dateStr) + '</div></div>',
          '<div style="padding:20px 22px;font-size:14px;line-height:1.6">', bodyHtml,
          '</div></div>'
        ].join('');

        try {
          MailApp.sendEmail({ to: item.emailRaw, subject: subject, body: plain, htmlBody: html });
          res.sent++;
          sentKeys[key] = 1;
          Notifications.appendLog_({
            kind: 'Ежедневный (20:00 МСК)',
            contractor: item.contractor,
            email: item.emailRaw,
            status: 'Отправлено',
            key: key,
            details: 'Не сдан дневной отчёт: ' + missingList.slice(0, 4).join('; '),
            source: src
          });
        } catch (err) {
          res.errors++;
          Notifications.appendLog_({
            kind: 'Ежедневный (20:00 МСК)',
            contractor: item.contractor,
            email: item.emailRaw,
            status: 'Ошибка отправки',
            key: key,
            details: String(err && err.message || 'Ошибка MailApp'),
            source: src
          });
        }
      });

      bumpData_();
      Log.act(null, 'DAILY_DEADLINE_RUN', 'sent=' + res.sent + ', skip=' + res.skipped + ', err=' + res.errors);
      return res;
    });
  },

  runWeeklyDeadline: function (force, sourceLabel, opts) {
    opts = opts || {};
    return lock_(function () {
      const msk = Notifications.mskParts_();
      const src = sourceLabel || (force ? 'Ручной запуск' : 'Авто-триггер Пн 10:30 МСК');
      const settings = Notifications.loadSettings_();
      if (!settings.weeklyEnabled && opts.ignoreGlobalDisable !== true) {
        return { skipped: true, disabledByDev: true, checked: 0, sent: 0, skippedCount: 0, errors: 0, dueMonday: Notifications.lastMonday_(msk.dateStr), mskTime: msk.hhmm, reason: 'Еженедельная рассылка отключена разработчиком (DEV_ROOT).' };
      }
      if (!force && (msk.isoDow !== 1 || msk.hhmm < '10:30')) {
        return { skipped: true, reason: 'Недельный контроль срабатывает в понедельник с 10:30 МСК (сейчас ' + msk.dateStr + ' ' + msk.hhmm + ')' };
      }
      const sys = sysAuth_();
      const progress = Notifications.buildProgress_(sys, sys, msk, true);
      const sentKeys = Notifications.readLogKeysSent_();
      const dueMon = Notifications.lastMonday_(msk.dateStr);
      const res = { checked: 0, sent: 0, skipped: 0, errors: 0, dueMonday: dueMon, mskTime: msk.hhmm };

      progress.forEach(item => {
        if (!item.contractsCount) return;
        if (item.weeklyStatus === 'done' || item.weeklyStatus === 'done_late') return; // Недельный отчёт заполнен
        res.checked++;
        const key = 'WEEKLY|' + dueMon + '|' + norm_(item.contractor);
        if (!force && sentKeys[key]) {
          res.skipped++;
          return;
        }

        if (!item.emailConfigured || !item.emailRaw) {
          res.skipped++;
          Notifications.appendLog_({
            kind: 'Недельный (Пн 10:30 МСК)',
            contractor: item.contractor,
            email: '',
            status: 'Пропущено (нет email)',
            key: key,
            details: 'Не сдан недельный отчёт на ' + dueMon + ', email подрядчика не указан',
            source: src
          });
          return;
        }
        if (!item.enabled) {
          res.skipped++;
          Notifications.appendLog_({
            kind: 'Недельный (Пн 10:30 МСК)',
            contractor: item.contractor,
            email: item.emailRaw,
            status: 'Пропущено (отключено)',
            key: key,
            details: 'Уведомления поставлены на паузу для этого подрядчика',
            source: src
          });
          return;
        }

        const tplVars = {
          contractor: item.contractor,
          date: msk.dateStr,
          time: msk.hhmm,
          missing: 'Еженедельный отчёт на ' + dueMon,
          missingBullets: '  1. Еженедельный отчёт на ' + dueMon,
          monday: dueMon,
          contracts: String(item.contractsCount || 0),
          objects: (item.objects || []).join(', ') || 'по реестру'
        };
        const subject = Notifications.renderTemplate_(settings.weeklySubject, tplVars, false);
        const plain = Notifications.renderTemplate_(settings.weeklyBody, tplVars, false);
        const bodyHtml = Notifications.renderTemplate_(settings.weeklyBody, tplVars, true);
        const html = [
          '<div style="font-family:Inter,Arial,sans-serif;max-width:600px;margin:0 auto;color:#1F1624;background:#FFFFFF;border:1px solid #E5DDF0;border-radius:14px;overflow:hidden">',
          '<div style="background:linear-gradient(120deg,#2A0B31,#6B1D7B,#CB11AB);color:#fff;padding:18px 22px">',
          '<div style="font-size:12px;opacity:.85;letter-spacing:.06em;text-transform:uppercase">ВБИ — RWB · Еженедельный контроль (МСК)</div>',
          '<div style="font-size:19px;font-weight:700;margin-top:4px">Не сдан еженедельный отчёт (' + Notifications.escHtml_(dueMon) + ')</div></div>',
          '<div style="padding:20px 22px;font-size:14px;line-height:1.6">', bodyHtml,
          '</div></div>'
        ].join('');

        try {
          MailApp.sendEmail({ to: item.emailRaw, subject: subject, body: plain, htmlBody: html });
          res.sent++;
          sentKeys[key] = 1;
          Notifications.appendLog_({
            kind: 'Недельный (Пн 10:30 МСК)',
            contractor: item.contractor,
            email: item.emailRaw,
            status: 'Отправлено',
            key: key,
            details: 'Не сдан еженедельный отчёт на ' + dueMon,
            source: src
          });
        } catch (err) {
          res.errors++;
          Notifications.appendLog_({
            kind: 'Недельный (Пн 10:30 МСК)',
            contractor: item.contractor,
            email: item.emailRaw,
            status: 'Ошибка отправки',
            key: key,
            details: String(err && err.message || 'Ошибка MailApp'),
            source: src
          });
        }
      });

      bumpData_();
      Log.act(null, 'WEEKLY_DEADLINE_RUN', 'sent=' + res.sent + ', skip=' + res.skipped + ', err=' + res.errors);
      return res;
    });
  },

  sendTestEmail: function (a, p) {
    devOnly_(a);
    p = p || {};
    const ctr = clean_(p.contractor || '', 200).trim();
    if (!ctr) throw new Error('Укажите подрядчика для тестового письма.');
    const msk = this.mskParts_();
    const emMap = this.loadEmailsMap_().map;
    const rec = emMap[norm_(ctr)];
    const targetEmail = (p.emails && this.parseEmails_(p.emails).list.join(', ')) || (rec && rec.emailsStr) || '';
    if (!targetEmail) throw new Error('У подрядчика «' + ctr + '» не указан email.');

    const subject = '✅ Проверка уведомлений ВБИ — RWB (' + ctr + ')';
    const body = [
      'Тестовое уведомление системы контроля отчётности ВБИ — RWB.',
      'Подрядчик: ' + ctr,
      'Время отправки (МСК): ' + msk.dateStr + ' ' + msk.timeStr,
      'Расписание напоминаний:',
      '• Ежедневный отчёт — при отсутствии сдачи до 20:00 МСК',
      '• Еженедельный отчёт — при отсутствии сдачи в понедельник до 10:30 МСК'
    ].join('\n');

    try {
      MailApp.sendEmail({ to: targetEmail, subject: subject, body: body });
      this.appendLog_({
        kind: 'Тест подключения',
        contractor: ctr,
        email: targetEmail,
        status: 'Отправлено',
        key: 'TEST|' + msk.dateStr + '|' + norm_(ctr),
        details: 'Проверочное письмо от администратора (' + (a.label || 'DEV_ROOT') + ')',
        source: 'Ручной тест DEV_ROOT'
      });
      bumpData_();
      return { success: true, sentTo: targetEmail, ecosystem: this.ecosystem(a) };
    } catch (err) {
      this.appendLog_({
        kind: 'Тест подключения',
        contractor: ctr,
        email: targetEmail,
        status: 'Ошибка отправки',
        key: 'TEST|' + msk.dateStr + '|' + norm_(ctr),
        details: String(err && err.message || 'Ошибка MailApp'),
        source: 'Ручной тест DEV_ROOT'
      });
      throw new Error('Ошибка отправки письма: ' + String(err && err.message || err));
    }
  },

  runManual: function (a, p) {
    devOnly_(a);
    p = p || {};
    const mode = String(p.mode || 'daily').trim();
    const who = 'Вручную (' + (a.label || 'DEV_ROOT') + ')';
    const opts = { ignoreGlobalDisable: p.forceEvenIfDisabled === true };
    let result;
    if (mode === 'weekly') {
      result = this.runWeeklyDeadline(true, who, opts);
    } else if (mode === 'test_email') {
      return this.sendTestEmail(a, p);
    } else if (mode === 'digest_morning' || mode === 'digest_evening') {
      const kind = mode === 'digest_morning' ? 'morning' : 'evening';
      const lbl = kind === 'morning' ? 'Утренний дайджест' : 'Вечерний дайджест';
      if (!propBool_('DIGEST_ENABLED', false) && !opts.ignoreGlobalDisable) {
        result = {
          mode: mode,
          skipped: 1,
          sent: 0,
          errors: 0,
          disabledByDev: true,
          reason: 'Дайджест отключён разработчиком (DEV_ROOT)'
        };
      } else {
        const d = this.buildDigest_(kind);
        const list = this.parseEmails_(prop_('DIGEST_EMAILS', ''), 10).list;
        const msk = this.mskParts_();
        let em;
        try {
          em = this.sendEmail_(d.title, d.text);
        } catch (err) {
          const msg = String(err && err.message || 'Ошибка MailApp');
          this.appendLog_({
            kind: lbl,
            contractor: 'Руководство / Портфель',
            email: list.join(', '),
            status: 'Ошибка отправки',
            key: 'DIGEST|' + kind.toUpperCase() + '|' + msk.dateStr,
            details: msg,
            source: who
          });
          bumpData_();
          try { Audit.log(a, lbl, 'DIGEST', 'ошибка', '', msg.slice(0, 200)); } catch (e) {}
          result = { mode: mode, sent: 0, skipped: 0, errors: 1, recipients: 0, reason: msg, preview: d.title };
          return { result: result, ecosystem: this.ecosystem(a, { nocache: true }) };
        }
        this.appendLog_({
          kind: lbl,
          contractor: 'Руководство / Портфель',
          email: list.join(', '),
          status: em.ok ? 'Отправлено' : 'Пропущено (нет email)',
          key: 'DIGEST|' + kind.toUpperCase() + '|' + msk.dateStr,
          details: em.ok ? ('Получателей: ' + em.recipients) : String(em.reason || 'Не указан email'),
          source: who
        });
        bumpData_();
        try { Audit.log(a, lbl, 'DIGEST', 'отправка', '', em.ok ? ('получателей: ' + em.recipients) : String(em.reason || 'пропущено')); } catch (e) {}
        result = { mode: mode, sent: em.ok ? 1 : 0, skipped: em.ok ? 0 : 1, errors: 0, recipients: em.recipients || 0, reason: em.reason || '', preview: d.title };
      }
    } else {
      result = this.runDailyDeadline(true, who, opts);
    }
    return { result: result, ecosystem: this.ecosystem(a, { nocache: true }) };
  },

  /* ─── Вспомогательное планирование точной минуты (10:30 / 20:00 МСК) ─── */
  clearTriggersByName_: function (fnName) {
    try {
      ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getHandlerFunction() === fnName) ScriptApp.deleteTrigger(t);
      });
    } catch (e) {}
  },
  scheduleExactMsk_: function (fnName, hh, mm) {
    this.clearTriggersByName_(fnName);
    const msk = this.mskParts_();
    const at = this.mskInstant_(msk.dateStr, hh, mm);
    if (!at || at.getTime() <= Date.now()) return false;
    ScriptApp.newTrigger(fnName).timeBased().at(at).create();
    return true;
  },

  /* ─── Утренние и вечерние дайджесты руководству ─── */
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
  sendEmail_: function (subject, text) {
    const raw = prop_('DIGEST_EMAILS', '');
    const list = this.parseEmails_(raw, 10).list;
    if (!list.length) return { skipped: true, reason: 'Не задан email руководства для дайджеста' };
    MailApp.sendEmail({ to: list.join(','), subject: subject, body: text });
    return { ok: true, recipients: list.length };
  },
  sendIfEnabled: function (kind) {
    if (!propBool_('DIGEST_ENABLED', false)) return { skipped: true, reason: 'DIGEST_ENABLED != true' };
    const k = kind === 'morning' ? 'morning' : 'evening';
    const lbl = k === 'morning' ? 'Утренний дайджест' : 'Вечерний дайджест';
    const list = this.parseEmails_(prop_('DIGEST_EMAILS', ''), 10).list;
    const msk = this.mskParts_();
    const d = this.buildDigest_(k);
    let em;
    try {
      em = this.sendEmail_(d.title, d.text);
      try {
        this.appendLog_({
          kind: lbl,
          contractor: 'Руководство / Портфель',
          email: list.join(', '),
          status: em.ok ? 'Отправлено' : 'Пропущено (нет email)',
          key: 'DIGEST|' + k.toUpperCase() + '|' + msk.dateStr,
          details: em.ok ? ('Получателей: ' + em.recipients) : String(em.reason || 'Не указан email'),
          source: k === 'morning' ? 'Авто-триггер 06:00 МСК' : 'Авто-триггер 19:00 МСК'
        });
      } catch (le) {}
    } catch (err) {
      em = { ok: false, error: String(err && err.message || 'Ошибка MailApp') };
      try {
        this.appendLog_({
          kind: lbl,
          contractor: 'Руководство / Портфель',
          email: list.join(', '),
          status: 'Ошибка отправки',
          key: 'DIGEST|' + k.toUpperCase() + '|' + msk.dateStr,
          details: em.error,
          source: k === 'morning' ? 'Авто-триггер 06:00 МСК' : 'Авто-триггер 19:00 МСК'
        });
      } catch (le) {}
    }
    Log.act(null, 'DIGEST_' + k.toUpperCase(), JSON.stringify({ em: em.ok || em.skipped || false, err: em.error || '' }));
    return { email: em };
  }
};

function shRangeVals_(sh, startRow, numCols) {
  const count = sh.getLastRow() - startRow + 1;
  if (count <= 0) return [];
  return sh.getRange(startRow, 1, count, numCols).getDisplayValues();
}

function eveningDigestTrigger() {
  return Notifications.sendIfEnabled('evening');
}

function dailyDeadlineTrigger() {
  const m = Notifications.mskParts_();
  if (m.hhmm < '20:00') {
    const scheduled = Notifications.scheduleExactMsk_('dailyDeadlineExactTrigger', 20, 1);
    return { deferredTo: '20:01 MSK', scheduled: scheduled, nowMsk: m.hhmm };
  }
  return Notifications.runDailyDeadline(false, 'Авто-триггер 20:00 МСК');
}

function dailyDeadlineExactTrigger() {
  Notifications.clearTriggersByName_('dailyDeadlineExactTrigger');
  return Notifications.runDailyDeadline(false, 'Авто-триггер 20:00 МСК (точный)');
}

function weeklyDeadlineTrigger() {
  const m = Notifications.mskParts_();
  if (m.isoDow !== 1) return { skipped: true, reason: 'Не понедельник (' + m.dateStr + ')' };
  if (m.hhmm < '10:30') {
    const scheduled = Notifications.scheduleExactMsk_('weeklyDeadlineExactTrigger', 10, 31);
    return { deferredTo: '10:31 MSK', scheduled: scheduled, nowMsk: m.hhmm };
  }
  return Notifications.runWeeklyDeadline(false, 'Авто-триггер Пн 10:30 МСК');
}

function weeklyDeadlineExactTrigger() {
  Notifications.clearTriggersByName_('weeklyDeadlineExactTrigger');
  return Notifications.runWeeklyDeadline(false, 'Авто-триггер Пн 10:30 МСК (точный)');
}

function sendDigestMenu() {
  const d = Notifications.buildDigest_('evening');
  const em = Notifications.sendEmail_(d.title, d.text);
  SpreadsheetApp.getUi().alert(
    'Сводка сформирована:\n\n' + d.text + '\n\n' +
    'Email: ' + (em.ok ? 'отправлено (' + em.recipients + ')' : em.reason)
  );
}

function dailyDeadlineMenu() {
  const r = Notifications.runDailyDeadline(true, 'Меню таблицы (вручную)');
  SpreadsheetApp.getUi().alert(
    'Проверка ежедневных отчётов (20:00 МСК) на ' + r.date + ' (' + r.mskTime + ' МСК):\n' +
    '• Проверено несдавших: ' + r.checked + '\n' +
    '• Отправлено писем: ' + r.sent + '\n' +
    '• Пропущено: ' + r.skipped + '\n' +
    '• Ошибок: ' + r.errors
  );
}

function weeklyDeadlineMenu() {
  const r = Notifications.runWeeklyDeadline(true, 'Меню таблицы (вручную)');
  SpreadsheetApp.getUi().alert(
    'Проверка недельных отчётов (Пн 10:30 МСК) на ' + r.dueMonday + ' (' + r.mskTime + ' МСК):\n' +
    '• Проверено несдавших: ' + r.checked + '\n' +
    '• Отправлено писем: ' + r.sent + '\n' +
    '• Пропущено: ' + r.skipped + '\n' +
    '• Ошибок: ' + r.errors
  );
}
