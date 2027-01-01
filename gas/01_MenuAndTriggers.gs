/* ══════════ 01_MenuAndTriggers (v97) ══════════ */
const MANAGED_TRIGGERS_ = [
  'dailyMorningRoutine',
  'eveningDigestTrigger',
  'dailyDeadlineTrigger',
  'dailyDeadlineExactTrigger',
  'weeklyDeadlineTrigger',
  'weeklyDeadlineExactTrigger',
  'rebuildVorTotalsNow',
  'onEditTrigger',
  'onChangeTrigger'
];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('RWB / ВБИ v97')
    .addItem('🧪 Самотест системы (изолированный)', 'runSelfTestFromMenu')
    .addItem('🔥 Прогреть кэш + пересчитать Агрегаты_ВОР', 'warmCacheNow')
    .addItem('📊 Пересчитать Агрегаты_ВОР (в фоне)', 'rebuildVorTotalsNow')
    .addItem('🆔 Присвоить contractId строкам «Справки»', 'ensureContractIdsMenu')
    .addItem('🚀 Подготовить структуру журнала', 'setupDailyReportsSheet')
    .addItem('🎯 Акцент только на сегодняшней дате', 'highlightTodayOnly')
    .addItem('🖼 Ремонт фото-ссылок', 'repairPhotoFormulasNow')
    .addItem('🔍 Аудит формул (#REF!)', 'auditFormulasNow')
    .addItem('🔎 Просмотр формул с #REF!', 'previewRefErrors')
    .addItem('🛠 Исправить формулы с #REF!', 'fixRefErrorsNow')
    .addSeparator()
    .addItem('🔗 Индексировать Диск (ДС + фото)', 'indexDriveNow')
    .addItem('🔗 Обновить «ID договоров»', 'syncIdContractsNow')
    .addItem('📊 Диагностика журнала', 'diagnoseReportDays')
    .addItem('🔎 План ремонта порядка', 'repairReportOrderPreview')
    .addItem('🧯 Применить ремонт порядка', 'repairReportOrderApply')
    .addSeparator()
    .addItem('➕ Создать блок на сегодня', 'ensureTodayReportBlock')
    .addItem('🛠 Восстановить пропущенные дни', 'recoverMissingReportDays')
    .addItem('⛔ Остановить автовосстановление', 'stopRecovery')
    .addItem('👁️ Скрыть дни старше 7 дней', 'hideOldReportDays')
    .addItem('📖 Показать всю историю журнала', 'showAllReportDays')
    .addSeparator()
    .addItem('🔎 Предпросмотр переноса реестра', 'migrateRegistryPreview')
    .addItem('📥 Перенести реестр в «Отчет»', 'migrateRegistryApply')
    .addItem('📦 Архивировать реестр Фотоотчеты_СМР', 'archiveLegacyRegistry')
    .addItem('↩️ Откат «Отчет» из бэкапа', 'restoreReportBackup')
    .addSeparator()
    .addItem('🙈 Скрыть системные листы', 'hideSystemSheetsNow')
    .addItem('🔗 Восстановить связность данных', 'normalizeLinksNow')
    .addItem('🧹 Автоочистка логов и хвостов', 'runAutoCleanupNow')
    .addItem('🧮 Сформировать «Расчеты» из «Справки»', 'initCalculationsFromMenu')
    .addItem('💰 Обновить «Расчеты» (числа сохраняются)', 'rebuildFinanceSheetSafe')
    .addItem('📥 Импорт операций из листа «Импорт_операций»', 'finImportFromSheet')
    .addItem('🔄 Заменить операции из «Импорт_операций»', 'finImportReplaceFromSheet')
    .addSeparator()
    .addItem('🔐 Обновить «Доступ_и_токены»', 'initOrUpdateTokensSheet')
    .addItem('🛡 Перевести старые токены в SHA-256 хэши', 'migrateTokensToHashesMenu')
    .addItem('📨 Отправить дайджест сейчас (тест)', 'sendDigestMenu')
    .addItem('⏰ Проверить дневные отчёты (20:00 МСК)', 'dailyDeadlineMenu')
    .addItem('📅 Проверить недельные отчёты (Пн 10:30 МСК)', 'weeklyDeadlineMenu')
    .addItem('⚙️ Установить авто-триггеры (безопасно)', 'setupTriggers')
    .addToUi();
}

function installManagedTriggersQuiet_() {
  // Удаляем ТОЛЬКО триггеры, которыми управляет модуль — не трогаем recoveryTick и пользовательские триггеры
  const errors = [];
  ScriptApp.getProjectTriggers().forEach(t => {
    try {
      if (MANAGED_TRIGGERS_.indexOf(t.getHandlerFunction()) >= 0) {
        ScriptApp.deleteTrigger(t);
      }
    } catch (e) {
      errors.push('Удаление триггера: ' + String(e && e.message || e));
    }
  });
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const withTz = b => {
    try { return (b && typeof b.inTimezone === 'function') ? b.inTimezone('Europe/Moscow') : b; }
    catch (e) { return b; }
  };
  const created = [];
  const defs = [
    ['dailyMorningRoutine', () => withTz(ScriptApp.newTrigger('dailyMorningRoutine').timeBased().everyDays(1).atHour(6)).create()],
    ['rebuildVorTotalsNow', () => ScriptApp.newTrigger('rebuildVorTotalsNow').timeBased().everyHours(2).create()],
    ['eveningDigestTrigger', () => withTz(ScriptApp.newTrigger('eveningDigestTrigger').timeBased().everyDays(1).atHour(19)).create()],
    ['dailyDeadlineTrigger', () => withTz(ScriptApp.newTrigger('dailyDeadlineTrigger').timeBased().everyDays(1).atHour(20)).create()],
    ['weeklyDeadlineTrigger', () => withTz(ScriptApp.newTrigger('weeklyDeadlineTrigger').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(10)).create()],
    ['onEditTrigger', () => ScriptApp.newTrigger('onEditTrigger').forSpreadsheet(ss).onEdit().create()],
    ['onChangeTrigger', () => ScriptApp.newTrigger('onChangeTrigger').forSpreadsheet(ss).onChange().create()]
  ];
  defs.forEach(item => {
    try {
      item[1]();
      created.push(item[0]);
    } catch (e) {
      errors.push(item[0] + ': ' + String(e && e.message || e));
    }
  });
  let verifiedCount = created.length;
  try {
    const active = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
    verifiedCount = defs.filter(item => active.indexOf(item[0]) >= 0).length;
  } catch (e) {}
  return {
    ok: errors.length === 0 && verifiedCount === defs.length,
    installed: verifiedCount,
    attempted: defs.length,
    errors: errors,
    handlers: created,
    tz: 'Europe/Moscow'
  };
}

function setupTriggers() {
  installManagedTriggersQuiet_();
  SpreadsheetApp.getUi().alert(
    'Авто-триггеры установлены (recoveryTick и пользовательские триггеры сохранены):\n' +
    '• Утро 06:00 — дневной блок, очистка, индекс Диска, дайджест\n' +
    '• Каждые 2 ч — фоновый пересчёт «Агрегаты_ВОР»\n' +
    '• Вечер 19:00 — вечерний дайджест руководству (если настроен)\n' +
    '• Ежедневно 20:00 МСК — Email-напоминание подрядчикам о дневном отчёте\n' +
    '• Понедельник 10:30 МСК — Email-напоминание подрядчикам о недельном отчёте\n' +
    '• onEdit / onChange — синхронизация и сброс кэша'
  );
}

function dailyMorningRoutine() {
  lock_(function () {
    const sys = sysAuth_();
    try { ensureBlock_(sys, today_()); } catch (e) { Log.act(null, 'BLOCK_ERROR', e.message); }
    try { hideOldReportDays(); } catch (e) { Log.act(null, 'HIDE_OLD_ERROR', e.message); }
    try { highlightToday_(); } catch (e) { Log.act(null, 'HIGHLIGHT_ERROR', e.message); }
    try { Cleanup.run(); } catch (e) { Log.act(null, 'CLEANUP_ERROR', e.message); }
    try { Drive.indexLinks(); } catch (e) { Log.act(null, 'INDEX_LINKS_ERROR', e.message); }
    try { Drive.indexPhotos(); } catch (e) { Log.act(null, 'INDEX_PHOTOS_ERROR', e.message); }
    try { idSync_(sys); } catch (e) { Log.act(null, 'ID_SYNC_ERROR', e.message); }
    try { VOR.rebuildTotals(sys); } catch (e) { Log.act(null, 'VOR_AGG_ERROR', e.message); }
    try { Notifications.sendIfEnabled('morning'); } catch (e) { Log.act(null, 'DIGEST_ERROR', e.message); }
  });
}

function onEditTrigger(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet(), n = sh.getName();
  const dataSheets = [
    CONFIG.SHEETS.SUMMARY, CONFIG.SHEETS.FINANCE, CONFIG.SHEETS.FIN_OPS,
    CONFIG.SHEETS.REPORT, CONFIG.SHEETS.WEEKLY, CONFIG.SHEETS.FORMS,
    CONFIG.SHEETS.LINKS, CONFIG.SHEETS.IDS, CONFIG.SHEETS.NOTES,
    CONFIG.SHEETS.UI_DICT, CONFIG.SHEETS.VOR_AGG,
    CONFIG.SHEETS.CTR_EMAILS, CONFIG.SHEETS.NOTIF_LOG
  ];
  if (dataSheets.indexOf(n) >= 0) {
    // Не сбрасываем кэш при пустых изменениях без значения (например, правка стиля)
    if (e.value !== undefined || e.oldValue !== undefined || e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) {
      bumpData_();
    }
  }
  if (n === CONFIG.SHEETS.TOKENS) {
    const c1 = e.range.getColumn(), c2 = c1 + e.range.getNumColumns() - 1, T = SC.TOK;
    if ((c1 <= T.PERMS && c2 >= T.PERMS) || (c1 <= T.ROLE && c2 >= T.ROLE)) {
      const r1 = Math.max(3, e.range.getRow()), r2 = Math.min(e.range.getRow() + e.range.getNumRows() - 1, r1 + 100);
      try {
        const count = r2 - r1 + 1;
        const roles = sh.getRange(r1, T.ROLE, count, 1).getDisplayValues();
        const permsVals = sh.getRange(r1, T.PERMS, count, 1).getDisplayValues();
        let dirty = false;
        const out = permsVals.map((rowArr, idx) => {
          const role = normRole_(roles[idx][0]);
          const rawP = String(rowArr[0] || '').trim();
          const cleanP = JSON.stringify(sanitizePermsForRole_(perms_(rawP, role), role));
          if (cleanP !== rawP) dirty = true;
          return [cleanP];
        });
        if (dirty) sh.getRange(r1, T.PERMS, count, 1).setNumberFormat('@').setValues(out);
      } catch (err) { Log.act(null, 'PERMS_SYNC_ERROR', err.message); }
    }
    bumpAuth_();
  }
  if (n !== CONFIG.SHEETS.REPORT) return;
  const row = e.range.getRow();
  if (row < 3) return;
  const R = SC.REPORT;
  if (e.range.getColumn() === R.MOVE) {
    const raw = String(e.range.getDisplayValue() || '').trim(), g = GN.parse(raw);
    if (raw !== g.canonical) {
      const reason = String(sh.getRange(row, R.REASON).getDisplayValue() || '').trim();
      const real = reason && !/^(нет|не\s*т|-|—|no)$/i.test(reason);
      if (!g.shift && real) sh.getRange(row, R.MOVE).setValue('Нет');
      else {
        sh.getRange(row, R.MOVE).setValue(g.canonical);
        if (!g.shift) { sh.getRange(row, R.REASON).clearContent(); sh.getRange(row, R.PLAN).clearContent(); }
      }
      bumpData_();
    }
  }
  if (e.range.getColumn() !== R.CONC) return;
  const ctr = sh.getRange(row, R.CTR).getDisplayValue().trim();
  if (ctr) {
    syncConc_(ctr, sh.getRange(row, R.CITY).getDisplayValue().trim(),
      sh.getRange(row, R.WORK).getDisplayValue().trim(), e.range.getDisplayValue().trim());
  }
}

function onChangeTrigger(e) { if (e) bumpData_(); }

function warmCacheNow() {
  const sys = sysAuth_();
  let n = 0;
  try {
    const res = VOR.rebuildTotals(sys);
    n = res.sheets || 0;
  } catch (e) { Log.act(null, 'WARM_VOR_ERROR', e.message); }
  try { Registry.summary(sys); } catch (e) { Log.act(null, 'WARM_REG_ERROR', e.message); }
  try { Report.index(sys); } catch (e) { Log.act(null, 'WARM_REP_ERROR', e.message); }
  try { SpreadsheetApp.getUi().alert('Кэш прогрет и «Агрегаты_ВОР» обновлён.\nЛистов смет: ' + n + '. Приложение откроется быстрее.'); } catch (e) {}
  return { sheets: n };
}

function syncTokens_() {
  const ss = DAL.ss(), T = SC.TOK;
  const ts = ss.getSheetByName(CONFIG.SHEETS.TOKENS) || ss.insertSheet(CONFIG.SHEETS.TOKENS);
  DAL.sheet(CONFIG.SHEETS.LOGS, ['Дата и время', 'Отпечаток', 'Пользователь', 'Роль', 'Действие']);
  let url = String(ts.getRange('B1').getDisplayValue() || '').trim();
  if (!url || url.indexOf('http') !== 0) {
    url = 'https://ibrahimnalgievwb-sudo.github.io/vbi-rwb/';
    ts.getRange('A1').setValue('URL Оболочки GitHub Pages:').setFontWeight('bold');
    ts.getRange('B1').setValue(url);
  }
  const headers = ['Токен доступа (хэш)', 'Имя / Описание', 'Роль', 'Привязка к подрядчику', 'ID таблицы ВОР', 'Статус',
    'Персональная ссылка (выдаётся 1 раз)', 'Последний визит', 'Визитов', 'Права (JSON)'];
  ts.getRange(2, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#0f172a').setFontColor('#fff');
  ts.setFrozenRows(2);
  const start = 3, last = ts.getLastRow(), existing = [];
  const issuedLinks = [];
  if (last >= start) {
    ts.getRange(start, 1, last - start + 1, Math.max(ts.getLastColumn(), T.MAX)).getValues().forEach(r => {
      if (!r[0] && !r[1]) return;
      const role = normRole_(r[T.ROLE - 1]);
      if (!role) return;
      const scope = String(r[T.SCOPE - 1] || '').trim();
      const JUNK = ['подрядчик', 'наименование компании', 'контрагент', 'укажитеподрядчика'];
      const sk = norm_(scope).replace(/[\s_]/g, '');
      if (scoped_(role) && JUNK.indexOf(sk) >= 0 && !(Number(r[T.VISITS - 1]) > 0)) return;
      const storedTok = String(r[T.TOKEN - 1] || '').trim();
      existing.push({
        token: storedTok,
        label: String(r[T.LABEL - 1] || '').trim(),
        role: role,
        scope: scope,
        vorId: String(r[T.VOR - 1] || '').trim(),
        status: String(r[T.STATUS - 1] || '').trim() || 'Активен',
        link: String(r[T.LINK - 1] || '').trim(),
        last: r[T.LAST - 1] || '',
        visits: Number(r[T.VISITS - 1]) || 0,
        permissionsJson: JSON.stringify(sanitizePermsForRole_(perms_(r[T.PERMS - 1], role), role))
      });
    });
  }
  const master = prop_('DEV_MASTER_TOKEN', '');
  if (master) {
    const masterHash = hashToken_(master);
    const hasMaster = existing.some(e => e.token === master || e.token === masterHash);
    if (!hasMaster) {
      existing.push({
        token: masterHash,
        label: 'Разработчик системы (мастер)',
        role: 'DEV_ROOT',
        scope: '',
        vorId: '',
        status: 'Активен',
        link: 'хэш: ' + maskHash_(masterHash),
        last: '',
        visits: 0,
        permissionsJson: JSON.stringify(defaultPerms_('DEV_ROOT'))
      });
    }
  }
  const reqs = [
    { label: 'Разработчик системы', role: 'DEV_ROOT', scope: '', vorId: '', p: 'dev_' },
    { label: 'Руководитель / Начальник', role: 'DIRECTOR', scope: '', vorId: '', p: 'dir_' }
  ];
  const cmap = new Map();
  [CONFIG.SHEETS.SUMMARY, CONFIG.SHEETS.REPORT].forEach(sn => {
    const s = ss.getSheetByName(sn);
    if (!s || s.getLastRow() < 2) return;
    const col = sn === CONFIG.SHEETS.SUMMARY ? SC.SUM.CTR : SC.REPORT.CTR;
    s.getRange(2, col, s.getLastRow() - 1, 1).getDisplayValues().forEach(v => {
      const n = String(v[0] || '').trim();
      if (!n || /^(итого|работы)/i.test(n) || ['подрядчик', 'наименование компании', 'контрагент'].indexOf(n.toLowerCase()) >= 0) return;
      const k = norm_(n);
      if (k && !cmap.has(k)) cmap.set(k, n);
    });
  });
  const fs = ss.getSheetByName(CONFIG.SHEETS.FORMS);
  if (fs && fs.getLastRow() >= 2) {
    fs.getRange(2, 1, fs.getLastRow() - 1, 2).getDisplayValues().forEach(r => {
      const n = String(r[0] || '').trim(), k = norm_(n);
      if (k && !cmap.has(k)) cmap.set(k, n);
    });
  }
  cmap.forEach((raw) => {
    reqs.push({ label: raw, role: 'CONTRACTOR', scope: raw, vorId: '', p: 'ctr_' });
    reqs.push({ label: 'Наблюдатель: ' + raw, role: 'OBSERVER_2', scope: raw, vorId: '', p: 'obs2_' });
  });
  const final = existing.slice();
  const base = url.indexOf('http') === 0 ? url.replace(/\/$/, '') : 'ВСТАВЬТЕ_URL_В_ЯЧЕЙКУ_B1';
  reqs.forEach(q => {
    const qk = norm_(q.scope || q.label);
    const ex = final.some(e => q.role === 'OBSERVER_2' || q.role === 'CONTRACTOR'
      ? e.role === q.role && norm_(e.scope || e.label) === qk
      : e.role === q.role);
    if (!ex) {
      const plain = newToken_(q.p);
      const hashed = hashToken_(plain);
      const link = base + '?token=' + plain;
      issuedLinks.push(q.role + ' · ' + q.label + ': ' + link);
      final.push({
        token: hashed,
        label: q.label,
        role: q.role,
        scope: q.scope,
        vorId: q.vorId,
        status: 'Активен',
        link: 'выдан ' + now_() + ' (' + maskToken_(plain) + ')',
        last: '',
        visits: 0,
        permissionsJson: JSON.stringify(defaultPerms_(q.role))
      });
    }
  });
  if (last >= start) ts.getRange(start, 1, last - start + 1, T.MAX).clearContent();
  if (final.length) {
    DAL.rows(ts, start + final.length - 1);
    const out = final.map(x => [x.token, x.label, x.role, x.scope, x.vorId, x.status, x.link, x.last, x.visits, x.permissionsJson]);
    ts.getRange(start, 1, out.length, T.MAX).setNumberFormat('@').setValues(out);
    ts.getRange(start, T.ROLE, out.length, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(Object.keys(CONFIG.ROLES), true).build());
    ts.getRange(start, T.STATUS, out.length, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['Активен', 'Отключен'], true).build());
  }
  ts.autoResizeColumns(1, T.MAX);
  SpreadsheetApp.flush();
  bumpAuth_();
  bumpData_();
  return {
    contractors: final.filter(x => x.role === 'CONTRACTOR').length,
    observers: final.filter(x => x.role === 'OBSERVER_2').length,
    issuedLinks: issuedLinks
  };
}

function initOrUpdateTokensSheet() {
  const st = lock_(syncTokens_);
  try {
    const extra = st.issuedLinks.length
      ? '\n\nНовые ссылки (сохраните сейчас — в таблице хранятся только хэши):\n' + st.issuedLinks.slice(0, 15).join('\n')
      : '';
    SpreadsheetApp.getUi().alert('«Доступ_и_токены» обновлён. Подрядчиков: ' + st.contractors + ', наблюдателей: ' + st.observers + extra);
  } catch (e) {}
}

function migrateTokensToHashesMenu() {
  const ui = SpreadsheetApp.getUi();
  const ans = ui.alert(
    'Миграция токенов в SHA-256 хэши',
    'Все открытые токены в «Доступ_и_токены» будут заменены необратимыми хэшами (действующие ссылки продолжат работать!), ' +
    'а колонка с открытой ссылкой будет очищена до маски. Продолжить?',
    ui.ButtonSet.YES_NO
  );
  if (ans !== ui.Button.YES) return;
  const r = Auth.migrateToHashes();
  ui.alert('Готово. Переведено в хэши: ' + r.migrated + ', уже было в хэшах: ' + r.alreadyHashed + '.');
}

function ensureContractIdsMenu() {
  const r = lock_(ensureContractIds_);
  SpreadsheetApp.getUi().alert('contractId проверены. Присвоено новых ID: ' + r.assigned + '.');
}

function setupDailyReportsSheet() {
  const ss = DAL.ss();
  let sh = ss.getSheetByName(CONFIG.SHEETS.REPORT);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEETS.REPORT);
    const R = SC.REPORT;
    sh.getRange(1, 1, 1, R.MAX).setValues([['№', 'Дата', 'Подрядчик', 'Город / Объект', 'Вид работ', 'Участок / оси',
      'Движение в графике', 'Причина отхождения от графика', 'План восстановления графика', 'Проблемные вопросы',
      'План по вопросам', 'Переписка / документы', 'Примечания / Выполнение за день', 'Общий вывод', 'Фотоотчёт',
      'Раздел ДС', 'Численность людей', 'Состав бригады', 'Техника', 'Объём работ', 'Ед. изм.',
      'Описание выполненных работ', 'ID отчёта', 'Сдан (дата и время)', 'Автор', 'Роль', 'Служебные метки']]);
    sh.getRange(1, 1, 1, R.MAX).setFontWeight('bold').setBackground('#4A154B').setFontColor('#fff').setWrap(true);
    sh.setFrozenRows(1);
    sh.getRange(2, R.DATE).setValue(today_());
  }
  const lay = layout_(sh);
  if (blocks_(sh).length === 0) ensureTodayReportBlock();
  hideOldReportDays();
  highlightToday_();
  SpreadsheetApp.flush();
  bumpData_();
  try {
    SpreadsheetApp.getUi().alert('Журнал «Отчет» готов. Данные со строки ' + lay.dataStart + '. Акцент выставлен только на сегодняшней дате.');
  } catch (e) {}
  return CONFIG.SHEETS.REPORT;
}
// Алиас оставлен для совместимости со старыми триггерами и вызовами
function ensureDailyReportsSheet() { return setupDailyReportsSheet(); }

function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function scanRefErrors_() {
  const ss = DAL.ss(), out = [];
  ss.getSheets().forEach(sh => {
    const lr = sh.getLastRow(), lc = sh.getLastColumn();
    if (lr < 1 || lc < 1) return;
    const f = sh.getRange(1, 1, lr, lc).getFormulas();
    for (let r = 0; r < lr; r++) for (let c = 0; c < lc; c++) {
      const fm = f[r][c];
      if (fm && fm.indexOf('#REF!') >= 0) out.push({ sheet: sh.getName(), row: r + 1, col: c + 1, formula: fm });
    }
  });
  return out;
}
function previewRefErrors() {
  const list = scanRefErrors_();
  const sh = DAL.sheet('Диагностика_формул', ['Лист', 'Строка', 'Колонка', 'Формула с #REF!', 'Действие']);
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  if (!list.length) { SpreadsheetApp.getUi().alert('Ошибок #REF! не найдено.'); return { found: 0 }; }
  sh.getRange(2, 1, list.length, 4).setNumberFormat('@').setValues(list.map(x => [guard_(x.sheet), x.row, colLetter_(x.col), guard_(x.formula)]));
  sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#0f172a').setFontColor('#fff');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 5);
  SpreadsheetApp.getUi().alert('Найдено формул с #REF!: ' + list.length + NL_ + 'Список: лист «Диагностика_формул».');
  return { found: list.length, items: list };
}
function fixRefErrorsNow() {
  const ui = SpreadsheetApp.getUi(), list = scanRefErrors_();
  if (!list.length) { ui.alert('Ошибок #REF! нет.'); return { fixed: 0, cleared: 0 }; }
  if (ui.alert('Исправление формул с #REF!', 'Найдено: ' + list.length + NL_ +
    'Итоги пересобираются, недельная разница восстанавливается, прочее очищается.' + NL_ + 'Выполнить?',
    ui.ButtonSet.YES_NO) !== ui.Button.YES) return { cancelled: true };
  const ss = DAL.ss(), log = [];
  let fixed = 0, cleared = 0;
  list.forEach(item => {
    const sh = ss.getSheetByName(item.sheet);
    if (!sh) return;
    const cell = sh.getRange(item.row, item.col), fm = item.formula;
    let action = '';
    if (!action && item.sheet === CONFIG.SHEETS.FINANCE) {
      const a = String(sh.getRange(item.row, 1).getDisplayValue() || '').toUpperCase();
      if (a.indexOf('ИТОГО ПО ДОГОВОРУ') === 0) {
        let start = -1;
        for (let r = item.row - 1; r >= 1; r--) {
          const va = String(sh.getRange(r, 1).getDisplayValue() || '');
          const vb = String(sh.getRange(r, 2).getDisplayValue() || '');
          const vc = String(sh.getRange(r, 3).getDisplayValue() || '');
          if (va.indexOf('—') >= 0 && !vb && !vc) { start = r + 2; break; }
        }
        if (start > 0 && start < item.row) {
          const L = colLetter_(item.col), last = item.row - 1;
          if (item.col === SC.FIN.PCT) cell.setFormula('=IFERROR(SUMPRODUCT(D' + start + ':D' + last + ',E' + start + ':E' + last + ')/SUM(D' + start + ':D' + last + '),0)');
          else cell.setFormula('=SUM(' + L + start + ':' + L + last + ')');
          action = 'пересобрана по строкам ' + start + '–' + last;
          fixed++;
        }
      }
    }
    if (!action && /^=B\d+-#REF!$/.test(fm)) { cell.setFormula('=B' + item.row + '-B' + (item.row - 1)); action = 'восстановлена разница недели'; fixed++; }
    if (!action && /^=#REF!-B\d+$/.test(fm)) { cell.setFormula('=B' + item.row + '-B' + (item.row - 1)); action = 'восстановлена разница недели'; fixed++; }
    if (!action) { cell.clearContent(); action = 'формула удалена'; cleared++; }
    log.push([guard_(item.sheet), item.row, colLetter_(item.col), guard_(fm), guard_(action)]);
  });
  const sh = DAL.sheet('Диагностика_формул', ['Лист', 'Строка', 'Колонка', 'Исходная формула', 'Действие']);
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  sh.getRange(2, 1, log.length, 5).setNumberFormat('@').setValues(log);
  sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#0f172a').setFontColor('#fff');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 5);
  SpreadsheetApp.flush();
  bumpData_();
  Audit.log(null, 'Формулы #REF!', log.length, 'автоисправление', '', 'пересобрано: ' + fixed + ', очищено: ' + cleared);
  ui.alert('Готово.' + NL_ + 'Пересобрано: ' + fixed + NL_ + 'Очищено: ' + cleared);
  return { fixed: fixed, cleared: cleared, log: log };
}
