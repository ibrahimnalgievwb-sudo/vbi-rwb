/* ═══════════════════════════════════════════════════════════════════════════
   ВБИ — RWB Enterprise · v97 (рефакторинг и укрепление безопасности)
   Модули:
   00_Config · 01_MenuAndTriggers · 02_AuthAndSecurity · 03_ReportsAndAudit
   04_VorParser · 05_DriveAndPhotos · 06_CacheAndDiagnostics
   07_FinOps · 08_NotesAndUi · 09_Notifications
   ───────────────────────────────────────────────────────────────────────────
   Ключевые изменения v97:
   • Единая версия V97 для ключей кэша и диагностики.
   • Fail-closed обработка неизвестных ролей (без отката к OBSERVER_1).
   • Хэширование токенов (SHA-256) с плавной обратной совместимостью при миграции.
   • Стабильный contractId для привязки договоров, операций и форм ВОР.
   • Разделение 07_FinOps (операции) / 08_NotesAndUi (пометки и словарь UI) /
     09_Notifications (Email-дайджесты через ScriptProperties).
   • Материализованный лист «Агрегаты_ВОР» вместо открытия всех книг в запросе.
   • Безопасный setupTriggers (не сносит recoveryTick и чужие триггеры).
   • Исправлен deniedHtml_ (валидный HTML, без GET-утечки токена и XSS).
   • Удалён мёртвый код в Finance.update и опасный fallback || same[0] в finApply_.
   • Убраны реальные суммы подрядчиков из исходного кода finImportOnce().
   ═══════════════════════════════════════════════════════════════════════════ */

/* ══════════ 00_Config ══════════ */
const APP_VERSION = 'v97';
const NL_ = String.fromCharCode(10);

const CONFIG = {
  VERSION: APP_VERSION,
  SHEETS: {
    REPORT: 'Отчет',
    SUMMARY: 'Справка',
    FINANCE: 'Расчеты',
    FIN_OPS: 'Расчеты_операции',
    FIN_IMPORT: 'Импорт_операций',
    NOTES: 'Пометки_остаток',
    UI_DICT: 'Интерфейс',
    VOR_AGG: 'Агрегаты_ВОР',
    TOKENS: 'Доступ_и_токены',
    LOGS: 'Лог_посещений',
    WEEKLY: 'Недельные_отчеты',
    LEGACY: 'Фотоотчеты_СМР',
    IDEM: 'Идемпотентность',
    LINKS: 'Ссылки_подрядчиков',
    IDS: 'ID договоров',
    FORMS: 'Формы_ВОР',
    AUDIT: 'Журнал_аудита',
    DEV: 'Реестр_отклонений',
    PHOTO_IDX: 'Индекс_фото',
    TEST: 'Самотест',
    CTR_EMAILS: 'Контакты_подрядчиков',
    NOTIF_LOG: 'Карта_уведомлений'
  },
  SYSTEM: [
    'Доступ_и_токены', 'Лог_посещений', 'Идемпотентность', 'Ссылки_подрядчиков',
    'ID договоров', 'Формы_ВОР', 'Журнал_аудита', 'Индекс_фото', 'Самотест',
    'Реестр_отклонений', 'Агрегаты_ВОР', 'Импорт_операций', 'Пометки_остаток',
    'Интерфейс', 'Контакты_подрядчиков', 'Карта_уведомлений',
    'Фотоотчеты_СМР_архив', 'Перенос_несопоставлено',
    'Диагностика_Отчет', 'Диагностика_формул', 'Ремонт_фото_бэкап', 'Автоаудит'
  ],
  ROLES: {
    DEV_ROOT: 'DEV_ROOT',
    DIRECTOR: 'DIRECTOR',
    OBSERVER_1: 'OBSERVER_1',
    OBSERVER_2: 'OBSERVER_2',
    CONTRACTOR: 'CONTRACTOR'
  },
  ROLE_LABELS: {
    DEV_ROOT: 'Разработчик / Администратор',
    DIRECTOR: 'Начальник / Руководитель',
    OBSERVER_1: 'Наблюдатель 1',
    OBSERVER_2: 'Наблюдатель 2 (по подрядчику)',
    CONTRACTOR: 'Подрядчик'
  },
  DRIVE_ROOT: 'Дунья',
  PHOTO_DIRS: ['фотоотчет', 'фотоотчеты', 'фотоотчёт', 'фотоотчёты'],
  VISIBLE_DAYS: 7,
  TZ: (function () { try { return Session.getScriptTimeZone() || 'Europe/Moscow'; } catch (e) { return 'Europe/Moscow'; } })(),
  DF: 'dd.MM.yyyy',
  TF: 'HH:mm',
  AUTH_TTL: 300,
  DASH_TTL: 120,
  VISIT_THROTTLE: 1800,
  RATE: 120,
  WRITE_RATE: 30,
  MAX_STR: 4000,
  MAX_B64: 8 * 1024 * 1024,
  LOCK_MS: 15000,
  DASH_MAX: 95000,
  IDEM_TTL: 86400,
  EDIT_DAYS: 1,
  SILENT: 2,
  EXPIRE: 7,
  STALE: 14,
  PREFETCH: 21,
  DUP_DAYS: 7,
  EXIF_TOL: 2,
  KEEP_LOGS: 365,
  ORPHAN: 7,
  PHOTO_MAX: 20,
  PHOTO_BYTES: 5 * 1024 * 1024,
  PROXY_BYTES: 3.4 * 1024 * 1024,
  RECOVERY_BATCH: 10,
  DRIVE_BATCH: 400,
  DATE_COL: 2,
  TODAY_DATE_BG: '#6B1D7B',
  TODAY_DATE_FG: '#ffffff',
  TOKEN_PREFIX: 'rwb_',
  TOKEN_HASH_PREFIX: 'sha256:',
  TOKEN_SALT_KEY: 'RWB_TOKEN_SALT',
  DAILY_REMINDER_HOUR: 20,
  DAILY_REMINDER_MIN: 0,
  WEEKLY_REMINDER_DOW: 1,
  WEEKLY_REMINDER_HOUR: 10,
  WEEKLY_REMINDER_MIN: 30
};

const CONTRACT_FRAMEWORK = {
  PENALTY_RATE_1_10: 0.001,
  PENALTY_RATE_11_PLUS: 0.005,
  REPORT_FINE_VOL: 30000,
  REPORT_FINE_MAT: 30000,
  REPORT_FINE_SHIFT_MAX: 60000,
  ID_HOLDBACK_PCT: 20,
  ID_DELAY_PENALTY_PCT: 10,
  VOL_DEV_THRESHOLD_PCT: 10,
  LAG_THRESHOLD_DAYS: 3,
  TERMINATE_LAG_DAYS: 10,
  TERMINATE_IDLE_DAYS: 3,
  IDLE_MIN_FINE: 100000,
  UNAPPROVED_SUBCONTRACT_FINE: 100000,
  DAILY_LAG_RATES: [5, 15, 30],
  HSE_FINES: { PPE: 10000, FIRE_ELEC_LOW: 30000, PERMIT_ALT: 50000, ACCESS_TRAINING: 100000, INTOX: 150000 }
};

function prop_(k, d) {
  try {
    const v = PropertiesService.getScriptProperties().getProperty(k);
    return v == null || v === '' ? d : v;
  } catch (e) { return d; }
}
function propBool_(k, d) {
  const v = String(prop_(k, d ? 'true' : 'false')).trim().toLowerCase();
  return v === 'true' || v === '1' || v === 'yes';
}
function recoveryStart_() { return prop_('RECOVERY_START', '11.12.2026'); }
function photoPublicSharing_() { return propBool_('PHOTO_PUBLIC_SHARING', false); }

const SC = {
  REPORT: {
    NUM: 1, DATE: 2, CTR: 3, CITY: 4, WORK: 5, LOC: 6, MOVE: 7, REASON: 8, PLAN: 9, ISSUE: 10, IPLAN: 11, CORR: 12, NOTES: 13,
    CONC: 14, PHOTO: 15, DS: 16, PEOPLE: 17, CREW: 18, EQ: 19, VOL: 20, UNIT: 21, DESC: 22, RID: 23, AT: 24, AUTHOR: 25, ROLE: 26, FLAGS: 27, MAX: 27
  },
  SUM: {
    NUM: 1, CTR: 2, OBJ: 3, WORK: 4, START: 5, END: 6, LEFT: 7, EXT: 8, PREV: 9, DIFF: 10, CUR: 11, FW: 12, FL: 13, STAGE: 14, DS: 15,
    PHOTO: 16, SUM: 17, ID1: 18, ID2: 19, R10: 20, R10A: 21, D10: 22, D10A: 23, S10: 24, S10A: 25, FR: 26, DNR: 27, FT: 28, FF: 29, FTOT: 30, NOTES: 31, CID: 32, MAX: 32
  },
  FIN: {
    NUM: 1, OBJ: 2, WORK: 3, SUM: 4, PCT: 5, START: 6, END: 7, LEFT: 8, FF: 9, FC: 10, STAGE: 11, PAID: 12, PAY_NOTE: 13,
    ADV: 14, PAY1: 15, PAY2: 16, PAY3: 17, CLOSED_KS2: 18, KS_JSON: 19, PENDING_ID: 20, MATERIALS: 21, DIFF_DS: 22, MAX: 22
  },
  TOK: { TOKEN: 1, LABEL: 2, ROLE: 3, SCOPE: 4, VOR: 5, STATUS: 6, LINK: 7, LAST: 8, VISITS: 9, PERMS: 10, MAX: 10 },
  LOG: { MAX: 5 },
  WEEK: { AT: 1, FROM: 2, TO: 3, CTR: 4, OBJ: 5, SUM: 6, PLAN: 7, RISK: 8, LINKS: 9, AUTHOR: 10, TIME: 11, MAX: 11 },
  LEG: {
    ID: 1, DATE: 2, AT: 3, CTR: 4, CITY: 5, WORK: 6, DS: 7, LOC: 8, PEOPLE: 9, CREW: 10, EQ: 11, VOL: 12, UNIT: 13, DESC: 14,
    MOVE: 15, REASON: 16, PLAN: 17, ISSUE: 18, IPLAN: 19, DOCS: 20, PHOTO: 21, AUTHOR: 22, ROLE: 23, ROW: 24, MAX: 24
  },
  OPS: { ID: 1, CTR: 2, OBJ: 3, WORK: 4, TYPE: 5, DATE: 6, AMOUNT: 7, NOTE: 8, AUTHOR: 9, DELETED: 10, CID: 11, STATUS: 12, MAX: 12 },
  EMAIL: { CTR: 1, EMAILS: 2, BACKUP: 3, ENABLED: 4, UPDATED_AT: 5, UPDATED_BY: 6, ROLE: 7, MAX: 7 },
  NLOG: { AT: 1, KIND: 2, CTR: 3, EMAIL: 4, STATUS: 5, KEY: 6, DETAILS: 7, SOURCE: 8, MAX: 8 }
};

const PERM_KEYS = [
  'can_view_summary', 'can_view_reports', 'can_view_finance', 'can_submit_daily', 'can_submit_weekly',
  'can_load_vor', 'can_edit_daily_anytime', 'can_edit_registry', 'can_edit_finance', 'can_edit_conclusion',
  'can_admin_users', 'presentation_mode', 'canViewPortfolio'
];

const ROLE_FORBIDDEN_PERMS = {
  DIRECTOR: ['can_admin_users', 'can_edit_daily_anytime', 'can_submit_daily', 'can_submit_weekly'],
  OBSERVER_1: ['can_admin_users', 'can_edit_registry', 'can_edit_finance', 'can_edit_conclusion', 'can_submit_daily', 'can_submit_weekly', 'can_load_vor', 'can_edit_daily_anytime'],
  OBSERVER_2: ['can_admin_users', 'can_edit_registry', 'can_edit_finance', 'can_edit_conclusion', 'can_submit_daily', 'can_submit_weekly', 'can_load_vor', 'can_edit_daily_anytime'],
  CONTRACTOR: ['can_admin_users', 'can_edit_registry', 'can_edit_finance', 'can_edit_conclusion', 'can_view_summary']
};

function defaultPerms_(role) {
  const r = normRole_(role), b = {};
  PERM_KEYS.forEach(k => b[k] = false);
  if (!r) return b; // fail-closed: неизвестная роль не получает никаких прав
  const on = ks => { ks.forEach(k => b[k] = true); return b; };
  if (r === 'DEV_ROOT') return on(PERM_KEYS);
  if (r === 'DIRECTOR') return on(['can_view_summary', 'can_view_reports', 'can_view_finance', 'can_edit_conclusion']);
  if (r === 'OBSERVER_1') return on(['can_view_summary', 'can_view_reports', 'can_view_finance']);
  if (r === 'OBSERVER_2') return on(['can_view_summary', 'can_view_reports', 'can_view_finance', 'presentation_mode']);
  if (r === 'CONTRACTOR') return on(['can_view_reports', 'can_view_finance', 'can_submit_daily', 'can_submit_weekly', 'can_load_vor']);
  return b;
}

/* ══════════ Общий публичный конфиг для клиента (единый источник правды) ══════════ */
function publicConfig_() {
  return {
    version: CONFIG.VERSION,
    framework: CONTRACT_FRAMEWORK,
    roles: CONFIG.ROLE_LABELS,
    roleForbidden: ROLE_FORBIDDEN_PERMS,
    permKeys: PERM_KEYS,
    editDays: CONFIG.EDIT_DAYS,
    silentDays: CONFIG.SILENT,
    expireDays: CONFIG.EXPIRE,
    staleDays: CONFIG.STALE,
    photoMax: CONFIG.PHOTO_MAX,
    photoBytes: CONFIG.PHOTO_BYTES,
    proxyBytes: CONFIG.PROXY_BYTES,
    reminderSchedule: {
      tz: 'Europe/Moscow',
      dailyHour: CONFIG.DAILY_REMINDER_HOUR,
      dailyMin: CONFIG.DAILY_REMINDER_MIN,
      weeklyDow: CONFIG.WEEKLY_REMINDER_DOW,
      weeklyHour: CONFIG.WEEKLY_REMINDER_HOUR,
      weeklyMin: CONFIG.WEEKLY_REMINDER_MIN
    }
  };
}
