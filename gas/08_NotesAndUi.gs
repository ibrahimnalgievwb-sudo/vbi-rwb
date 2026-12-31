/* ══════════ 08_NotesAndUi (v97) · выделенный модуль пометок и словаря надписей ══════════ */

function getNotes_(a) {
  const all = cached_('notes_raw', function () {
    const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.NOTES);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues();
  }, 120);
  const out = {};
  all.forEach(r => {
    const ctr = String(r[0] || '').trim();
    if (!ctr) return;
    if (scoped_(a.role) && !inScope_(ctr, a)) return;
    const parts = String(r[1] || '').split('|');
    const key = [ctr, parts[0] || '', parts[1] || ''].map(norm_).join('|');
    out[key] = String(r[2] || '');
  });
  return { notes: out };
}

function saveNote_(a, p) {
  devOnly_(a);
  p = p || {};
  return lock_(() => {
    const sh = DAL.sheet(CONFIG.SHEETS.NOTES, ['Подрядчик', 'Объект|Вид работ', 'Текст', 'Изменено']);
    const ctr = clean_(p.ctr, 200);
    const ds = clean_(p.obj, 200) + '|' + clean_(p.work, 200);
    const text = clean_(p.text || '', 600);
    if (!ctr) throw new Error('Не указан подрядчик.');
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues() : [];
    const i = rows.findIndex(r => norm_(r[0]) === norm_(ctr) && norm_(r[1]) === norm_(ds));
    const row = i < 0 ? sh.getLastRow() + 1 : i + 2;
    DAL.rows(sh, row);
    sh.getRange(row, 1, 1, 4).setValues([[guard_(ctr), guard_(ds), guard_(text), now_()]]);
    bumpData_();
    Audit.log(a, 'Пометки', row, 'остаток работ', '', text);
    return getNotes_(a);
  });
}

/* ══════════ Словарь интерфейса (кэшируемый, пакетный сброс без построчных циклов) ══════════ */
function getUi_() {
  return cached_('ui_dict', function () {
    const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.UI_DICT), map = {};
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(r => {
        const k = String(r[0] || '').trim(), v = String(r[1] || '').trim();
        if (k && v) map[k] = v;
      });
    }
    return { map: map };
  }, 300);
}

function saveUi_(a, p) {
  devOnly_(a);
  p = p || {};
  return lock_(() => {
    const sh = DAL.sheet(CONFIG.SHEETS.UI_DICT, ['Ключ / Было', 'Стало']);
    const last = sh.getLastRow();
    if (p.reset) {
      if (last > 1) sh.getRange(2, 1, last - 1, 2).clearContent();
      bumpData_();
      Audit.log(a, 'Интерфейс', 0, 'сброс', '', '');
      return { map: {} };
    }
    const from = clean_(p.from || '', 300), to = clean_(p.to || '', 1200);
    if (!from) throw new Error('Не выбрана надпись.');
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, 2).getDisplayValues() : [];
    const i = rows.findIndex(r => r[0] === from);
    if (!to) {
      if (i >= 0) sh.deleteRow(i + 2);
    } else {
      const row = i < 0 ? last + 1 : i + 2;
      DAL.rows(sh, row);
      sh.getRange(row, 1, 1, 2).setValues([[guard_(from), guard_(to)]]);
    }
    bumpData_();
    Audit.log(a, 'Интерфейс', 0, from, '', to);
    return getUi_();
  });
}
