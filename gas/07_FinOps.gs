/* ══════════ 07_FinOps (v97) · журнал оплат, закрытий КС-2 и статусов согласования ══════════ */
const OPS_SHEET = CONFIG.SHEETS.FIN_OPS;
const OP_TYPES = ['Аванс', 'Оплата', 'Закрытие КС-2', 'ИД на проверке', 'Материалы'];
const OP_STATUSES = ['Черновик', 'На проверке', 'Подписан', 'Оплачен'];

function opsSheet_() {
  const sh = DAL.sheet(OPS_SHEET, [
    'ID', 'Подрядчик', 'Объект', 'Вид работ', 'Тип', 'Дата', 'Сумма',
    'Примечание', 'Автор', 'Удалено', 'contractId', 'Статус'
  ]);
  DAL.cols(sh, SC.OPS.MAX);
  return sh;
}

function opsRows_(nocache) {
  const read = function () {
    const sh = DAL.ss().getSheetByName(OPS_SHEET);
    if (!sh || sh.getLastRow() < 2) return [];
    const cols = Math.max(sh.getLastColumn(), SC.OPS.MAX);
    return sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues().map((r, i) => ({
      row: i + 2,
      id: String(r[0] || ''),
      ctr: String(r[1] || ''),
      obj: String(r[2] || ''),
      work: String(r[3] || ''),
      type: String(r[4] || ''),
      date: dateStr_(r[5]),
      amount: Number(r[6]) || 0,
      note: String(r[7] || ''),
      author: String(r[8] || ''),
      deleted: !!r[9],
      contractId: String(r[10] || '').trim(),
      status: OP_STATUSES.indexOf(String(r[11] || '').trim()) >= 0 ? String(r[11]).trim() : 'Оплачен'
    }));
  };
  return nocache ? read() : cached_('ops_rows', read, 90);
}

/**
 * Привязка операций к позициям «Расчеты»:
 * 1) приоритет — точный contractId;
 * 2) далее — точное совпадение (подрядчик + объект + вид работ);
 * 3) БЕЗ опасного fallback || same[0] — несопоставленные операции возвращаются явно.
 */
function finApply_(blocks, unmatchedOut) {
  const items = [];
  blocks.forEach(b => b.items.forEach(it => { it.ops = []; items.push({ b: b, it: it }); }));
  const unmatched = [];
  opsRows_(false).filter(o => !o.deleted).forEach(o => {
    let hit = null;
    if (o.contractId) {
      hit = items.filter(x => x.it.contractId && x.it.contractId === o.contractId)[0] || null;
    }
    if (!hit) {
      const same = items.filter(x => norm_(x.b.contractor) === norm_(o.ctr));
      hit = same.filter(x => norm_(x.it.objectName) === norm_(o.obj) && norm_(x.it.workType) === norm_(o.work))[0] || null;
      // Допускаем fallback ТОЛЬКО если у подрядчика ровно ОДНА позиция договора
      if (!hit && same.length === 1 && !o.obj && !o.work) hit = same[0];
    }
    if (hit) {
      hit.it.ops.push({
        id: o.id, type: o.type, date: o.date, amount: o.amount,
        note: o.note, status: o.status, contractId: o.contractId
      });
    } else {
      unmatched.push({ id: o.id, ctr: o.ctr, obj: o.obj, work: o.work, type: o.type, amount: o.amount });
    }
  });
  if (Array.isArray(unmatchedOut)) unmatched.forEach(u => unmatchedOut.push(u));

  items.forEach(x => {
    const it = x.it;
    if (!it.ops.length) {
      // Нет записей в журнале операций: сохраняем ВСЕ значения из листа «Расчеты» (L–V)
      it.opsManaged = false;
      return;
    }
    const activeOps = it.ops.filter(o => o.status !== 'Черновик');
    const sum = t => r2_(activeOps.filter(o => o.type === t).reduce((a, o) => a + o.amount, 0));
    const hasClosedOps = activeOps.some(o => o.type === 'Закрытие КС-2');
    const closedSumOps = sum('Закрытие КС-2');
    const inp = {
      contractSumNum: it.contractSumNum,
      completionPctNum: it.completionPctNum,
      advanceSum: sum('Аванс'),
      pay1: sum('Оплата'),
      paidExplicit: true,
      closedKs2: hasClosedOps ? String(closedSumOps) : '',
      pendingIdSum: sum('ИД на проверке'),
      materialsSum: sum('Материалы'),
      finedFactNum: it.finedFactNum,
      finedCalcNum: it.finedCalcNum
    };
    Object.assign(it, finCalc_(inp), {
      pay1: inp.pay1,
      pay2: 0,
      pay3: 0,
      closedKs2: hasClosedOps ? closedSumOps : null,
      closedExplicit: hasClosedOps,
      paidExplicit: true,
      opsManaged: true
    });
  });
  return blocks;
}

function finSyncSheetFromOps_(targetCtr, targetObj, targetWork, clearIfEmpty) {
  try {
    const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.FINANCE);
    if (!sh || sh.getLastRow() < 2) return 0;
    const F = SC.FIN;
    const parsed = finParse_(sh.getRange(1, 1, sh.getLastRow(), Math.max(sh.getLastColumn(), F.MAX)).getDisplayValues());
    const ops = opsRows_(true).filter(o => !o.deleted);
    let updated = 0;
    parsed.blocks.forEach(b => (b.items || []).forEach(it => {
      if (targetCtr && norm_(b.contractor) !== norm_(targetCtr)) return;
      if (targetObj && norm_(it.objectName) !== norm_(targetObj)) return;
      if (targetWork && norm_(it.workType) !== norm_(targetWork)) return;
      const myOps = ops.filter(o => {
        if (o.contractId && it.contractId) return o.contractId === it.contractId;
        if (norm_(o.ctr) !== norm_(b.contractor)) return false;
        if (norm_(o.obj) === norm_(it.objectName) && norm_(o.work) === norm_(it.workType)) return true;
        return b.items.length === 1 && !o.obj && !o.work;
      });
      if (!myOps.length) {
        if (!clearIfEmpty) return;
        finEnsureHeaders_(sh, it.rowNumber);
        sh.getRange(it.rowNumber, F.PAID).setValue(0).setNumberFormat('#,##0" ₽"');
        sh.getRange(it.rowNumber, F.ADV).setValue(0).setNumberFormat('#,##0" ₽"');
        sh.getRange(it.rowNumber, F.PAY1).setValue(0).setNumberFormat('#,##0" ₽"');
        sh.getRange(it.rowNumber, F.PAY2, 1, 2).setValues([[0, 0]]).setNumberFormat('#,##0" ₽"');
        sh.getRange(it.rowNumber, F.CLOSED_KS2).setValue('').setNumberFormat('#,##0" ₽"');
        sh.getRange(it.rowNumber, F.PENDING_ID).setValue(0).setNumberFormat('#,##0" ₽"');
        sh.getRange(it.rowNumber, F.MATERIALS).setValue(0).setNumberFormat('#,##0" ₽"');
        updated++;
        return;
      }
      const active = myOps.filter(o => o.status !== 'Черновик');
      const sum = t => r2_(active.filter(o => o.type === t).reduce((a, o) => a + o.amount, 0));
      const adv = sum('Аванс'), p1 = sum('Оплата'), hasCl = active.some(o => o.type === 'Закрытие КС-2'), cl = sum('Закрытие КС-2');
      const pend = sum('ИД на проверке'), mat = sum('Материалы'), paid = r2_(adv + p1);
      finEnsureHeaders_(sh, it.rowNumber);
      sh.getRange(it.rowNumber, F.PAID).setValue(paid).setNumberFormat('#,##0" ₽"');
      sh.getRange(it.rowNumber, F.ADV).setValue(adv).setNumberFormat('#,##0" ₽"');
      sh.getRange(it.rowNumber, F.PAY1).setValue(p1).setNumberFormat('#,##0" ₽"');
      sh.getRange(it.rowNumber, F.PAY2, 1, 2).setValues([[0, 0]]).setNumberFormat('#,##0" ₽"');
      sh.getRange(it.rowNumber, F.CLOSED_KS2).setValue(hasCl ? cl : '').setNumberFormat('#,##0" ₽"');
      sh.getRange(it.rowNumber, F.PENDING_ID).setValue(pend).setNumberFormat('#,##0" ₽"');
      sh.getRange(it.rowNumber, F.MATERIALS).setValue(mat).setNumberFormat('#,##0" ₽"');
      updated++;
    }));
    if (updated) finKpi_(sh, false);
    return updated;
  } catch (e) { return 0; }
}

function finArchiveOpsForRow_(rowNumber, a) {
  const info = FinOps.rowInfo_(rowNumber);
  const sh = opsSheet_();
  const stamp = now_() + ' · перенесено в Расчеты (' + (a && a.label ? a.label : 'система') + ')';
  let count = 0;
  opsRows_(true).forEach(o => {
    if (o.deleted) return;
    const matchCid = info.contractId && o.contractId && o.contractId === info.contractId;
    const matchTxt = norm_(o.ctr) === norm_(info.ctr) && norm_(o.obj) === norm_(info.obj) && norm_(o.work) === norm_(info.work);
    if (matchCid || matchTxt) {
      sh.getRange(o.row, SC.OPS.DELETED).setValue(stamp);
      count++;
    }
  });
  return count;
}

const FinOps = {
  rowInfo_: function (rowNumber) {
    const sh = DAL.ss().getSheetByName(CONFIG.SHEETS.FINANCE);
    if (!sh || sh.getLastRow() < 2) throw new Error('Лист «Расчеты» пуст.');
    const blocks = finParse_(sh.getRange(1, 1, sh.getLastRow(), SC.FIN.STAGE).getDisplayValues()).blocks;
    for (const b of blocks) {
      for (const it of b.items) {
        if (it.rowNumber === Number(rowNumber)) {
          return {
            ctr: b.contractor,
            obj: it.objectName,
            work: it.workType,
            contractId: it.contractId || contractIdLookup_(b.contractor, it.objectName, it.workType)
          };
        }
      }
    }
    throw new Error('Позиция расчётов не найдена. Обновите страницу.');
  },
  save: function (a, p) {
    p = p || {};
    if (scoped_(a.role)) throw new Error('Нет доступа к редактированию расчётов.');
    return lock_(() => {
      const amount = r2_(p.amount);
      const type = String(p.type || '').trim();
      const id = String(p.id || '').replace(/[^a-z0-9]/gi, '').slice(0, 40);
      const status = OP_STATUSES.indexOf(String(p.status || '').trim()) >= 0 ? String(p.status).trim() : 'Оплачен';
      if (OP_TYPES.indexOf(type) < 0) throw new Error('Неизвестный тип операции.');
      const allowZero = type === 'Закрытие КС-2' && amount === 0;
      if (!id || !isFinite(amount) || (amount === 0 && !allowZero)) throw new Error('Укажите ненулевую сумму.');
      if (amount < 0 && !p.isAdjustment) throw new Error('Отрицательная сумма разрешена только как корректировка (isAdjustment: true).');
      if (p.date && !ruOk_(p.date)) throw new Error('Дата в формате ДД.ММ.ГГГГ.');
      const sh = opsSheet_();
      const old = opsRows_(true).filter(o => o.id === id)[0];
      if (old && !p.edit) return { id: id, status: old.status };
      if (p.edit) {
        if (!old || old.deleted) throw new Error('Операция не найдена. Обновите страницу.');
        sh.getRange(old.row, 5, 1, 4).setValues([[type, p.date ? ruDate_(p.date) : '', amount, sheetText_(p.note, 300)]]);
        sh.getRange(old.row, SC.OPS.STATUS).setValue(status);
        if (p.contractId) sh.getRange(old.row, SC.OPS.CID).setNumberFormat('@').setValue(guard_(String(p.contractId)));
        Audit.log(a, 'Расчеты', old.row, 'правка операции', old.type + ' ' + old.amount, type + ' ' + amount + ' (' + status + ')');
        bumpData_();
        finSyncSheetFromOps_(old.ctr, old.obj, old.work);
        return { id: id, status: status };
      }
      const i = this.rowInfo_(p.rowNumber);
      sh.appendRow([
        id, guard_(i.ctr), guard_(i.obj), guard_(i.work), type,
        p.date ? ruDate_(p.date) : '', amount, sheetText_(p.note, 300),
        guard_(a.label), '', guard_(i.contractId || ''), status
      ]);
      Audit.log(a, 'Расчеты', p.rowNumber, type, '', String(amount) + ' (' + status + ')');
      bumpData_();
      finSyncSheetFromOps_(i.ctr, i.obj, i.work);
      return { id: id, status: status, contractId: i.contractId || '' };
    });
  },
  setStatus: function (a, p) {
    p = p || {};
    if (scoped_(a.role)) throw new Error('Нет доступа к редактированию расчётов.');
    const next = String(p.status || '').trim();
    if (OP_STATUSES.indexOf(next) < 0) throw new Error('Недопустимый статус согласования.');
    return lock_(() => {
      const o = opsRows_(true).filter(x => x.id === String(p.id) && !x.deleted)[0];
      if (!o) throw new Error('Операция не найдена.');
      opsSheet_().getRange(o.row, SC.OPS.STATUS).setValue(next);
      Audit.log(a, 'Расчеты', o.row, 'статус операции', o.status, next);
      bumpData_();
      finSyncSheetFromOps_(o.ctr, o.obj, o.work);
      return { id: o.id, status: next };
    });
  },
  remove: function (a, p) {
    p = p || {};
    if (scoped_(a.role)) throw new Error('Нет доступа к редактированию расчётов.');
    return lock_(() => {
      const o = opsRows_(true).filter(x => x.id === String(p.id) && !x.deleted)[0];
      if (!o) throw new Error('Операция не найдена.');
      opsSheet_().getRange(o.row, SC.OPS.DELETED).setValue(now_() + ' · ' + a.label);
      Audit.log(a, 'Расчеты', o.row, 'удаление операции', o.type + ' ' + o.amount, '');
      finSyncSheetFromOps_(o.ctr, o.obj, o.work, true);
      bumpData_();
      return { id: o.id };
    });
  }
};

function finRenameOps_(oldCtr, newCtr) {
  const sh = DAL.ss().getSheetByName(OPS_SHEET);
  if (sh && sh.getLastRow() >= 2) {
    const rng = sh.getRange(2, 2, sh.getLastRow() - 1, 1);
    const vals = rng.getDisplayValues();
    let dirty = false;
    const out = vals.map(r => {
      if (norm_(r[0]) === norm_(oldCtr)) { dirty = true; return [guard_(newCtr)]; }
      return [r[0]];
    });
    if (dirty) rng.setNumberFormat('@').setValues(out);
  }
  const fs = DAL.ss().getSheetByName(CONFIG.SHEETS.FINANCE);
  if (!fs || !fs.getLastRow()) return;
  const fRng = fs.getRange(1, 1, fs.getLastRow(), 1);
  const fVals = fRng.getDisplayValues();
  let fDirty = false;
  const fOut = fVals.map(r => {
    const t = String(r[0]), p = t.split('—');
    if (p.length > 1 && norm_(p[0]) === norm_(oldCtr)) {
      fDirty = true;
      return [guard_(newCtr + ' —' + p.slice(1).join('—'))];
    }
    return [r[0]];
  });
  if (fDirty) fRng.setValues(fOut);
}

/**
 * Безопасный импорт операций из листа «Импорт_операций» (без захардкоженных реальных сумм в коде).
 * Колонки листа: Подрядчик | Объект | Вид работ | Тип | Дата | Сумма | Примечание
 */
function finImportFromSheet(replaceExisting) {
  return lock_(() => {
    const ui = SpreadsheetApp.getUi();
    const imp = DAL.sheet(CONFIG.SHEETS.FIN_IMPORT, ['Подрядчик', 'Объект', 'Вид работ', 'Тип', 'Дата', 'Сумма', 'Примечание']);
    if (imp.getLastRow() < 2) {
      ui.alert('Лист «' + CONFIG.SHEETS.FIN_IMPORT + '» пуст. Заполните строки (Подрядчик, Объект, Вид работ, Тип, Дата, Сумма, Примечание) и запустите снова.');
      return { added: 0 };
    }
    const rows = imp.getRange(2, 1, imp.getLastRow() - 1, 7).getValues();
    const sh = opsSheet_();
    const existing = opsRows_(true);
    let replaced = 0;

    if (replaceExisting) {
      const targetKeys = {};
      rows.forEach(r => {
        const ctr = clean_(r[0], 200), obj = clean_(r[1], 200), work = clean_(r[2], 200);
        const type = String(r[3] || '').trim();
        if (!ctr || OP_TYPES.indexOf(type) < 0) return;
        targetKeys[[norm_(ctr), norm_(obj), norm_(work)].join('|')] = 1;
      });
      const stamp = now_() + ' · заменено импортом';
      existing.forEach(o => {
        if (o.deleted) return;
        const k = [norm_(o.ctr), norm_(o.obj), norm_(o.work)].join('|');
        if (targetKeys[k]) {
          sh.getRange(o.row, SC.OPS.DELETED).setValue(stamp);
          o.deleted = true;
          replaced++;
        }
      });
    }

    const seen = {};
    existing.forEach(o => {
      if (!o.deleted) seen[[norm_(o.ctr), norm_(o.obj), norm_(o.work), o.type, o.date, r2_(o.amount)].join('|')] = 1;
    });
    const out = [], skipped = [];
    rows.forEach((r, idx) => {
      const ctr = clean_(r[0], 200), obj = clean_(r[1], 200), work = clean_(r[2], 200);
      const type = String(r[3] || '').trim(), dt = dateStr_(r[4]), amount = r2_(num_(r[5])), note = clean_(r[6], 300);
      const allowZero = type === 'Закрытие КС-2' && amount === 0;
      if (!ctr || OP_TYPES.indexOf(type) < 0 || (amount === 0 && !allowZero)) { skipped.push('стр.' + (idx + 2) + ': неполные данные'); return; }
      const sig = [norm_(ctr), norm_(obj), norm_(work), type, dt, amount].join('|');
      if (seen[sig]) { skipped.push('стр.' + (idx + 2) + ': дубликат'); return; }
      seen[sig] = 1;
      const cid = contractIdLookup_(ctr, obj, work);
      out.push([
        Utilities.getUuid().replace(/-/g, ''), guard_(ctr), guard_(obj), guard_(work),
        type, dt && ruOk_(dt) ? ruDate_(dt) : '', amount, guard_(note || 'импорт из листа'),
        'Импорт', '', guard_(cid || ''), 'Оплачен'
      ]);
    });
    if (out.length) {
      DAL.rows(sh, sh.getLastRow() + out.length);
      sh.getRange(sh.getLastRow() + 1, 1, out.length, SC.OPS.MAX).setValues(out);
    }
    if (out.length || replaced) {
      bumpData_();
      finSyncSheetFromOps_();
    }
    let unmatchedNote = '';
    try {
      const fs = DAL.ss().getSheetByName(CONFIG.SHEETS.FINANCE);
      if (fs && fs.getLastRow() >= 2) {
        const blocks = finParse_(fs.getRange(1, 1, fs.getLastRow(), Math.max(fs.getLastColumn(), SC.FIN.MAX)).getDisplayValues()).blocks;
        const unm = [];
        finApply_(blocks, unm);
        if (unm.length) unmatchedNote = '\nНе привязано к строкам «Расчетов»: ' + unm.length + ' (' + unm.slice(0, 5).map(u => u.ctr).join(', ') + ')';
      }
    } catch (e) { if (typeof Log !== 'undefined' && Log.act) Log.act(null, 'FIN_IMPORT_MATCH_ERROR', e.message); }
    ui.alert(
      (replaced ? 'Помечено заменёнными старых операций: ' + replaced + '\n' : '') +
      'Импортировано операций: ' + out.length +
      (skipped.length ? '\nПропущено: ' + skipped.length + '\n' + skipped.slice(0, 10).join('\n') : '') +
      unmatchedNote
    );
    return { added: out.length, replaced: replaced, skipped: skipped };
  });
}

function finImportReplaceFromSheet() {
  const ui = SpreadsheetApp.getUi();
  const ans = ui.alert(
    'Замена операций из «' + CONFIG.SHEETS.FIN_IMPORT + '»',
    'Старые операции для договоров из листа «' + CONFIG.SHEETS.FIN_IMPORT + '» будут помечены удалёнными (история сохранится), а вместо них загрузятся новые строки. Продолжить?',
    ui.ButtonSet.YES_NO
  );
  if (ans !== ui.Button.YES) return { cancelled: true };
  return finImportFromSheet(true);
}
