/** Port of scripts/procurement/calc.mjs — keep in sync. */

function computeTarget_(turnover3m, buffer) {
  if (buffer === undefined) buffer = 1.1;
  var t = Number(turnover3m) || 0;
  return t * buffer;
}

function computeOrderQty_(opts) {
  var buffer = opts.buffer !== undefined ? opts.buffer : 1.1;
  if ((Number(opts.inTransit) || 0) > 0) return 0;
  var target = computeTarget_(opts.turnover3m, buffer);
  // минусы остатка не раздувают заказ
  var avail = Math.max(0, Number(opts.available) || 0);
  return Math.max(0, target - avail);
}

function computeOrderByDate_(opts) {
  if (!(Number(opts.orderQty) > 0)) return null;
  var monthly = Number(opts.monthlyAvg) || 0;
  if (monthly <= 0) return null;
  var today = opts.today || new Date();
  var perDay = monthly / 30;
  var daysCover = (Number(opts.available) || 0) / perDay;
  var lead = Number(opts.leadTimeDays) || 0;
  var ms = today.getTime() + (daysCover - lead) * 86400000;
  var d = new Date(ms);
  d.setHours(0, 0, 0, 0);
  return d;
}

function buildSupplierOrderRows_(rows) {
  return rows
    .filter(function (r) {
      return (Number(r.orderQty) || 0) > 0 && String(r.supplier || '').trim();
    })
    .slice()
    .sort(function (a, b) {
      var s = String(a.supplier).localeCompare(String(b.supplier), 'ru');
      if (s !== 0) return s;
      var ta = a.orderByDate ? a.orderByDate.getTime() : Infinity;
      var tb = b.orderByDate ? b.orderByDate.getTime() : Infinity;
      if (ta !== tb) return ta - tb;
      return String(a.name).localeCompare(String(b.name), 'ru');
    });
}

function startOfLocalDay_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function mondayOfWeek_(d) {
  var day = startOfLocalDay_(d);
  var sinceMon = (day.getDay() + 6) % 7;
  return new Date(day.getFullYear(), day.getMonth(), day.getDate() - sinceMon);
}

/** red = эта неделя или раньше; yellow = следующая неделя; иначе null */
function orderByDateUrgency_(orderByDate, today) {
  if (!(orderByDate instanceof Date) || isNaN(orderByDate.getTime())) return null;
  if (!today) today = new Date();
  var d = startOfLocalDay_(orderByDate);
  var thisMon = mondayOfWeek_(today);
  var thisSun = new Date(thisMon.getFullYear(), thisMon.getMonth(), thisMon.getDate() + 6);
  var nextMon = new Date(thisMon.getFullYear(), thisMon.getMonth(), thisMon.getDate() + 7);
  var nextSun = new Date(thisMon.getFullYear(), thisMon.getMonth(), thisMon.getDate() + 13);
  if (d.getTime() <= thisSun.getTime()) return 'red';
  if (d.getTime() >= nextMon.getTime() && d.getTime() <= nextSun.getTime()) return 'yellow';
  return null;
}

function sheetIsProtected_(name) {
  var n = String(name || '').trim().toLowerCase();
  if (!n) return false;
  var list = PROC_CONFIG.PROTECTED_SHEETS || [];
  for (var i = 0; i < list.length; i++) {
    if (String(list[i] || '').trim().toLowerCase() === n) return true;
  }
  return false;
}

/** clear только для рабочих листов скрипта; защищённые — никогда. */
function sheetClearWritable_(sh) {
  if (!sh) return;
  var name = sh.getName();
  if (sheetIsProtected_(name)) {
    throw new Error('Запрещено очищать защищённый лист «' + name + '»');
  }
  sh.clear();
}

/**
 * Создаёт недостающие рабочие листы. Никогда не удаляет листы
 * и не трогает PROTECTED_SHEETS (в т.ч. «План закупки наборы»).
 */
function ensureSheets_() {
  var ss = SpreadsheetApp.getActive();
  [
    PROC_CONFIG.SHEETS.SOSTAV,
    PROC_CONFIG.SHEETS.ZAKUPKA,
    PROC_CONFIG.SHEETS.ORDERS,
    PROC_CONFIG.SHEETS.MAP,
    PROC_CONFIG.SHEETS.EXCLUSIONS,
    PROC_CONFIG.SHEETS.SOSTAV_SETS,
  ].forEach(function (name) {
    if (sheetIsProtected_(name)) return; // на всякий случай не «создаём поверх»
    if (!ss.getSheetByName(name)) ss.insertSheet(name);
  });
  ensureExclusionsHeaders_();
}

function zakupkaWidth_() {
  return Number(PROC_CONFIG.ZAKUPKA_WIDTH) || 13;
}

function findHeaderCol_(headerRow, needles) {
  for (var c = 0; c < headerRow.length; c++) {
    var h = String(headerRow[c] || '')
      .trim()
      .toLowerCase();
    if (!h) continue;
    for (var i = 0; i < needles.length; i++) {
      if (h.indexOf(String(needles[i]).toLowerCase()) >= 0) return c;
    }
  }
  return -1;
}

/**
 * Читает «План продаж наборы»:
 * A артикул (pn_CLOZ…), B название, C согласованный СТМ для сборки.
 */
function readSalesPlanSets_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(PROC_CONFIG.SHEETS.SALES_PLAN_SETS);
  if (!sh) return [];
  var last = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), 3);
  if (last < 2) return [];
  var header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var colName = findHeaderCol_(header, ['название набора', 'название']);
  var colStm = findHeaderCol_(header, [
    'согласованный стм',
    'стм для сборки',
    'стм сборки',
  ]);
  if (colName < 0) colName = 1;
  if (colStm < 0) colStm = 2;
  var colArticle = 0;
  var data = sh.getRange(2, 1, last, lastCol).getValues();
  var rows = [];
  data.forEach(function (row) {
    var article = String(row[colArticle] || '').trim();
    var name = String(row[colName] || '').trim();
    var stmText = String(row[colStm] || '').trim();
    if (!article && !name) return;
    rows.push({
      article: article,
      name: name,
      stmText: stmText,
      setNum: extractGiftSetNumber_(article, name),
    });
  });
  return rows;
}

/** «№3 …» / pn_CLOZ_3 / pn_CLOZ → номер набора. */
function extractGiftSetNumber_(article, name) {
  var m = String(name || '').match(/№\s*(\d+)/);
  if (m) return String(m[1]);
  m = String(article || '').match(/pn[_-]?cloz[_-]?(\d+)/i);
  if (m) return String(m[1]);
  if (/^pn[_-]?cloz$/i.test(String(article || '').trim())) return '1';
  return '';
}

/**
 * «КМФ / Павловское» → [{key,label,…}, …] в порядке GIFT_SET_STMS.
 */
function parseAssemblyStms_(text) {
  var raw = String(text || '').toLowerCase();
  var out = [];
  var stms = PROC_CONFIG.GIFT_SET_STMS || [];
  stms.forEach(function (s) {
    var aliases = s.aliases || [s.key];
    for (var i = 0; i < aliases.length; i++) {
      var a = String(aliases[i] || '').toLowerCase();
      if (a && raw.indexOf(a) >= 0) {
        out.push(s);
        return;
      }
    }
  });
  return out;
}

/**
 * Подбирает техкарту в папке СТМ по номеру набора (исключая _ЗЯ).
 */
function matchGiftSetPlan_(planIndex, stm, setNum, setName) {
  if (!stm || !setNum) return null;
  var list = (planIndex && planIndex.byStmKey && planIndex.byStmKey[stm.key]) || [];
  if (!list.length) return null;

  var best = null;
  var bestScore = -1;
  var nameNorm = String(setName || '')
    .trim()
    .toLowerCase();

  list.forEach(function (p) {
    var score = scoreGiftSetPlanName_(p.name, setNum, stm.key);
    if (nameNorm && String(p.name || '').toLowerCase().indexOf(nameNorm) >= 0) {
      score += 3;
    }
    if (score > bestScore) {
      bestScore = score;
      best = p;
    }
  });
  return bestScore >= 0 ? best : null;
}

function scoreGiftSetPlanName_(planName, setNum, stmKey) {
  var name = String(planName || '').trim();
  if (!name) return -1;
  if (/_ЗЯ/i.test(name)) return -100;

  // «Набор №3_» в МС бывает с хвостовым «_» без суффикса
  var m = name.match(/^Набор\s*№\s*(\d+)(?:_(.*))?$/i);
  if (!m || String(m[1]) !== String(setNum)) return -1;
  var suffix = m[2] != null ? String(m[2]).trim() : '';

  if (stmKey === 'Павловское') {
    if (/^Павловское$/i.test(suffix)) return 10;
    return 2;
  }
  // КМФ: не Павловское; лучше _Космедфарм или без суффикса
  if (/^Павловское$/i.test(suffix)) return -50;
  if (/^Космедфарм$/i.test(suffix)) return 10;
  if (!suffix) return 9;
  return 5;
}

function writeSostavSetsHeaders_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV_SETS);
  sheetClearWritable_(sh);
  sh.getRange(1, 1, 1, 11).setValues([
    [
      'Артикул набора',
      'Название набора',
      'СТМ сборки',
      'Техкарта',
      'Код ГП',
      'Продукт (ГП)',
      'Комплектующая',
      'Код комплектующей',
      'Норма на 1 шт',
      'Остаток Павловское',
      'Остаток КМФ',
    ],
  ]);
  sh.setFrozenRows(1);
}

/**
 * Пишет «Состав наборы». A–F (набор/СТМ/техкарта/ГП) только в первой
 * строке блока набор+СТМ+техкарта+ГП; комплектующие G–I в каждой строке.
 * Dual-STM: два блока подряд с разным «СТМ сборки» (КМФ / Павловское).
 * Колонки J–K (остатки по складам) заполняет fillGiftSetWarehouseStock_.
 */
function writeSostavSets_(rows) {
  writeSostavSetsHeaders_();
  if (!rows || !rows.length) return;
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV_SETS);
  var values = [];
  var prevKey = null;
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var key = [
      r.article || '',
      r.stmLabel || '',
      r.planName || '',
      r.productCode || r.product || '',
    ].join('\0');
    var isFirst = key !== prevKey;
    prevKey = key;
    values.push([
      isFirst ? r.article || '' : '',
      isFirst ? r.setName || '' : '',
      isFirst ? r.stmLabel || '' : '',
      isFirst ? r.planName || '' : '',
      isFirst ? r.productCode || '' : '',
      isFirst ? r.product || '' : '',
      r.component || '',
      r.componentCode || '',
      r.norm,
      '', // Остаток Павловское — fillGiftSetWarehouseStock_
      '', // Остаток КМФ
    ]);
  }
  sh.getRange(2, 1, values.length, 11).setValues(values);
  sh.getRange(2, 1, values.length, 6).setVerticalAlignment('middle');
}

/** Гарантирует заголовки колонок остатков (если пользователь добавил вручную — ок). */
function ensureSostavSetsStockHeaders_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV_SETS);
  if (!sh) return null;
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var colPav = findHeaderCol_(header, ['остаток павловское']);
  var colKmf = findHeaderCol_(header, ['остаток кмф']);
  var nextCol = lastCol; // 1-based append pointer
  if (colPav < 0) {
    nextCol++;
    colPav = nextCol - 1;
    sh.getRange(1, nextCol).setValue('Остаток Павловское');
  }
  if (colKmf < 0) {
    nextCol++;
    colKmf = nextCol - 1;
    sh.getRange(1, nextCol).setValue('Остаток КМФ');
  }
  // перечитать шапку после возможного append
  lastCol = Math.max(sh.getLastColumn(), nextCol, colPav + 1, colKmf + 1);
  header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  colPav = findHeaderCol_(header, ['остаток павловское']);
  colKmf = findHeaderCol_(header, ['остаток кмф']);
  var colCode = findHeaderCol_(header, ['код комплектующей']);
  if (colCode < 0) colCode = (PROC_CONFIG.SOSTAV_SETS_COLS.CODE || 8) - 1;
  var colStm = findHeaderCol_(header, ['стм сборки', 'стм']);
  if (colStm < 0) colStm = (PROC_CONFIG.SOSTAV_SETS_COLS.STM || 3) - 1;
  return { sh: sh, colPav: colPav, colKmf: colKmf, colCode: colCode, colStm: colStm };
}

/**
 * Заполняет «Остаток Павловское» / «Остаток КМФ» по коду комплектующей (H)
 * и СТМ сборки строки: только нужный склад; free = stock − reserve.
 * @returns {{ filled: number, blanked: number, missingStores: string[] }}
 */
function fillGiftSetWarehouseStock_() {
  var cols = ensureSostavSetsStockHeaders_();
  if (!cols) return { filled: 0, blanked: 0, missingStores: ['лист отсутствует'] };
  var sh = cols.sh;
  var last = sh.getLastRow();
  if (last < 2) return { filled: 0, blanked: 0, missingStores: [] };

  var stockPack = msFetchGiftSetWarehouseFreeStock_();
  var pavMap = stockPack.byStmKey['Павловское'] || {};
  var kmfMap = stockPack.byStmKey['КМФ'] || {};

  var width = Math.max(sh.getLastColumn(), cols.colPav + 1, cols.colKmf + 1);
  var data = sh.getRange(2, 1, last, width).getValues();
  var filled = 0;
  var blanked = 0;
  var curStm = '';

  for (var i = 0; i < data.length; i++) {
    var stmCell = String(data[i][cols.colStm] || '').trim();
    if (stmCell) curStm = stmCell;
    var code = String(data[i][cols.colCode] || '').trim();
    var stms = parseAssemblyStms_(curStm);
    var wantPav = false;
    var wantKmf = false;
    stms.forEach(function (s) {
      if (s.key === 'Павловское') wantPav = true;
      if (s.key === 'КМФ') wantKmf = true;
    });
    // если СТМ не распознан — не трогаем остатки
    if (!wantPav && !wantKmf) continue;

    var pavVal = '';
    var kmfVal = '';
    if (wantPav) {
      pavVal = code && pavMap[code] != null ? Math.max(0, Number(pavMap[code]) || 0) : 0;
      filled++;
    } else {
      blanked++;
    }
    if (wantKmf) {
      kmfVal = code && kmfMap[code] != null ? Math.max(0, Number(kmfMap[code]) || 0) : 0;
      filled++;
    } else {
      blanked++;
    }
    data[i][cols.colPav] = pavVal;
    data[i][cols.colKmf] = kmfVal;
  }

  sh.getRange(2, 1, data.length, width).setValues(data);
  return {
    filled: filled,
    blanked: blanked,
    missingStores: stockPack.missingStores || [],
  };
}

function ensureExclusionsHeaders_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.EXCLUSIONS);
  if (sh.getLastRow() >= 1 && sh.getRange(1, 1).getValue()) return;
  sh.getRange(1, 1, 1, 3).setValues([['Тип', 'Значение', 'Комментарий']]);
  sh.getRange(2, 1, 5, 3).setValues([
    ['supplier', 'ЭВЕНТУС', 'больше не работаем'],
    ['name', 'фулфилмент', 'услуги фулфилмент'],
    ['name', 'fulfillment', 'услуги фулфилмент'],
    ['code', '', 'сюда коды, которые удалила с Закупки и не надо возвращать'],
    ['code', '', ''],
  ]);
}

/**
 * Исключения с листа: { codes:{}, names:[], suppliers:[] }
 * Тип: code | name | supplier (без учёта регистра для name/supplier)
 */
function loadExclusions_() {
  ensureExclusionsHeaders_();
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.EXCLUSIONS);
  var last = sh.getLastRow();
  var out = { codes: {}, names: [], suppliers: [] };
  if (last < 2) return out;
  var rows = sh.getRange(2, 1, last, 3).getValues();
  rows.forEach(function (r) {
    var typ = String(r[0] || '')
      .trim()
      .toLowerCase();
    var val = String(r[1] || '').trim();
    if (!typ || !val) return;
    if (typ === 'code') out.codes[val] = true;
    else if (typ === 'name') out.names.push(val.toLowerCase());
    else if (typ === 'supplier') out.suppliers.push(val.toLowerCase());
  });
  return out;
}

function addExclusionCode_(code, comment) {
  ensureExclusionsHeaders_();
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.EXCLUSIONS);
  sh.appendRow(['code', String(code), comment || 'удалено вручную']);
}

/**
 * Добавляет коды на «Исключения», если их ещё нет.
 * @returns {{ added: number, skipped: number }}
 */
function seedExclusionCodes_(codes, comment) {
  ensureExclusionsHeaders_();
  var existing = loadExclusions_().codes;
  var added = 0;
  var skipped = 0;
  (codes || []).forEach(function (c) {
    var code = String(c || '').trim();
    if (!code) return;
    if (existing[code]) {
      skipped++;
      return;
    }
    addExclusionCode_(code, comment || 'засеяно вручную');
    existing[code] = true;
    added++;
  });
  return { added: added, skipped: skipped };
}

/** Убирает с «Закупка» строки с кодами из исключений; сроки остальных не трогает. */
function removeExcludedFromZakupka_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var W = zakupkaWidth_();
  var ex = loadExclusions_();
  var data = sh.getRange(2, 1, last, W).getValues();
  var kept = [];
  var removed = 0;
  data.forEach(function (row) {
    var code = String(row[C.CODE - 1] || '').trim();
    if (code && ex.codes[code]) {
      removed++;
      return;
    }
    kept.push(row);
  });
  writeZakupkaHeaders_();
  if (kept.length) {
    sh.getRange(2, 1, kept.length, W).setValues(kept);
  }
  return removed;
}

function msHrefIsService_(href) {
  return href && String(href).indexOf('/entity/service/') >= 0;
}

function matchesAnySubstring_(text, list) {
  var t = String(text || '').toLowerCase();
  if (!t) return false;
  for (var i = 0; i < list.length; i++) {
    if (list[i] && t.indexOf(list[i]) >= 0) return true;
  }
  return false;
}

/**
 * true = не брать в Закупку.
 * gpCodes — коды, которые являются готовой продукцией хотя бы одной техкарты.
 */
function shouldSkipForZakupka_(opts) {
  var code = opts.code || '';
  var name = opts.name || '';
  var supplier = opts.supplier || '';
  var href = opts.href || '';
  var gpCodes = opts.gpCodes || {};
  var ex = opts.exclusions || { codes: {}, names: [], suppliers: [] };

  if (!code) return true;
  if (gpCodes[code]) return true;
  if (ex.codes[code]) return true;
  if (msHrefIsService_(href)) return true;
  if (matchesAnySubstring_(name, PROC_CONFIG.NAME_SKIP || [])) return true;
  if (matchesAnySubstring_(name, ex.names)) return true;
  if (matchesAnySubstring_(supplier, PROC_CONFIG.SUPPLIER_SKIP || [])) return true;
  if (matchesAnySubstring_(supplier, ex.suppliers)) return true;
  return false;
}

function writeSostavHeaders_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV);
  sheetClearWritable_(sh);
  sh.getRange(1, 1, 1, 8).setValues([
    [
      'Техкарта',
      'СТМ',
      'Канал',
      'Продукт (ГП)',
      'Код ГП',
      'Комплектующая',
      'Код комплектующей',
      'Норма на 1 шт',
    ],
  ]);
}

/**
 * Пишет «Состав»: A–E (техкарта/СТМ/канал/ГП/код) только в первой строке
 * блока техкарта+ГП; дальше пусто, комплектующие F–H в каждой строке.
 */
function writeSostav_(rows) {
  writeSostavHeaders_();
  if (!rows.length) return;
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV);
  var values = [];
  var prevKey = null;
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var key = String(r.planName || '') + '\0' + String(r.productCode || r.product || '');
    var isFirst = key !== prevKey;
    prevKey = key;
    values.push([
      isFirst ? r.planName || '' : '',
      isFirst ? r.stm || '' : '',
      isFirst ? r.channel || '' : '',
      isFirst ? r.product || '' : '',
      isFirst ? r.productCode || '' : '',
      r.component || '',
      r.componentCode || '',
      r.norm,
    ]);
  }
  sh.getRange(2, 1, values.length, 8).setValues(values);
  // вертикальное выравнивание у «шапки» блока — как на Лист1
  sh.getRange(2, 1, values.length, 5).setVerticalAlignment('middle');
}

function readManualZakupkaByCode_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  var map = {};
  if (last < 2) return map;
  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var W = zakupkaWidth_();
  var data = sh.getRange(2, 1, last, W).getValues();
  data.forEach(function (row) {
    var code = String(row[C.CODE - 1] || '').trim();
    if (!code) return;
    map[code] = {
      supplier: row[C.SUPPLIER - 1] || '',
      enoughUntil: row[C.ENOUGH_UNTIL - 1] || '',
      leadDays: row[C.LEAD_DAYS - 1] || '',
    };
  });
  return map;
}

function writeZakupkaHeaders_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  sheetClearWritable_(sh);
  sh.getRange(1, 1, 1, zakupkaWidth_()).setValues([
    [
      'Поставщик',
      'Комплектующая',
      'Код',
      'СТМ / продукты',
      'Расход 3 мес',
      'Средний/мес',
      'Доступно',
      'Хватит до',
      'Ожидание',
      'Цель (3м+10%)',
      'К заказу',
      'Срок, дн',
      'Заказать не позже',
    ],
  ]);
}

function upsertZakupka_(components) {
  var manual = readManualZakupkaByCode_();
  writeZakupkaHeaders_();
  var today = new Date();
  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var values = components.map(function (c) {
    var m = manual[c.code] || { supplier: '', enoughUntil: '', leadDays: '' };
    // поставщик из МС (карточка); «Хватит до» и срок — только ручные
    var supplier = c.supplier || m.supplier || '';
    var monthly = (Number(c.turnover3m) || 0) / 3;
    var target = computeTarget_(c.turnover3m, PROC_CONFIG.BUFFER);
    var orderQty = computeOrderQty_({
      turnover3m: c.turnover3m,
      available: c.available,
      inTransit: c.inTransit,
      buffer: PROC_CONFIG.BUFFER,
    });
    var orderBy = computeOrderByDate_({
      available: Math.max(0, Number(c.available) || 0),
      monthlyAvg: monthly,
      leadTimeDays: m.leadDays,
      orderQty: orderQty,
      today: today,
    });
    var row = [];
    row[C.SUPPLIER - 1] = supplier;
    row[C.COMPONENT - 1] = c.name;
    row[C.CODE - 1] = c.code;
    row[C.STM_PRODUCTS - 1] = c.stmProducts;
    row[C.TURNOVER_3M - 1] = c.turnover3m;
    row[C.MONTHLY - 1] = monthly;
    row[C.AVAILABLE - 1] = c.available;
    row[C.ENOUGH_UNTIL - 1] = m.enoughUntil; // не затираем
    row[C.IN_TRANSIT - 1] = c.inTransit;
    row[C.TARGET - 1] = target;
    row[C.ORDER_QTY - 1] = orderQty;
    row[C.LEAD_DAYS - 1] = m.leadDays;
    row[C.ORDER_BY - 1] = orderBy;
    return row;
  });
  values.sort(function (a, b) {
    var s = String(a[0]).localeCompare(String(b[0]), 'ru');
    if (s !== 0) return s;
    return String(a[1]).localeCompare(String(b[1]), 'ru');
  });
  if (values.length) {
    SpreadsheetApp.getActive()
      .getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA)
      .getRange(2, 1, values.length, zakupkaWidth_())
      .setValues(values);
  }
}

/** Ручные комментарии с «Заказы» по коду (колонка H) — чтобы не стереть при пересборке. */
function readOrdersCommentsByCode_() {
  var osh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ORDERS);
  var map = {};
  if (!osh) return map;
  var last = osh.getLastRow();
  if (last < 2) return map;
  var OC = PROC_CONFIG.ORDERS_COLS;
  var cols = Math.max(osh.getLastColumn(), OC.COMMENT || 8);
  var data = osh.getRange(2, 1, last, cols).getValues();
  data.forEach(function (row) {
    var code = String(row[OC.CODE - 1] || '').trim();
    if (!code) return;
    var comment = row[(OC.COMMENT || 8) - 1];
    if (comment === '' || comment === null || comment === undefined) return;
    map[code] = comment;
  });
  return map;
}

function rebuildOrdersFromZakupka_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var rows = [];
  if (last >= 2) {
    var data = sh.getRange(2, 1, last, zakupkaWidth_()).getValues();
    data.forEach(function (row) {
      var orderBy = row[C.ORDER_BY - 1];
      rows.push({
        supplier: row[C.SUPPLIER - 1],
        name: row[C.COMPONENT - 1],
        code: row[C.CODE - 1],
        orderQty: row[C.ORDER_QTY - 1],
        stmProducts: row[C.STM_PRODUCTS - 1],
        orderByDate: orderBy instanceof Date ? orderBy : null,
        leadTimeDays: row[C.LEAD_DAYS - 1],
      });
    });
  }
  var comments = readOrdersCommentsByCode_();
  var out = buildSupplierOrderRows_(rows);
  var osh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ORDERS);
  sheetClearWritable_(osh);
  osh.getRange(1, 1, 1, 8).setValues([
    [
      'Поставщик',
      'Комплектующая',
      'Код',
      'К заказу',
      'СТМ / продукты',
      'Заказать не позже',
      'Срок, дн',
      'Комментарий',
    ],
  ]);
  if (!out.length) return;
  var values = out.map(function (r) {
    var code = String(r.code || '').trim();
    return [
      r.supplier,
      r.name,
      r.code,
      r.orderQty,
      r.stmProducts,
      r.orderByDate,
      r.leadTimeDays,
      comments[code] != null ? comments[code] : '',
    ];
  });
  osh.getRange(2, 1, values.length, 8).setValues(values);
  applyOrderByDateColors_(osh, out);
}

/** Красит только колонку «Заказать не позже» (F). */
function applyOrderByDateColors_(osh, rows) {
  var col = PROC_CONFIG.ORDERS_COLS.ORDER_BY;
  var colors = PROC_CONFIG.ORDER_BY_COLORS || {};
  var today = new Date();
  var bgs = rows.map(function (r) {
    var u = orderByDateUrgency_(r.orderByDate, today);
    if (u === 'red') return [colors.red || '#F4C7C3'];
    if (u === 'yellow') return [colors.yellow || '#FFE599'];
    return [null];
  });
  // getRange(row, column, numRows, numColumns)
  osh.getRange(2, col, rows.length, 1).setBackgrounds(bgs);
}

function ensureMapHeaders_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.MAP);
  if (sh.getLastRow() >= 1 && sh.getRange(1, 1).getValue()) return;
  sh.getRange(1, 1, 1, 3).setValues([['Подстрока в имени техкарты', 'СТМ', 'Канал']]);
  sh.getRange(2, 1, 4, 3).setValues([
    ['ЗЯ', '', 'Золотое яблоко'],
    ['подар', '', 'Подарочные наборы'],
    ['МП', '', 'Маркетплейсы'],
    ['WB', '', 'Маркетплейсы'],
  ]);
}

function mapPlanMeta_(planName) {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.MAP);
  var last = sh.getLastRow();
  if (last < 2) return { stm: '', channel: '' };
  var data = sh.getRange(2, 1, last, 3).getValues();
  var name = String(planName || '').toLowerCase();
  for (var i = 0; i < data.length; i++) {
    var needle = String(data[i][0] || '').trim().toLowerCase();
    if (!needle) continue;
    if (name.indexOf(needle) >= 0) {
      return {
        stm: String(data[i][1] || '').trim(),
        channel: String(data[i][2] || '').trim(),
      };
    }
  }
  return { stm: '', channel: '' };
}

/** Верхняя папка техкарты из pathName («1 Космедфарм/Гели…» → «1 Космедфарм»). */
function msPlanTopFolder_(pathName) {
  var path = String(pathName || '').trim();
  if (!path) return '';
  var slash = path.indexOf('/');
  return slash >= 0 ? path.slice(0, slash).trim() : path;
}

/** Корневые папки не-СТМ: Золотое яблоко, Креатив Пак. */
function msShouldSkipPlanFolder_(pathName) {
  var top = msPlanTopFolder_(pathName).toLowerCase();
  if (!top) return false;
  var skip = PROC_CONFIG.PLAN_FOLDER_SKIP || [];
  for (var i = 0; i < skip.length; i++) {
    if (top === String(skip[i] || '').toLowerCase()) return true;
  }
  return false;
}

/**
 * СТМ = верхняя папка техкарты в МС; канал — из «Справочник».
 * Если pathName пуст — stm из справочника (fallback).
 */
function resolvePlanMeta_(plan) {
  var mapped = mapPlanMeta_(plan && plan.name);
  var stmFromFolder = msPlanTopFolder_(plan && plan.pathName);
  return {
    stm: stmFromFolder || mapped.stm || '',
    channel: mapped.channel || '',
  };
}
