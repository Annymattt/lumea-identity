function onOpen() {
  ensureSheets_();
  SpreadsheetApp.getUi()
    .createMenu('МойСклад')
    .addItem('Обновить закупки', 'updateProcurement')
    .addItem('Остатки и заказы (быстро)', 'updateStockAndOrders')
    .addItem('Только обороты (быстро)', 'updateTurnoverOnly')
    .addItem('Обновить поставщиков', 'updateSuppliersOnly')
    .addItem('Состав подарочных наборов', 'updateGiftSetComponents')
    .addItem('Остатки наборов по складам', 'updateGiftSetWarehouseStock')
    .addItem('Заполнить строку по коду…', 'fillZakupkaRowPrompt')
    .addItem('Код в исключения…', 'addExclusionCodePrompt')
    .addItem('Засеять исключения и убрать с Закупки', 'seedExclusionsAndCleanZakupka')
    .addItem('Диагностика оборотов', 'debugTurnover')
    .addToUi();
}

/**
 * Читает «План продаж наборы» → тянет техкарты ПН из МС по СТМ сборки
 * (КМФ / Павловское) → пишет комплектующие на «Состав наборы»
 * (по одной строке на комплектующую; dual-STM → два блока с меткой СТМ).
 */
function updateGiftSetComponents() {
  ensureSheets_();
  var sets = readSalesPlanSets_();
  if (!sets.length) {
    SpreadsheetApp.getUi().alert(
      'Лист «' +
        PROC_CONFIG.SHEETS.SALES_PLAN_SETS +
        '» пуст или не найдены колонки «Название набора» / «Согласованный СТМ».'
    );
    return;
  }

  var planIndex = msFetchGiftSetPlanIndex_();
  var neededIds = {};
  var jobs = [];
  var missing = [];

  sets.forEach(function (setRow) {
    var stms = parseAssemblyStms_(setRow.stmText);
    if (!stms.length) {
      missing.push(setRow.article + ' / ' + setRow.name + ' — нет СТМ в колонке сборки');
      return;
    }
    stms.forEach(function (stm) {
      var plan = matchGiftSetPlan_(planIndex, stm, setRow.setNum, setRow.name);
      if (!plan) {
        missing.push(
          setRow.article +
            ' / ' +
            setRow.name +
            ' @ ' +
            stm.label +
            ' — техкарта не найдена'
        );
        return;
      }
      neededIds[plan.id] = true;
      jobs.push({ setRow: setRow, stm: stm, planId: plan.id, planName: plan.name });
    });
  });

  var detailed = msFetchProcessingPlansByIds_(Object.keys(neededIds));
  var byId = {};
  detailed.forEach(function (p) {
    byId[p.id] = p;
  });

  var cache = {};
  var outRows = [];
  jobs.forEach(function (job) {
    var plan = byId[job.planId];
    if (!plan) return;
    var products = plan.products || [];
    if (!products.length) {
      // техкарта без ГП — всё равно выгрузим материалы один раз
      products = [{ assortment: { name: '', code: '' }, quantity: 1 }];
    }
    products.forEach(function (prodPos) {
      var prod = msAssortmentFromPos_(prodPos, cache);
      (plan.materials || []).forEach(function (matPos) {
        var mat = msAssortmentFromPos_(matPos, cache);
        outRows.push({
          article: job.setRow.article,
          setName: job.setRow.name,
          stmLabel: job.stm.label,
          planName: plan.name || job.planName || '',
          product: prod.name,
          productCode: prod.code,
          component: mat.name,
          componentCode: mat.code,
          norm: Number(matPos.quantity) || 0,
        });
      });
    });
  });

  writeSostavSets_(outRows);
  var stockStats = fillGiftSetWarehouseStock_();
  var msg =
    'Наборы: ' +
    sets.length +
    ', строк комплектующих: ' +
    outRows.length +
    ' → лист «' +
    PROC_CONFIG.SHEETS.SOSTAV_SETS +
    '».';
  if (stockStats && stockStats.missingStores && stockStats.missingStores.length) {
    msg +=
      '\nСклады не найдены в МС: ' + stockStats.missingStores.join(', ');
  }
  if (missing.length) {
    msg +=
      '\n\nНе сопоставлено (' +
      missing.length +
      '):\n' +
      missing.slice(0, 12).join('\n');
    if (missing.length > 12) msg += '\n…';
  }
  SpreadsheetApp.getUi().alert(msg);
}

/**
 * Только остатки на «Состав наборы»:
 * «Остаток Павловское» / «Остаток КМФ» по коду комплектующей и СТМ сборки.
 * Free stock = stock − reserve со складов МС «Павловское» и «Космедфарм».
 */
function updateGiftSetWarehouseStock() {
  ensureSheets_();
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV_SETS);
  if (!sh || sh.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert(
      'Лист «' +
        PROC_CONFIG.SHEETS.SOSTAV_SETS +
        '» пуст — сначала «Состав подарочных наборов».'
    );
    return;
  }
  var stats = fillGiftSetWarehouseStock_();
  var msg =
    'Остатки по складам обновлены на «' +
    PROC_CONFIG.SHEETS.SOSTAV_SETS +
    '».\nЯчеек с остатком: ' +
    stats.filled +
    ', очищено (чужой СТМ): ' +
    stats.blanked +
    '.';
  if (stats.missingStores && stats.missingStores.length) {
    msg += '\nСклады не найдены в МС: ' + stats.missingStores.join(', ');
  }
  SpreadsheetApp.getUi().alert(msg);
}

/**
 * Коды из PROC_CONFIG.EXCLUSION_SEED_CODES → «Исключения»,
 * затем убрать их с «Закупка» и пересобрать «Заказы».
 */
function seedExclusionsAndCleanZakupka() {
  ensureSheets_();
  var codes = PROC_CONFIG.EXCLUSION_SEED_CODES || [];
  var seed = seedExclusionCodes_(codes, 'удалено с Закупки');
  var removed = removeExcludedFromZakupka_();
  rebuildOrdersFromZakupka_();
  SpreadsheetApp.getUi().alert(
    'Исключения: добавлено ' +
      seed.added +
      ', уже были ' +
      seed.skipped +
      '.\nС «Закупки» убрано строк: ' +
      removed +
      '.\nЛист «Заказы» пересобран.'
  );
}

/** Создать служебные листы (в т.ч. Исключения), если их ещё нет. */
function setupSheets() {
  ensureSheets_();
  SpreadsheetApp.getUi().alert('Листы готовы, включая «Исключения».');
}

function formatMsMoment_(d) {
  function p(n) {
    return (n < 10 ? '0' : '') + n;
  }
  return (
    d.getFullYear() +
    '-' +
    p(d.getMonth() + 1) +
    '-' +
    p(d.getDate()) +
    ' 00:00:00'
  );
}

function formatMsMomentEnd_(d) {
  function p(n) {
    return (n < 10 ? '0' : '') + n;
  }
  return (
    d.getFullYear() +
    '-' +
    p(d.getMonth() + 1) +
    '-' +
    p(d.getDate()) +
    ' 23:59:59'
  );
}

function lookupTurnover_(turnoverMaps, code, name, id) {
  if (id && turnoverMaps.byId && turnoverMaps.byId[id] != null) {
    return turnoverMaps.byId[id];
  }
  if (code && turnoverMaps.byCode[code] != null) {
    return turnoverMaps.byCode[code];
  }
  if (name) {
    var key = String(name).trim().toLowerCase();
    if (turnoverMaps.byName[key] != null) return turnoverMaps.byName[key];
  }
  return 0;
}

function fetchTurnoverForUpdate_(writeDebug) {
  var end = new Date();
  var start = new Date(end.getTime() - PROC_CONFIG.TURNOVER_DAYS * 86400000);
  var from = formatMsMoment_(start);
  var to = formatMsMomentEnd_(end);
  if (writeDebug) {
    var sample = msGet_('/report/turnover/all', {
      momentFrom: from,
      momentTo: to,
      limit: 30,
      offset: 0,
    });
    writeTurnoverDebugSheet_(from, to, sample);
  }
  return msFetchTurnoverMaps_(from, to);
}

function updateProcurement() {
  ensureSheets_();
  ensureMapHeaders_();

  var cache = {};
  var plans = msFetchProcessingPlansDetailed_();
  var sostavRows = [];
  var componentAgg = {};
  var gpCodes = {}; // готовая продукция техкарт — не в Закупку
  var exclusions = loadExclusions_();

  plans.forEach(function (plan) {
    if (msShouldSkipPlanFolder_(plan.pathName)) return;
    var meta = resolvePlanMeta_(plan);
    plan.products.forEach(function (prodPos) {
      var prod = msAssortmentFromPos_(prodPos, cache);
      if (prod.code) gpCodes[prod.code] = true;
      plan.materials.forEach(function (matPos) {
        var mat = msAssortmentFromPos_(matPos, cache);
        var norm = Number(matPos.quantity) || 0;
        var matHref =
          matPos.assortment && matPos.assortment.meta
            ? matPos.assortment.meta.href
            : '';
        var matId = msIdFromHref_(matHref);
        sostavRows.push({
          planName: plan.name,
          stm: meta.stm,
          channel: meta.channel,
          product: prod.name,
          productCode: prod.code,
          component: mat.name,
          componentCode: mat.code,
          norm: norm,
        });
        if (!mat.code) return;
        if (!componentAgg[mat.code]) {
          componentAgg[mat.code] = {
            name: mat.name,
            id: matId,
            href: matHref,
            labels: {},
          };
        } else if (!componentAgg[mat.code].id && matId) {
          componentAgg[mat.code].id = matId;
          if (matHref) componentAgg[mat.code].href = matHref;
        }
        var label = [meta.stm || plan.name, prod.name || prod.code]
          .filter(Boolean)
          .join(': ');
        if (label) componentAgg[mat.code].labels[label] = true;
      });
    });
  });

  writeSostav_(sostavRows);

  var stock = msFetchStockByCode_();
  var turnoverMaps = fetchTurnoverForUpdate_(false);

  var skipped = 0;
  var pendingCodes = [];
  Object.keys(componentAgg).forEach(function (code) {
    var name = componentAgg[code].name;
    // без поставщика: отсекаем ГП / услуги / имя / код из исключений
    if (
      shouldSkipForZakupka_({
        code: code,
        name: name,
        supplier: '',
        href: componentAgg[code].href,
        gpCodes: gpCodes,
        exclusions: exclusions,
      })
    ) {
      skipped++;
      return;
    }
    pendingCodes.push(code);
  });

  var suppliers = msFetchSuppliersForCodes_(pendingCodes);
  var components = [];
  pendingCodes.forEach(function (code) {
    var name = componentAgg[code].name;
    var supplier = suppliers[code] || '';
    if (
      shouldSkipForZakupka_({
        code: code,
        name: name,
        supplier: supplier,
        href: componentAgg[code].href,
        gpCodes: gpCodes,
        exclusions: exclusions,
      })
    ) {
      skipped++;
      return;
    }
    var s = stock[code] || { available: 0, inTransit: 0 };
    var id = componentAgg[code].id;
    components.push({
      code: code,
      name: name,
      supplier: supplier,
      stmProducts: Object.keys(componentAgg[code].labels).join('; '),
      turnover3m: lookupTurnover_(turnoverMaps, code, name, id),
      available: s.available || 0,
      inTransit: s.inTransit || 0,
    });
  });

  upsertZakupka_(components);
  rebuildOrdersFromZakupka_();
  var st = turnoverMaps.stats;
  SpreadsheetApp.getActive().toast(
    'Закупки: ' +
      components.length +
      ' комплектующих (пропущено ' +
      skipped +
      '). Обороты с расходом: ' +
      st.withOutcome,
    'МойСклад',
    10
  );
}

function addExclusionCodePrompt() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt(
    'В исключения',
    'Код, который не возвращать на «Закупка» при обновлении:',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var code = String(res.getResponseText() || '').trim();
  if (!code) {
    ui.alert('Код пустой');
    return;
  }
  addExclusionCode_(code, 'добавлено вручную');
  ui.alert('Код ' + code + ' добавлен на лист «Исключения».');
}

/**
 * Быстро: остатки (доступно/ожидание) + обороты → пересчёт к заказу → «Заказы».
 * Без техкарт и поставщиков — укладывается в лимит 6 мин.
 * «Хватит до», срок (дн) и комментарии на заказах не трогает.
 */
function updateStockAndOrders() {
  ensureSheets_();
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  if (last < 2) {
    SpreadsheetApp.getUi().alert('Лист «Закупка» пуст — сначала «Обновить закупки».');
    return;
  }

  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var W = zakupkaWidth_();
  var data = sh.getRange(2, 1, last, W).getValues();
  var stock = msFetchStockByCode_();
  var turnoverMaps = fetchTurnoverForUpdate_(false);
  var today = new Date();
  var matched = 0;

  for (var i = 0; i < data.length; i++) {
    var code = String(data[i][C.CODE - 1] || '').trim();
    var name = String(data[i][C.COMPONENT - 1] || '').trim();
    var s = stock[code] || { available: 0, inTransit: 0 };
    var available = s.available || 0;
    var inTransit = s.inTransit || 0;
    var turnover = lookupTurnover_(turnoverMaps, code, name, '');
    if (turnover > 0) matched++;
    var leadDays = data[i][C.LEAD_DAYS - 1];
    var monthly = turnover / 3;
    var target = computeTarget_(turnover, PROC_CONFIG.BUFFER);
    var orderQty = computeOrderQty_({
      turnover3m: turnover,
      available: available,
      inTransit: inTransit,
      buffer: PROC_CONFIG.BUFFER,
    });
    var orderBy = computeOrderByDate_({
      available: Math.max(0, available),
      monthlyAvg: monthly,
      leadTimeDays: leadDays,
      orderQty: orderQty,
      today: today,
    });
    data[i][C.AVAILABLE - 1] = available;
    data[i][C.IN_TRANSIT - 1] = inTransit;
    data[i][C.TURNOVER_3M - 1] = turnover;
    data[i][C.MONTHLY - 1] = monthly;
    data[i][C.TARGET - 1] = target;
    data[i][C.ORDER_QTY - 1] = orderQty;
    data[i][C.ORDER_BY - 1] = orderBy;
    // C.ENOUGH_UNTIL (H «Хватит до») не трогаем
  }

  sh.getRange(2, 1, data.length, W).setValues(data);
  rebuildOrdersFromZakupka_();
  var st = turnoverMaps.stats;
  SpreadsheetApp.getUi().alert(
    'Остатки и заказы обновлены.\n' +
      'Обороты API: ' +
      st.rows +
      ' (с расходом ' +
      st.withOutcome +
      ')\nСовпало оборотов с Закупка: ' +
      matched
  );
}

/**
 * Быстро: только расход/цель/к заказу (остатки не трогает).
 * «Хватит до» и срок (дн) не трогает.
 */
function updateTurnoverOnly() {
  ensureSheets_();
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  if (last < 2) {
    SpreadsheetApp.getUi().alert('Лист «Закупка» пуст — сначала «Обновить закупки».');
    return;
  }

  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var W = zakupkaWidth_();
  var data = sh.getRange(2, 1, last, W).getValues();
  var turnoverMaps = fetchTurnoverForUpdate_(false);
  var today = new Date();
  var matched = 0;

  for (var i = 0; i < data.length; i++) {
    var code = String(data[i][C.CODE - 1] || '').trim();
    var name = String(data[i][C.COMPONENT - 1] || '').trim();
    var turnover = lookupTurnover_(turnoverMaps, code, name, '');
    if (turnover > 0) matched++;
    var available = Number(data[i][C.AVAILABLE - 1]) || 0;
    var inTransit = Number(data[i][C.IN_TRANSIT - 1]) || 0;
    var leadDays = data[i][C.LEAD_DAYS - 1];
    var monthly = turnover / 3;
    var target = computeTarget_(turnover, PROC_CONFIG.BUFFER);
    var orderQty = computeOrderQty_({
      turnover3m: turnover,
      available: available,
      inTransit: inTransit,
      buffer: PROC_CONFIG.BUFFER,
    });
    var orderBy = computeOrderByDate_({
      available: Math.max(0, available),
      monthlyAvg: monthly,
      leadTimeDays: leadDays,
      orderQty: orderQty,
      today: today,
    });
    data[i][C.TURNOVER_3M - 1] = turnover;
    data[i][C.MONTHLY - 1] = monthly;
    data[i][C.TARGET - 1] = target;
    data[i][C.ORDER_QTY - 1] = orderQty;
    data[i][C.ORDER_BY - 1] = orderBy;
  }

  sh.getRange(2, 1, data.length, W).setValues(data);
  rebuildOrdersFromZakupka_();
  var st = turnoverMaps.stats;
  SpreadsheetApp.getUi().alert(
    'Обороты обновлены.\n' +
      'Строк API: ' +
      st.rows +
      '\nС расходом >0: ' +
      st.withOutcome +
      '\nКодов в карте: ' +
      st.codes +
      '\nСовпало с Закупка: ' +
      matched
  );
}

/** Диалог: заполнить расчётные колонки для одного кода (H «Хватит до» и срок не трогает). */
function fillZakupkaRowPrompt() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt(
    'Заполнить строку Закупка',
    'Введите код комплектующей (например 408586332):',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var code = String(res.getResponseText() || '').trim();
  if (!code) {
    ui.alert('Код пустой');
    return;
  }
  fillZakupkaRowByCode_(code);
}

/**
 * Заполняет на «Закупка» для кода расчётные поля.
 * Не затирает: поставщик/название/код, H «Хватит до», срок.
 */
function fillZakupkaRowByCode_(code) {
  ensureSheets_();
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  if (last < 2) throw new Error('Лист «Закупка» пуст');

  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var W = zakupkaWidth_();
  var data = sh.getRange(2, 1, last, W).getValues();
  var rowIdx = -1;
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][C.CODE - 1] || '').trim() === String(code)) {
      rowIdx = i;
      break;
    }
  }
  if (rowIdx < 0) {
    SpreadsheetApp.getUi().alert('Код ' + code + ' на листе «Закупка» не найден');
    return;
  }

  var stockMap = msFetchStockByCode_();
  var turnoverMaps = fetchTurnoverForUpdate_(false);
  var name = String(data[rowIdx][C.COMPONENT - 1] || '').trim();
  var stmProducts = collectStmProductsForCode_(code);
  var stock = stockMap[code] || { available: 0, inTransit: 0 };
  var turnover = lookupTurnover_(turnoverMaps, code, name, '');
  var monthly = turnover / 3;
  var target = computeTarget_(turnover, PROC_CONFIG.BUFFER);
  var leadDays = data[rowIdx][C.LEAD_DAYS - 1];
  var orderQty = computeOrderQty_({
    turnover3m: turnover,
    available: stock.available,
    inTransit: stock.inTransit,
    buffer: PROC_CONFIG.BUFFER,
  });
  var orderBy = computeOrderByDate_({
    available: Math.max(0, Number(stock.available) || 0),
    monthlyAvg: monthly,
    leadTimeDays: leadDays,
    orderQty: orderQty,
    today: new Date(),
  });

  data[rowIdx][C.STM_PRODUCTS - 1] = stmProducts;
  data[rowIdx][C.TURNOVER_3M - 1] = turnover;
  data[rowIdx][C.MONTHLY - 1] = monthly;
  data[rowIdx][C.AVAILABLE - 1] = stock.available || 0;
  data[rowIdx][C.IN_TRANSIT - 1] = stock.inTransit || 0;
  data[rowIdx][C.TARGET - 1] = target;
  data[rowIdx][C.ORDER_QTY - 1] = orderQty;
  data[rowIdx][C.ORDER_BY - 1] = orderBy;
  // ENOUGH_UNTIL / LEAD_DAYS не трогаем

  sh.getRange(2, 1, data.length, W).setValues(data);
  rebuildOrdersFromZakupka_();

  SpreadsheetApp.getUi().alert(
    'Код ' +
      code +
      ' заполнен.\n' +
      'Расход 3 мес: ' +
      turnover +
      '\nДоступно: ' +
      (stock.available || 0) +
      '\nК заказу: ' +
      orderQty
  );
}

function collectStmProductsForCode_(code) {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV);
  if (!sh || sh.getLastRow() < 2) return '';
  var last = sh.getLastRow();
  // A Техкарта, B СТМ, C Канал, D Продукт, E Код ГП, F Комплектующая, G Код комплектующей, H Норма
  // A–E заполнены только в первой строке блока — протаскиваем вниз при чтении
  var values = sh.getRange(2, 1, last, 8).getValues();
  var labels = {};
  var curStm = '';
  var curPlan = '';
  var curProduct = '';
  values.forEach(function (row) {
    if (String(row[0] || '').trim()) curPlan = String(row[0]).trim();
    if (String(row[1] || '').trim()) curStm = String(row[1]).trim();
    if (String(row[3] || '').trim()) curProduct = String(row[3]).trim();
    var compCode = String(row[6] || '').trim();
    if (compCode !== String(code)) return;
    var label = [curStm || curPlan, curProduct].filter(Boolean).join(': ');
    if (label) labels[label] = true;
  });
  return Object.keys(labels).join('; ');
}

/** Поставщик из карточки товара МС → колонка «Поставщик». «Хватит до» и срок не трогает. */
function updateSuppliersOnly() {
  ensureSheets_();
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  if (last < 2) {
    SpreadsheetApp.getUi().alert('Лист «Закупка» пуст — сначала «Обновить закупки».');
    return;
  }

  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var W = zakupkaWidth_();
  var data = sh.getRange(2, 1, last, W).getValues();
  var codes = [];
  for (var j = 0; j < data.length; j++) {
    var c0 = String(data[j][C.CODE - 1] || '').trim();
    if (c0) codes.push(c0);
  }
  var suppliers = msFetchSuppliersForCodes_(codes);
  var filled = 0;

  for (var i = 0; i < data.length; i++) {
    var code = String(data[i][C.CODE - 1] || '').trim();
    if (!code) continue;
    var name = suppliers[code] || '';
    if (name) {
      data[i][C.SUPPLIER - 1] = name;
      filled++;
    }
  }

  // пересортировать по поставщику → название
  data.sort(function (a, b) {
    var s = String(a[C.SUPPLIER - 1] || '').localeCompare(
      String(b[C.SUPPLIER - 1] || ''),
      'ru'
    );
    if (s !== 0) return s;
    return String(a[C.COMPONENT - 1] || '').localeCompare(
      String(b[C.COMPONENT - 1] || ''),
      'ru'
    );
  });

  sh.getRange(2, 1, data.length, W).setValues(data);
  rebuildOrdersFromZakupka_();
  SpreadsheetApp.getUi().alert(
    'Поставщики обновлены из карточек МС.\nЗаполнено: ' +
      filled +
      ' из ' +
      data.length
  );
}
