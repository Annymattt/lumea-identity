function msToken_() {
  var t = PropertiesService.getScriptProperties().getProperty('MS_TOKEN');
  if (!t) throw new Error('Задайте Script Property MS_TOKEN');
  return t;
}

function msAuthHeaders_() {
  return {
    Authorization: 'Bearer ' + msToken_(),
    Accept: 'application/json;charset=utf-8',
    'Accept-Encoding': 'gzip',
  };
}

function msBuildUrl_(path, query) {
  var url = PROC_CONFIG.MS_BASE + path;
  if (query) {
    var parts = [];
    Object.keys(query).forEach(function (k) {
      if (query[k] === undefined || query[k] === null) return;
      parts.push(encodeURIComponent(k) + '=' + encodeURIComponent(query[k]));
    });
    if (parts.length) url += '?' + parts.join('&');
  }
  return url;
}

function msGet_(path, query) {
  var res = UrlFetchApp.fetch(msBuildUrl_(path, query), {
    method: 'get',
    headers: msAuthHeaders_(),
    muteHttpExceptions: true,
  });
  return msParseFetchResponse_(res, path);
}

function msParseFetchResponse_(res, pathHint) {
  var code = res.getResponseCode();
  var body = res.getContentText();
  if (code >= 300) {
    throw new Error(
      'MS ' + code + ' ' + (pathHint || '') + ': ' + body.slice(0, 300)
    );
  }
  return JSON.parse(body);
}

/** Параметры для UrlFetchApp.fetchAll */
function msFetchRequest_(path, query) {
  return {
    url: msBuildUrl_(path, query),
    method: 'get',
    headers: msAuthHeaders_(),
    muteHttpExceptions: true,
  };
}

/** Параллельные GET пачками (иначе 6 мин на сотнях последовательных запросов). */
function msFetchAllBatched_(requests, batchSize) {
  if (!batchSize) batchSize = 40;
  var out = [];
  for (var i = 0; i < requests.length; i += batchSize) {
    var chunk = requests.slice(i, i + batchSize);
    var responses = UrlFetchApp.fetchAll(chunk);
    for (var j = 0; j < responses.length; j++) {
      out.push(msParseFetchResponse_(responses[j], chunk[j].url));
    }
    if (i + batchSize < requests.length) Utilities.sleep(20);
  }
  return out;
}

function msFetchAll_(path, query) {
  var rows = [];
  var offset = 0;
  var limit = 1000;
  query = query || {};
  while (true) {
    var q = {};
    Object.keys(query).forEach(function (k) {
      q[k] = query[k];
    });
    q.limit = limit;
    q.offset = offset;
    var data = msGet_(path, q);
    var chunk = data.rows || [];
    rows = rows.concat(chunk);
    if (chunk.length < limit) break;
    offset += limit;
    Utilities.sleep(15);
  }
  return rows;
}

/** available := stock - reserve (do NOT use API quantity — it adds inTransit) */
function msFetchStockByCode_() {
  var rows = msFetchAll_('/report/stock/all', { stockMode: 'all' });
  var map = {};
  rows.forEach(function (r) {
    var code = r.code != null ? String(r.code) : '';
    if (!code) return;
    var stock = Number(r.stock) || 0;
    var reserve = Number(r.reserve) || 0;
    var inTransit = Number(r.inTransit) || 0;
    map[code] = {
      stock: stock,
      reserve: reserve,
      inTransit: inTransit,
      available: stock - reserve,
      name: r.name || '',
    };
  });
  return map;
}

function msOutcomeQty_(r) {
  if (!r) return 0;
  if (r.outcome && typeof r.outcome === 'object' && r.outcome.quantity != null) {
    return Math.abs(Number(r.outcome.quantity) || 0);
  }
  if (r.outcomeQuantity != null) return Math.abs(Number(r.outcomeQuantity) || 0);
  if (r.outcome != null && typeof r.outcome !== 'object') {
    return Math.abs(Number(r.outcome) || 0);
  }
  return 0;
}

function msIdFromHref_(href) {
  if (!href) return '';
  var m = String(href).match(/\/([0-9a-f-]{36})(?:\?|$)/i);
  return m ? m[1] : '';
}

function msTurnoverHref_(r) {
  if (r.assortment && r.assortment.meta && r.assortment.meta.href) {
    return r.assortment.meta.href;
  }
  if (r.meta && r.meta.href) return r.meta.href;
  return '';
}

/**
 * Расход за период из report/turnover/all.
 * В ответе МС имя/код обычно внутри assortment, не в корне.
 * Возвращает { byCode, byName, byId, stats }.
 */
function msFetchTurnoverMaps_(momentFrom, momentTo) {
  var rows = msFetchAll_('/report/turnover/all', {
    momentFrom: momentFrom,
    momentTo: momentTo,
  });
  var byCode = {};
  var byName = {};
  var byId = {};
  var withOutcome = 0;

  rows.forEach(function (r) {
    var outcome = msOutcomeQty_(r);
    if (!(outcome > 0)) return;
    withOutcome++;

    var href = msTurnoverHref_(r);
    var id = msIdFromHref_(href);
    var a = r.assortment || {};
    var code = '';
    if (r.code != null && String(r.code).trim()) code = String(r.code).trim();
    else if (a.code != null && String(a.code).trim()) code = String(a.code).trim();
    else if (r.article != null && String(r.article).trim()) {
      code = String(r.article).trim();
    }

    var name = '';
    if (a.name) name = String(a.name).trim();
    else if (r.name) name = String(r.name).trim();
    // без отдельных GET на каждый товар — иначе упираемся в лимит 6 мин

    if (id) byId[id] = (byId[id] || 0) + outcome;
    if (code) byCode[code] = (byCode[code] || 0) + outcome;
    if (name) {
      byName[name.toLowerCase()] = (byName[name.toLowerCase()] || 0) + outcome;
    }
  });

  return {
    byCode: byCode,
    byName: byName,
    byId: byId,
    stats: {
      rows: rows.length,
      withOutcome: withOutcome,
      codes: Object.keys(byCode).length,
      ids: Object.keys(byId).length,
    },
  };
}

/** Пишет сырые обороты на лист «Отладка_обороты». */
function debugTurnover() {
  var end = new Date();
  var start = new Date(end.getTime() - PROC_CONFIG.TURNOVER_DAYS * 86400000);
  var from = formatMsMoment_(start);
  var to = formatMsMomentEnd_(end);
  var data = msGet_('/report/turnover/all', {
    momentFrom: from,
    momentTo: to,
    limit: 50,
    offset: 0,
  });
  writeTurnoverDebugSheet_(from, to, data);
  SpreadsheetApp.getUi().alert(
    'Готово: лист «Отладка_обороты». size=' +
      ((data.meta && data.meta.size) || (data.rows && data.rows.length) || 0)
  );
}

function writeTurnoverDebugSheet_(from, to, data) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('Отладка_обороты');
  if (!sh) sh = ss.insertSheet('Отладка_обороты');
  sh.clear();
  var rows = data.rows || [];
  sh.getRange(1, 1, 1, 6).setValues([
    [
      'period',
      from + ' … ' + to,
      'size',
      (data.meta && data.meta.size) || rows.length,
      'sampleKeys',
      rows[0] ? Object.keys(rows[0]).join(',') : '',
    ],
  ]);
  sh.getRange(2, 1, 1, 6).setValues([
    ['assortment.name', 'assortment.code', 'root.code', 'outcome', 'id', 'href'],
  ]);
  var out = rows.map(function (r) {
    var a = r.assortment || {};
    var href = msTurnoverHref_(r);
    return [
      a.name || r.name || '',
      a.code != null ? a.code : '',
      r.code != null ? r.code : '',
      msOutcomeQty_(r),
      msIdFromHref_(href),
      href,
    ];
  });
  if (out.length) sh.getRange(3, 1, out.length, 6).setValues(out);
}

function msFetchProcessingPlansDetailed_() {
  var plans = msFetchAll_('/entity/processingplan', {});
  return msFetchProcessingPlansByIds_(
    plans.map(function (p) {
      return p.id;
    }),
    plans
  );
}

/**
 * Тянет products+materials только для указанных id техкарт (быстрее, чем все).
 * @param {string[]} ids
 * @param {Object[]=} metaPlans optional list with id/name/pathName already loaded
 */
function msFetchProcessingPlansByIds_(ids, metaPlans) {
  var uniq = [];
  var seen = {};
  (ids || []).forEach(function (id) {
    if (!id || seen[id]) return;
    seen[id] = true;
    uniq.push(String(id));
  });
  if (!uniq.length) return [];

  var metaById = {};
  (metaPlans || []).forEach(function (p) {
    if (p && p.id) metaById[p.id] = p;
  });
  var missingMeta = uniq.filter(function (id) {
    return !metaById[id];
  });
  if (missingMeta.length) {
    // один общий список — дешевле, чем N GET по id
    var all = msFetchAll_('/entity/processingplan', {});
    all.forEach(function (p) {
      metaById[p.id] = p;
    });
  }

  var reqs = [];
  uniq.forEach(function (id) {
    reqs.push(
      msFetchRequest_('/entity/processingplan/' + id + '/products', {
        limit: 1000,
        expand: 'assortment',
      })
    );
    reqs.push(
      msFetchRequest_('/entity/processingplan/' + id + '/materials', {
        limit: 1000,
        expand: 'assortment',
      })
    );
  });
  var results = msFetchAllBatched_(reqs, 40);
  var detailed = [];
  for (var i = 0; i < uniq.length; i++) {
    var id = uniq[i];
    var p = metaById[id] || { id: id, name: '', pathName: '' };
    detailed.push({
      id: id,
      name: p.name || '',
      pathName: p.pathName || '',
      products: (results[i * 2] && results[i * 2].rows) || [],
      materials: (results[i * 2 + 1] && results[i * 2 + 1].rows) || [],
    });
  }
  return detailed;
}

/**
 * Индекс техкарт подарочных наборов по СТМ-папкам из PROC_CONFIG.GIFT_SET_STMS.
 * @returns {{ byStmKey: Object.<string, Array>, all: Array }}
 */
function msFetchGiftSetPlanIndex_() {
  var plans = msFetchAll_('/entity/processingplan', {});
  var byStmKey = {};
  var stms = PROC_CONFIG.GIFT_SET_STMS || [];
  stms.forEach(function (s) {
    byStmKey[s.key] = [];
  });
  plans.forEach(function (p) {
    var path = String(p.pathName || '');
    for (var i = 0; i < stms.length; i++) {
      var s = stms[i];
      if (path.indexOf(s.pathPrefix) !== 0) continue;
      if (path.indexOf(s.pathMustContain) < 0) continue;
      byStmKey[s.key].push({
        id: p.id,
        name: p.name || '',
        pathName: path,
      });
    }
  });
  return { byStmKey: byStmKey, all: plans };
}

/** Достаёт code/name из позиции техкарты (с expand или отдельным GET). */
function msAssortmentFromPos_(pos, cache) {
  var a = pos && pos.assortment;
  if (!a) return { code: '', name: '' };
  if (a.name || a.code != null) {
    return {
      code: a.code != null ? String(a.code) : '',
      name: a.name || '',
    };
  }
  var href = a.meta && a.meta.href ? a.meta.href : '';
  return msResolveAssortment_(href, cache);
}

/** Resolve assortment href → { code, name } (cached). */
function msResolveAssortment_(href, cache) {
  if (!href) return { code: '', name: '' };
  // убрать query у href для ключа кэша
  var key = href.split('?')[0];
  if (cache[key]) return cache[key];

  var res = UrlFetchApp.fetch(key, {
    headers: {
      Authorization: 'Bearer ' + msToken_(),
      Accept: 'application/json;charset=utf-8',
    },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() >= 300) {
    cache[key] = { code: '', name: '' };
    return cache[key];
  }
  var data = JSON.parse(res.getContentText());
  cache[key] = {
    code: data.code != null ? String(data.code) : '',
    name: data.name || '',
  };
  return cache[key];
}

/**
 * Поставщики только для нужных кодов (не весь справочник — иначе таймаут 6 мин).
 */
function msFetchSuppliersForCodes_(codes) {
  var map = {};
  var uniq = {};
  (codes || []).forEach(function (c) {
    if (c) uniq[String(c)] = true;
  });
  var list = Object.keys(uniq);
  if (!list.length) return map;

  var reqs = list.map(function (code) {
    return msFetchRequest_('/entity/product', {
      filter: 'code=' + code,
      expand: 'supplier',
      limit: 1,
    });
  });
  var results = msFetchAllBatched_(reqs, 40);
  for (var i = 0; i < list.length; i++) {
    try {
      var data = results[i];
      var p = data && data.rows && data.rows[0];
      if (p && p.supplier && p.supplier.name) {
        map[list[i]] = String(p.supplier.name).trim();
      }
    } catch (err) {
      // пропускаем проблемный код
    }
  }
  return map;
}

/** @deprecated используйте msFetchSuppliersForCodes_ */
function msFetchSupplierByCode_() {
  return msFetchSuppliersForCodes_([]);
}
