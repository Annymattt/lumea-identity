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

function msRetryBaseMs_() {
  return Number(PROC_CONFIG.MS_RETRY_BASE_MS) || 400;
}

function msRetryMaxMs_() {
  return Number(PROC_CONFIG.MS_RETRY_MAX_MS) || 8000;
}

function msMaxRetries_() {
  return Number(PROC_CONFIG.MS_MAX_RETRIES) || 8;
}

function msSerialSleepMs_() {
  return Number(PROC_CONFIG.MS_SERIAL_SLEEP_MS) || 120;
}

function msBackoffSleep_(attempt) {
  var base = msRetryBaseMs_();
  var cap = msRetryMaxMs_();
  var ms = Math.min(cap, base * Math.pow(2, Math.max(0, attempt)));
  // небольшой джиттер, чтобы не долбить API синхронно
  ms += Math.floor(Math.random() * 150);
  Utilities.sleep(ms);
}

/** 429 или тело с code 1073 («одновременное количество запросов»). */
function msIsConcurrencyLimited_(httpCode, bodyText) {
  if (httpCode === 429) return true;
  var t = String(bodyText || '');
  if (t.indexOf('"code":1073') >= 0 || t.indexOf('"code": 1073') >= 0) {
    return true;
  }
  if (t.indexOf('одновременн') >= 0) return true;
  return false;
}

function msParseFetchResponse_(res, pathHint) {
  var code = res.getResponseCode();
  var body = res.getContentText();
  if (code >= 300) {
    var err = new Error(
      'MS ' + code + ' ' + (pathHint || '') + ': ' + body.slice(0, 300)
    );
    err.msHttpCode = code;
    err.msBody = body;
    err.msRateLimited = msIsConcurrencyLimited_(code, body);
    throw err;
  }
  return JSON.parse(body);
}

/**
 * GET с retry/backoff на 429 и error 1073 (лимит одновременных запросов МС).
 */
function msGet_(path, query) {
  var url = msBuildUrl_(path, query);
  var lastErr = null;
  var retries = msMaxRetries_();
  for (var attempt = 0; attempt <= retries; attempt++) {
    try {
      var res = UrlFetchApp.fetch(url, {
        method: 'get',
        headers: msAuthHeaders_(),
        muteHttpExceptions: true,
      });
      return msParseFetchResponse_(res, path);
    } catch (err) {
      lastErr = err;
      if (err && err.msRateLimited && attempt < retries) {
        msBackoffSleep_(attempt);
        continue;
      }
      throw err;
    }
  }
  throw lastErr;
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

/**
 * Последовательные GET (без fetchAll) — для техкарт products/materials,
 * где параллелизм даёт MS 429 / code 1073.
 */
function msFetchSerial_(requests) {
  var out = [];
  var gap = msSerialSleepMs_();
  for (var i = 0; i < (requests || []).length; i++) {
    var req = requests[i];
    var lastErr = null;
    var retries = msMaxRetries_();
    var parsed = null;
    for (var attempt = 0; attempt <= retries; attempt++) {
      try {
        var res = UrlFetchApp.fetch(req.url, {
          method: req.method || 'get',
          headers: req.headers || msAuthHeaders_(),
          muteHttpExceptions: true,
        });
        parsed = msParseFetchResponse_(res, req.url);
        lastErr = null;
        break;
      } catch (err) {
        lastErr = err;
        if (err && err.msRateLimited && attempt < retries) {
          msBackoffSleep_(attempt);
          continue;
        }
        throw err;
      }
    }
    if (lastErr) throw lastErr;
    out.push(parsed);
    if (i + 1 < requests.length && gap > 0) Utilities.sleep(gap);
  }
  return out;
}

/**
 * Маленькие пачки fetchAll + retry; при 429/1073 в пачке — добор
 * провалившихся URL последовательно (без параллелизма).
 */
function msFetchAllBatched_(requests, batchSize) {
  if (!batchSize) batchSize = Number(PROC_CONFIG.MS_BATCH_SIZE) || 3;
  if (batchSize > 5) batchSize = 5; // жёсткий потолок: иначе 1073
  var sleepMs = Number(PROC_CONFIG.MS_BATCH_SLEEP_MS) || 250;
  var out = [];
  for (var i = 0; i < requests.length; i += batchSize) {
    var chunk = requests.slice(i, i + batchSize);
    var responses = UrlFetchApp.fetchAll(chunk);
    for (var j = 0; j < responses.length; j++) {
      var res = responses[j];
      var code = res.getResponseCode();
      var body = res.getContentText();
      if (msIsConcurrencyLimited_(code, body)) {
        // не валим всю пачку — один URL добираем серийно с backoff
        out.push(msFetchSerial_([chunk[j]])[0]);
      } else {
        out.push(msParseFetchResponse_(res, chunk[j].url));
      }
    }
    if (i + batchSize < requests.length) Utilities.sleep(sleepMs);
  }
  return out;
}

function msFetchAll_(path, query) {
  var rows = [];
  var offset = 0;
  var limit = 1000;
  var pageSleep = Number(PROC_CONFIG.MS_PAGE_SLEEP_MS) || 80;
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
    Utilities.sleep(pageSleep);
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

/** Кэш href складов по имени (точное совпадение без регистра). */
function msResolveStoreHrefByName_(storeName) {
  var want = String(storeName || '')
    .trim()
    .toLowerCase();
  if (!want) return '';
  if (!msResolveStoreHrefByName_._cache) {
    msResolveStoreHrefByName_._cache = {};
    var rows = msFetchAll_('/entity/store', {});
    rows.forEach(function (s) {
      var n = String(s.name || '')
        .trim()
        .toLowerCase();
      if (!n) return;
      var href =
        s.meta && s.meta.href ? String(s.meta.href).split('?')[0] : '';
      if (href) msResolveStoreHrefByName_._cache[n] = href;
    });
  }
  return msResolveStoreHrefByName_._cache[want] || '';
}

/**
 * Остатки по одному складу: code → free (stock − reserve).
 * Не использует quantity (там уже +inTransit / «ожидание»).
 */
function msFetchFreeStockByCodeForStore_(storeHref) {
  var map = {};
  if (!storeHref) return map;
  var rows = msFetchAll_('/report/stock/all', {
    stockMode: 'all',
    filter: 'store=' + storeHref,
  });
  rows.forEach(function (r) {
    var code = r.code != null ? String(r.code).trim() : '';
    if (!code) return;
    var stock = Number(r.stock) || 0;
    var reserve = Number(r.reserve) || 0;
    // на лист «Состав наборы» отрицательный free stock пишем как 0
    map[code] = Math.max(0, stock - reserve);
  });
  return map;
}

/**
 * Free-stock карты для складов подарочных наборов.
 * @returns {{ byStmKey: Object.<string, Object.<string, number>>, missingStores: string[] }}
 */
function msFetchGiftSetWarehouseFreeStock_() {
  var cfg = PROC_CONFIG.GIFT_SET_WAREHOUSES || {};
  var byStmKey = {};
  var missingStores = [];
  Object.keys(cfg).forEach(function (stmKey) {
    var w = cfg[stmKey] || {};
    var href = msResolveStoreHrefByName_(w.storeName);
    if (!href) {
      missingStores.push(w.storeName || stmKey);
      byStmKey[stmKey] = {};
      return;
    }
    byStmKey[stmKey] = msFetchFreeStockByCodeForStore_(href);
  });
  return { byStmKey: byStmKey, missingStores: missingStores };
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

  // products/materials строго по одному: fetchAll → MS 429 / code 1073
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
  var results = msFetchSerial_(reqs);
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

/** Resolve assortment href → { code, name } (cached), с retry на 429/1073. */
function msResolveAssortment_(href, cache) {
  if (!href) return { code: '', name: '' };
  // убрать query у href для ключа кэша
  var key = href.split('?')[0];
  if (cache[key]) return cache[key];

  var lastErr = null;
  var retries = msMaxRetries_();
  for (var attempt = 0; attempt <= retries; attempt++) {
    try {
      var res = UrlFetchApp.fetch(key, {
        headers: msAuthHeaders_(),
        muteHttpExceptions: true,
      });
      var code = res.getResponseCode();
      var body = res.getContentText();
      if (msIsConcurrencyLimited_(code, body)) {
        var lim = new Error('MS ' + code + ' assortment: ' + body.slice(0, 200));
        lim.msRateLimited = true;
        throw lim;
      }
      if (code >= 300) {
        cache[key] = { code: '', name: '' };
        return cache[key];
      }
      var data = JSON.parse(body);
      cache[key] = {
        code: data.code != null ? String(data.code) : '',
        name: data.name || '',
      };
      return cache[key];
    } catch (err) {
      lastErr = err;
      if (err && err.msRateLimited && attempt < retries) {
        msBackoffSleep_(attempt);
        continue;
      }
      if (err && err.msRateLimited) throw err;
      cache[key] = { code: '', name: '' };
      return cache[key];
    }
  }
  if (lastErr) throw lastErr;
  cache[key] = { code: '', name: '' };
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
  var results = msFetchAllBatched_(
    reqs,
    Number(PROC_CONFIG.MS_BATCH_SIZE) || 3
  );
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
