# Procurement Planning Table Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Google Таблица с Apps Script, которая тянет техкарты/остатки/обороты из МойСклада и считает закупку комплектующих на 3 месяца с буфером 10%, сводкой по поставщикам.

**Architecture:** Чистая логика расчёта в `scripts/procurement/calc.mjs` (тесты в Node). Apps Script в `scripts/procurement/apps-script/` — тонкий слой: API МойСклада → три листа. Пользователь копирует `.gs` в редактор таблицы; токен хранится в Script Properties.

**Tech Stack:** Google Apps Script, МойСклад JSON API Remap 1.2, Node.js (`node:test`) для unit-тестов calc.

**Spec:** `docs/superpowers/specs/2026-12-03-procurement-planning-design.md`

## Global Constraints

- Три листа: `Состав`, `Закупка`, `Заказы по поставщикам`.
- Оборачиваемость = расход комплектующей из отчёта оборотов МС за 3 месяца (`outcome`), не взрыв продаж ГП.
- `цель = расход_3м × 1.10`; `к_заказу = max(0, цель − доступно)`; если `ожидание > 0` → `к_заказу = 0`.
- **Доступно в формуле = `stock − reserve`**, не поле API `quantity` (у `quantity` ожидание уже прибавлено).
- Поставщик и срок (дни) вводит пользователь; скрипт их не затирает.
- Целевой запас v1: 3 месяца для всех комплектующих.
- Автосоздание заказов поставщику в МС — вне scope.

## File Structure

| Path | Responsibility |
|------|----------------|
| `scripts/procurement/calc.mjs` | Чистые функции: цель, к заказу, дата, группировка по поставщику |
| `scripts/procurement/calc.test.mjs` | Unit-тесты calc |
| `scripts/procurement/package.json` | `"type":"module"`, скрипт test |
| `scripts/procurement/apps-script/Config.gs` | Имена листов, колонки, BUFFER=1.10, PERIOD_DAYS=90 |
| `scripts/procurement/apps-script/MsClient.gs` | HTTP к МС: paging, processingplan, stock/all, turnover |
| `scripts/procurement/apps-script/SheetsIO.gs` | Чтение/запись листов, merge поставщик/срок |
| `scripts/procurement/apps-script/Code.gs` | `onOpen`, меню, `updateProcurement` |
| `scripts/procurement/SETUP.md` | Как создать таблицу, вставить скрипт, токен |

---

### Task 1: Pure calc + tests

**Files:**
- Create: `scripts/procurement/package.json`
- Create: `scripts/procurement/calc.mjs`
- Create: `scripts/procurement/calc.test.mjs`

**Interfaces:**
- Produces:
  - `computeTarget(turnover3m, buffer = 1.1) → number`
  - `computeOrderQty({ turnover3m, available, inTransit, buffer = 1.1 }) → number`
  - `computeOrderByDate({ available, monthlyAvg, leadTimeDays, orderQty, today = new Date() }) → Date|null`
  - `buildSupplierOrderRows(zakupkaRows) → rows` where each zakupka row has `{ supplier, name, code, orderQty, stmProducts, orderByDate, leadTimeDays }`; output only `orderQty > 0` and non-empty supplier, sorted by supplier → orderByDate → name

- [ ] **Step 1: Create package.json**

```json
{
  "name": "procurement-calc",
  "private": true,
  "type": "module",
  "scripts": {
    "test": "node --test calc.test.mjs"
  }
}
```

- [ ] **Step 2: Write failing tests**

```js
import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  computeTarget,
  computeOrderQty,
  computeOrderByDate,
  buildSupplierOrderRows,
} from './calc.mjs';

test('target = turnover3m * 1.1', () => {
  assert.equal(computeTarget(9000), 9900);
});

test('order qty when no in-transit', () => {
  assert.equal(
    computeOrderQty({ turnover3m: 9000, available: 5000, inTransit: 0 }),
    4900
  );
});

test('order qty is 0 when in-transit > 0', () => {
  assert.equal(
    computeOrderQty({ turnover3m: 9000, available: 5000, inTransit: 100 }),
    0
  );
});

test('order qty is 0 when available covers target', () => {
  assert.equal(
    computeOrderQty({ turnover3m: 9000, available: 10000, inTransit: 0 }),
    0
  );
});

test('order-by date null when nothing to order', () => {
  assert.equal(
    computeOrderByDate({
      available: 5000,
      monthlyAvg: 3000,
      leadTimeDays: 14,
      orderQty: 0,
      today: new Date('2026-12-03'),
    }),
    null
  );
});

test('order-by date = today + daysCover - leadTime', () => {
  // available 3000, monthly 3000 → ~30 days cover; lead 10 → +20 days
  const d = computeOrderByDate({
    available: 3000,
    monthlyAvg: 3000,
    leadTimeDays: 10,
    orderQty: 100,
    today: new Date('2026-12-03T12:00:00Z'),
  });
  assert.ok(d instanceof Date);
  assert.equal(d.toISOString().slice(0, 10), '2026-12-23');
});

test('supplier sheet groups and filters', () => {
  const out = buildSupplierOrderRows([
    { supplier: 'B', name: 'x', code: '1', orderQty: 0, stmProducts: '', orderByDate: null, leadTimeDays: 5 },
    { supplier: 'A', name: 'cap', code: '2', orderQty: 100, stmProducts: 'КМФ', orderByDate: new Date('2026-12-10'), leadTimeDays: 7 },
    { supplier: 'A', name: 'bottle', code: '3', orderQty: 200, stmProducts: 'ЗЯ', orderByDate: new Date('2026-12-05'), leadTimeDays: 14 },
    { supplier: '', name: 'orphan', code: '4', orderQty: 50, stmProducts: '', orderByDate: null, leadTimeDays: 1 },
  ]);
  assert.equal(out.length, 2);
  assert.equal(out[0].code, '3'); // earlier date first within A
  assert.equal(out[1].code, '2');
});
```

- [ ] **Step 3: Run tests — expect FAIL**

Run: `cd scripts/procurement && npm test`  
Expected: FAIL (module not found / functions missing)

- [ ] **Step 4: Implement calc.mjs**

```js
export function computeTarget(turnover3m, buffer = 1.1) {
  const t = Number(turnover3m) || 0;
  return t * buffer;
}

export function computeOrderQty({ turnover3m, available, inTransit, buffer = 1.1 }) {
  if ((Number(inTransit) || 0) > 0) return 0;
  const target = computeTarget(turnover3m, buffer);
  const avail = Number(available) || 0;
  return Math.max(0, target - avail);
}

export function computeOrderByDate({
  available,
  monthlyAvg,
  leadTimeDays,
  orderQty,
  today = new Date(),
}) {
  if (!(Number(orderQty) > 0)) return null;
  const monthly = Number(monthlyAvg) || 0;
  if (monthly <= 0) return null;
  const perDay = monthly / 30;
  const daysCover = (Number(available) || 0) / perDay;
  const lead = Number(leadTimeDays) || 0;
  const ms = today.getTime() + (daysCover - lead) * 86400000;
  const d = new Date(ms);
  d.setUTCHours(0, 0, 0, 0);
  return d;
}

export function buildSupplierOrderRows(rows) {
  return rows
    .filter((r) => (Number(r.orderQty) || 0) > 0 && String(r.supplier || '').trim())
    .slice()
    .sort((a, b) => {
      const s = String(a.supplier).localeCompare(String(b.supplier), 'ru');
      if (s !== 0) return s;
      const ta = a.orderByDate ? a.orderByDate.getTime() : Infinity;
      const tb = b.orderByDate ? b.orderByDate.getTime() : Infinity;
      if (ta !== tb) return ta - tb;
      return String(a.name).localeCompare(String(b.name), 'ru');
    });
}
```

- [ ] **Step 5: Run tests — expect PASS**

Run: `cd scripts/procurement && npm test`  
Expected: all tests PASS

- [ ] **Step 6: Commit**

```bash
git add scripts/procurement/package.json scripts/procurement/calc.mjs scripts/procurement/calc.test.mjs
git commit -m "feat(procurement): add pure order qty and supplier grouping calc"
```

---

### Task 2: Apps Script Config + sheet column maps

**Files:**
- Create: `scripts/procurement/apps-script/Config.gs`

**Interfaces:**
- Produces: global `PROC_CONFIG` used by Code/SheetsIO

- [ ] **Step 1: Write Config.gs**

```javascript
var PROC_CONFIG = {
  SHEETS: {
    SOSTAV: 'Состав',
    ZAKUPKA: 'Закупка',
    ORDERS: 'Заказы по поставщикам',
    MAP: 'Справочник', // СТМ/канал по подстрокам имени техкарты (вручную)
  },
  BUFFER: 1.1,
  TURNOVER_DAYS: 90,
  MS_BASE: 'https://api.moysklad.ru/api/remap/1.2',
  // Состав columns (1-based)
  SOSTAV_COLS: {
    STM: 1,
    CHANNEL: 2,
    PRODUCT: 3,
    PRODUCT_CODE: 4,
    COMPONENT: 5,
    COMPONENT_CODE: 6,
    NORM: 7,
  },
  // Закупка columns (1-based) — supplier & leadTime preserved on refresh
  ZAKUPKA_COLS: {
    SUPPLIER: 1,       // manual
    COMPONENT: 2,
    CODE: 3,           // key
    STM_PRODUCTS: 4,
    TURNOVER_3M: 5,
    MONTHLY: 6,
    AVAILABLE: 7,      // stock - reserve
    IN_TRANSIT: 8,
    TARGET: 9,
    ORDER_QTY: 10,
    LEAD_DAYS: 11,     // manual
    ORDER_BY: 12,
  },
  ORDERS_COLS: {
    SUPPLIER: 1,
    COMPONENT: 2,
    CODE: 3,
    ORDER_QTY: 4,
    STM_PRODUCTS: 5,
    ORDER_BY: 6,
    LEAD_DAYS: 7,
  },
};
```

- [ ] **Step 2: Manual check**

Open file and confirm sheet names match the spec exactly: `Состав`, `Закупка`, `Заказы по поставщикам`.

- [ ] **Step 3: Commit**

```bash
git add scripts/procurement/apps-script/Config.gs
git commit -m "feat(procurement): add Apps Script sheet/column config"
```

---

### Task 3: MoySklad client (Apps Script)

**Files:**
- Create: `scripts/procurement/apps-script/MsClient.gs`

**Interfaces:**
- Consumes: `PROC_CONFIG.MS_BASE`, Script Property `MS_TOKEN`
- Produces:
  - `msFetchAll_(path, query) → rows[]`
  - `msFetchProcessingPlans_() → plans with materials+products expanded locally`
  - `msFetchStockByCode_() → Map code → { stock, reserve, inTransit, available }` where `available = stock - reserve`
  - `msFetchTurnoverOutcomeByCode_(from, to) → Map code → outcome`

- [ ] **Step 1: Implement MsClient.gs**

```javascript
function msToken_() {
  var t = PropertiesService.getScriptProperties().getProperty('MS_TOKEN');
  if (!t) throw new Error('Задайте Script Property MS_TOKEN');
  return t;
}

function msGet_(path, query) {
  var url = PROC_CONFIG.MS_BASE + path;
  if (query) {
    var parts = [];
    Object.keys(query).forEach(function (k) {
      if (query[k] === undefined || query[k] === null) return;
      parts.push(encodeURIComponent(k) + '=' + encodeURIComponent(query[k]));
    });
    if (parts.length) url += '?' + parts.join('&');
  }
  var res = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: {
      Authorization: 'Bearer ' + msToken_(),
      'Accept-Encoding': 'gzip',
    },
    muteHttpExceptions: true,
  });
  var code = res.getResponseCode();
  var body = res.getContentText();
  if (code >= 300) throw new Error('MS ' + code + ' ' + path + ': ' + body.slice(0, 300));
  return JSON.parse(body);
}

function msFetchAll_(path, query) {
  var rows = [];
  var offset = 0;
  var limit = 1000;
  query = query || {};
  while (true) {
    query.limit = limit;
    query.offset = offset;
    var data = msGet_(path, query);
    var chunk = data.rows || [];
    rows = rows.concat(chunk);
    if (chunk.length < limit) break;
    offset += limit;
    Utilities.sleep(200);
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

/**
 * Turnover report: use outcome as расход за период.
 * Endpoint: /report/turnover/all?filter=momentFrom=...;momentTo=...
 * If account uses different filter names, adjust once against live API.
 */
function msFetchTurnoverOutcomeByCode_(momentFrom, momentTo) {
  var filter = 'momentFrom=' + momentFrom + ';momentTo=' + momentTo;
  var rows = msFetchAll_('/report/turnover/all', { filter: filter });
  var map = {};
  rows.forEach(function (r) {
    var code = r.code != null ? String(r.code) : '';
    if (!code) return;
    var outcome = 0;
    if (r.outcome && r.outcome.quantity != null) outcome = Number(r.outcome.quantity) || 0;
    else if (r.outcome != null) outcome = Number(r.outcome) || 0;
    map[code] = Math.abs(outcome);
  });
  return map;
}

function msFetchProcessingPlansDetailed_() {
  var plans = msFetchAll_('/entity/processingplan', {});
  var detailed = [];
  plans.forEach(function (p) {
    var products = msGet_('/entity/processingplan/' + p.id + '/products', { limit: 1000 }).rows || [];
    var materials = msGet_('/entity/processingplan/' + p.id + '/materials', { limit: 1000 }).rows || [];
    detailed.push({
      id: p.id,
      name: p.name || '',
      products: products,
      materials: materials,
    });
    Utilities.sleep(100);
  });
  return detailed;
}

/**
 * Resolve assortment href → { code, name } via product GET (cached).
 */
function msResolveAssortment_(href, cache) {
  if (!href) return { code: '', name: '' };
  if (cache[href]) return cache[href];
  var data = msGet_(href.replace(PROC_CONFIG.MS_BASE, ''), null);
  // href is absolute — strip base manually:
  // prefer fetching by full URL:
  var res = UrlFetchApp.fetch(href + (href.indexOf('?') >= 0 ? '&' : '?') + 'fields=code,name', {
    headers: { Authorization: 'Bearer ' + msToken_(), 'Accept-Encoding': 'gzip' },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() >= 300) {
    cache[href] = { code: '', name: '' };
    return cache[href];
  }
  data = JSON.parse(res.getContentText());
  cache[href] = { code: data.code != null ? String(data.code) : '', name: data.name || '' };
  return cache[href];
}
```

Note for implementer: при первой живой проверке сверить путь фильтра оборотов (`momentFrom`/`momentTo` vs `periodStart` и т.п.) по фактическому ответу API; при 412/400 — поправить только `msFetchTurnoverOutcomeByCode_`.

- [ ] **Step 2: Commit**

```bash
git add scripts/procurement/apps-script/MsClient.gs
git commit -m "feat(procurement): add MoySklad client for plans, stock, turnover"
```

---

### Task 4: Sheet I/O — build Состав, merge Закупка, rebuild Orders

**Files:**
- Create: `scripts/procurement/apps-script/SheetsIO.gs`

**Interfaces:**
- Consumes: `PROC_CONFIG`, MsClient helpers, calc logic **ported inline** as `computeTarget_`, `computeOrderQty_`, `computeOrderByDate_`, `buildSupplierOrderRows_` (copy from `calc.mjs` — Apps Script has no module import; keep in sync)
- Produces:
  - `ensureSheets_()`
  - `writeSostav_(rows)`
  - `upsertZakupka_(componentMap)`
  - `rebuildOrdersFromZakupka_()`

- [ ] **Step 1: Port calc helpers into SheetsIO.gs (same formulas as calc.mjs)**

Duplicate the four functions with `_` suffix for Apps Script (no bundler in v1).

- [ ] **Step 2: Implement sheet writers**

```javascript
function ensureSheets_() {
  var ss = SpreadsheetApp.getActive();
  [PROC_CONFIG.SHEETS.SOSTAV, PROC_CONFIG.SHEETS.ZAKUPKA, PROC_CONFIG.SHEETS.ORDERS, PROC_CONFIG.SHEETS.MAP].forEach(function (name) {
    if (!ss.getSheetByName(name)) ss.insertSheet(name);
  });
}

function writeSostavHeaders_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV);
  sh.clear();
  sh.getRange(1, 1, 1, 7).setValues([[
    'СТМ', 'Канал', 'Продукт (ГП)', 'Код ГП', 'Комплектующая', 'Код комплектующей', 'Норма на 1 шт'
  ]]);
}

function writeSostav_(rows) {
  writeSostavHeaders_();
  if (!rows.length) return;
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.SOSTAV);
  var values = rows.map(function (r) {
    return [r.stm, r.channel, r.product, r.productCode, r.component, r.componentCode, r.norm];
  });
  sh.getRange(2, 1, values.length, 7).setValues(values);
}

function readManualZakupkaByCode_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  var map = {};
  if (last < 2) return map;
  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var data = sh.getRange(2, 1, last - 1, C.LEAD_DAYS).getValues();
  data.forEach(function (row) {
    var code = String(row[C.CODE - 1] || '').trim();
    if (!code) return;
    map[code] = {
      supplier: row[C.SUPPLIER - 1] || '',
      leadDays: row[C.LEAD_DAYS - 1] || '',
    };
  });
  return map;
}

function writeZakupkaHeaders_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  // Do not clear entire sheet — rebuild with merge
  sh.clear();
  sh.getRange(1, 1, 1, 12).setValues([[
    'Поставщик', 'Комплектующая', 'Код', 'СТМ / продукты',
    'Расход 3 мес', 'Средний/мес', 'Доступно', 'Ожидание',
    'Цель (3м+10%)', 'К заказу', 'Срок, дн', 'Заказать не позже'
  ]]);
}

function upsertZakupka_(components) {
  // components: [{ code, name, stmProducts, turnover3m, available, inTransit }]
  var manual = readManualZakupkaByCode_();
  writeZakupkaHeaders_();
  var today = new Date();
  var values = components.map(function (c) {
    var m = manual[c.code] || { supplier: '', leadDays: '' };
    var monthly = (Number(c.turnover3m) || 0) / 3;
    var target = computeTarget_(c.turnover3m, PROC_CONFIG.BUFFER);
    var orderQty = computeOrderQty_({
      turnover3m: c.turnover3m,
      available: c.available,
      inTransit: c.inTransit,
      buffer: PROC_CONFIG.BUFFER,
    });
    var orderBy = computeOrderByDate_({
      available: c.available,
      monthlyAvg: monthly,
      leadTimeDays: m.leadDays,
      orderQty: orderQty,
      today: today,
    });
    return [
      m.supplier,
      c.name,
      c.code,
      c.stmProducts,
      c.turnover3m,
      monthly,
      c.available,
      c.inTransit,
      target,
      orderQty,
      m.leadDays,
      orderBy,
    ];
  });
  values.sort(function (a, b) {
    return String(a[0]).localeCompare(String(b[0]), 'ru') || String(a[1]).localeCompare(String(b[1]), 'ru');
  });
  if (values.length) {
    SpreadsheetApp.getActive()
      .getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA)
      .getRange(2, 1, values.length, 12)
      .setValues(values);
  }
}

function rebuildOrdersFromZakupka_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ZAKUPKA);
  var last = sh.getLastRow();
  var C = PROC_CONFIG.ZAKUPKA_COLS;
  var rows = [];
  if (last >= 2) {
    var data = sh.getRange(2, 1, last - 1, 12).getValues();
    data.forEach(function (row) {
      rows.push({
        supplier: row[C.SUPPLIER - 1],
        name: row[C.COMPONENT - 1],
        code: row[C.CODE - 1],
        orderQty: row[C.ORDER_QTY - 1],
        stmProducts: row[C.STM_PRODUCTS - 1],
        orderByDate: row[C.ORDER_BY - 1] instanceof Date ? row[C.ORDER_BY - 1] : null,
        leadTimeDays: row[C.LEAD_DAYS - 1],
      });
    });
  }
  var out = buildSupplierOrderRows_(rows);
  var osh = SpreadsheetApp.getActive().getSheetByName(PROC_CONFIG.SHEETS.ORDERS);
  osh.clear();
  osh.getRange(1, 1, 1, 7).setValues([[
    'Поставщик', 'Комплектующая', 'Код', 'К заказу', 'СТМ / продукты', 'Заказать не позже', 'Срок, дн'
  ]]);
  if (!out.length) return;
  var values = out.map(function (r) {
    return [r.supplier, r.name, r.code, r.orderQty, r.stmProducts, r.orderByDate, r.leadTimeDays];
  });
  osh.getRange(2, 1, values.length, 7).setValues(values);
}
```

**Bug to avoid in `readManualZakupkaByCode_` / getRange:** use `sh.getRange(2, 1, last, cols)` when `last >= 2` (not `last - 1` as row count). Fix when implementing: `getRange(2, 1, last, 12)`.

- [ ] **Step 3: Commit**

```bash
git add scripts/procurement/apps-script/SheetsIO.gs
git commit -m "feat(procurement): sheet writers for Sostav, Zakupka merge, Orders"
```

---

### Task 5: Orchestration + channel/STM mapping + menu

**Files:**
- Create: `scripts/procurement/apps-script/Code.gs`
- Create: `scripts/procurement/SETUP.md`

**Interfaces:**
- Consumes: all previous
- Produces: menu `МойСклад → Обновить закупки`; `updateProcurement()`

- [ ] **Step 1: Mapping helpers**

Лист `Справочник`: две таблицы или простые колонки:

| A: подстрока в имени техкарты | B: СТМ | C: Канал |
|-------------------------------|--------|----------|
| КМФ | КМФ | Маркетплейсы |
| ЗЯ | … | Золотое яблоко |
| подар | … | Подарочные наборы |

Функция `mapPlanMeta_(planName)`: первое совпадение подстроки (case-insensitive) → `{ stm, channel }`; иначе `{ stm: '', channel: '' }`.

- [ ] **Step 2: Build sostav rows from plans**

Для каждого plan → products × materials:

- resolve product code/name, material code/name, norm = material.quantity
- stm/channel from `mapPlanMeta_(plan.name)`
- aggregate unique components with `stmProducts` = joined unique `"СТМ: продукт"` strings for Zakupka

- [ ] **Step 3: `updateProcurement` pipeline**

```javascript
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('МойСклад')
    .addItem('Обновить закупки', 'updateProcurement')
    .addToUi();
}

function updateProcurement() {
  ensureSheets_();
  var cache = {};
  var plans = msFetchProcessingPlansDetailed_();
  var sostavRows = [];
  var componentAgg = {}; // code -> { name, stmProducts: Set }

  plans.forEach(function (plan) {
    var meta = mapPlanMeta_(plan.name);
    plan.products.forEach(function (prodPos) {
      var prod = msResolveAssortment_(prodPos.assortment && prodPos.assortment.meta.href, cache);
      plan.materials.forEach(function (matPos) {
        var mat = msResolveAssortment_(matPos.assortment && matPos.assortment.meta.href, cache);
        var norm = Number(matPos.quantity) || 0;
        sostavRows.push({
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
          componentAgg[mat.code] = { name: mat.name, labels: {} };
        }
        var label = [meta.stm, prod.name].filter(Boolean).join(': ');
        if (label) componentAgg[mat.code].labels[label] = true;
      });
    });
  });

  writeSostav_(sostavRows);

  var end = new Date();
  var start = new Date(end.getTime() - PROC_CONFIG.TURNOVER_DAYS * 86400000);
  function fmt(d) {
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' 00:00:00';
  }
  var stock = msFetchStockByCode_();
  var turnover = msFetchTurnoverOutcomeByCode_(fmt(start), fmt(end));

  var components = Object.keys(componentAgg).map(function (code) {
    var s = stock[code] || { available: 0, inTransit: 0 };
    return {
      code: code,
      name: componentAgg[code].name,
      stmProducts: Object.keys(componentAgg[code].labels).join('; '),
      turnover3m: turnover[code] || 0,
      available: s.available || 0,
      inTransit: s.inTransit || 0,
    };
  });

  upsertZakupka_(components);
  rebuildOrdersFromZakupka_();
  SpreadsheetApp.getActive().toast('Закупки обновлены', 'МойСклад', 5);
}
```

- [ ] **Step 4: Write SETUP.md**

Contents must include:

1. Создать Google Таблицу.
2. Расширения → Apps Script → вставить 4 файла (`Config.gs`, `MsClient.gs`, `SheetsIO.gs`, `Code.gs`).
3. Свойства скрипта: `MS_TOKEN`.
4. Заполнить лист `Справочник` подстроками СТМ/каналов.
5. Запуск `Обновить закупки` → прописать поставщиков и сроки на `Закупка` → снова обновить (поставщик/срок сохранятся) → смотреть `Заказы по поставщикам`.

- [ ] **Step 5: Commit**

```bash
git add scripts/procurement/apps-script/Code.gs scripts/procurement/SETUP.md
git commit -m "feat(procurement): wire update menu and setup docs"
```

---

### Task 6: Live smoke check (with user token locally — never commit token)

**Files:**
- Modify: `scripts/procurement/SETUP.md` if API filter names differ

- [ ] **Step 1: User pastes script + token into a test sheet**

- [ ] **Step 2: Run `updateProcurement` once**

Verify:

| Check | Expected |
|-------|----------|
| `Состав` rows | > 0, codes filled |
| `Закупка` available | equals stock−reserve for a known component |
| inTransit > 0 row | order qty 0 |
| Manual supplier survives second refresh | yes |
| `Заказы по поставщикам` | only orderQty > 0, grouped |

- [ ] **Step 3: If turnover endpoint/filter wrong — fix `msFetchTurnoverOutcomeByCode_` only, retest**

- [ ] **Step 4: Commit any API fixes**

```bash
git add scripts/procurement/apps-script/MsClient.gs
git commit -m "fix(procurement): align turnover API filter with live MoySklad"
```

---

## Spec coverage checklist

| Spec requirement | Task |
|------------------|------|
| Лист Состав (СТМ/канал/ГП/комплектующая/норма) | 4–5 |
| Лист Закупка + формула цель/заказ | 1, 4–5 |
| Доступно = с учётом резерва ПЗ | 3 (`stock - reserve`) |
| Ожидание блокирует заказ | 1, 4 |
| +10% буфер | 1 |
| Расход 3 мес из оборотов | 3, 5 |
| Ручной поставщик/срок, не затираются | 4 |
| Дата «заказать не позже» | 1, 4 |
| Лист заказов по поставщику | 1, 4–5 |
| Меню обновления | 5 |

## Placeholder / consistency review

- Calc ported twice (`calc.mjs` + Apps Script `_` copies) — documented; no bundler in v1.
- `quantity` API field intentionally unused for «доступно».
- Turnover filter names may need Task 6 live adjust — called out, not left as vague TODO.
