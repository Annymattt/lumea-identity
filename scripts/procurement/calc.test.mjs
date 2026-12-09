import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  computeTarget,
  computeOrderQty,
  computeOrderByDate,
  buildSupplierOrderRows,
  orderByDateUrgency,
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

// today = Fri 2026-12-04 → week Mon 12-01 … Sun 12-07; next Mon 12-08 … Sun 12-14
test('order-by urgency: this week and past are red', () => {
  const today = new Date(2026, 11, 4);
  assert.equal(orderByDateUrgency(new Date(2026, 11, 1), today), 'red');
  assert.equal(orderByDateUrgency(new Date(2026, 11, 7), today), 'red');
  assert.equal(orderByDateUrgency(new Date(2026, 10, 30), today), 'red');
});

test('order-by urgency: next week is yellow', () => {
  const today = new Date(2026, 11, 4);
  assert.equal(orderByDateUrgency(new Date(2026, 11, 8), today), 'yellow');
  assert.equal(orderByDateUrgency(new Date(2026, 11, 14), today), 'yellow');
});

test('order-by urgency: later or missing is null', () => {
  const today = new Date(2026, 11, 4);
  assert.equal(orderByDateUrgency(new Date(2026, 11, 15), today), null);
  assert.equal(orderByDateUrgency(null, today), null);
});
