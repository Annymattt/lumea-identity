export function computeTarget(turnover3m, buffer = 1.1) {
  const t = Number(turnover3m) || 0;
  return t * buffer;
}

export function computeOrderQty({ turnover3m, available, inTransit, buffer = 1.1 }) {
  if ((Number(inTransit) || 0) > 0) return 0;
  const target = computeTarget(turnover3m, buffer);
  const avail = Math.max(0, Number(available) || 0);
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

function startOfLocalDay_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

/** Понедельник календарной недели (пн–вс) для даты. */
export function mondayOfWeek(d) {
  const day = startOfLocalDay_(d);
  const sinceMon = (day.getDay() + 6) % 7;
  return new Date(day.getFullYear(), day.getMonth(), day.getDate() - sinceMon);
}

/**
 * Срочность «заказать не позже» по календарным неделям.
 * @returns {'red'|'yellow'|null} red = эта неделя или раньше; yellow = следующая неделя
 */
export function orderByDateUrgency(orderByDate, today = new Date()) {
  if (!(orderByDate instanceof Date) || Number.isNaN(orderByDate.getTime())) return null;
  const d = startOfLocalDay_(orderByDate);
  const thisMon = mondayOfWeek(today);
  const thisSun = new Date(thisMon.getFullYear(), thisMon.getMonth(), thisMon.getDate() + 6);
  const nextMon = new Date(thisMon.getFullYear(), thisMon.getMonth(), thisMon.getDate() + 7);
  const nextSun = new Date(thisMon.getFullYear(), thisMon.getMonth(), thisMon.getDate() + 13);
  if (d.getTime() <= thisSun.getTime()) return 'red';
  if (d.getTime() >= nextMon.getTime() && d.getTime() <= nextSun.getTime()) return 'yellow';
  return null;
}
