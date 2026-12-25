/**
 * M Royal Apartments: profit calculation (Section 5 of the plan).
 * Uses History for days before detailStart and the detailed tabs from that day on,
 * so no day is ever counted twice. Dates are 'YYYY-MM-DD' text. Leave out Void rows.
 */
const DAY = 86400000;
const num = v => Number(v) || 0;
const blank = v => v === '' || v === null || v === undefined;
const toDay = s => { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d) / DAY; };
const daysInMonth = n => {
  const d = new Date(n * DAY);
  return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate();
};

function hotelProfit(data, from, to) {
  const first = toDay(from);
  const last = Math.min(toDay(to), toDay(data.today)); // never count future days
  const start0 = data.detailStart ? toDay(data.detailStart) : -Infinity;
  const inRange = d => d >= first && d <= last;
  const detailed = d => inRange(d) && d >= start0;
  const net = v => num(v) / (1 + num(data.taxPct) / 100);
  const r = { overnight: 0, shortStay: 0, extras: 0, kept: 0, history: 0, running: 0,
              commission: 0, fixed: 0, nights: 0, errors: [],
              daysWithoutCosts: 0, daysMissing: 0 };

  data.bookings.forEach(b => {
    const start = toDay(b.checkIn);
    if (b.status === 'Cancelled' || b.status === 'No-show') {
      if (detailed(start)) r.kept += net(b.chargeKept);
      return;
    }
    if (b.status !== 'Checked in' && b.status !== 'Checked out') return;
    const isShort = b.stayType === 'Short stay';
    const n = isShort ? 1 : toDay(b.checkOut) - start;
    if (!(n >= 1)) { r.errors.push(b.id + ': check-out must be after check-in'); return; }
    for (let i = 0; i < n; i++) {
      if (!detailed(start + i)) continue;
      const income = net(num(b.price) - num(b.discount) / n);
      if (isShort) r.shortStay += income;
      else { r.overnight += income; r.nights++; }
      r.commission += num(b.commission) / n;
    }
  });

  data.extras.forEach(e => { if (detailed(toDay(e.date))) r.extras += net(e.amount); });

  data.expenses.filter(e => e.kind === 'Running cost').forEach(e => {
    const start = toDay(e.date);
    if (start < start0) return; // already inside the History totals
    const n = Math.max(1, Math.round(num(e.coversDays)));
    for (let i = 0; i < n; i++) if (inRange(start + i)) r.running += num(e.amount) / n;
  });

  const seen = {};
  (data.history || []).forEach(h => {
    const d = toDay(h.date);
    if (!inRange(d) || d >= start0) return;
    if (seen[d]) { r.errors.push(h.date + ': two History rows for one day'); return; }
    seen[d] = true;
    if (blank(h.income)) r.daysMissing++;
    else r.history += num(h.income);
    if (blank(h.costs)) r.daysWithoutCosts++;
    else r.running += num(h.costs);
  });
  if (data.detailStart) {
    for (let d = first; d <= last && d < start0; d++) if (!seen[d]) r.daysMissing++;
  }

  for (let d = first; d <= last; d++) {
    data.fixedCosts.forEach(f => {
      if (d >= toDay(f.start) && (!f.end || d <= toDay(f.end))) r.fixed += num(f.monthly) / daysInMonth(d);
    });
  }

  r.income = r.overnight + r.shortStay + r.extras + r.kept + r.history;
  r.costs = r.running + r.commission + r.fixed;
  r.profit = r.income - r.costs;
  r.incomplete = r.daysWithoutCosts > 0 || r.daysMissing > 0;
  r.profitLabel = data.fixedCosts.length ? 'Profit' : 'Profit before fixed costs';
  return r;
}
