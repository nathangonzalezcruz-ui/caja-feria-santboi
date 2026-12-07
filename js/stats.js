// Cálculo de estadísticas (puro, sin pantalla). Importes en céntimos.
// Solo cuentan las ventas válidas; las anuladas se informan aparte.

const TZS = 'Europe/Madrid';
const paysOf = s => (Array.isArray(s.payments) && s.payments.length ? s.payments : [{ method: s.method, amountCents: s.totalCents, tipCents: s.tipCents || 0 }]);
const hourF = new Intl.DateTimeFormat('en-GB', { timeZone: TZS, hour: '2-digit', hourCycle: 'h23' });
export const madridHour = iso => parseInt(hourF.format(new Date(iso)), 10) % 24;
const dayF = new Intl.DateTimeFormat('en-CA', { timeZone: TZS, year: 'numeric', month: '2-digit', day: '2-digit' });

/** sales: ventas (todas), expenses: gastos (todos), products: carta actual, days: jornadas.
 *  scope: { dayId } para una jornada, o null para toda la feria. */
export function computeStats(sales, expenses, products, days, scope = null) {
  const inScope = s => !scope || s.dayId === scope.dayId;
  const all = sales.filter(inScope);
  const validAll = all.filter(s => s.status !== 'void');           // con ajustes de cierre (dinero)
  const valid = validAll.filter(s => !s.adjust);                     // solo ventas de verdad
  const voided = all.filter(s => s.status === 'void' && !s.adjust);
  const adjustCents = validAll.filter(s => s.adjust).reduce((a, s) => a + s.totalCents, 0);
  const sum = (l, f) => l.reduce((a, x) => a + f(x), 0);
  const income = sum(validAll, s => s.totalCents);
  const tips = sum(valid, s => s.tipCents || 0);
  const units = sum(valid, s => s.items.reduce((a, i) => a + i.qty, 0));
  const pays = validAll.flatMap(paysOf);
  const cash = pays.filter(p => p.method === 'cash'), card = pays.filter(p => p.method === 'card');
  const nReal = m => valid.flatMap(paysOf).filter(p => p.method === m).length;
  const splitCount = valid.filter(s => s.method === 'split').length;

  // Por hora (hora de España)
  const byHour = Array.from({ length: 24 }, (_, h) => ({ h, n: 0, income: 0 }));
  for (const s of valid) { const h = parseInt(hourF.format(new Date(s.createdAt)), 10) % 24; byHour[h].n++; byHour[h].income += s.totalCents; }
  const used = byHour.filter(x => x.n);
  let hours = [];
  if (used.length) {
    // franja continua desde la primera hasta la última hora con ventas (la feria puede pasar de medianoche)
    const hs = used.map(x => x.h);
    const order = [...Array(24).keys()].map(i => (i + 6) % 24);            // empieza a las 6:00
    const idx = hs.map(h => order.indexOf(h));
    const from = Math.min(...idx), to = Math.max(...idx);
    hours = order.slice(from, to + 1).map(h => byHour[h]);
  }
  const peak = used.length ? used.reduce((a, b) => (b.income > a.income ? b : a)) : null;

  // Por jornada (solo en toda la feria)
  const byDay = [...days].sort((a, b) => a.openedAt.localeCompare(b.openedAt)).map((d, i) => {
    const l = sales.filter(s => s.dayId === d.id && s.status !== 'void');
    return { id: d.id, n: i + 1, openedAt: d.openedAt, closedAt: d.closedAt, count: l.filter(s => !s.adjust).length, income: sum(l, s => s.totalCents), tips: sum(l, s => s.tipCents || 0),
      cash: sum(l.flatMap(paysOf).filter(p => p.method === 'cash'), p => p.amountCents), card: sum(l.flatMap(paysOf).filter(p => p.method === 'card'), p => p.amountCents), diff: d.closedAt ? d.diffCents : null };
  });

  // Por producto (con precio y coste del momento de cada venta)
  const prod = new Map();
  for (const s of valid) for (const it of s.items) {
    const p = prod.get(it.name) || { name: it.name, units: 0, income: 0, cost: 0, missingCostUnits: 0, orders: 0 };
    p.units += it.qty; p.income += it.lineTotalCents; p.orders++;
    if (it.unitCostCents === null || it.unitCostCents === undefined) p.missingCostUnits += it.qty; else p.cost += it.unitCostCents * it.qty;
    prod.set(it.name, p);
  }
  const productRows = [...prod.values()].map(p => ({ ...p, share: income ? p.income / income : 0,
    margin: p.missingCostUnits ? null : p.income - p.cost, marginPct: p.missingCostUnits || !p.income ? null : (p.income - p.cost) / p.income }));
  // Unidades servidas contando lo que lleva cada combo (según la composición guardada en cada venta)
  const served = new Map();
  const add = (name, k, q) => { const o = served.get(name) || { name, loose: 0, inCombos: 0 }; o[k] += q; served.set(name, o); };
  let anyCombo = false;
  for (const s of valid) for (const it of s.items) {
    if (it.components && it.components.length) { anyCombo = true; for (const c of it.components) add(c.name, 'inCombos', c.qty * it.qty); }
    else add(it.name, 'loose', it.qty);
  }
  const servedRows = anyCombo ? [...served.values()].map(o => ({ ...o, total: o.loose + o.inCombos })).sort((a, b) => b.total - a.total) : [];
  const soldNames = new Set(productRows.map(p => p.name));
  const notSold = products.filter(p => p.visible && !soldNames.has(p.name)).map(p => p.name);

  // Costes: estimado por unidad (orientativo) y gastos reales apuntados (lo que usa el reparto)
  const knownCost = sum(productRows, p => p.cost);
  const missingCostUnits = sum(productRows, p => p.missingCostUnits);
  const expAll = expenses.filter(e => e.status !== 'void');
  // En una jornada solo se pueden atribuir los gastos de caja de esa jornada; los de socios son de toda la feria.
  const realExpenses = scope ? sum(expAll.filter(e => e.partnerId === 'caja' && e.dayId === scope.dayId), e => e.amountCents) : sum(expAll, e => e.amountCents);

  // Tamaño de los pedidos
  const sizes = valid.map(s => s.totalCents).sort((a, b) => a - b);
  const median = sizes.length ? (sizes.length % 2 ? sizes[(sizes.length - 1) / 2] : Math.round((sizes[sizes.length / 2 - 1] + sizes[sizes.length / 2]) / 2)) : null;
  const itemsPerOrder = valid.length ? units / valid.length : null;

  const discount = sum(valid, s => s.discountCents || 0);
  const discountedUnits = sum(valid, s => s.items.filter(i => i.special).reduce((a, i) => a + i.qty, 0));
  const freeUnits = sum(valid, s => s.items.filter(i => i.special && i.unitPriceCents === 0).reduce((a, i) => a + i.qty, 0));
  return {
    discount, discountedUnits, freeUnits,
    count: valid.length, income, adjustCents, tips, units, avg: valid.length ? Math.round((income - adjustCents) / valid.length) : null, median, itemsPerOrder,
    maxOrder: sizes.length ? sizes[sizes.length - 1] : null,
    voidCount: voided.length, voidAmount: sum(voided, s => s.totalCents),
    cash: { n: nReal('cash'), income: sum(cash, p => p.amountCents), tips: sum(cash, p => p.tipCents || 0) },
    card: { n: nReal('card'), income: sum(card, p => p.amountCents) }, splitCount,
    hours, peak, byDay, productRows, notSold, servedRows,
    cost: { known: knownCost, missingUnits: missingCostUnits, complete: missingCostUnits === 0 && productRows.length > 0,
      grossMargin: missingCostUnits === 0 ? income - knownCost : null },
    realExpenses, scoped: !!scope,
    days: new Set(valid.map(s => dayF.format(new Date(s.createdAt)))).size,
  };
}
