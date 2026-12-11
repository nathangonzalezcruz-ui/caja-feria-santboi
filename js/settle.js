// Cálculo del reparto final. Todo en céntimos (enteros) y porcentajes en centésimas (2000 = 20 %).

/** Reparte `total` céntimos según porcentajes, de forma que la suma sea EXACTAMENTE `total`.
 *  Método del resto mayor: cada uno recibe la parte entera y los céntimos sobrantes
 *  van a quienes tenían la parte decimal más grande. Funciona también con totales negativos (pérdidas). */
export function allocate(total, pctsBp) {
  const raw = pctsBp.map(p => (total * p) / 10000);
  const base = raw.map(Math.floor);
  let rest = total - base.reduce((a, b) => a + b, 0);
  const order = raw.map((r, i) => ({ i, frac: r - Math.floor(r) })).sort((a, b) => b.frac - a.frac || a.i - b.i);
  for (let k = 0; rest > 0; k = (k + 1) % order.length, rest--) base[order[k].i] += 1;
  return base;
}

/** partners: [{id, name, pctBp}], sales: ventas (se ignoran las anuladas), expenses: gastos (se ignoran los anulados). */
export const CAJA = 'caja';   // gastos pagados con dinero de la caja: restan beneficio, no se devuelven a nadie
export const PEND = 'pendiente';   // gastos aún sin pagar: restan beneficio y se reserva el dinero para pagarlos

export function settle(partners, sales, expenses) {
  const validSales = sales.filter(s => s.status !== 'void');
  const validExp = expenses.filter(e => e.status !== 'void');
  const productsCents = validSales.reduce((a, s) => a + s.totalCents, 0);
  const tipsCents = validSales.reduce((a, s) => a + (s.tipCents || 0), 0);
  const expensesCents = validExp.reduce((a, e) => a + e.amountCents, 0);
  const productProfitCents = productsCents - expensesCents;       // beneficio de las ventas, sin propinas
  const profitCents = productProfitCents + tipsCents;              // beneficio total a repartir

  const pcts = partners.map(p => p.pctBp);
  const profitShares = allocate(productProfitCents, pcts);
  const tipShares = allocate(tipsCents, pcts);
  const known = new Set(partners.map(p => p.id));
  const cashBoxCents = validExp.filter(e => e.partnerId === CAJA).reduce((a, e) => a + e.amountCents, 0);   // pagado con dinero de la caja
  const pendingCents = validExp.filter(e => e.partnerId === PEND).reduce((a, e) => a + e.amountCents, 0);   // aún por pagar
  const orphanExpenses = validExp.filter(e => e.partnerId !== CAJA && e.partnerId !== PEND && !known.has(e.partnerId));

  const rows = partners.map((p, i) => {
    const paidCents = validExp.filter(e => e.partnerId === p.id).reduce((a, e) => a + e.amountCents, 0);
    const receivesCents = paidCents + profitShares[i] + tipShares[i];
    return { id: p.id, name: p.name, pctBp: p.pctBp, paidCents, profitShareCents: profitShares[i], tipShareCents: tipShares[i],
      gainCents: profitShares[i] + tipShares[i], receivesCents };
  });
  // Dinero que queda para repartir: lo obtenido (efectivo neto + tarjeta) menos lo que ya salió de la caja para gastos.
  // Los pendientes de pago también se apartan: ese dinero no es para repartir, es para pagarlos.
  const totalToShare = productsCents + tipsCents - cashBoxCents - pendingCents;
  return {
    productsCents, tipsCents, expensesCents, productProfitCents, profitCents, totalToShare,
    salesCount: validSales.length, expensesCount: validExp.length, rows, orphanExpenses, cashBoxCents, pendingCents,
    pendingCount: validExp.filter(e => e.partnerId === PEND).length,
    partnerExpensesCents: expensesCents - cashBoxCents - pendingCents,
    orphanCents: orphanExpenses.reduce((a, e) => a + e.amountCents, 0),
    // Comprobación: lo que se llevan todos = dinero obtenido (menos gastos de socios que ya no existen)
    check: rows.reduce((a, r) => a + r.receivesCents, 0) === totalToShare - orphanExpenses.reduce((a, e) => a + e.amountCents, 0),
  };
}
