// Cálculos de dinero. Todo se maneja en CÉNTIMOS (números enteros)
// para evitar errores de redondeo (0,1 + 0,2 no da exactamente 0,3 con decimales).

/** Convierte un texto escrito por el usuario ("10", "10,5", "10.50 €") en céntimos.
 *  Devuelve null si está vacío o no es un importe válido. */
export function parseEuros(text) {
  if (text === null || text === undefined) return null;
  let s = String(text).trim().replace(/€/g, '').replace(/\s/g, '');
  if (s === '') return null;
  s = s.replace(',', '.');
  if (!/^\d+(\.\d{0,2})?$/.test(s)) return null;
  const [ent, dec = ''] = s.split('.');
  const cents = parseInt(ent, 10) * 100 + parseInt((dec + '00').slice(0, 2), 10);
  if (!Number.isSafeInteger(cents) || cents > 10_000_000) return null; // máx. 100.000 €
  return cents;
}

const fmt = new Intl.NumberFormat('es-ES', { style: 'currency', currency: 'EUR', minimumFractionDigits: 2, maximumFractionDigits: 2 });
/** 850 -> "8,50 €" */
export function formatEuros(cents) {
  if (cents === null || cents === undefined) return '—';
  return fmt.format(cents / 100);
}
/** 850 -> "8,50" (para rellenar campos de texto) */
export function centsToInput(cents) {
  if (cents === null || cents === undefined) return '';
  return (cents / 100).toFixed(2).replace('.', ',');
}

/** Calcula las líneas del pedido con los precios actuales.
 *  lines: [{productId, qty}], products: [{id, name, priceCents, costCents}] */
export function priceOrder(lines, products) {
  const byId = new Map(products.map(p => [p.id, p]));
  let totalCents = 0;
  let units = 0;
  const problems = [];
  const priced = lines.map(l => {
    // Producto personalizado (no está en la carta): nombre y precio puestos al cobrar
    // Combo con elección: el id de la línea es «combo|opción+opción»; el producto es el combo
    const base = byId.get(String(l.productId).split('|')[0]);
    const p = l.custom ? { name: l.custom.name, priceCents: l.custom.priceCents, costCents: l.custom.costCents ?? null }
      : base && l.choice && l.choice.names && l.choice.names.length ? { ...base, name: `${base.name} (${l.choice.names.join(', ')})` } : base;
    if (!p) {
      problems.push('Un producto del pedido ya no existe en la carta.');
      return { ...l, name: '(producto eliminado)', unitPriceCents: null, lineTotalCents: null, missing: true };
    }
    const hasSpecial = l.priceOverride !== undefined && l.priceOverride !== null;
    const list = p.priceCents === undefined ? null : p.priceCents;
    if (!hasSpecial && list === null) {
      problems.push(`«${p.name}» tiene el precio pendiente.`);
      return { ...l, name: p.name, unitPriceCents: null, lineTotalCents: null, pending: true };
    }
    const unit = hasSpecial ? l.priceOverride : list;           // precio aplicado en este pedido
    const lineTotalCents = unit * l.qty;
    totalCents += lineTotalCents;
    units += l.qty;
    const discountCents = hasSpecial && list !== null && unit < list ? (list - unit) * l.qty : 0;
    return { ...l, name: p.name, unitPriceCents: unit, listPriceCents: list, special: hasSpecial, discountCents,
      unitCostCents: p.costCents ?? null, lineTotalCents };
  });
  const discountCents = priced.reduce((a, l) => a + (l.discountCents || 0), 0);
  return { lines: priced, totalCents, units, discountCents, problems, canCharge: priced.length > 0 && problems.length === 0 };
}

/** Cálculo del pago en efectivo.
 *  tipMode: 'none' (devolver todo), 'all' (todo el cambio es propina), 'partial'. */
export function computeCash({ totalCents, givenCents, tipMode, tipPartialCents }) {
  const res = { totalCents, givenCents, tipCents: 0, changeCents: null, valid: false, error: null };
  if (givenCents === null || givenCents === undefined) {
    res.error = 'Introduce el efectivo entregado.';
    return res;
  }
  if (givenCents < totalCents) {
    res.error = `El efectivo no cubre el total. Faltan ${formatEuros(totalCents - givenCents)}.`;
    return res;
  }
  const excess = givenCents - totalCents;
  if (tipMode === 'all') {
    res.tipCents = excess;
  } else if (tipMode === 'partial') {
    if (tipPartialCents === null || tipPartialCents === undefined) {
      res.changeCents = null;
      res.error = 'Indica el importe de la propina.';
      return res;
    }
    if (tipPartialCents > excess) {
      res.tipCents = tipPartialCents;
      res.error = `El efectivo no cubre el total más la propina. La propina máxima es ${formatEuros(excess)}.`;
      return res;
    }
    res.tipCents = tipPartialCents;
  } else {
    res.tipCents = 0;
  }
  res.changeCents = excess - res.tipCents;
  res.valid = true;
  return res;
}

/** Pagos de una venta: una venta normal tiene un pago; una cuenta dividida, varios. */
export function paymentsOf(s) {
  if (Array.isArray(s.payments) && s.payments.length) return s.payments;
  return [{ method: s.method, amountCents: s.totalCents, tipCents: s.tipCents || 0, cashGivenCents: s.cashGivenCents ?? null, changeCents: s.changeCents ?? null }];
}
/** Reparte un total en n partes iguales que suman exactamente el total (los céntimos sobrantes, a las primeras). */
export function splitEqual(total, n) {
  const base = Math.floor(total / n), extra = total - base * n;
  return Array.from({ length: n }, (_, i) => base + (i < extra ? 1 : 0));
}
