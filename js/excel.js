// Exportación a Excel (.xlsx) con formato, usando la librería ExcelJS.
// Hojas: Resumen, Ventas, Detalle productos, Productos, Por día y hora, Caja diaria, Gastos, Reparto, Carta.

const EUR = '#,##0.00 "€";[Red]-#,##0.00 "€"';
const PCT = '0.00%';
const GREEN = 'FF1F6F43', GREEN_SOFT = 'FFE3F1E8', GREY = 'FF8A8A8A', VOID_FILL = 'FFF3EFEE', LINE = 'FFDEDAD0';
const XL_TZ = 'Europe/Madrid';
const partsFmt = new Intl.DateTimeFormat('en-GB', { timeZone: XL_TZ, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' });

/** Fecha/hora de España como fecha de Excel (Excel no tiene zona horaria). */
function madrid(iso) {
  if (!iso) return null;
  const p = Object.fromEntries(partsFmt.formatToParts(new Date(iso)).map(x => [x.type, x.value]));
  return new Date(Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour % 24, +p.minute, +p.second));
}
const dayOnly = iso => { const d = madrid(iso); return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())); };
const eur = c => (c === null || c === undefined ? null : c / 100);
const methodLabel = m => (m === 'card' ? 'Tarjeta' : m === 'cash' ? 'Efectivo' : m === 'split' ? 'Cuenta dividida' : m);
const paysOf = s => (Array.isArray(s.payments) && s.payments.length ? s.payments : [{ method: s.method, amountCents: s.totalCents, tipCents: s.tipCents || 0, cashGivenCents: s.cashGivenCents ?? null, changeCents: s.changeCents ?? null }]);

function styleHeader(row) {
  row.eachCell(c => {
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN } };
    c.alignment = { vertical: 'middle', wrapText: true };
    c.border = { bottom: { style: 'thin', color: { argb: LINE } } };
  });
  row.height = 30;
}

/** Crea una hoja de tabla: título, columnas con formato, filas, filtros y fila de totales opcional. */
function tableSheet(wb, name, title, columns, rows, opts = {}) {
  const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 3 }], pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
  ws.getCell('A1').value = title;
  ws.getCell('A1').font = { bold: true, size: 14, color: { argb: GREEN } };
  if (opts.subtitle) { ws.getCell('A2').value = opts.subtitle; ws.getCell('A2').font = { italic: true, color: { argb: GREY } }; }
  ws.columns = columns.map(c => ({ key: c.key, width: c.width || 14 }));
  const header = ws.getRow(3);
  columns.forEach((c, i) => { header.getCell(i + 1).value = c.header; });
  styleHeader(header);
  rows.forEach((r, idx) => {
    const row = ws.getRow(4 + idx);
    columns.forEach((c, i) => {
      const cell = row.getCell(i + 1);
      cell.value = r[c.key] === undefined ? null : r[c.key];
      if (c.fmt) cell.numFmt = c.fmt;
    });
    if (opts.rowStyle) opts.rowStyle(row, r);
  });
  const last = 3 + rows.length;
  if (rows.length) ws.autoFilter = { from: { row: 3, column: 1 }, to: { row: last, column: columns.length } };
  if (opts.totals && rows.length) {
    const tr = ws.getRow(last + 1);
    tr.getCell(1).value = opts.totalsLabel || 'Total (filas visibles)';
    columns.forEach((c, i) => {
      if (opts.totals.includes(c.key)) {
        const col = ws.getColumn(i + 1).letter;
        const cell = tr.getCell(i + 1);
        cell.value = { formula: `SUBTOTAL(109,${col}4:${col}${last})` };
        cell.numFmt = c.fmt || '0';
      }
    });
    tr.eachCell(c => { c.font = { bold: true }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_SOFT } }; });
  }
  return ws;
}

function kvSheet(wb, name, title, sections) {
  const ws = wb.addWorksheet(name, { pageSetup: { orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
  ws.columns = [{ width: 44 }, { width: 20 }, { width: 50 }];
  ws.getCell('A1').value = title;
  ws.getCell('A1').font = { bold: true, size: 16, color: { argb: GREEN } };
  let r = 3;
  for (const sec of sections) {
    const h = ws.getRow(r++);
    h.getCell(1).value = sec.title; styleHeader(h); h.getCell(2).fill = h.getCell(1).fill; h.getCell(3).fill = h.getCell(1).fill;
    for (const [label, value, fmt, note] of sec.rows) {
      const row = ws.getRow(r++);
      row.getCell(1).value = label;
      row.getCell(2).value = value;
      if (fmt) row.getCell(2).numFmt = fmt;
      if (note) { row.getCell(3).value = note; row.getCell(3).font = { italic: true, color: { argb: GREY } }; }
      row.getCell(2).font = { bold: true };
    }
    r++;
  }
  return ws;
}

/**
 * data: { products, sales, expenses, partners, days, settlement, appVersion, generatedAt }
 * settlement: resultado de settle() (reparto).
 */
export function buildWorkbook(ExcelJS, data) {
  const { products, sales, expenses, partners, days, settlement: st } = data;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Caja Feria Sant Boi'; wb.created = new Date();
  const valid = sales.filter(s => s.status !== 'void');
  const voided = sales.filter(s => s.status === 'void');
  const sum = (l, f) => l.reduce((a, x) => a + f(x), 0);
  const allPays = valid.flatMap(paysOf);
  const cash = allPays.filter(p => p.method === 'cash'), card = allPays.filter(p => p.method === 'card');
  const sorted = [...sales].sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  const dayIndex = new Map([...days].sort((a, b) => a.openedAt.localeCompare(b.openedAt)).map((d, i) => [d.id, i + 1]));
  const generated = madrid(data.generatedAt || new Date().toISOString());

  // --- Productos: unidades, ingresos y costes desde las ventas válidas (precio y coste del momento) ---
  const prod = new Map();
  for (const s of valid) for (const it of s.items) {
    const k = it.name;
    const p = prod.get(k) || { name: k, units: 0, income: 0, cost: 0, costMissingUnits: 0 };
    p.units += it.qty; p.income += it.lineTotalCents;
    if (it.unitCostCents === null || it.unitCostCents === undefined) p.costMissingUnits += it.qty;
    else p.cost += it.unitCostCents * it.qty;
    prod.set(k, p);
  }
  const prodRows = [...prod.values()].sort((a, b) => b.income - a.income).map((p, i) => ({
    rank: i + 1, name: p.name, units: p.units, income: eur(p.income),
    share: st.productsCents ? p.income / st.productsCents : 0,
    cost: p.costMissingUnits ? null : eur(p.cost),
    margin: p.costMissingUnits ? null : eur(p.income - p.cost),
    note: p.costMissingUnits ? `Falta el coste de ${p.costMissingUnits} ud.: margen no calculado` : '',
  }));
  const costMissing = prodRows.some(r => r.note);
  // Unidades servidas contando combos
  const served = new Map(); let anyCombo = false;
  for (const s of valid) for (const it of s.items) {
    if (it.components && it.components.length) { anyCombo = true; for (const c of it.components) { const o = served.get(c.name) || { loose: 0, combo: 0 }; o.combo += c.qty * it.qty; served.set(c.name, o); } }
    else { const o = served.get(it.name) || { loose: 0, combo: 0 }; o.loose += it.qty; served.set(it.name, o); }
  }
  const knownCost = [...prod.values()].reduce((a, p) => a + p.cost, 0);

  // --- Resumen ---
  kvSheet(wb, 'Resumen', `${data.editionName || 'Feria'} · resumen de ventas y reparto`, [
    { title: 'Ventas', rows: [
      ['Ventas válidas', valid.length],
      ['Ingresos por productos (sin propinas)', eur(st.productsCents), EUR],
      ['Importe medio por pedido (sin propinas)', valid.length ? eur(Math.round(st.productsCents / valid.length)) : null, EUR],
      ['Cobrado en efectivo', eur(sum(cash, p => p.amountCents)), EUR, `${cash.length} pagos`],
      ['Cobrado con tarjeta', eur(sum(card, p => p.amountCents)), EUR, `${card.length} pagos`],
      ['Cuentas divididas', valid.filter(s => s.method === 'split').length, null, 'Cada parte cuenta en su método (hoja Pagos)'],
      ['Propinas', eur(st.tipsCents), EUR, 'Se guardan aparte de los ingresos'],
      ['Descuentos e invitaciones', eur(sum(valid, s => s.discountCents || 0)), EUR, 'Diferencia entre el precio normal y lo cobrado'],
      ['Ventas anuladas (no cuentan)', voided.length, null, `${(sum(voided, s => s.totalCents) / 100).toFixed(2).replace('.', ',')} € en total`],
      ['Unidades vendidas', sum(valid, s => s.items.reduce((a, i) => a + i.qty, 0))],
    ] },
    { title: 'Costes y beneficio', rows: [
      ['Gastos pagados por los socios', eur(st.partnerExpensesCents), EUR, 'Se les devuelve en el reparto'],
      ['Gastos pagados con dinero de la caja', eur(st.cashBoxCents), EUR, 'No se devuelven a nadie'],
      ['Beneficio de las ventas (ventas − todos los gastos)', eur(st.productProfitCents), EUR],
      ['Dinero a repartir (efectivo + tarjeta)', eur(st.totalToShare), EUR, 'Ventas + propinas − gastos pagados con la caja. Es la suma de lo que se lleva cada socio'],
      ['Beneficio total a repartir (con propinas)', eur(st.profitCents), EUR, st.profitCents < 0 ? 'Pérdida: se reparte según los porcentajes' : 'Lo que se reparte por porcentajes, después de devolver a cada socio lo que pagó'],
      ['Coste de los productos vendidos (estimado)', costMissing ? null : eur(knownCost), EUR, costMissing ? 'Incompleto: faltan costes por unidad (ver hoja Productos). Solo orientativo.' : 'Orientativo; el reparto usa los gastos reales'],
    ] },
    { title: 'Caja', rows: [
      ['Jornadas cerradas', days.filter(d => d.closedAt).length],
      ['Descuadre acumulado (contado − esperado)', eur(days.filter(d => d.closedAt).reduce((a, d) => a + (d.diffCents || 0), 0)), EUR],
    ] },
    { title: 'Archivo', rows: [
      ['Generado', generated, 'dd/mm/yyyy hh:mm', 'Hora de España'],
      ['Versión de la app', data.appVersion || ''],
    ] },
  ]);

  // --- Ventas ---
  tableSheet(wb, 'Ventas', 'Todas las ventas (incluidas las anuladas)', [
    { key: 'id', header: 'ID', width: 12 },
    { key: 'orderNo', header: 'Nº pedido', width: 10 },
    { key: 'invoiceNo', header: 'Nº factura', width: 16 },
    { key: 'date', header: 'Fecha', width: 12, fmt: 'dd/mm/yyyy' },
    { key: 'time', header: 'Hora', width: 9, fmt: 'hh:mm' },
    { key: 'day', header: 'Jornada', width: 9 },
    { key: 'status', header: 'Estado', width: 11 },
    { key: 'method', header: 'Método', width: 11 },
    { key: 'total', header: 'Total productos', width: 15, fmt: EUR },
    { key: 'tip', header: 'Propina', width: 11, fmt: EUR },
    { key: 'given', header: 'Efectivo entregado', width: 15, fmt: EUR },
    { key: 'change', header: 'Cambio devuelto', width: 14, fmt: EUR },
    { key: 'items', header: 'Productos', width: 50 },
    { key: 'voidedAt', header: 'Anulada el', width: 16, fmt: 'dd/mm/yyyy hh:mm' },
    { key: 'voidReason', header: 'Motivo anulación', width: 30 },
    { key: 'by', header: 'Cobrado por', width: 14 },
    { key: 'fullId', header: 'Identificador completo', width: 38 },
  ], sorted.map(s => {
    const d = madrid(s.createdAt);
    const isVoid = s.status === 'void';
    return {
      id: s.id.slice(0, 8).toUpperCase(), orderNo: s.orderNo ?? null, invoiceNo: s.invoiceNo || '', by: s.by || '', date: dayOnly(s.createdAt), time: d, day: s.dayId ? dayIndex.get(s.dayId) || '' : '',
      status: isVoid ? 'ANULADA' : 'Válida', method: s.method === 'split' ? `Dividida (${s.payments.length})` : methodLabel(s.method),
      // Las anuladas se muestran con importe 0 en las columnas que suman, para que los totales sean correctos.
      total: isVoid ? 0 : eur(s.totalCents), tip: isVoid ? 0 : eur(s.tipCents || 0),
      given: s.method === 'cash' ? eur(s.cashGivenCents) : null, change: s.method === 'cash' ? eur(s.changeCents) : null,
      items: (isVoid ? `[Anulada: ${(s.totalCents / 100).toFixed(2).replace('.', ',')} €] ` : '') + s.items.map(i => `${i.qty}× ${i.name}`).join(', '),
      voidedAt: madrid(s.voidedAt), voidReason: s.voidReason || '', fullId: s.id,
    };
  }), {
    subtitle: 'Las ventas anuladas aparecen con importe 0 (su importe original está en «Productos»). Usa los filtros de la cabecera.',
    totals: ['total', 'tip'],
    rowStyle: (row, r) => { if (r.status === 'ANULADA') row.eachCell(c => { c.font = { italic: true, color: { argb: GREY } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: VOID_FILL } }; }); },
  });

  // --- Pagos (una fila por pago; las cuentas divididas tienen varias) ---
  const payRows = [];
  for (const s of sorted) paysOf(s).forEach((p, i, arr) => {
    const isVoid = s.status === 'void';
    payRows.push({ id: s.id.slice(0, 8).toUpperCase(), date: dayOnly(s.createdAt), time: madrid(s.createdAt), status: isVoid ? 'ANULADA' : 'Válida',
      part: arr.length > 1 ? `${i + 1} de ${arr.length}` : 'Única', method: methodLabel(p.method), amount: isVoid ? 0 : eur(p.amountCents), tip: isVoid ? 0 : eur(p.tipCents || 0),
      given: p.method === 'cash' ? eur(p.cashGivenCents) : null, change: p.method === 'cash' ? eur(p.changeCents) : null });
  });
  const wsPagos = tableSheet(wb, 'Pagos', 'Pagos (efectivo y tarjeta); las cuentas divididas tienen una fila por parte', [
    { key: 'id', header: 'ID venta', width: 12 }, { key: 'date', header: 'Fecha', width: 12, fmt: 'dd/mm/yyyy' }, { key: 'time', header: 'Hora', width: 9, fmt: 'hh:mm' },
    { key: 'status', header: 'Estado', width: 11 }, { key: 'part', header: 'Parte', width: 9 }, { key: 'method', header: 'Método', width: 11 },
    { key: 'amount', header: 'Importe', width: 12, fmt: EUR }, { key: 'tip', header: 'Propina', width: 11, fmt: EUR },
    { key: 'given', header: 'Efectivo entregado', width: 15, fmt: EUR }, { key: 'change', header: 'Cambio', width: 11, fmt: EUR },
  ], payRows, { totals: ['amount', 'tip'], subtitle: 'Filtra por «Método» para ver el total cobrado en efectivo o con tarjeta.',
    rowStyle: (row, r) => { if (r.status === 'ANULADA') row.eachCell(c => { c.font = { italic: true, color: { argb: GREY } }; }); } });

  // --- Detalle de productos por venta ---
  const lines = [];
  for (const s of sorted) for (const it of s.items) {
    const isVoid = s.status === 'void';
    lines.push({
      id: s.id.slice(0, 8).toUpperCase(), date: dayOnly(s.createdAt), time: madrid(s.createdAt), status: isVoid ? 'ANULADA' : 'Válida',
      method: methodLabel(s.method), name: it.name, qty: isVoid ? 0 : it.qty, price: eur(it.unitPriceCents), amount: isVoid ? 0 : eur(it.lineTotalCents),
      list: it.listPriceCents === null || it.listPriceCents === undefined ? null : eur(it.listPriceCents),
      special: it.special ? (it.unitPriceCents === 0 ? 'Invitación' : 'Precio especial') : '', disc: isVoid ? 0 : eur(it.discountCents || 0),
      cost: it.unitCostCents === null || it.unitCostCents === undefined ? 'falta' : eur(it.unitCostCents),
    });
  }
  tableSheet(wb, 'Detalle productos', 'Productos de cada venta (precio y coste del momento de la venta)', [
    { key: 'id', header: 'ID venta', width: 12 }, { key: 'date', header: 'Fecha', width: 12, fmt: 'dd/mm/yyyy' },
    { key: 'time', header: 'Hora', width: 9, fmt: 'hh:mm' }, { key: 'status', header: 'Estado', width: 11 },
    { key: 'method', header: 'Método', width: 11 }, { key: 'name', header: 'Producto', width: 28 },
    { key: 'qty', header: 'Cantidad', width: 10 }, { key: 'price', header: 'Precio cobrado / ud.', width: 16, fmt: EUR },
    { key: 'amount', header: 'Importe', width: 12, fmt: EUR }, { key: 'list', header: 'Precio normal / ud.', width: 16, fmt: EUR },
    { key: 'special', header: 'Precio especial', width: 15 }, { key: 'disc', header: 'Descuento', width: 12, fmt: EUR },
    { key: 'cost', header: 'Coste unitario', width: 14, fmt: EUR },
  ], lines, {
    totals: ['qty', 'amount', 'disc'],
    rowStyle: (row, r) => { if (r.status === 'ANULADA') row.eachCell(c => { c.font = { italic: true, color: { argb: GREY } }; }); },
  });

  // --- Productos ---
  tableSheet(wb, 'Productos', 'Ventas por producto (más vendidos primero, solo ventas válidas)', [
    { key: 'rank', header: '#', width: 5 }, { key: 'name', header: 'Producto', width: 28 }, { key: 'units', header: 'Unidades', width: 10 },
    { key: 'income', header: 'Ingresos', width: 13, fmt: EUR }, { key: 'share', header: '% de ingresos', width: 13, fmt: PCT },
    { key: 'cost', header: 'Coste estimado', width: 14, fmt: EUR }, { key: 'margin', header: 'Margen estimado', width: 15, fmt: EUR },
    { key: 'note', header: 'Nota', width: 44 },
  ], prodRows, { totals: ['units', 'income'], subtitle: costMissing ? 'Faltan costes por unidad en algunos productos: el margen de esos productos no se calcula.' : 'Coste y margen según el coste por unidad de cada venta (orientativo).' });

  if (anyCombo) {
    tableSheet(wb, 'Servido con combos', 'Unidades servidas contando lo que lleva cada combo', [
      { key: 'name', header: 'Producto', width: 28 }, { key: 'loose', header: 'Sueltas', width: 10 },
      { key: 'combo', header: 'Dentro de combos', width: 16 }, { key: 'total', header: 'Total servido', width: 14 },
    ], [...served.entries()].map(([name, o]) => ({ name, loose: o.loose, combo: o.combo, total: o.loose + o.combo })).sort((a, b) => b.total - a.total),
    { totals: ['loose', 'combo', 'total'], subtitle: 'El dinero de cada combo cuenta en el propio combo (hoja Productos); aquí solo se cuentan unidades.' });
  }

  // --- Combos: cuántos se venden, con qué y qué se elige ---
  if (anyCombo) {
    const prodName = new Map((products || []).map(p => [p.id, p.name]));
    const comboName = it => prodName.get(String(it.productId).split('|')[0]) || String(it.name).replace(/\s*\(.*\)$/, '');
    const lleva = it => (it.components || []).map(c => `${c.qty > 1 ? c.qty + '× ' : ''}${c.name}`).join(' + ');
    const nDays = dayIndex.size;
    const combos = new Map(), choices = new Map();
    let comboUnits = 0, comboIncome = 0;
    for (const s of valid) for (const it of s.items) {
      if (!it.components || !it.components.length) continue;
      const name = comboName(it), dn = dayIndex.get(s.dayId) || 0;
      const c = combos.get(name) || { name, units: 0, income: 0, orders: 0, perDay: Array(nDays + 1).fill(0), lleva: new Map() };
      c.units += it.qty; c.income += it.lineTotalCents; c.orders += 1; c.perDay[dn] += it.qty;
      const ll = lleva(it); c.lleva.set(ll, (c.lleva.get(ll) || 0) + it.qty);
      combos.set(name, c);
      const elec = it.choice && it.choice.names && it.choice.names.length ? it.choice.names.join(' + ') : '— (sin elegir nada)';
      const k = name + '|' + elec;
      const e = choices.get(k) || { name, elec, lleva: ll, units: 0, income: 0 };
      e.units += it.qty; e.income += it.lineTotalCents; choices.set(k, e);
      comboUnits += it.qty; comboIncome += it.lineTotalCents;
    }
    const dayCols = [...Array(nDays).keys()].map(i => ({ key: 'd' + (i + 1), header: `Jornada ${i + 1}`, width: 11 }));
    tableSheet(wb, 'Combos', 'Combos vendidos: cuántos, cuánto dinero y qué llevan', [
      { key: 'rank', header: '#', width: 5 }, { key: 'name', header: 'Combo', width: 22 },
      { key: 'units', header: 'Vendidos', width: 10 }, { key: 'income', header: 'Ingresos', width: 13, fmt: EUR },
      { key: 'avg', header: 'Precio medio', width: 13, fmt: EUR }, { key: 'share', header: '% de los combos', width: 15, fmt: '0%' },
      ...dayCols, { key: 'lleva', header: 'Qué lleva', width: 60 },
    ], [...combos.values()].sort((a, b) => b.units - a.units || b.income - a.income).map((c, i) => ({
      rank: i + 1, name: c.name, units: c.units, income: eur(c.income), avg: c.units ? eur(Math.round(c.income / c.units)) : null,
      share: comboUnits ? c.units / comboUnits : 0,
      ...Object.fromEntries(dayCols.map((d, j) => [d.key, c.perDay[j + 1]])),
      lleva: [...c.lleva.entries()].sort((a, b) => b[1] - a[1]).map(([t, n]) => c.lleva.size > 1 ? `${t} (${n})` : t).join(' · '),
    })), { totals: ['units', 'income', ...dayCols.map(d => d.key)],
      subtitle: `En total ${comboUnits} combos (${(comboIncome / 100).toFixed(2).replace('.', ',')} €). «Jornada» = cada día de feria. Ordenados de más a menos vendido.` });
    tableSheet(wb, 'Combos por elección', 'Qué eligió la gente dentro de cada combo', [
      { key: 'name', header: 'Combo', width: 22 }, { key: 'elec', header: 'Elección', width: 34 },
      { key: 'units', header: 'Veces', width: 9 }, { key: 'pct', header: '% dentro del combo', width: 17, fmt: '0%' },
      { key: 'income', header: 'Ingresos', width: 13, fmt: EUR }, { key: 'lleva', header: 'Lleva', width: 60 },
    ], [...choices.values()].sort((a, b) => a.name.localeCompare(b.name) || b.units - a.units).map(e => ({
      ...e, pct: combos.get(e.name).units ? e.units / combos.get(e.name).units : 0, income: eur(e.income),
    })), { totals: ['units', 'income'], subtitle: 'Sirve para saber qué opción gusta más en los combos que dejan elegir (por ejemplo, caña o vermut).' });
  }

  // --- Por día y hora ---
  const byDH = new Map();
  for (const s of valid) {
    const d = madrid(s.createdAt);
    const k = `${d.getUTCFullYear()}-${d.getUTCMonth()}-${d.getUTCDate()}-${d.getUTCHours()}`;
    const o = byDH.get(k) || { date: dayOnly(s.createdAt), hour: `${String(d.getUTCHours()).padStart(2, '0')}:00–${String((d.getUTCHours() + 1) % 24).padStart(2, '0')}:00`, n: 0, income: 0, tips: 0, sort: d.getTime() - d.getUTCMinutes() * 60000 - d.getUTCSeconds() * 1000 };
    o.n += 1; o.income += s.totalCents; o.tips += s.tipCents || 0; byDH.set(k, o);
  }
  tableSheet(wb, 'Por día y hora', 'Ventas por día y franja horaria (hora de España)', [
    { key: 'date', header: 'Fecha', width: 12, fmt: 'dd/mm/yyyy' }, { key: 'hour', header: 'Franja', width: 13 },
    { key: 'n', header: 'Ventas', width: 9 }, { key: 'income', header: 'Ingresos', width: 13, fmt: EUR }, { key: 'tips', header: 'Propinas', width: 12, fmt: EUR },
  ], [...byDH.values()].sort((a, b) => a.sort - b.sort).map(o => ({ ...o, income: eur(o.income), tips: eur(o.tips) })), { totals: ['n', 'income', 'tips'] });

  // --- Caja diaria ---
  tableSheet(wb, 'Caja diaria', 'Apertura y cierre de caja de cada jornada', [
    { key: 'n', header: 'Jornada', width: 9 }, { key: 'opened', header: 'Apertura', width: 17, fmt: 'dd/mm/yyyy hh:mm' },
    { key: 'closed', header: 'Cierre', width: 17, fmt: 'dd/mm/yyyy hh:mm' }, { key: 'opening', header: 'Caja inicial', width: 13, fmt: EUR },
    { key: 'cashIn', header: 'Efectivo cobrado', width: 15, fmt: EUR }, { key: 'cashOut', header: 'Gastos de caja', width: 14, fmt: EUR },
    { key: 'expected', header: 'Debería haber', width: 14, fmt: EUR },
    { key: 'counted', header: 'Contado', width: 12, fmt: EUR }, { key: 'diff', header: 'Diferencia', width: 12, fmt: EUR },
    { key: 'card', header: 'Tarjeta (datáfono)', width: 16, fmt: EUR }, { key: 'note', header: 'Nota', width: 36 },
  ], [...days].sort((a, b) => a.openedAt.localeCompare(b.openedAt)).map((d, i) => ({
    n: i + 1, opened: madrid(d.openedAt), closed: d.closedAt ? madrid(d.closedAt) : 'Abierta', opening: eur(d.openingCents),
    cashIn: d.summary ? eur(d.summary.cashInCents) : null, cashOut: d.summary ? eur(d.summary.cashOutCents || 0) : null, expected: d.closedAt ? eur(d.expectedCents) : null,
    counted: d.closedAt ? eur(d.countedCents) : null, diff: d.closedAt ? eur(d.diffCents) : null,
    card: d.summary ? eur(d.summary.cardSalesCents) : null, note: d.note || '',
  })), { subtitle: 'Cifras guardadas en el momento del cierre. Diferencia = contado − debería haber.', totals: ['diff', 'card'] });

  // --- Gastos ---
  const pName = e => e.partnerId === 'pendiente' ? 'PENDIENTE DE PAGO' : e.partnerId === 'caja' ? 'Caja (dinero de la caja)' : (partners.find(p => p.id === e.partnerId)?.name || `${e.partnerName} (ya no es socio)`);
  tableSheet(wb, 'Gastos', 'Gastos (de socios y pagados con la caja)', [
    { key: 'date', header: 'Fecha', width: 17, fmt: 'dd/mm/yyyy hh:mm' }, { key: 'who', header: 'Pagado por', width: 18 },
    { key: 'concept', header: 'Concepto', width: 40 }, { key: 'amount', header: 'Importe', width: 12, fmt: EUR }, { key: 'status', header: 'Estado', width: 11 },
    { key: 'edited', header: 'Editado', width: 17, fmt: 'dd/mm/yyyy hh:mm' }, { key: 'before', header: 'Datos anteriores', width: 48 },
  ], [...expenses].sort((a, b) => a.createdAt.localeCompare(b.createdAt)).map(e => ({
    date: madrid(e.createdAt), who: pName(e), concept: e.concept, amount: e.status === 'void' ? 0 : eur(e.amountCents),
    status: e.status === 'void' ? `ANULADO (${(e.amountCents / 100).toFixed(2).replace('.', ',')} €)` : 'Válido',
    edited: e.editedAt ? madrid(e.editedAt) : null,
    before: (e.history || []).map(h => h.prevLabel).join(' → '),
  })), { totals: ['amount'], rowStyle: (row, r) => { if (r.status !== 'Válido') row.eachCell(c => { c.font = { italic: true, color: { argb: GREY } }; }); } });

  // --- Reparto ---
  const ws = tableSheet(wb, 'Reparto', 'Reparto final entre socios', [
    { key: 'name', header: 'Socio', width: 18 }, { key: 'pct', header: 'Porcentaje', width: 11, fmt: PCT },
    { key: 'paid', header: 'Pagó (se le devuelve)', width: 18, fmt: EUR }, { key: 'profit', header: 'Parte del beneficio', width: 18, fmt: EUR },
    { key: 'tips', header: 'Parte de propinas', width: 16, fmt: EUR }, { key: 'gain', header: 'Gana en total', width: 14, fmt: EUR },
    { key: 'receives', header: 'Se lleva', width: 14, fmt: EUR },
  ], st.rows.map(r => ({ name: r.name, pct: r.pctBp / 10000, paid: eur(r.paidCents), profit: eur(r.profitShareCents), tips: eur(r.tipShareCents), gain: eur(r.gainCents), receives: eur(r.receivesCents) })), {
    subtitle: 'Beneficio = ventas + propinas − gastos. Cada socio recupera lo que pagó y se lleva su porcentaje del beneficio. Si «Se lleva» es negativo, tiene que poner ese dinero.',
    totals: ['pct', 'paid', 'profit', 'tips', 'gain', 'receives'], totalsLabel: 'Total',
  });
  const base = 3 + st.rows.length + 3;
  [['Ventas', st.productsCents], ['Propinas', st.tipsCents], ['Gastos pagados con dinero de la caja', -st.cashBoxCents], ['Apartado para gastos pendientes de pago', -(st.pendingCents || 0)], ['DINERO A REPARTIR (efectivo + tarjeta)', st.totalToShare, true],
   [null], ['Se reparte así:'], ['1. Se devuelve a los socios lo que pagaron', st.partnerExpensesCents], [st.profitCents >= 0 ? '2. Beneficio (por porcentajes)' : '2. Pérdida (por porcentajes)', st.profitCents],
   ['TOTAL QUE OS LLEVÁIS', st.partnerExpensesCents + st.profitCents, true]].forEach(([l, v, bold], i) => {
    const row = ws.getRow(base + i); if (l === null) return;
    row.getCell(1).value = l; row.getCell(1).font = { bold: !!bold };
    if (v !== undefined) { row.getCell(3).value = eur(v); row.getCell(3).numFmt = EUR; row.getCell(3).font = { bold: !!bold }; }
  });

  // --- Carta (para el año que viene) ---
  const pname = id => products.find(p => p.id === id)?.name || '?';
  tableSheet(wb, 'Carta', 'Carta y precios actuales', [
    { key: 'name', header: 'Producto', width: 28 }, { key: 'price', header: 'Precio de venta', width: 15, fmt: EUR },
    { key: 'cost', header: 'Coste por unidad', width: 16, fmt: EUR }, { key: 'visible', header: 'Visible', width: 9 },
    { key: 'comps', header: 'Lleva (combo)', width: 40 },
  ], products.map(p => ({ name: p.name, price: p.priceCents === null ? 'pendiente' : eur(p.priceCents), cost: p.costCents === null ? 'falta' : eur(p.costCents), visible: p.visible ? 'Sí' : 'No',
    comps: (p.components || []).map(c => `${c.qty}× ${pname(c.productId)}`).join(', ') })));

  return wb;
}
