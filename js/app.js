import { parseEuros, formatEuros, centsToInput, priceOrder, computeCash, paymentsOf, splitEqual } from './money.js';
import * as db from './db.js';
import { dayKey, dayLabel, timeLabel, fullLabel } from './time.js';
import { settle, CAJA, PEND } from './settle.js';
import { buildWorkbook } from './excel.js';
import { computeStats } from './stats.js';
import * as printer from './print.js';

// Nube (Firebase) solo en la app publicada: no en la vista previa ni en las pruebas locales.
const CLOUD = !window.__CAJA_PREVIEW && (!['localhost', '127.0.0.1'].includes(location.hostname) || /[?&]nube\b/.test(location.search));
let cloud = null;                                   // módulo cargado bajo demanda
async function loadCloud() { if (!cloud) cloud = await import('./cloud.js'); return cloud; }

export const APP_VERSION = '0.43.0 · gastos pendientes de pago';

// Carta inicial. Los precios y costes empiezan PENDIENTES (null), nunca a cero.
const INITIAL_NAMES = [
  'Cerveza', 'Agua', 'Coca-Cola', 'Combinado de ron', 'Combinado de ginebra', 'Aquarius',
  'Vino blanco', 'Vino tinto', 'Migas', 'Queso', 'Gildas', 'Olivas', 'Fuet',
  'Bocadillo de pulled pork', 'Bocadillo de lomo',
  'Patatas', 'Combo 1', 'Combo 2', 'Alitas',
];
// Productos añadidos después de la carta inicial: se incorporan a cartas ya guardadas
// (sin tocar precios existentes). Cada versión solo se aplica una vez.
const CATALOG_ADDITIONS = [
  { version: 2, products: [['p16', 'Patatas'], ['p17', 'Combo 1'], ['p18', 'Combo 2'], ['p19', 'Alitas']] },
];
const CATALOG_VERSION = 2;
const initialProducts = () => INITIAL_NAMES.map((name, i) => ({
  id: 'p' + String(i + 1).padStart(2, '0'), name, priceCents: null, costCents: null, visible: true,
}));

// Socios: porcentaje en centésimas de punto (2000 = 20,00 %), para no tener errores de redondeo.
const PARTNER_NAMES = ['Susana', 'Loli', 'Nathan', 'Oscar', 'David'];
const PARTNER_PCTS = [1250, 1250, 2500, 2500, 2500];   // Susana 12,5 %, Loli 12,5 %, Nathan 25 %, Oscar 25 %, David 25 %
const defaultPartners = () => PARTNER_NAMES.map((name, i) => ({ id: 's' + (i + 1), name, pctBp: PARTNER_PCTS[i] }));

/** Reparte 100 % a partes iguales; el resto de centésimas va a los primeros. */
export function equalSplit(n) {
  const base = Math.floor(10000 / n), extra = 10000 - base * n;
  return Array.from({ length: n }, (_, i) => base + (i < extra ? 1 : 0));
}
function parsePct(text) {
  const s = String(text).trim().replace('%', '').replace(',', '.');
  if (!/^\d{1,3}(\.\d{0,2})?$/.test(s)) return null;
  const v = Math.round(parseFloat(s) * 100);
  return v >= 0 && v <= 10000 ? v : null;
}
const pctToInput = bp => (bp / 100).toFixed(2).replace(/\.?0+$/, '').replace('.', ',');
const pctLabel = bp => pctToInput(bp) + ' %';

// Precios inventados SOLO para la vista previa (nunca en la versión real).
const DEMO_PRICES = { 'Cerveza': 300, 'Agua': 150, 'Coca-Cola': 250, 'Combinado de ron': 700, 'Combinado de ginebra': 700,
  'Aquarius': 250, 'Vino blanco': 300, 'Vino tinto': 300, 'Migas': 600, 'Queso': 500, 'Gildas': 300, 'Olivas': 250, 'Fuet': 400,
  'Bocadillo de pulled pork': 800, 'Bocadillo de lomo': 700, 'Patatas': 350, 'Combo 1': 1000, 'Combo 2': 1200, 'Alitas': 650 };

const emptyCash = () => ({ givenText: '', tipMode: 'none', tipText: '', forTotal: null, target: 'given' });
const newDraft = () => ({ lines: [], screen: 'order', method: null, cash: emptyCash(), saleId: null, notice: null, split: null, ticket: null });

// Negocios de este dispositivo; cada uno guarda sus datos en una base de datos distinta.
const DEFAULT_BUSINESSES = () => [
  { id: 'feria', name: 'Caja Feria Sant Boi', dbName: 'caja-feria' },
  { id: 'n2', name: 'Segundo negocio', dbName: 'caja-n2', provisional: true },
];

const state = {
  business: null,        // negocio abierto (null = pantalla de elegir negocio)
  businesses: [],
  bizEdit: null,         // { id, name } renombrar o crear negocio
  ready: false,
  fatal: null,
  view: 'sell',          // 'sell' | 'history' | 'settings'
  sales: [],             // ventas cargadas (para historial)
  salesLoaded: false,
  histDay: null,         // null = todos los días
  histMethod: 'all',     // 'all' | 'card' | 'cash'
  openSaleId: null,      // venta abierta en detalle
  modal: null,           // diálogo de confirmación
  voiding: false,
  exporting: false,
  partnerDetail: null,   // socio abierto en el reparto (lista de sus gastos)
  excelPreview: null,    // { wb, sheet, filename } vista previa antes de descargar
  statsScope: null,      // null = toda la feria; id de jornada
  statsSort: 'income',   // 'income' | 'units' | 'margin'
  edition: null,         // { name } edición en curso
  editions: [],          // ferias archivadas
  compEdit: null,        // { productId, comps: {id: qty}, groups: [{id, label, opts: [ids]}] } edición de un combo
  choicePick: null,      // { productId, picks: {groupId: optionId} } elegir opciones de un combo al vender
  compareWith: null,     // id de edición archivada a comparar
  linePrice: null,       // { productId, text } precio especial de una línea del pedido
  partners: [],          // socios guardados
  partnersForm: null,    // edición en curso [{id,name,pctText}]
  days: [],              // jornadas: apertura y cierre de caja
  expenses: [],          // gastos pagados por los socios
  me: null,              // socio que usa este móvil (para apuntar gastos)
  expenseForm: null,     // { partnerId, text, concept, saving }
  expenseEdit: null,     // { id, partnerId, text, concept, saving } edición de un gasto
  dayForm: null,         // { mode: 'open'|'close', text, note, summary, saving, result }
  products: [],
  draft: newDraft(),
  sheetOpen: false,      // pedido desplegado en pantallas estrechas (iPhone)
  saving: false,
  lastSale: null,        // venta recién guardada (pantalla de confirmación)
  persisted: false,
  salesCount: 0,
  estimate: null,
};

const $app = () => document.getElementById('app');
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const isStandalone = () => window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
function uuid() {
  if (crypto.randomUUID) return crypto.randomUUID();
  const b = crypto.getRandomValues(new Uint8Array(16));
  b[6] = (b[6] & 0x0f) | 0x40; b[8] = (b[8] & 0x3f) | 0x80;
  const h = [...b].map(x => x.toString(16).padStart(2, '0')).join('');
  return `${h.slice(0, 8)}-${h.slice(8, 12)}-${h.slice(12, 16)}-${h.slice(16, 20)}-${h.slice(20)}`;
}

// ---------- Guardado ----------
function saveDraft() {
  db.kvSet('draft', state.draft).catch(err => showError('No se ha podido guardar el pedido en curso: ' + err.message));
}
function saveProducts() {
  return db.kvSet('products', state.products).catch(err => showError('No se han podido guardar los productos: ' + err.message));
}

let toastTimer = null;
function toast(msg, kind = '') {
  const t = document.getElementById('toast');
  if (!t) return;
  t.textContent = msg;
  t.className = 'toast show ' + kind;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.className = 'toast'; }, 2600);
}
function showError(msg) { toast(msg, 'error'); reportError('guardar', msg, null); }

// ---------- Lógica del pedido ----------
function order() { return priceOrder(state.draft.lines, state.products); }

function addToOrder(productId, choice = null) {
  const p = state.products.find(x => x.id === baseId(productId));
  if (!p) return;
  if (p.priceCents === null) { toast(`«${p.name}»: precio pendiente. Ponlo en Ajustes.`, 'error'); return; }
  const groups = (p.choices || []).filter(g => g.options.length);
  if (groups.length && !choice) {
    // Combo con elección: preguntar qué quiere el cliente (si un grupo tiene una sola opción, se elige sola)
    const picks = {};
    for (const g of groups) if (g.options.length === 1) picks[g.id] = g.options[0];
    state.choicePick = { productId: p.id, picks };
    render(); return;
  }
  if (choice) {
    const id = p.id + '|' + choice.ids.join('+');
    const line = state.draft.lines.find(l => l.productId === id);
    if (line) line.qty += 1; else state.draft.lines.push({ productId: id, qty: 1, choice });
    saveDraft(); render(); return;
  }
  const line = state.draft.lines.find(l => l.productId === productId);
  if (line) line.qty += 1; else state.draft.lines.push({ productId, qty: 1 });
  saveDraft();
  render();
}
function changeQty(productId, delta) {
  const line = state.draft.lines.find(l => l.productId === productId);
  if (!line) return;
  line.qty += delta;
  if (line.qty <= 0) state.draft.lines = state.draft.lines.filter(l => l !== line);
  saveDraft();
  render();
}
function removeLine(productId) {
  state.draft.lines = state.draft.lines.filter(l => l.productId !== productId);
  saveDraft();
  render();
}
function cancelOrder() {
  if (!state.draft.lines.length) return;
  state.modal = {
    title: '¿Cancelar este pedido?',
    html: '<p>Se quitarán todos los productos. <strong>No se registra ninguna venta.</strong></p>',
    confirmLabel: 'Sí, cancelar pedido', cancelLabel: 'No, seguir', danger: true,
    onConfirm: () => {
      state.modal = null;
      state.draft = newDraft();
      state.sheetOpen = false;
      saveDraft();
      render();
      toast('Pedido cancelado. No se ha registrado ninguna venta.');
    },
  };
  render();
}

/** Importe que se está cobrando ahora: el total, o la parte activa si la cuenta está dividida. */
function payTotal() {
  const sp = state.draft.split;
  if (sp && sp.active !== null && sp.parts[sp.active]) return sp.parts[sp.active].amountCents;
  return order().totalCents;
}
const paidParts = () => (state.draft.split ? state.draft.split.parts.filter(p => p.payment).length : 0);
/** Si el total cambió, la división ya no vale (solo puede pasar si no hay partes cobradas). */
function syncSplitWithTotal(totalCents) {
  const sp = state.draft.split;
  if (sp && sp.forTotal !== totalCents && !sp.parts.some(p => p.payment)) {
    state.draft.split = null; state.draft.method = null; state.draft.cash = emptyCash();
    state.draft.notice = 'El importe del pedido ha cambiado: se ha quitado la división de la cuenta.';
    saveDraft();
  }
}
/** Si el importe del pedido ha cambiado desde que se escribió el efectivo, borra esos datos. */
function syncCashWithTotal(totalCents) {
  const c = state.draft.cash;
  if (c.forTotal !== null && c.forTotal !== totalCents) {
    state.draft.cash = emptyCash();
    state.draft.notice = 'El importe del pedido ha cambiado: se han borrado los datos de efectivo. Vuelve a introducirlos.';
    saveDraft();
  }
}

function goCheckout() {
  const o = order();
  if (!o.canCharge) { if (o.problems.length) toast(o.problems[0], 'error'); return; }
  state.draft.screen = 'checkout';
  if (!state.draft.saleId) state.draft.saleId = uuid();
  state.draft.notice = null;
  syncSplitWithTotal(o.totalCents);
  syncCashWithTotal(payTotal());
  state.sheetOpen = false;
  saveDraft();
  render();
}
function backToOrder() {
  if (paidParts()) {
    state.modal = { title: 'Hay partes ya cobradas', html: '<p>Para cambiar el pedido, primero deshaz las partes cobradas (y devuelve ese dinero si hace falta).</p>', confirmLabel: 'Entendido', noCancel: true, onConfirm: () => { state.modal = null; render(); } };
    render(); return;
  }
  if (state.draft.split) { state.draft.split = null; state.draft.method = null; state.draft.cash = emptyCash(); }
  state.draft.screen = 'order';
  state.draft.notice = null;
  saveDraft();
  render();
}
function selectMethod(m) {
  if (state.draft.method === m) return;
  state.draft.method = m;
  state.draft.cash = emptyCash();   // los datos de efectivo no valen para tarjeta (ni al revés)
  state.draft.notice = null;
  saveDraft();
  render();
}

function cashCalc(totalCents) {
  const c = state.draft.cash;
  // Sin importe escrito = te lo dan exacto: se puede cobrar directamente, sin cambio ni propina.
  if (!String(c.givenText || '').trim()) {
    return { ...computeCash({ totalCents, givenCents: totalCents, tipMode: 'none', tipPartialCents: null }), exact: true };
  }
  return computeCash({
    totalCents,
    givenCents: parseEuros(c.givenText),
    tipMode: c.tipMode,
    tipPartialCents: parseEuros(c.tipText),
  });
}

async function confirmSale() {
  if (state.saving) return;                    // evita la doble pulsación
  const o = order();
  const sp = state.draft.split;
  if (!o.canCharge || state.draft.screen !== 'checkout') return;
  if (sp ? !sp.parts.every(p => p.payment) : !state.draft.method) return;
  let cash = null;
  if (!sp && state.draft.method === 'cash') {
    cash = cashCalc(o.totalCents);
    if (!cash.valid) { toast(cash.error, 'error'); return; }
  }
  state.saving = true;
  const btn = document.getElementById('confirmBtn');
  if (btn) { btn.disabled = true; btn.textContent = 'Guardando…'; }

  // Número de pedido: 1, 2, 3… y vuelve a empezar cada día (hora de Madrid)
  const nowIso = new Date().toISOString();
  const today = dayKey(nowIso);
  let seq = null;
  try { seq = await db.kvGet('orderSeq'); } catch { seq = null; }
  const orderNo = (seq && seq.day === today ? seq.n : 0) + 1;
  const invoice = fiscalReady() ? await nextInvoice(nowIso) : null;

  const sale = {
    id: state.draft.saleId || uuid(),
    createdAt: nowIso,
    orderNo,
    ...(profilesOn() && currentProfile() ? { by: currentProfile().name } : {}),
    ...(invoice ? { invoiceNo: invoice.no, invoiceYear: invoice.year, invoiceSeq: invoice.n,
      fiscal: { name: state.fiscal.name, nif: state.fiscal.nif, address: state.fiscal.address || '', tradeName: state.fiscal.tradeName || '', vatBp: state.fiscal.vatBp } } : {}),
    items: o.lines.map(l => ({
      productId: l.productId, name: l.name, qty: l.qty,
      unitPriceCents: l.unitPriceCents, lineTotalCents: l.lineTotalCents,
      unitCostCents: l.unitCostCents ?? null,     // coste en ese momento (null = falta)
      components: componentsSnapshot(l.productId, l.choice), // lo que lleva (si es un combo), con lo elegido
      ...(l.choice ? { choice: l.choice } : {}),
      listPriceCents: l.listPriceCents ?? null,   // precio normal de la carta en ese momento
      special: !!l.special, discountCents: l.discountCents || 0,
      ...(l.custom ? { custom: true, food: !!l.custom.food } : {}),
    })),
    discountCents: o.discountCents || 0,          // total de descuentos (precio normal − precio cobrado)
    totalCents: o.totalCents,                     // ingresos por productos (sin propina)
    method: sp ? 'split' : state.draft.method,    // 'card' | 'cash' | 'split' (cuenta dividida)
    tipCents: sp ? sp.parts.reduce((a, p) => a + p.payment.tipCents, 0) : cash ? cash.tipCents : 0,
    cashGivenCents: cash ? cash.givenCents : null,
    changeCents: cash ? cash.changeCents : null,
    payments: sp ? sp.parts.map(p => ({ ...p.payment })) : undefined,   // un pago por parte
    status: 'valid',
    dayId: currentDay()?.id || null,
    voidedAt: null,
    voidReason: '',
    updatedAt: null,
    appVersion: APP_VERSION,
  };
  // Comanda para la pantalla de cocina: solo los productos que son comida
  if (state.kitchen.enabled) {
    const idx = sale.items.map((it, i) => itemIsFood(it) ? i : -1).filter(i => i >= 0);
    if (idx.length) sale.kitchen = { lines: idx.map(i => ({ i, done: false, st: lineStation(sale.items[i]) })), doneAt: null };
  }
  const wantTicket = state.printing.enabled && ticketWanted(o);
  try {
    const empty = newDraft();
    const { duplicate } = await db.saveSaleAndClearDraft(sale, empty);
    if (!duplicate) { try { await db.kvSet('orderSeq', { day: today, n: orderNo }); } catch { /* no bloquea la venta */ } }
    if (!duplicate && invoice) { try { await db.kvSet('invoiceSeq', { year: invoice.year, n: invoice.n }); } catch { /* no bloquea la venta */ } }
    state.draft = empty;
    state.lastSale = sale;
    state.printStatus = null;
    if (!duplicate && state.printing.enabled) {
      // Solo imprime el aparato que tiene impresora conectada alguna vez; los demás móviles cobran sin dar error.
      if (!wantTicket) state.printStatus = { saleId: sale.id, kind: 'none' };
      else if (!printer.getPrefs().hasPrinter) state.printStatus = { saleId: sale.id, kind: 'nodevice' };
      else printSale(sale, true);
    }
    state.salesCount += duplicate ? 0 : 1;
    if (!duplicate && state.salesLoaded) state.sales.push(sale);
    render();
  } catch (err) {
    showError('NO se ha guardado la venta: ' + err.message + '. El pedido sigue abierto.');
    render();
  } finally {
    state.saving = false;
  }
}

// ---------- Ordenar productos arrastrando (carta y botones de vender) ----------
let drag = null;
function scrollParentOf(el) {
  for (let n = el.parentElement; n && n !== document.body; n = n.parentElement) {
    const st = getComputedStyle(n);
    if (/(auto|scroll)/.test(st.overflowY) && n.scrollHeight > n.clientHeight) return n;
  }
  return null;
}
document.addEventListener('pointerdown', e => {
  const h = e.target.closest('[data-drag]');
  if (!h || e.button > 0) return;
  const item = h.closest('[data-sort-id]'), list = item && item.closest('[data-sort-list]');
  if (!item || !list) return;
  e.preventDefault();
  drag = { item, list, kind: list.dataset.sortList, x: e.clientX, y: e.clientY, moved: false, scroller: scrollParentOf(list), pid: e.pointerId };
  item.classList.add('dragging');
  try { h.setPointerCapture(e.pointerId); } catch { /* nada */ }
  drag.timer = setInterval(() => {               // desplazar la página si se arrastra cerca del borde
    if (!drag) return;
    const H = window.innerHeight, dy = drag.y < 90 ? -14 : drag.y > H - 90 ? 14 : 0;
    if (!dy) return;
    if (drag.scroller) drag.scroller.scrollTop += dy; else window.scrollBy(0, dy);
    dragMoveTo(drag.x, drag.y);
  }, 30);
});
function dragMoveTo(x, y) {
  const { item, list } = drag;
  const under = document.elementFromPoint(x, y);
  const target = under && under.closest('[data-sort-id]');
  if (!target || target === item || target.parentElement !== list) return;
  const items = [...list.querySelectorAll(':scope > [data-sort-id]')];
  const from = items.indexOf(item), to = items.indexOf(target);
  list.insertBefore(item, from < to ? target.nextSibling : target);
  drag.moved = true;
}
document.addEventListener('pointermove', e => {
  if (!drag || e.pointerId !== drag.pid) return;
  e.preventDefault();
  drag.x = e.clientX; drag.y = e.clientY;
  dragMoveTo(e.clientX, e.clientY);
}, { passive: false });
function endDrag() {
  if (!drag) return;
  const { item, list, moved, timer } = drag;
  clearInterval(timer);
  item.classList.remove('dragging');
  drag = null;
  if (!moved) return;
  const ids = [...list.querySelectorAll(':scope > [data-sort-id]')].map(x => x.dataset.sortId);
  applyOrder(ids);
}
document.addEventListener('pointerup', endDrag);
document.addEventListener('pointercancel', endDrag);
/** Aplica el orden nuevo. Si solo se ordenaron los visibles, los ocultos se quedan en su sitio. */
function applyOrder(ids) {
  const moved = new Set(ids);
  const byId = new Map(state.products.map(p => [p.id, p]));
  const queue = ids.map(id => byId.get(id)).filter(Boolean);
  state.products = state.products.map(p => (moved.has(p.id) ? queue.shift() : p));
  saveProducts();
  render();
}

// ---------- Tickets (solo si el negocio imprime) ----------
/** ¿Este producto lleva ticket? Sí si está marcado como comida o si es un combo que lleva comida. */
const baseId = id => String(id).split('|')[0];
function isFood(productId, seen = new Set()) {
  const id = baseId(productId);
  const p = state.products.find(x => x.id === id);
  if (!p || seen.has(id)) return false;
  if (p.food) return true;
  seen.add(id);
  return (p.components || []).some(c => isFood(c.productId, seen))
    || (p.choices || []).some(g => g.options.some(o => isFood(o, seen)));
}
/** ¿Esta línea vendida lleva comida? En combos con elección cuenta lo que se ha elegido. */
function itemIsFood(it) {
  if (it.custom) return !!it.food;
  const p = state.products.find(x => x.id === baseId(it.productId));
  if (p && p.food) return true;
  if (it.components && it.components.length) return it.components.some(c => isFood(c.productId));
  return isFood(it.productId);
}
function saleNeedsTicket(sale) {
  return sale.items.some(i => itemIsFood(i) || (i.components || []).some(c => isFood(c.productId)));
}
function orderHasFood(o) { return o.lines.some(l => (l.custom ? !!l.custom.food : itemIsFood({ productId: l.productId, components: componentsSnapshot(l.productId, l.choice) }))); }
/** ¿Se imprime ticket para este pedido? Lo elegido en el cobro manda; si no, «siempre» o «si lleva comida». */
function ticketWanted(o) {
  const d = state.draft.ticket;
  if (d === true || d === false) return d;
  return state.printing.always || orderHasFood(o);
}
function renderTicketToggle(o) {
  if (!state.printing.enabled) return '';
  const on = ticketWanted(o);
  const why = state.draft.ticket !== null ? 'elegido para este pedido' : state.printing.always ? 'ticket siempre activado' : orderHasFood(o) ? 'lleva comida' : 'solo bebida';
  return `<button class="ticket-toggle ${on ? 'on' : ''}" data-action="ticket-toggle" aria-pressed="${on}">
    <span>🖨 Ticket: <strong>${on ? 'Sí' : 'No'}</strong></span><small>${why} · toca para ${on ? 'quitarlo' : 'imprimirlo'}</small></button>`;
}
async function printSale(sale, auto) {
  state.printStatus = { saleId: sale.id, kind: 'printing' };
  render();
  try {
    await printer.send(printer.buildTicket(sale, { title: state.business.name, fiscal: sale.fiscal || null, header: state.ticketText }));
    state.printStatus = { saleId: sale.id, kind: 'ok' };
    if (!auto) toast(`Ticket del pedido ${sale.orderNo ?? ''} impreso.`);
  } catch (err) {
    state.printStatus = { saleId: sale.id, kind: 'error', msg: err.message };
    reportError('impresora', `No se ha impreso el ticket del pedido ${sale.orderNo ?? ''}: ${err.message}`, err, 'warn');
    if (!auto) toast('No se ha podido imprimir: ' + err.message, 'error');
  }
  render();
}
async function setPrinting(enabled, always = state.printing.always) {
  state.printing = { enabled, always };
  await db.kvSet('printing', state.printing);
  render();
}
async function connectPrinter(mode) {
  state.printBusy = true; render();
  try { const name = await printer.connect(mode); toast('Impresora conectada: ' + name); }
  catch (err) { if (err && err.name !== 'NotFoundError') toast('No se ha podido conectar: ' + err.message, 'error'); }
  state.printBusy = false; render();
}
async function testPrint() {
  try { await printer.send(printer.buildTestTicket({ title: state.business.name, header: state.ticketText })); toast('Ticket de prueba enviado.'); }
  catch (err) { toast('No se ha podido imprimir: ' + err.message, 'error'); }
}
function renderPrintStatus(s) {
  if (!state.printing.enabled) return '';
  const st = state.printStatus && state.printStatus.saleId === s.id ? state.printStatus : null;
  if (!st) return '';
  if (st.kind === 'none') return '<p class="print-st muted">Sin ticket.</p>';
  if (st.kind === 'nodevice') return '<p class="print-st muted">Este aparato no tiene impresora: el ticket no se imprime aquí.</p>';
  if (st.kind === 'printing') return '<p class="print-st">🖨 Imprimiendo ticket…</p>';
  if (st.kind === 'ok') return '<p class="print-st ok">🖨 Ticket impreso</p>';
  return `<div class="print-st err">⚠ No se ha impreso el ticket: ${esc(st.msg)}<br>
    <button class="btn small" data-action="reprint" data-id="${esc(s.id)}">Reintentar</button></div>`;
}
function renderPrintCard() {
  const on = state.printing.enabled;
  const foodCount = state.products.filter(p => isFood(p.id)).length;
  const pf = printer.getPrefs();
  const supported = printer.supported(pf.conn);
  const connected = printer.isConnected();
  const seg = (action, value, cur, label) => `<button class="seg-btn ${String(cur) === String(value) ? 'sel' : ''}" data-action="${action}" data-v="${value}">${label}</button>`;
  return `
    <section class="card print-card">
      <h2>🖨 Tickets</h2>
      <p class="hint">¿Este negocio imprime tickets? Si eliges «No», no aparecerá nada de impresora en la app.</p>
      <div class="seg">
        <button class="seg-btn ${on ? 'sel' : ''}" data-action="print-enable" data-on="1">Sí, imprime</button>
        <button class="seg-btn ${!on ? 'sel' : ''}" data-action="print-enable" data-on="0">No imprime</button>
      </div>
      ${on ? `
      <p class="hint">El ticket sale <strong>al confirmar el cobro</strong>, normalmente <strong>solo si el pedido lleva comida</strong>. Lleva el número de pedido en grande para llamar al cliente.
        Marca en la carta qué productos son comida (casilla «🍔 Comida»). Un combo cuenta como comida si lleva algo marcado.</p>
      <p class="hint">${foodCount ? `✓ ${foodCount} producto(s) cuentan como comida.` : '⚠ Ningún producto marcado como comida: no se imprimirá ningún ticket.'}</p>
      <p class="sub-q"><strong>Ticket siempre</strong> (también solo bebida), por ejemplo en un rato con mucha bebida:</p>
      <div class="seg">
        <button class="seg-btn ${state.printing.always ? 'sel' : ''}" data-action="print-always" data-on="1">Siempre</button>
        <button class="seg-btn ${!state.printing.always ? 'sel' : ''}" data-action="print-always" data-on="0">Solo con comida</button>
      </div>
      <p class="hint">En cada cobro puedes cambiarlo para ese pedido con el botón «🖨 Ticket».</p>

      <h3 class="print-sub">Impresora de este aparato</h3>
      <p class="hint">Esto se guarda en este aparato (la tablet que tiene la impresora al lado). Los aparatos que nunca han conectado una impresora cobran igual, sin imprimir ni dar error.</p>
      ${pf.hasPrinter ? '<p class="hint">Este aparato imprime los tickets. <button class="link" data-action="print-forget">Dejar de imprimir en este aparato</button></p>' : ''}
      <p class="sub-q">Conexión</p>
      <div class="seg">${seg('print-pref-conn', 'usb', pf.conn, '🔌 Cable USB')}${seg('print-pref-conn', 'bt', pf.conn, '📶 Bluetooth')}</div>
      <p class="sub-q">Ancho del papel</p>
      <div class="seg">${seg('print-pref-width', 80, pf.width, '80 mm (grande)')}${seg('print-pref-width', 58, pf.width, '58 mm (pequeña)')}</div>
      <p class="sub-q">Letras</p>
      <div class="seg">${seg('print-pref-plain', 0, pf.plain ? 1 : 0, 'Con acentos y €')}${seg('print-pref-plain', 1, pf.plain ? 1 : 0, 'Sin acentos')}</div>
      <p class="hint">Si en el ticket salen símbolos raros en lugar de á, ñ o €, elige «Sin acentos».</p>
      ${!supported ? `<p class="warn-box">Este aparato o navegador no puede usar la impresora ${pf.conn === 'bt' ? 'por Bluetooth' : 'USB'}${window.__CAJA_PREVIEW ? ' (en la vista previa está bloqueado)' : ''}. Hay que usar <strong>Chrome en la tablet Android</strong>${pf.conn === 'bt' ? ' con el Bluetooth activado' : ' con la impresora conectada por cable'}.</p>` : `
      ${pf.conn === 'bt' ? `<p class="hint">Enciende la impresora (botón redondo) y activa el Bluetooth de la tablet. <strong>No hace falta emparejarla</strong> en los ajustes de Android: al pulsar «Conectar impresora», Chrome enseña una lista y eliges la impresora. Si Chrome pide permiso de ubicación o de dispositivos cercanos, acéptalo.</p>` : ''}
      <p>Impresora: <strong>${connected ? esc(printer.printerName()) + ' ✓ conectada' : 'no conectada en este aparato'}</strong></p>
      <div class="btn-row">
        <button class="btn" data-action="print-connect" data-mode="${pf.conn}" ${state.printBusy ? 'disabled' : ''}>${connected ? 'Cambiar impresora' : 'Conectar impresora'}</button>
        <button class="btn" data-action="print-test" ${connected ? '' : 'disabled'}>Ticket de prueba</button>
      </div>
      ${pf.conn === 'bt' && printer.serialSupported() ? '<p class="hint">¿No sale tu impresora en la lista? Algunas solo tienen Bluetooth «clásico»: <button class="link" data-action="print-connect" data-mode="serial">probar con Bluetooth clásico</button> (antes empareja la impresora en los ajustes de Bluetooth de Android; el código suele ser 0000 o 1234).</p>' : ''}
      ${pf.conn === 'bt' ? '<p class="hint">Si se apaga la impresora o se recarga la app, puede que tengas que pulsar «Conectar impresora» otra vez.</p>' : ''}`}` : ''}
    </section>`;
}

// ---------- Combos con elección ----------
function syncGroupLabels() {
  const ce = state.compEdit; if (!ce) return;
  for (const g of ce.groups) { const i = document.getElementById('cgl-' + g.id); if (i) g.label = i.value; }
}
function renderChoicePick() {
  const cp = state.choicePick;
  const p = state.products.find(x => x.id === cp.productId);
  if (!p) { state.choicePick = null; return ''; }
  const groups = (p.choices || []).filter(g => g.options.length);
  const nameOf = id => state.products.find(x => x.id === id)?.name || '?';
  const done = groups.every(g => cp.picks[g.id]);
  return `
  <div class="overlay edit-layer">
    <div class="detail choice-pick" role="dialog" aria-label="Elegir opciones de ${esc(p.name)}">
      <div class="detail-head"><h2>${esc(p.name)} · ${formatEuros(p.priceCents)}</h2><button class="btn ghost" data-action="pick-cancel">Cancelar</button></div>
      ${groups.map(g => `
        <p class="pick-label">${esc(g.label || 'Elige')}</p>
        <div class="pick-opts">${g.options.map(o => `<button class="pick-opt ${cp.picks[g.id] === o ? 'on' : ''}" data-action="pick-opt" data-g="${g.id}" data-id="${o}">${cp.picks[g.id] === o ? '✓ ' : ''}${esc(nameOf(o))}</button>`).join('')}</div>`).join('')}
      <button class="btn primary big full" data-action="pick-add" ${done ? '' : 'disabled'}>${done ? 'Añadir al pedido' : 'Elige una opción de cada'}</button>
    </div>
  </div>`;
}
function pickAdd() {
  const cp = state.choicePick; if (!cp) return;
  const p = state.products.find(x => x.id === cp.productId); if (!p) return;
  const groups = (p.choices || []).filter(g => g.options.length);
  if (!groups.every(g => cp.picks[g.id])) return;
  const ids = groups.map(g => cp.picks[g.id]);
  const names = ids.map(id => state.products.find(x => x.id === id)?.name || '?');
  state.choicePick = null;
  addToOrder(p.id, { ids, names });
}

// ---------- Producto personalizado (fuera de carta) ----------
function openCustom() {
  const flags = state.printing.enabled || state.kitchen.enabled;
  state.modal = {
    title: '✏️ Producto personalizado',
    html: `<p class="hint">Para algo especial que no está en la carta. Solo se añade a este pedido.</p>
      <label class="fld"><span>Nombre</span><input id="cu_name" type="text" maxlength="40" placeholder="Ej.: Bocadillo especial" autocomplete="off"></label>
      <label class="fld"><span>Precio (€) *</span><input id="cu_price" type="text" inputmode="decimal" placeholder="Ej.: 6,50" autocomplete="off"></label>
      <label class="fld"><span>Cantidad</span><input id="cu_qty" type="text" inputmode="numeric" value="1" autocomplete="off"></label>
      <label class="fld"><span>Coste por unidad (opcional, para el beneficio)</span><input id="cu_cost" type="text" inputmode="decimal" placeholder="Si no lo sabes, déjalo vacío" autocomplete="off"></label>
      ${flags ? '<label class="flag cu-food"><input id="cu_food" type="checkbox"><span>🍔 Es comida (va a cocina y lleva ticket)</span></label>' : ''}
      <p id="cu_err" class="warn-text" hidden></p>`,
    confirmLabel: 'Añadir al pedido',
    onConfirm: addCustom,
  };
  render();
  setTimeout(() => { const i = document.getElementById('cu_name'); if (i) i.focus(); }, 50);
}
function addCustom() {
  const v = id => (document.getElementById(id) || {}).value || '';
  const err = msg => { const e = document.getElementById('cu_err'); if (e) { e.textContent = msg; e.hidden = false; } };
  const priceCents = parseEuros(v('cu_price'));
  if (priceCents === null || priceCents <= 0) { err('Pon un precio válido, por ejemplo 6,50.'); return; }
  const qty = parseInt(v('cu_qty'), 10);
  if (!Number.isInteger(qty) || qty < 1 || qty > 99) { err('La cantidad tiene que ser un número entre 1 y 99.'); return; }
  const costTxt = v('cu_cost').trim();
  const costCents = costTxt === '' ? null : parseEuros(costTxt);
  if (costTxt !== '' && costCents === null) { err('El coste no es válido (o déjalo vacío).'); return; }
  const name = v('cu_name').trim() || 'Producto personalizado';
  const food = !!(document.getElementById('cu_food') || {}).checked;
  state.draft.lines.push({ productId: 'custom:' + uuid().slice(0, 8), qty, custom: { name, priceCents, costCents, food } });
  state.modal = null;
  saveDraft();
  render();
  toast(`Añadido: ${qty} × ${name}`);
}

// ---------- Perfiles: Caja (reducido) y Encargado (con contraseña, lo ve todo) ----------
// Sin perfiles activados la app va como siempre. Con perfiles, al abrir se elige quién está;
// los de tipo caja solo pueden vender, ver las 5 últimas ventas y la cocina.
const LOCKED_VIEWS = ['sell', 'recent', 'kitchen'];
function profilesOn() { return (state.profiles || []).some(p => p.role === 'encargado' && p.hash); }
function currentProfile() { return (state.profiles || []).find(p => p.id === state.profileId) || null; }
function locked() { if (!profilesOn()) return false; const c = currentProfile(); return !c || c.role !== 'encargado'; }
function needPick() { return profilesOn() && !currentProfile() && !state.kitchenOnly; }
async function hashPin(pin, salt) {
  const data = new TextEncoder().encode(salt + ':' + pin);
  const buf = await crypto.subtle.digest('SHA-256', data);
  return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
}
async function saveProfiles() { await db.kvSet('profiles', state.profiles); }
let pinFails = 0, pinBlockedUntil = 0;
/** Pide la contraseña de un encargado (cualquiera, o uno concreto) y pasa a su perfil. */
function askPin(then, target = null) { state.pinPad = { mode: 'unlock', text: '', error: null, then, target }; render(); }
function renderProfilePick() {
  const ps = state.profiles;
  return `
  <div class="profile-pick">
    <h1>${esc(state.business.name)}</h1>
    <h2>¿Quién está en la caja?</h2>
    <div class="profile-grid">
      ${ps.map(p => `<button class="profile-btn ${p.role}" data-action="pick-profile" data-id="${esc(p.id)}">
        <span class="p-icon">${p.role === 'encargado' ? '🔒' : '🧑'}</span>
        <span class="p-name">${esc(p.name)}</span>
      </button>`).join('')}
    </div>
  </div>
  ${state.pinPad ? renderPinPad() : ''}
  <div id="toast" class="toast" role="status" aria-live="polite"></div>`;
}
function renderPinPad() {
  const pp = state.pinPad;
  const tp = pp.target ? state.profiles.find(p => p.id === pp.target) : null;
  const title = pp.mode === 'unlock' ? `🔒 ${tp ? esc(tp.name) : 'Contraseña de encargado'}`
    : pp.first === null ? `Contraseña para ${esc(pp.name || 'el encargado')}` : 'Repite la contraseña';
  const hint = pp.mode === 'unlock' ? (tp ? 'Escribe tu contraseña.' : 'Hace falta un perfil de encargado para ver el historial, los datos y los ajustes, o para cerrar el día.')
    : pp.first === null ? '4 cifras. Distinta del código del negocio.' : 'Escríbela otra vez para comprobarla.';
  const dots = Array.from({ length: 4 }, (_, i) => `<span class="pin-dot ${i < pp.text.length ? 'on' : ''}"></span>`).join('');
  return `
  <div class="overlay edit-layer">
    <div class="detail pin-modal" role="dialog" aria-label="Contraseña">
      <h2>${title}</h2>
      <p class="hint">${hint}</p>
      <div class="pin-dots">${dots}</div>
      ${pp.error ? `<p class="warn-text">${esc(pp.error)}</p>` : ''}
      <div class="keypad pinpad">
        ${['1', '2', '3', '4', '5', '6', '7', '8', '9'].map(k => `<button class="key" data-action="pinpad" data-k="${k}">${k}</button>`).join('')}
        <button class="key fn" data-action="pinpad" data-k="clear">Borrar</button>
        <button class="key" data-action="pinpad" data-k="0">0</button>
        <button class="key fn" data-action="pinpad" data-k="back" aria-label="Borrar último">⌫</button>
      </div>
      <button class="btn full" data-action="pinpad-cancel">Cancelar</button>
    </div>
  </div>`;
}
async function pinPadKey(k) {
  const pp = state.pinPad; if (!pp) return;
  if (k === 'clear') pp.text = ''; else if (k === 'back') pp.text = pp.text.slice(0, -1); else if (pp.text.length < 4) pp.text += k;
  pp.error = null;
  if (pp.text.length < 4) { render(); return; }
  if (pp.mode === 'set') {
    if (pp.first === null) { pp.first = pp.text; pp.text = ''; render(); return; }
    if (pp.first !== pp.text) { pp.first = null; pp.text = ''; pp.error = 'No coinciden. Empieza otra vez.'; render(); return; }
    const salt = uuid(), hash = await hashPin(pp.text, salt);
    const then = pp.then; state.pinPad = null;
    await then(salt, hash);
    return;
  }
  if (Date.now() < pinBlockedUntil) { pp.text = ''; pp.error = `Demasiados intentos. Espera ${Math.ceil((pinBlockedUntil - Date.now()) / 1000)} s.`; render(); return; }
  const cands = state.profiles.filter(p => p.role === 'encargado' && p.hash && (!pp.target || p.id === pp.target));
  let match = null;
  for (const c of cands) if ((await hashPin(pp.text, c.salt)) === c.hash) { match = c; break; }
  if (!match) {
    pinFails += 1; pp.text = '';
    if (pinFails >= 5) { pinBlockedUntil = Date.now() + 30000; pinFails = 0; pp.error = 'Contraseña incorrecta. Demasiados intentos: espera 30 s.'; }
    else pp.error = 'Contraseña incorrecta.';
    render(); return;
  }
  pinFails = 0;
  state.profileId = match.id;
  const then = pp.then; state.pinPad = null;
  if (then) then(); else render();
}
function pickProfile(id) {
  const p = state.profiles.find(x => x.id === id); if (!p) return;
  if (p.role === 'encargado') { askPin(() => { state.view = 'sell'; render(); toast(`Hola, ${p.name}. Ves todo.`); }, p.id); return; }
  state.profileId = p.id; state.view = 'sell'; render(); toast(`Hola, ${p.name}.`);
}
function changeProfile() { state.profileId = null; state.view = 'sell'; state.openSaleId = null; state.sheetOpen = false; render(); }
/** Formulario de perfil (nuevo o editar). */
function askProfileForm(existing = null, first = false) {
  const p = existing || { name: first ? 'Encargado' : '', role: first ? 'encargado' : 'caja' };
  state.modal = { title: first ? 'Activar perfiles' : existing ? 'Editar perfil' : 'Nuevo perfil', confirmLabel: existing ? 'Guardar' : 'Siguiente',
    html: `${first ? '<p>Primero crea tu perfil de <strong>encargado</strong> (con contraseña). Después se crea uno de <strong>Caja</strong> sin contraseña; puedes añadir más.</p>' : ''}
      <label class="field"><span>Nombre</span><input id="profName" maxlength="24" value="${esc(p.name)}" autocomplete="off"></label>
      ${first ? '' : `<fieldset class="field"><legend>Tipo</legend>
        <label class="radio"><input type="radio" name="profRole" value="caja" ${p.role === 'caja' ? 'checked' : ''}> 🧑 Caja: solo vender y las 5 últimas ventas</label>
        <label class="radio"><input type="radio" name="profRole" value="encargado" ${p.role === 'encargado' ? 'checked' : ''}> 🔒 Encargado: lo ve todo, con contraseña</label>
      </fieldset>`}
      <p id="profErr" class="warn-text"></p>`,
    onConfirm: async () => {
      const name = (document.getElementById('profName').value || '').trim();
      const role = first ? 'encargado' : (document.querySelector('input[name=profRole]:checked') || {}).value || 'caja';
      const err = document.getElementById('profErr');
      if (!name) { err.textContent = 'Pon un nombre.'; return; }
      if (state.profiles.some(x => x.name.toLowerCase() === name.toLowerCase() && (!existing || x.id !== existing.id))) { err.textContent = 'Ya hay un perfil con ese nombre.'; return; }
      if (existing && existing.role === 'encargado' && role === 'caja' && state.profiles.filter(x => x.role === 'encargado').length === 1) { err.textContent = 'Tiene que quedar al menos un encargado.'; return; }
      state.modal = null;
      const finish = async (salt, hash) => {
        if (existing) {
          Object.assign(existing, { name, role }, role === 'encargado' ? (salt ? { salt, hash } : {}) : { salt: undefined, hash: undefined });
          if (role === 'caja') { delete existing.salt; delete existing.hash; }
        } else {
          const np = { id: uuid(), name, role, ...(salt ? { salt, hash } : {}) };
          state.profiles.push(np);
          if (first) { state.profiles.push({ id: uuid(), name: 'Caja', role: 'caja' }); state.profileId = np.id; }
        }
        await saveProfiles(); render();
        toast(first ? 'Perfiles activados. Al abrir la app se elegirá quién está.' : 'Perfil guardado.');
      };
      const needsPin = role === 'encargado' && !(existing && existing.role === 'encargado' && existing.hash);
      if (needsPin) { state.pinPad = { mode: 'set', text: '', first: null, error: null, name, then: finish }; render(); }
      else await finish();
    } };
  render();
  setTimeout(() => { const i = document.getElementById('profName'); if (i) i.focus(); }, 30);
}
function askProfilePin(id) {
  const p = state.profiles.find(x => x.id === id); if (!p) return;
  state.pinPad = { mode: 'set', text: '', first: null, error: null, name: p.name,
    then: async (salt, hash) => { p.salt = salt; p.hash = hash; await saveProfiles(); render(); toast('Contraseña cambiada.'); } };
  render();
}
function askProfileDelete(id) {
  const p = state.profiles.find(x => x.id === id); if (!p) return;
  if (p.role === 'encargado' && state.profiles.filter(x => x.role === 'encargado').length === 1) { toast('Tiene que quedar al menos un encargado. Para quitarlo todo, usa «Desactivar perfiles».'); return; }
  state.modal = { title: `Eliminar el perfil «${p.name}»`, danger: true, confirmLabel: 'Eliminar',
    html: '<p>Las ventas que ya hizo se quedan igual.</p>',
    onConfirm: async () => { state.profiles = state.profiles.filter(x => x.id !== id); if (state.profileId === id) state.profileId = null; await saveProfiles(); state.modal = null; render(); toast('Perfil eliminado.'); } };
  render();
}
function askProfilesOff() {
  state.modal = { title: 'Desactivar perfiles', danger: true, confirmLabel: 'Desactivar',
    html: '<p>Se borran todos los perfiles y sus contraseñas. Cualquiera que abra la app podrá ver el historial, los datos y los ajustes.</p>',
    onConfirm: async () => { state.profiles = []; state.profileId = null; await saveProfiles(); state.modal = null; render(); toast('Perfiles desactivados.'); } };
  render();
}
function renderProfilesCard() {
  const on = profilesOn();
  return `
    <section class="card admin-card">
      <h2>👥 Perfiles</h2>
      <p class="hint">Para que quien cobra no vea ni cambie nada. Al abrir la app se elige el perfil.
        <strong>Caja</strong>: solo vender, ver las 5 últimas ventas (para anular o reimprimir) y la cocina.
        <strong>Encargado</strong>: lo ve todo, con su contraseña. Al recargar la app se vuelve a elegir el perfil.</p>
      ${on ? `<ul class="profile-list">${state.profiles.map(p => `
        <li><span class="p-icon">${p.role === 'encargado' ? '🔒' : '🧑'}</span>
          <span class="p-name">${esc(p.name)}${p.id === state.profileId ? ' <small>(tú)</small>' : ''}<small class="p-role">${p.role === 'encargado' ? 'Encargado' : 'Caja'}</small></span>
          <span class="p-acts">
            <button class="btn small" data-action="prof-edit" data-id="${esc(p.id)}">Editar</button>
            ${p.role === 'encargado' ? `<button class="btn small" data-action="prof-pin" data-id="${esc(p.id)}">Contraseña</button>` : ''}
            <button class="btn small danger" data-action="prof-del" data-id="${esc(p.id)}" aria-label="Eliminar ${esc(p.name)}">✕</button>
          </span></li>`).join('')}</ul>
        <div class="btn-row"><button class="btn primary" data-action="prof-add">+ Añadir perfil</button><button class="btn danger" data-action="prof-off">Desactivar perfiles</button></div>`
      : '<button class="btn primary full" data-action="prof-first">Activar perfiles</button>'}
    </section>`;
}
/** Últimas 5 ventas (modo caja): para corregir un error al momento. */
function renderRecent() {
  if (!state.salesLoaded) return '<div class="loading">Cargando…</div>';
  const last = state.sales.filter(s => !s.adjust).sort((a, b) => b.createdAt.localeCompare(a.createdAt)).slice(0, 5);
  return `
  <div class="recent">
    <h2>Últimas ventas</h2>
    <p class="hint">Toca una venta para anularla o volver a imprimir el ticket. Si te has equivocado, anúlala y vuelve a cobrarla bien.</p>
    ${last.length ? `<ul class="sales">${last.map(s => `
      <li><button class="sale-row ${s.status === 'void' ? 'void' : ''}" data-action="open-sale" data-id="${esc(s.id)}">
        <span class="s-time">${s.orderNo ? `<b class="s-no">#${s.orderNo}</b> ` : ''}${timeLabel(s.createdAt)}</span>
        <span class="s-items">${esc(s.items.map(i => `${i.qty}× ${i.name}`).join(', '))}</span>
        <span class="s-total">${s.status === 'void' ? 'ANULADA' : formatEuros(s.totalCents)}</span>
      </button></li>`).join('')}</ul>` : '<p class="empty">Todavía no hay ventas.</p>'}
  </div>`;
}

// ---------- Datos fiscales (factura simplificada) ----------
function fiscalReady() {
  const f = state.fiscal;
  return !!(f && f.enabled && f.name && f.nif && Number.isInteger(f.vatBp));
}
/** Número de factura correlativo por año (F2026-000001…). No se reinicia al cambiar de día ni al finalizar la feria. */
async function nextInvoice(nowIso) {
  const year = dayKey(nowIso).slice(0, 4);
  let n = 0;
  try { const k = await db.kvGet('invoiceSeq'); if (k && k.year === year) n = k.n || 0; } catch { /* nada */ }
  try { for (const x of await db.getAllSales()) if (x.invoiceYear === year && x.invoiceSeq > n) n = x.invoiceSeq; } catch { /* nada */ }
  n += 1;
  const series = (state.fiscal.series || 'F').toUpperCase();
  return { year, n, no: `${series}${year}-${String(n).padStart(6, '0')}` };
}
function renderFiscalCard() {
  const f = state.fiscal || {};
  const ff = state.fiscalForm;
  const ready = fiscalReady();
  if (ff) {
    const inp = (k, label, ph = '', mode = 'text') => `<label class="fld"><span>${label}</span><input type="text" ${mode !== 'text' ? `inputmode="${mode}"` : ''} id="fis_${k}" value="${esc(ff[k] ?? '')}" placeholder="${esc(ph)}"></label>`;
    return `
    <section class="card fiscal-card">
      <h2>🧾 Datos fiscales del ticket</h2>
      <p class="hint">Salen en cada ticket (factura simplificada). Se guardan en la nube, protegidos con el código del negocio.</p>
      ${inp('tradeName', 'Nombre comercial (opcional)', 'Ej.: el nombre del puesto')}
      ${inp('name', 'Nombre y apellidos o razón social *')}
      ${inp('nif', 'NIF *')}
      ${inp('address', 'Dirección (opcional)')}
      ${inp('vat', 'IVA aplicado (%) *', 'Ej.: 10', 'decimal')}
      <p class="hint">El IVA que corresponde lo confirma vuestro gestor (en comida y bebida para consumir suele ser el 10 %). Los precios de la carta se entienden con IVA incluido.</p>
      <div class="btn-row"><button class="btn" data-action="fiscal-cancel">Cancelar</button><button class="btn primary" data-action="fiscal-save">Guardar</button></div>
    </section>`;
  }
  return `
    <section class="card fiscal-card">
      <h2>🧾 Factura simplificada</h2>
      <p class="hint">Si estáis dados de alta, el ticket del cliente tiene que ser una factura simplificada: con número de factura correlativo, nombre y NIF, IVA incluido y total.</p>
      <div class="seg two">
        <button class="seg-btn ${f.enabled ? 'sel' : ''}" data-action="fiscal-enable" data-on="1">Sí, emitir factura</button>
        <button class="seg-btn ${!f.enabled ? 'sel' : ''}" data-action="fiscal-enable" data-on="0">No (justificante)</button>
      </div>
      ${f.enabled ? `
        ${f.name ? `<ul class="facts">
          ${f.tradeName ? `<li><strong>${esc(f.tradeName)}</strong></li>` : ''}
          <li>${esc(f.name)} · NIF ${esc(f.nif || '—')}</li>
          ${f.address ? `<li>${esc(f.address)}</li>` : ''}
          <li>IVA ${Number.isInteger(f.vatBp) ? (f.vatBp / 100).toLocaleString('es-ES') + ' % incluido' : '<strong>sin indicar</strong>'}</li>
        </ul>` : ''}
        ${ready ? '<p class="hint">✓ Cada venta lleva su número de factura (F' + new Date().getFullYear() + '-000001, 000002…). No se repite ni vuelve a empezar.</p>' : '<p class="warn-text">⚠ Faltan datos: hasta que estén nombre, NIF e IVA, las ventas no llevan número de factura.</p>'}
        <button class="btn full" data-action="fiscal-edit">${f.name ? 'Cambiar datos fiscales' : 'Poner datos fiscales'}</button>` : '<p class="hint">El papel se imprime como «Justificante de pedido».</p>'}
    </section>`;
}
/** Texto del ticket normal (justificante): título, líneas debajo y despedida. */
function renderTicketTextCard() {
  if (!state.printing.enabled) return '';
  const t = state.ticketText || {};
  const f = state.ticketTextForm;
  const title = t.title || state.business.name;
  if (f) return `
    <section class="card ticket-text-card">
      <h2>✏️ Texto del ticket</h2>
      <label class="fld"><span>Título (en grande)</span><input type="text" id="tt_title" maxlength="32" value="${esc(f.title ?? '')}" placeholder="${esc(state.business.name)}"></label>
      <label class="fld"><span>Líneas debajo del título (una por línea)</span><textarea id="tt_lines" rows="4" placeholder="Ej.: nombre, NIF, dirección, teléfono, Instagram…">${esc(f.lines ?? '')}</textarea></label>
      <label class="fld"><span>Mensaje del final</span><input type="text" id="tt_footer" maxlength="40" value="${esc(f.footer ?? '')}" placeholder="¡Gracias!"></label>
      <div class="btn-row"><button class="btn" data-action="tt-cancel">Cancelar</button><button class="btn primary" data-action="tt-save">Guardar</button></div>
    </section>`;
  const lines = (t.lines || '').split('\n').map(x => x.trim()).filter(Boolean);
  return `
    <section class="card ticket-text-card">
      <h2>✏️ Texto del ticket</h2>
      <p class="hint">Lo que sale arriba y abajo del ticket normal${state.fiscal && state.fiscal.enabled ? ' (con la factura simplificada activada, arriba salen los datos fiscales)' : ''}.</p>
      <div class="ticket-mini">
        <div class="tm-title">${esc(title.toUpperCase())}</div>
        ${lines.map(l => `<div>${esc(l)}</div>`).join('')}
        <div>Justificante de pedido</div>
        <div class="tm-sep">· pedido, hora y productos ·</div>
        <div>${esc(t.footer || '¡Gracias!')}</div>
      </div>
      <button class="btn full" data-action="tt-edit">Cambiar el texto del ticket</button>
    </section>`;
}
async function saveTicketText() {
  const g = k => (document.getElementById('tt_' + k) || {}).value ?? '';
  state.ticketText = { title: g('title').trim(), lines: g('lines').split('\n').map(x => x.trim()).filter(Boolean).join('\n'), footer: g('footer').trim() };
  state.ticketTextForm = null;
  await db.kvSet('ticketText', state.ticketText);
  render(); toast('Texto del ticket guardado.');
}
async function saveFiscal(patch) {
  state.fiscal = { ...(state.fiscal || {}), ...patch };
  await db.kvSet('fiscal', state.fiscal);
  render();
}
function submitFiscal() {
  const g = k => (document.getElementById('fis_' + k) || {}).value?.trim() || '';
  const vatTxt = g('vat').replace('%', '').replace(',', '.');
  const vat = vatTxt === '' ? null : Number(vatTxt);
  if (!g('name') || !g('nif')) { toast('Faltan el nombre y el NIF.', 'error'); return; }
  if (vat === null || !Number.isFinite(vat) || vat < 0 || vat > 30) { toast('Indica el IVA en %, por ejemplo 10.', 'error'); return; }
  state.fiscalForm = null;
  saveFiscal({ enabled: true, tradeName: g('tradeName'), name: g('name'), nif: g('nif').toUpperCase().replace(/\s+/g, ''), address: g('address'), vatBp: Math.round(vat * 100) });
  toast('Datos fiscales guardados.');
}

// ---------- Pantalla de cocina ----------
function localGet(k) { try { return localStorage.getItem(k); } catch { return null; } }
function localSet(k, v) { try { v === null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch { /* sin almacenamiento */ } }
async function setKitchen(enabled) {
  state.kitchen = { ...state.kitchen, enabled };
  await db.kvSet('kitchen', state.kitchen);
  if (!enabled) { state.kitchenOnly = false; localSet('caja-cocina-' + state.business.id, null); if (state.view === 'kitchen') state.view = 'settings'; }
  render();
}
function setKitchenOnly(on) {
  state.kitchenOnly = on;
  localSet('caja-cocina-' + state.business.id, on ? '1' : null);
  state.view = on ? 'kitchen' : 'sell';
  kitchenWatch();
  render();
}
function renderKitchenCard() {
  const on = state.kitchen.enabled;
  const foodCount = state.products.filter(p => isFood(p.id)).length;
  return `
    <section class="card kitchen-card">
      <h2>👨‍🍳 Pantalla de cocina</h2>
      <p class="hint">Un iPad o tablet en cocina donde salen las comandas con comida al cobrar. Cocina marca lo que va saliendo.</p>
      <div class="seg two">
        <button class="seg-btn ${on ? 'sel' : ''}" data-action="kitchen-enable" data-on="1">Sí, hay cocina</button>
        <button class="seg-btn ${!on ? 'sel' : ''}" data-action="kitchen-enable" data-on="0">No</button>
      </div>
      ${on ? `<p class="hint">${foodCount ? `✓ ${foodCount} producto(s) cuentan como comida (casilla «🍔 Comida» de la carta).` : '⚠ Marca en la carta qué productos son comida: si no, no llegará nada a cocina.'}
        Aparece la pestaña <strong>Cocina</strong>. En el aparato de cocina, ábrela y pulsa «Solo cocina».</p>
      ${renderStationsBlock()}` : ''}
    </section>`;
}
// ---------- Varias cocinas (puestos) ----------
// «Cocina» es la principal. Se pueden añadir más (p. ej. «Pinchos») y elegir qué comida va a cada una.
const MAIN_ST = 'main';
function stations() { return [{ id: MAIN_ST, name: 'Cocina' }, ...(state.kitchen.stations || [])]; }
function productStation(id) {
  const p = state.products.find(x => x.id === baseId(id));
  const st = p && p.station;
  return st && (state.kitchen.stations || []).some(x => x.id === st) ? st : null;
}
/** A qué cocina va una línea vendida. Un combo va a la de su producto; si no tiene, a la de su comida si es toda de la misma. */
function lineStation(it) {
  if (it.custom) return MAIN_ST;
  const own = productStation(it.productId); if (own) return own;
  const comps = (it.components || []).filter(c => isFood(c.productId)).map(c => productStation(c.productId) || MAIN_ST);
  if (comps.length && comps.every(x => x === comps[0])) return comps[0];
  return MAIN_ST;
}
/** ¿Esta línea se ve en la cocina «st»? La principal lo ve todo; las otras, solo lo suyo. */
const linePid = (s, l) => { const it = s && s.items && s.items[l.i]; return it ? baseId(it.productId || '') : ''; };
const inStation = (l, st, s) => st === MAIN_ST ? !(state.kitchen.mainHide || []).includes(linePid(s, l)) : lineSt(l) === st;
const lineSt = l => l.st && (state.kitchen.stations || []).some(x => x.id === l.st) ? l.st : MAIN_ST;
function myStation() {
  const st = localGet('caja-cocina-puesto-' + state.business.id);
  return stations().some(x => x.id === st) ? st : MAIN_ST;
}
function setMyStation(st) { localSet('caja-cocina-puesto-' + state.business.id, st === MAIN_ST ? null : st); kitchenSeen = null; kitchenNoteSeen(); render(); }
async function saveKitchenCfg() { await db.kvSet('kitchen', state.kitchen); render(); }
function renderStationsBlock() {
  const extra = state.kitchen.stations || [];
  const foods = state.products.filter(p => p.food && !(p.components || []).length && !(p.choices || []).length);
  return `
    <div class="stations">
      <h3>Cocinas</h3>
      <p class="hint">Marca qué sale en cada pantalla de cocina. Un producto puede salir en las dos. Lo que se tacha en una se tacha también en la otra.</p>
      <div class="station-box">
        <div class="st-head"><strong>👨‍🍳 Cocina</strong></div>
        <p class="hint">Qué sale en «Cocina»:</p>
        <div class="st-prods">${state.products.filter(p => p.food).map(p => `<label class="chk"><input type="checkbox" class="st-main" data-pid="${esc(p.id)}" ${(state.kitchen.mainHide || []).includes(p.id) ? '' : 'checked'}> ${esc(p.name)}</label>`).join('') || '<span class="hint">No hay comida en la carta.</span>'}</div>
      </div>
      ${extra.map(st => `
        <div class="station-box">
          <div class="st-head"><strong>👨‍🍳 ${esc(st.name)}</strong>
            <span><button class="btn small" data-action="st-rename" data-id="${esc(st.id)}">Nombre</button>
            <button class="btn small danger" data-action="st-del" data-id="${esc(st.id)}" aria-label="Quitar ${esc(st.name)}">✕</button></span></div>
          <p class="hint">Qué va a «${esc(st.name)}»:</p>
          <div class="st-prods">${foods.map(p => `<label class="chk"><input type="checkbox" class="st-prod" data-st="${esc(st.id)}" data-pid="${esc(p.id)}" ${p.station === st.id ? 'checked' : ''}> ${esc(p.name)}</label>`).join('') || '<span class="hint">No hay comida en la carta.</span>'}</div>
        </div>`).join('')}
      <button class="btn full" data-action="st-add">+ Añadir otra cocina</button>
    </div>`;
}
function askStationName(st = null) {
  state.modal = { title: st ? 'Nombre de la cocina' : 'Nueva cocina', confirmLabel: 'Guardar',
    html: `<label class="field fld"><span>Nombre</span><input id="stName" maxlength="20" value="${esc(st ? st.name : '')}" placeholder="Ej.: Pinchos" autocomplete="off"></label><p id="stErr" class="warn-text"></p>`,
    onConfirm: async () => {
      const name = (document.getElementById('stName').value || '').trim();
      if (!name) { document.getElementById('stErr').textContent = 'Pon un nombre.'; return; }
      if (stations().some(x => x.name.toLowerCase() === name.toLowerCase() && (!st || x.id !== st.id))) { document.getElementById('stErr').textContent = 'Ya hay una cocina con ese nombre.'; return; }
      if (st) st.name = name; else state.kitchen.stations = [...(state.kitchen.stations || []), { id: 'st' + uuid().slice(0, 8), name }];
      state.modal = null; await saveKitchenCfg(); toast(st ? 'Nombre cambiado.' : `Cocina «${name}» creada. Marca qué productos van a ella.`);
    } };
  render();
  setTimeout(() => { const i = document.getElementById('stName'); if (i) i.focus(); }, 30);
}
function askStationDelete(id) {
  const st = (state.kitchen.stations || []).find(x => x.id === id); if (!st) return;
  state.modal = { title: `Quitar la cocina «${st.name}»`, danger: true, confirmLabel: 'Quitar',
    html: '<p>Sus productos volverán a salir en «Cocina».</p>',
    onConfirm: async () => {
      state.kitchen.stations = state.kitchen.stations.filter(x => x.id !== id);
      let touched = false;
      for (const p of state.products) if (p.station === id) { delete p.station; touched = true; state.kitchen.mainHide = (state.kitchen.mainHide || []).filter(x => x !== p.id); }
      if (touched) await saveProducts();
      state.modal = null; await saveKitchenCfg(); toast('Cocina quitada.');
    } };
  render();
}
async function toggleStationProduct(st, pid, on) {
  const p = state.products.find(x => x.id === pid); if (!p) return;
  if (on) p.station = st; else if (p.station === st) delete p.station;
  await saveProducts(); render();
}
function kitchenOrders() {
  return state.sales.filter(s => s.kitchen && s.status !== 'void');
}
function minsAgo(iso) { return Math.max(0, Math.floor((Date.now() - Date.parse(iso)) / 60000)); }
function renderKitchen() {
  if (!state.kitchen.enabled) return '<p class="empty">La pantalla de cocina está desactivada en Ajustes.</p>';
  if (!state.salesLoaded) return '<div class="loading">Cargando comandas…</div>';
  const me = myStation(), sts = stations();
  const mine = s => s.kitchen.lines.filter(l => inStation(l, me, s));
  const all = kitchenOrders().filter(s => mine(s).length);
  const pending = all.filter(s => mine(s).some(l => !l.done)).sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  const doneAt = s => (s.kitchen.stDone && s.kitchen.stDone[me]) || s.kitchen.doneAt || s.createdAt;
  const done = all.filter(s => mine(s).every(l => l.done)).sort((a, b) => doneAt(b).localeCompare(doneAt(a))).slice(0, 6);
  const card = s => {
    const m = minsAgo(s.createdAt);
    return `
    <article class="kcard ${m >= 15 ? 'late' : m >= 8 ? 'warn' : ''}">
      <header><span class="k-no">${s.orderNo ?? '—'}</span><span class="k-age">${m === 0 ? 'ahora' : `hace ${m} min`}</span></header>
      <ul>${mine(s).map(l => { const it = s.items[l.i]; if (!it) return ''; const comps = (it.components || []).filter(c => isFood(c.productId));
        return `<li><button class="kline ${l.done ? 'done' : ''}" data-action="k-line" data-id="${esc(s.id)}" data-i="${l.i}">
          <span class="k-qty">${it.qty}</span><span class="k-name">${esc(it.name)}${comps.length ? `<small>${comps.map(c => `${c.qty * it.qty} ${esc(c.name)}`).join(' · ')}</small>` : ''}</span><span class="k-tick">${l.done ? '✓' : ''}</span></button></li>`; }).join('')}</ul>
      <button class="btn primary full k-all" data-action="k-all" data-id="${esc(s.id)}">✓ Ha salido todo</button>
    </article>`;
  };
  return `
  <div class="kitchen">
    ${sts.length > 1 ? `<div class="k-stations" role="group" aria-label="Qué cocina es esta pantalla">${sts.map(x => `<button class="seg-btn ${x.id === me ? 'sel' : ''}" data-action="k-station" data-st="${esc(x.id)}">${esc(x.name)}</button>`).join('')}</div>` : ''}
    <div class="k-bar">
      <strong>${pending.length ? `${pending.length} comanda${pending.length === 1 ? '' : 's'} pendiente${pending.length === 1 ? '' : 's'}` : 'Sin comandas pendientes'}</strong>
      <button class="btn small ${kitchenAudio ? '' : 'dark'}" data-action="k-sound">${kitchenAudio ? '🔔 Sonido activado' : '🔕 Activar sonido'}</button>
      ${state.kitchenOnly ? '<button class="btn small" data-action="k-only" data-on="0">Salir de solo cocina</button>' : '<button class="btn small" data-action="k-only" data-on="1">⛶ Solo cocina</button>'}
    </div>
    <p class="hint">Toca un producto cuando salga (queda tachado). Cuando sale todo, la comanda pasa a «Ya servidas».</p>
    ${pending.length ? `<div class="kgrid">${pending.map(card).join('')}</div>` : '<p class="empty k-empty">No hay comandas pendientes 👌</p>'}
    ${done.length ? `<h3 class="k-sub">Ya servidas</h3><ul class="kdone">${done.map(s => `<li><span>Pedido <strong>${s.orderNo ?? '—'}</strong> · ${esc(mine(s).map(l => s.items[l.i] ? `${s.items[l.i].qty} ${s.items[l.i].name}` : '').join(', '))}</span>
      <button class="btn small" data-action="k-undo" data-id="${esc(s.id)}">Deshacer</button></li>`).join('')}</ul>` : ''}
  </div>`;
}
async function kitchenPatch(id, fn) {
  try {
    const u = await db.patchSale(id, s => ({ kitchen: fn(JSON.parse(JSON.stringify(s.kitchen))) }));
    if (u) { const i = state.sales.findIndex(x => x.id === id); if (i >= 0) state.sales[i] = u; }
    render();
  } catch (err) { showError('No se ha podido guardar en cocina: ' + err.message); }
}
/** Recalcula si la comanda está terminada (entera y en cada cocina). */
function kitchenSettle(k) {
  const now = new Date().toISOString();
  k.stDone = k.stDone || {};
  for (const st of new Set(k.lines.map(lineSt))) {
    const ls = k.lines.filter(l => lineSt(l) === st);
    if (ls.every(l => l.done)) k.stDone[st] = k.stDone[st] || now; else delete k.stDone[st];
  }
  k.doneAt = k.lines.every(x => x.done) ? (k.doneAt || now) : null;
  return k;
}
function kitchenToggleLine(id, i) {
  kitchenPatch(id, k => { const l = k.lines.find(x => x.i === i); if (l) l.done = !l.done; return kitchenSettle(k); });
}
function kitchenAllDone(id) { const me = myStation(), s = state.sales.find(x => x.id === id); kitchenPatch(id, k => { k.lines.forEach(l => { if (inStation(l, me, s)) l.done = true; }); return kitchenSettle(k); }); }
function kitchenUndo(id) { const me = myStation(), s = state.sales.find(x => x.id === id); kitchenPatch(id, k => { k.lines.forEach(l => { if (inStation(l, me, s)) l.done = false; }); return kitchenSettle(k); }); }

// Sonido de comanda nueva (el navegador exige un toque para activar el audio).
let kitchenAudio = null, kitchenSeen = null, kitchenTimer = null, wakeLock = null;
function enableSound() {
  try { kitchenAudio = kitchenAudio || new (window.AudioContext || window.webkitAudioContext)(); kitchenAudio.resume(); beep(); }
  catch { kitchenAudio = null; toast('Este aparato no permite sonido.', 'error'); }
  render();
}
function beep() {
  if (!kitchenAudio) return;
  const t0 = kitchenAudio.currentTime;
  [0, 0.25, 0.5].forEach((dt, n) => {
    const o = kitchenAudio.createOscillator(), g = kitchenAudio.createGain();
    o.frequency.value = n === 2 ? 1320 : 880; o.type = 'sine';
    g.gain.setValueAtTime(0.0001, t0 + dt); g.gain.exponentialRampToValueAtTime(0.5, t0 + dt + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, t0 + dt + 0.2);
    o.connect(g); g.connect(kitchenAudio.destination); o.start(t0 + dt); o.stop(t0 + dt + 0.22);
  });
}
/** Recuerda qué comandas había; si aparece una nueva pendiente, suena. */
function kitchenNoteSeen() {
  if (!state.kitchen.enabled) return;
  const me = myStation();
  const ids = kitchenOrders().filter(s => s.kitchen.lines.some(l => inStation(l, me, s) && !l.done)).map(s => s.id);
  if (kitchenSeen && state.view === 'kitchen' && ids.some(id => !kitchenSeen.has(id))) { beep(); }
  kitchenSeen = new Set([...(kitchenSeen || []), ...ids]);
}
function kitchenWatch() {
  const active = state.view === 'kitchen' && state.kitchen.enabled;
  if (active && !kitchenTimer) {
    kitchenTimer = setInterval(async () => {
      if (state.view !== 'kitchen') return;
      try {
        const fresh = await db.getAllSales();
        const sig = x => x.map(s => s.id + (s.status) + JSON.stringify(s.kitchen || '')).join('|');
        const changed = sig(fresh) !== sig(state.sales);
        state.sales = fresh; state.salesLoaded = true;
        kitchenNoteSeen();
        if (!state.modal && !state.openSaleId) render();   // también actualiza «hace X min»
        void changed;
      } catch { /* reintenta en la siguiente vuelta */ }
    }, 3000);
    try { navigator.wakeLock && navigator.wakeLock.request('screen').then(l => { wakeLock = l; }).catch(() => {}); } catch { /* sin bloqueo de pantalla */ }
  } else if (!active && kitchenTimer) {
    clearInterval(kitchenTimer); kitchenTimer = null;
    try { wakeLock && wakeLock.release(); } catch { /* nada */ } wakeLock = null;
  }
}

// ---------- Ajustes de productos ----------
function updateProductField(id, field, raw, inputEl) {
  const p = state.products.find(x => x.id === id);
  if (!p) return;
  if (field === 'name') {
    const v = raw.trim();
    if (!v) { inputEl.value = p.name; toast('El nombre no puede quedar vacío.', 'error'); return; }
    p.name = v;
  } else if (field === 'priceCents' || field === 'costCents') {
    if (raw.trim() === '') { p[field] = null; }
    else {
      const c = parseEuros(raw);
      if (c === null) { inputEl.classList.add('invalid'); toast('Importe no válido. Ejemplo: 3,50', 'error'); return; }
      p[field] = c;
      inputEl.value = centsToInput(c);
    }
    inputEl.classList.remove('invalid');
  } else if (field === 'visible') {
    p.visible = !!raw;
  } else if (field === 'food') {
    p.food = !!raw;
    saveProducts();
    render();          // actualiza el recuento de la tarjeta de tickets
    return;
  }
  saveProducts();
  renderSettingsStatus(id);
}
function moveProduct(id, dir) {
  const i = state.products.findIndex(x => x.id === id);
  const j = i + dir;
  if (i < 0 || j < 0 || j >= state.products.length) return;
  [state.products[i], state.products[j]] = [state.products[j], state.products[i]];
  saveProducts();
  render();
}
function addProduct() {
  state.products.push({ id: 'p-' + uuid().slice(0, 8), name: 'Nuevo producto', priceCents: null, costCents: null, visible: true });
  saveProducts();
  render();
  const inputs = document.querySelectorAll('.prod-row input[data-field="name"]');
  const last = inputs[inputs.length - 1];
  if (last) { last.focus(); last.select(); }
}
function deleteProduct(id) {
  const p = state.products.find(x => x.id === id);
  if (!p) return;
  state.modal = {
    title: `¿Eliminar «${p.name}»?`,
    html: '<p>Las ventas ya registradas lo conservan. Si solo quieres que no salga en la pantalla de venta, desmarca «Visible».</p>',
    confirmLabel: 'Eliminar', danger: true,
    onConfirm: () => {
      state.modal = null;
      state.products = state.products.filter(x => x.id !== id);
      if (state.draft.lines.some(l => l.productId === id)) {
        state.draft.lines = state.draft.lines.filter(l => l.productId !== id);
        if (state.draft.screen === 'checkout') state.draft.screen = 'order';
        saveDraft();
      }
      saveProducts();
      render();
    },
  };
  render();
}

// ---------- Socios ----------
function partnersFormFromSaved() {
  return state.partners.map(p => ({ id: p.id, name: p.name, pctText: pctToInput(p.pctBp) }));
}
function validatePartners(form) {
  const errors = [];
  const names = form.map(f => f.name.trim());
  if (form.length < 1) errors.push('Tiene que haber al menos un socio.');
  if (names.some(n => !n)) errors.push('Todos los socios necesitan un nombre.');
  if (new Set(names.map(n => n.toLowerCase())).size !== names.length) errors.push('Hay nombres repetidos.');
  const pcts = form.map(f => parsePct(f.pctText));
  if (pcts.some(p => p === null)) errors.push('Algún porcentaje no es válido (ejemplo: 20 o 22,5).');
  const sum = pcts.reduce((a, p) => a + (p || 0), 0);
  if (!pcts.some(p => p === null) && sum !== 10000) errors.push(`Los porcentajes suman ${pctLabel(sum)}: deben sumar 100 %.`);
  return { ok: errors.length === 0, errors, sum, pcts };
}
function renderPartnersCard() {
  const form = state.partnersForm || partnersFormFromSaved();
  const v = validatePartners(form);
  const dirty = !!state.partnersForm;
  return `
  <section class="card" id="partnersCard">
    <h2>Socios y reparto</h2>
    <p class="hint">Nombre y porcentaje de beneficio de cada socio. Al final, cada uno recupera lo que pagó y se lleva su porcentaje del beneficio (propinas incluidas).
      Los porcentajes tienen que sumar 100 %.</p>
    <div class="partner-list">
      ${form.map((f, i) => `
      <div class="partner-row">
        <label class="f-name"><span>Nombre</span><input type="text" value="${esc(f.name)}" data-pform="name" data-i="${i}"></label>
        <label class="f-pct"><span>Porcentaje</span><span class="pct-wrap"><input type="text" inputmode="decimal" value="${esc(f.pctText)}" data-pform="pct" data-i="${i}"><b>%</b></span></label>
        <button class="rm" data-action="partner-remove" data-i="${i}" aria-label="Quitar socio" ${form.length <= 1 ? 'disabled' : ''}>🗑</button>
      </div>`).join('')}
    </div>
    <p id="partnersStatus" class="${v.ok ? 'ok-text' : 'warn-text'}">${v.ok ? `✓ Suman 100 %${dirty ? ' · cambios sin guardar' : ''}` : esc(v.errors[0])}</p>
    <div class="partner-btns">
      <button class="btn" data-action="partner-add">+ Añadir socio</button>
      <button class="btn" data-action="partner-equal">Repartir a partes iguales</button>
      ${dirty ? '<button class="btn" data-action="partner-discard">Descartar cambios</button>' : ''}
      <button id="partnersSave" class="btn primary" data-action="partner-save" ${dirty && v.ok ? '' : 'disabled'}>Guardar socios</button>
    </div>
  </section>`;
}
function updatePartnersStatus() {
  const form = state.partnersForm; if (!form) return;
  const v = validatePartners(form);
  const st = document.getElementById('partnersStatus');
  if (st) { st.className = v.ok ? 'ok-text' : 'warn-text'; st.textContent = v.ok ? '✓ Suman 100 % · cambios sin guardar' : v.errors[0]; }
  const b = document.getElementById('partnersSave'); if (b) b.disabled = !v.ok;
}
function partnerAction(a, el) {
  if (!state.partnersForm) state.partnersForm = partnersFormFromSaved();
  const f = state.partnersForm;
  if (a === 'partner-add') { f.push({ id: 's-' + uuid().slice(0, 8), name: '', pctText: '0' }); }
  else if (a === 'partner-remove') { f.splice(parseInt(el.dataset.i, 10), 1); }
  else if (a === 'partner-equal') { equalSplit(f.length).forEach((bp, i) => { f[i].pctText = pctToInput(bp); }); }
  else if (a === 'partner-discard') { state.partnersForm = null; }
  else if (a === 'partner-save') {
    const v = validatePartners(f);
    if (!v.ok) { toast(v.errors[0], 'error'); return; }
    state.partners = f.map((x, i) => ({ id: x.id, name: x.name.trim(), pctBp: v.pcts[i] }));
    state.partnersForm = null;
    db.kvSet('partners', state.partners).then(() => toast('Socios guardados.')).catch(err => showError('No se han podido guardar los socios: ' + err.message));
  }
  render();
}

// ---------- Pintado de pantallas ----------
// Recuerda dónde estaba cada zona con scroll para no volver arriba al repintar.
function scrollKeyOf(el) {
  const cls = typeof el.className === 'string' ? el.className.trim().split(/\s+/).filter(c => !['active', 'sel', 'open'].includes(c)).sort().join('.') : '';
  return el.tagName + '.' + cls;
}
function captureScroll(app) {
  const list = [];
  const seen = {};
  app.querySelectorAll('*').forEach(el => {
    if (el.scrollTop > 0 || el.scrollLeft > 0) {
      const k = scrollKeyOf(el); seen[k] = (seen[k] || 0);
      list.push({ k, n: seen[k]++, top: el.scrollTop, left: el.scrollLeft });
    } else { const k = scrollKeyOf(el); seen[k] = (seen[k] || 0) + 1; }
  });
  return { win: window.scrollY, list };
}
function restoreScroll(app, snap) {
  if (window.scrollY !== snap.win) window.scrollTo(0, snap.win);
  if (!snap.list.length) return;
  const counts = {};
  const want = new Map(snap.list.map(x => [x.k + '#' + x.n, x]));
  app.querySelectorAll('*').forEach(el => {
    const k = scrollKeyOf(el); const n = counts[k] = (counts[k] ?? -1) + 1;
    const w = want.get(k + '#' + n);
    if (w) { el.scrollTop = w.top; el.scrollLeft = w.left; }
  });
}
let lastScreen = null;
/** ¿Se está viendo la pantalla de gastos (pestaña o sección de Ajustes)? */
function onExpenses() { return state.view === 'settings' && state.setSec === 'gastos'; }
function render() {
  const app = $app();
  // Misma pantalla (aunque se abra o cierre una ventana encima): se conserva el scroll.
  const screen = [state.business && state.business.id, state.view, state.setSec, state.draft && state.draft.screen].join('|');
  const same = screen === lastScreen;
  const snap = same ? captureScroll(app) : null;
  lastScreen = screen;
  try {
    renderInner(app);
  } catch (err) {
    // Si una pantalla falla, no dejar la app en blanco: aviso y botones para seguir
    reportError('app', 'Una pantalla de la app ha fallado', err);
    app.innerHTML = `<div class="fatal"><h1>⚠ Esta pantalla ha fallado</h1>
      <p>Los datos están guardados. Prueba a volver a la pantalla de vender o recarga la app.</p>
      <p class="btn-row"><button class="btn primary" onclick="location.reload()">Recargar la app</button>
      <button class="btn" id="errBackSell">Ir a Vender</button></p>
      <pre class="err-detail">${esc(String(err && (err.stack || err.message) || err))}</pre></div>`;
    const bk = document.getElementById('errBackSell');
    if (bk) bk.onclick = () => { state.view = 'sell'; state.modal = null; state.openSaleId = null; render(); };
    return;
  }
  if (snap) restoreScroll(app, snap);
  else window.scrollTo(0, 0);   // pantalla nueva: arriba
}
function renderInner(app) {
  if (state.fatal) { app.innerHTML = `<div class="fatal"><h1>No se puede iniciar</h1><p>${esc(state.fatal)}</p></div>`; return; }
  if (!state.business) { app.innerHTML = renderChooser(); return; }
  if (state.codeForm) { app.innerHTML = renderCodeScreen(); return; }
  if (!state.ready) { app.innerHTML = '<div class="loading">Cargando…</div>'; return; }
  if (needPick()) { app.innerHTML = renderProfilePick(); return; }
  app.innerHTML = `
    ${window.__CAJA_PREVIEW ? `<div class="preview-bar">Vista previa · ${db.memoryMode ? '<strong>no se guarda: se pierde al recargar</strong>' : 'datos solo en este navegador'}</div>` : ''}
    ${state.kitchenOnly ? '' : renderHeader()}
    <main>${state.dayForm && state.dayForm.mode === 'edit' ? renderEditDay() : locked() && !LOCKED_VIEWS.includes(state.view) ? renderSell() : state.view === 'recent' ? renderRecent() : state.view === 'kitchen' ? renderKitchen() : state.view === 'settings' ? renderSettings() : state.view === 'history' ? renderHistory() : state.view === 'stats' ? renderStats() : renderSell()}</main>
    <div id="tip" class="tip" role="tooltip"></div>
    ${state.lastSale ? renderSuccess(state.lastSale) : ''}
    ${state.openSaleId ? renderSaleDetail() : ''}
    ${state.partnerDetail ? renderPartnerDetail() : ''}
    ${state.expenseEdit ? renderExpenseEdit() : ''}
    ${state.excelPreview ? renderExcelPreview() : ''}
    ${state.compEdit ? renderCompEdit() : ''}
    ${state.choicePick ? renderChoicePick() : ''}
    ${state.linePrice ? renderLinePrice() : ''}
    ${state.modal ? renderModal(state.modal) : ''}
    ${state.pinPad ? renderPinPad() : ''}
    <div id="toast" class="toast" role="status" aria-live="polite"></div>`;
}

function renderHeader() {
  const online = navigator.onLine;
  return `
  <header class="topbar">
    <button class="brand" data-action="${locked() ? 'unlock' : 'switch-biz'}" title="Cambiar de negocio">${esc(state.business.name)} <span class="switch">⇄</span></button>
    <div class="chips">
      <span id="netChip" class="chip ${online ? (state.syncPending ? 'warn' : 'ok') : 'off'}">${netChipText()}</span>
    </div>
    <nav class="tabs">
      <button class="tab ${state.view === 'sell' ? 'active' : ''}" data-action="view" data-view="sell">Vender</button>
      ${locked() ? `<button class="tab ${state.view === 'recent' ? 'active' : ''}" data-action="view" data-view="recent">Últimas</button>` : `
      <button class="tab ${state.view === 'history' ? 'active' : ''}" data-action="view" data-view="history">Historial</button>
      <button class="tab ${state.view === 'stats' ? 'active' : ''}" data-action="view" data-view="stats">Datos</button>`}
      ${state.kitchen.enabled ? `<button class="tab ${state.view === 'kitchen' ? 'active' : ''}" data-action="view" data-view="kitchen">Cocina</button>` : ''}
      ${locked() ? '' : `<button class="tab ${state.view === 'settings' ? 'active' : ''}" data-action="view" data-view="settings">Ajustes</button>`}
    </nav>
    ${profilesOn() && currentProfile() ? `<button class="relock ${locked() ? 'is-caja' : ''}" data-action="change-profile">${locked() ? '🧑' : '🔓'} ${esc(currentProfile().name)} · Cambiar de perfil</button>` : ''}
  </header>`;
}

function renderSell() {
  if (state.dayForm && state.dayForm.mode === 'close') return renderCloseDay();
  if (state.dayForm && state.dayForm.mode === 'closed') return renderClosedResult();
  if (!currentDay()) return renderOpenDay();
  const o = order();
  if (state.draft.screen === 'checkout') {
    if (!o.canCharge && !paidParts()) { state.draft.screen = 'order'; saveDraft(); }
    else { syncSplitWithTotal(o.totalCents); syncCashWithTotal(payTotal()); return renderCheckout(o); }
  }
  const qtyById = new Map(state.draft.lines.map(l => [l.productId, l.qty]));
  const visible = state.products.filter(p => p.visible);
  const sorting = state.sortingGrid;
  const buttons = visible.map(p => {
    const pending = p.priceCents === null;
    const q = qtyById.get(p.id);
    if (sorting) return `<div class="prod sortable ${pending ? 'pending' : ''}" data-drag="grid" data-sort-id="${p.id}">
      <span class="drag-dots" aria-hidden="true">⠿</span>
      <span class="pname">${esc(p.name)}</span>
      <span class="pprice">${pending ? 'Precio pendiente' : formatEuros(p.priceCents)}</span>
    </div>`;
    return `<button class="prod ${pending ? 'pending' : ''}" data-action="add" data-id="${p.id}" ${pending ? 'aria-disabled="true"' : ''}>
      ${q ? `<span class="badge">${q}</span>` : ''}
      <span class="pname">${esc(p.name)}</span>
      <span class="pprice">${pending ? 'Precio pendiente' : formatEuros(p.priceCents)}</span>
    </button>`;
  }).join('');
  return `
  ${renderDayBar()}
  <div class="sell ${state.sheetOpen ? 'sheet-open' : ''}">
    <section class="grid ${sorting ? 'sorting' : ''}" aria-label="Productos" data-sort-list="grid">
      ${sorting ? '<div class="sort-banner"><span>✋ Arrastra los productos para cambiar el orden</span><button class="btn small primary" data-action="sort-grid" data-on="0">Hecho</button></div>' : ''}
      ${buttons || '<p class="empty">No hay productos visibles. Añádelos en Ajustes.</p>'}
      ${sorting ? '' : '<button class="prod custom-tile" data-action="custom-open"><span class="pname">✏️ Personalizado</span><span class="pprice">Nombre y precio a mano</span></button>'}
    </section>
    <aside class="order" aria-label="Pedido actual">
      <div class="order-head">
        <h2>Pedido</h2>
        <button class="link close-sheet" data-action="sheet" data-open="0">Cerrar ✕</button>
      </div>
      ${renderOrderLines(o)}
      <div class="order-foot">
        ${o.discountCents ? `<div class="disc-row"><span>Descuentos aplicados</span><span>− ${formatEuros(o.discountCents)}</span></div>` : ''}
        <div class="total-row"><span>Total</span><strong id="orderTotal">${formatEuros(o.totalCents)}</strong></div>
        ${o.problems.length ? `<p class="warn-text">${esc(o.problems[0])}</p>` : ''}
        <div class="foot-btns">
          <button class="btn ghost" data-action="cancel-order" ${o.lines.length ? '' : 'disabled'}>Cancelar pedido</button>
          <button class="btn primary big" data-action="checkout" ${o.canCharge ? '' : 'disabled'}>Cobrar</button>
        </div>
      </div>
    </aside>
    ${o.lines.length ? `
    <div class="mini-order" aria-label="Pedido actual">
      ${o.lines.map(l => `
      <div class="mini-line">
        <span class="ml-name"><b>${l.qty}×</b> ${esc(l.name)}${l.special ? ' <small class="special">especial</small>' : ''}</span>
        <span class="ml-total">${l.lineTotalCents === null ? '—' : formatEuros(l.lineTotalCents)}</span>
        <button class="mbtn" data-action="dec" data-id="${l.productId}" aria-label="Quitar una unidad de ${esc(l.name)}">−</button>
        <button class="mbtn" data-action="inc" data-id="${l.productId}" aria-label="Añadir una unidad de ${esc(l.name)}">+</button>
        <button class="mbtn rmv" data-action="remove" data-id="${l.productId}" aria-label="Quitar ${esc(l.name)} del pedido">✕</button>
      </div>`).join('')}
      ${o.problems.length ? `<p class="warn-text small-np">${esc(o.problems[0])}</p>` : ''}
    </div>
    ${o.lines.length > 2 ? `<div class="mini-more">+${o.lines.length - 2} producto${o.lines.length - 2 === 1 ? '' : 's'} más · desliza la lista ↕</div>` : ''}` : ''}
    <div class="bottombar">
      <button class="btn ghost bb-clear" data-action="cancel-order" ${o.lines.length ? '' : 'disabled'} aria-label="Vaciar el pedido">Vaciar</button>
      <button class="bb-summary" data-action="sheet" data-open="1" ${o.lines.length ? '' : 'disabled'}>
        <span>${o.lines.length ? `${o.units} ud.${o.discountCents ? ' · con descuento' : ''}` : 'Pedido vacío'}</span>
        <strong>${formatEuros(o.totalCents)}</strong>
      </button>
      <button class="btn primary" data-action="checkout" ${o.canCharge ? '' : 'disabled'}>Cobrar</button>
    </div>
  </div>`;
}

function renderOrderLines(o) {
  if (!o.lines.length) return '<p class="empty">Toca un producto para añadirlo.</p>';
  return `<ul class="lines">${o.lines.map(l => `
    <li class="line">
      <div class="l-info">
        <span class="l-name">${esc(l.name)}</span>
        <span class="l-unit">${l.unitPriceCents === null ? 'Precio pendiente' : l.special ? `<span class="special">${formatEuros(l.unitPriceCents)} / ud. · precio especial</span>${l.listPriceCents !== null && l.listPriceCents !== l.unitPriceCents ? ` <s>${formatEuros(l.listPriceCents)}</s>` : ''}` : formatEuros(l.unitPriceCents) + ' / ud.'}</span>
        <button class="link price-btn" data-action="line-price" data-id="${l.productId}">💲 ${l.special ? 'Cambiar precio' : 'Precio especial'}</button>
      </div>
      <div class="qty">
        <button class="qbtn" data-action="dec" data-id="${l.productId}" aria-label="Quitar una unidad">−</button>
        <span class="qnum">${l.qty}</span>
        <button class="qbtn" data-action="inc" data-id="${l.productId}" aria-label="Añadir una unidad">+</button>
      </div>
      <span class="l-total">${l.lineTotalCents === null ? '—' : formatEuros(l.lineTotalCents)}</span>
      <button class="rm" data-action="remove" data-id="${l.productId}" aria-label="Quitar ${esc(l.name)}">✕</button>
    </li>`).join('')}</ul>`;
}

function renderCheckout(o) {
  const d = state.draft;
  return `
  <div class="checkout">
    <div class="co-top">
      <button class="btn ghost" data-action="back">← Volver al pedido</button>
      <h2>Cobro</h2>
    </div>
    ${d.notice ? `<p class="notice">${esc(d.notice)}</p>` : ''}
    <div class="co-body">
      <section class="co-summary">
        <ul class="sum-lines">${o.lines.map(l => `<li><span>${l.qty} × ${esc(l.name)}${l.special ? ` <small class="special">a ${formatEuros(l.unitPriceCents)}</small>` : ''}</span><span>${formatEuros(l.lineTotalCents)}</span></li>`).join('')}</ul>
        ${o.discountCents ? `<p class="disc-note">Incluye descuentos por ${formatEuros(o.discountCents)}</p>` : ''}
        <div class="sum-total"><span>Total</span><strong>${formatEuros(o.totalCents)}</strong></div>
      </section>
      <section class="co-pay">
        ${d.split ? renderSplit(o) : `
        <p class="hint">Elegir un método <strong>no</strong> cobra la venta. Puedes cambiarlo hasta pulsar «Confirmar cobro».</p>
        ${renderTicketToggle(o)}
        <button class="btn full split-btn" data-action="split-start">➗ Dividir la cuenta (pagar por separado)</button>
        ${methodButtons()}
        ${d.method === 'card' ? renderCard(o) : d.method === 'cash' ? renderCash(o) : '<p class="empty">Elige «Tarjeta» o «Efectivo».</p>'}`}
      </section>
    </div>
  </div>`;
}

function renderCard(o, opt = {}) {
  return `
  <div class="pay-panel">
    <p class="big-amount">Cobra en el datáfono<br><strong>${formatEuros(o.totalCents)}</strong></p>
    <p class="hint">Esta app no procesa tarjetas. Confirma solo cuando el datáfono haya <strong>aceptado</strong> el pago.
      Si falla, ${opt.part ? 'elige «Efectivo» para esta parte' : 'vuelve al pedido o elige «Efectivo»'}: no se registrará nada.</p>
    <div class="co-confirm">
      <button id="confirmBtn" class="btn primary big full" data-action="${opt.action || 'confirm'}">${opt.label || 'Confirmar cobro'} · ${formatEuros(o.totalCents)}</button>
    </div>
  </div>`;
}

const BILLS = [500, 1000, 2000, 5000, 10000];
function renderCash(o, opt = {}) {
  const c = state.draft.cash;
  const target = c.tipMode === 'partial' ? (c.target || 'given') : 'given';
  const bills = BILLS.filter(v => v >= o.totalCents).slice(0, 3);
  const box = (key, label, text) => `
    <button class="amount-box ${target === key ? 'active' : ''}" data-action="cash-target" data-t="${key}" aria-label="${label}">
      <span class="ab-label">${label}${target === key && c.tipMode === 'partial' ? ' · escribiendo' : ''}</span>
      <span class="ab-value"><span id="${key}Val">${esc(text)}</span>${text ? ' €' : `<span class="ph">${key === 'given' ? `Exacto (${formatEuros(o.totalCents)})` : '0,00 €'}</span>`}</span>
    </button>`;
  return `
  <div class="pay-panel">
    <div class="amount-boxes ${c.tipMode === 'partial' ? 'two' : ''}">
      ${box('given', 'Efectivo entregado', c.givenText)}
      ${c.tipMode === 'partial' ? box('tip', 'Propina', c.tipText) : ''}
    </div>
    <div class="quick">
      <button class="btn small" data-action="quick" data-v="${o.totalCents}">Exacto</button>
      ${bills.map(v => `<button class="btn small bill" data-action="quick" data-v="${v}">${v / 100} €</button>`).join('')}
    </div>
    <div class="keypad" aria-label="Teclado numérico">
      ${['1', '2', '3', '4', '5', '6', '7', '8', '9', ',', '0'].map(k => `<button class="key" data-action="key" data-k="${k}">${k}</button>`).join('')}
      <button class="key fn" data-action="key" data-k="back" aria-label="Borrar último">⌫</button>
      <button class="key fn wide" data-action="key" data-k="clear">Borrar importe</button>
    </div>
    <div class="tipmodes" role="radiogroup" aria-label="Propina">
      <span class="tip-title">Cambio</span>
      <button class="tipm ${c.tipMode === 'none' ? 'sel' : ''}" data-action="tipmode" data-t="none">Devolver todo</button>
      <button class="tipm ${c.tipMode === 'all' ? 'sel' : ''}" data-action="tipmode" data-t="all">Todo propina</button>
      <button class="tipm ${c.tipMode === 'partial' ? 'sel' : ''}" data-action="tipmode" data-t="partial">Propina parcial</button>
    </div>
    <div id="cashSummary">${renderCashSummary(o.totalCents)}</div>
    <div class="co-confirm">
      <div id="stickyChange" class="sticky-change">${stickyChangeText(o.totalCents)}</div>
      <button id="confirmBtn" class="btn primary big full" data-action="${opt.action || 'confirm'}" ${cashCalc(o.totalCents).valid ? '' : 'disabled'}>${opt.label || 'Confirmar cobro'}</button>
    </div>
  </div>`;
}

/** Aplica una tecla al texto del importe ("12,5" + "0" -> "12,50"). */
export function applyKey(text, k) {
  let t = text || '';
  if (k === 'back') return t.slice(0, -1);
  if (k === 'clear') return '';
  if (k === ',') return t.includes(',') ? t : (t || '0') + ',';
  if (!/^\d$/.test(k)) return t;
  if (t.includes(',') && t.split(',')[1].length >= 2) return t;   // máximo 2 decimales
  if (t === '0') t = '';
  if (t.replace(',', '').length >= 6) return t;                   // máximo 9999,99
  return t + k;
}

function cashKey(k) {
  if (state.linePrice) { state.linePrice.text = applyKey(state.linePrice.text, k); render(); return; }
  if (state.expenseEdit) {
    state.expenseEdit.text = applyKey(state.expenseEdit.text, k);
    render();
    return;
  }
  if (onExpenses()) {
    if (!state.expenseForm) state.expenseForm = newExpenseForm();
    state.expenseForm.text = applyKey(state.expenseForm.text, k);
    render();
    return;
  }
  if (state.dayForm && ['open', 'close', 'edit'].includes(state.dayForm.mode)) {
    if (state.dayForm.mode === 'edit' && state.dayForm.field === 'card') state.dayForm.cardText = applyKey(state.dayForm.cardText, k);
    else if (state.dayForm.mode === 'edit' && state.dayForm.field === 'opening') state.dayForm.openText = applyKey(state.dayForm.openText, k);
    else state.dayForm.text = applyKey(state.dayForm.text, k);
    render();
    return;
  }
  const c = state.draft.cash;
  const field = c.tipMode === 'partial' && c.target === 'tip' ? 'tipText' : 'givenText';
  c[field] = applyKey(c[field], k);
  c.forTotal = payTotal();
  state.draft.notice = null;
  saveDraft();
  render();
}

function renderCashSummary(totalCents) {
  const r = cashCalc(totalCents);
  return `
  <dl class="cash-sum">
    <div><dt>Total del pedido</dt><dd>${formatEuros(totalCents)}</dd></div>
    <div><dt>Efectivo entregado</dt><dd>${r.exact ? `${formatEuros(r.givenCents)} <small>(exacto)</small>` : formatEuros(r.givenCents)}</dd></div>
    <div><dt>Propina</dt><dd>${formatEuros(r.tipCents)}</dd></div>
    <div class="change"><dt>A devolver</dt><dd>${r.changeCents === null ? '—' : formatEuros(r.changeCents)}</dd></div>
  </dl>
  ${r.error ? `<p class="warn-text">${esc(r.error)}</p>` : ''}`;
}

function stickyChangeText(totalCents) {
  const r = cashCalc(totalCents);
  if (r.valid && r.exact) return 'Exacto · <strong>no hay cambio</strong>';
  return r.valid ? `A devolver <strong>${formatEuros(r.changeCents)}</strong>${r.tipCents ? ` · propina ${formatEuros(r.tipCents)}` : ''}` : esc(r.error || '');
}

function updateCashUI() {
  const t = payTotal();
  const sc = document.getElementById('stickyChange');
  if (sc) sc.innerHTML = stickyChangeText(t);
  const box = document.getElementById('cashSummary');
  if (box) box.innerHTML = renderCashSummary(t);
  const btn = document.getElementById('confirmBtn');
  if (btn && !state.saving) btn.disabled = !cashCalc(t).valid;
}

function renderSuccess(s) {
  return `
  <div class="overlay" data-action="dismiss-success">
    <div class="success" role="dialog" aria-label="Venta guardada">
      <div class="ok-icon">✓</div>
      <h2>Venta guardada</h2>
      ${s.orderNo ? `<p class="order-no">Pedido<strong>${s.orderNo}</strong></p>` : ''}
      <p>${s.method === 'split' ? `Cuenta dividida en ${s.payments.length}` : s.method === 'card' ? 'Tarjeta' : 'Efectivo'} · ${formatEuros(s.totalCents)}</p>
      ${s.method === 'split' ? `<ul class="pay-list">${s.payments.map((p, i) => `<li>Parte ${i + 1}: ${p.method === 'card' ? '💳 Tarjeta' : '💶 Efectivo'} ${formatEuros(p.amountCents)}${p.method === 'cash' ? ` · cambio ${formatEuros(p.changeCents)}` : ''}${p.tipCents ? ` · propina ${formatEuros(p.tipCents)}` : ''}</li>`).join('')}</ul>` : ''}
      ${s.method === 'cash' ? (s.changeCents === 0 && !s.tipCents ? `
        <p class="change-big">Pagado exacto<br><strong>Sin cambio</strong></p>` : `
        <p class="change-big">Devolver<br><strong>${formatEuros(s.changeCents)}</strong></p>
        <p>Entregado ${formatEuros(s.cashGivenCents)} · Propina ${formatEuros(s.tipCents)}</p>`) : ''}
      ${renderPrintStatus(s)}
      <button class="btn primary big full" data-action="dismiss-success">Nuevo pedido</button>
    </div>
  </div>`;
}

const SETTINGS_SECTIONS = [
  ['carta', '🍽 Carta'], ['gastos', '💸 Gastos'], ['socios', '👥 Socios'], ['tickets', '🖨 Tickets y cocina'], ['feria', '📊 Excel y feria'], ['datos', 'ℹ️ Datos'],
];
function renderSettings() {
  const sec = SETTINGS_SECTIONS.some(([k]) => k === state.setSec) ? state.setSec : 'carta';
  // (solo para las pruebas automáticas: ?all-sections muestra todas las secciones a la vez)
  const all = /all-sections/.test(location.search);
  const body = all ? (sec === 'gastos' ? renderExpenses() : '') + renderCartaCard() + renderPartnersCard() + renderPrintCard() + renderTicketTextCard() + renderFiscalCard() + renderKitchenCard() + renderExcelCard() + renderEditionCard() + renderProfilesCard() + renderDataCard()
    : sec === 'gastos' ? renderExpenses()
    : sec === 'socios' ? renderPartnersCard()
    : sec === 'tickets' ? renderPrintCard() + renderTicketTextCard() + renderFiscalCard() + renderKitchenCard()
    : sec === 'feria' ? renderExcelCard() + renderEditionCard()
    : sec === 'datos' ? renderProfilesCard() + renderDataCard()
    : renderCartaCard();
  return `
  <div class="settings">
    <nav class="set-nav" aria-label="Secciones de ajustes">
      ${SETTINGS_SECTIONS.map(([k, label]) => `<button class="set-tab ${k === sec ? 'sel' : ''}" data-action="set-sec" data-sec="${k}">${label}</button>`).join('')}
    </nav>
    ${body}
  </div>`;
}
function renderCartaCard() {
  const flags = state.printing.enabled || state.kitchen.enabled;
  const rows = state.products.map((p, i) => `
    <div class="prod-row" data-id="${p.id}" data-sort-id="${p.id}">
      <div class="pr-top">
        <div class="move">
          <span class="drag-handle" data-drag="carta" title="Arrastra para mover" aria-label="Arrastrar ${esc(p.name)}">⠿</span>
          <button class="qbtn" data-action="move" data-id="${p.id}" data-dir="-1" ${i === 0 ? 'disabled' : ''} aria-label="Subir">▲</button>
          <button class="qbtn" data-action="move" data-id="${p.id}" data-dir="1" ${i === state.products.length - 1 ? 'disabled' : ''} aria-label="Bajar">▼</button>
        </div>
        <input class="pr-name" type="text" value="${esc(p.name)}" data-field="name" data-id="${p.id}" aria-label="Nombre del producto">
        <button class="rm" data-action="delete-product" data-id="${p.id}" aria-label="Eliminar ${esc(p.name)}">🗑</button>
      </div>
      <div class="pr-mid">
        <label class="f-money"><span>Precio</span><input type="text" inputmode="decimal" placeholder="Pendiente" value="${centsToInput(p.priceCents)}" data-field="priceCents" data-id="${p.id}"></label>
        <label class="f-money"><span>Coste / ud.</span><input type="text" inputmode="decimal" placeholder="Falta" value="${centsToInput(p.costCents)}" data-field="costCents" data-id="${p.id}"></label>
        <div class="pr-flags">
          <label class="flag"><input type="checkbox" ${p.visible ? 'checked' : ''} data-field="visible" data-id="${p.id}"><span>Visible</span></label>
          ${flags ? `<label class="flag f-food"><input type="checkbox" ${p.food ? 'checked' : ''} data-field="food" data-id="${p.id}"><span>🍔 Comida</span></label>` : ''}
        </div>
      </div>
      <div class="row-status"><span id="status-${p.id}">${productStatus(p)}</span>
        <button class="link comp-btn" data-action="comp-edit" data-id="${p.id}">🧩 ${(p.components && p.components.length) || (p.choices && p.choices.length) ? 'Combo: ' + esc(compSummary(p)) : 'Es un combo…'}</button></div>
    </div>`).join('');
  const pendingPrices = state.products.filter(p => p.priceCents === null).length;
  const missingCost = state.products.filter(p => p.costCents === null).length;
  return `
    <section class="card">
      <h2>Carta, precios y costes</h2>
      ${window.__CAJA_PREVIEW ? '<p class="warn-box">Vista previa: los precios son <strong>inventados, de prueba</strong>. En la versión real empiezan pendientes.</p>' : ''}
      <p class="hint">Importes con coma: <strong>3,50</strong>. Sin precio, el producto sale en gris y no se puede vender. Cambiar un precio no toca las ventas ya hechas.</p>
      <p class="carta-sum">
        <span class="${pendingPrices ? 'tag warn' : 'tag ok'}">${pendingPrices ? `${pendingPrices} sin precio` : '✓ Todos con precio'}</span>
        <span class="tag">${missingCost ? `${missingCost} sin coste` : '✓ Todos con coste'}</span>
        <span class="tag">${state.products.length} productos</span>
      </p>
      <p class="hint">Arrastra ⠿ para cambiar el orden (es el orden de los botones al vender).</p>
      <div class="prod-list" data-sort-list="carta">${rows}</div>
      <button class="btn full" data-action="add-product">+ Añadir producto</button>
    </section>`;
}
function renderExcelCard() {
  return `
    <section class="card">
      <h2>Descargar Excel</h2>
      <p class="hint">Un archivo .xlsx con todo: resumen, ventas (con las anuladas marcadas), productos, día y hora, caja diaria, gastos, reparto y la carta. Primero verás una vista previa.</p>
      <button id="excelBtn" class="btn primary big full" data-action="export-excel" ${state.exporting ? 'disabled' : ''}>${state.exporting ? 'Preparando Excel…' : '👁 Ver Excel'}</button>
    </section>`;
}
function renderDataCard() {
  const est = state.estimate;
  return `
    <section class="card">
      <h2>Datos y almacenamiento</h2>
      <ul class="facts">
        <li>Ventas guardadas: <strong>${state.salesCount}</strong></li>
        <li>Protección contra borrado automático: <strong>${state.persisted ? 'sí' : 'no (habitual en iPhone/iPad)'}</strong></li>
        ${est ? `<li>Espacio usado: <strong>${(est.usage / 1024).toFixed(0)} KB</strong></li>` : ''}
        <li>Versión: <strong>${APP_VERSION}</strong></li>
      </ul>
      ${db.getRemote() ? `<p class="hint">Los datos están <strong>en la nube</strong> (Firebase) y se ven en todos los aparatos que tengan el código de este negocio.
        Si no hay cobertura, se guardan en este aparato y se suben solos al volver la conexión. Estado: <strong>${netChipText()}</strong>.</p>
        <button class="btn danger full" data-action="biz-logout">Cerrar sesión de este negocio en este aparato</button>`
      : '<p class="hint">Ahora los datos se guardan solo en este aparato. Descarga el Excel de vez en cuando como copia.</p>'}
    </section>
    ${renderHealthCard()}
    <section class="card danger-card">
      <h2>🗑 Borrar datos de prueba</h2>
      <p class="hint">Para dejar la app limpia antes de empezar de verdad. Se borra para todos los aparatos de este negocio y no se puede deshacer.
        <strong>No se tocan</strong> la carta, los precios, los combos, los socios ni los ajustes (tickets, cocina, datos fiscales).</p>
      <button class="btn danger full" data-action="wipe-ask">Borrar datos de prueba…</button>
    </section>`;
}
function productStatus(p) {
  const bits = [];
  if (p.priceCents === null) bits.push('<span class="tag warn">Precio pendiente</span>');
  if (p.costCents === null) bits.push('<span class="tag">Falta coste</span>');
  if (!p.visible) bits.push('<span class="tag">Oculto</span>');
  return bits.join(' ');
}
function renderSettingsStatus(id) {
  const p = state.products.find(x => x.id === id);
  const el = document.getElementById('status-' + id);
  if (p && el) el.innerHTML = productStatus(p);
}

// ---------- Jornadas: apertura y cierre de caja ----------
function currentDay() { return state.days.find(d => !d.closedAt) || null; }
function saveDays() { return db.kvSet('days', state.days); }

function renderKeypad() {
  return `
    <div class="keypad" aria-label="Teclado numérico">
      ${['1', '2', '3', '4', '5', '6', '7', '8', '9', ',', '0'].map(k => `<button class="key" data-action="key" data-k="${k}">${k}</button>`).join('')}
      <button class="key fn" data-action="key" data-k="back" aria-label="Borrar último">⌫</button>
      <button class="key fn wide" data-action="key" data-k="clear">Borrar importe</button>
    </div>`;
}

function renderDayBar() {
  const d = currentDay();
  return `
  <div class="daybar">
    <span>Jornada abierta desde <strong>${timeLabel(d.openedAt)}</strong>${dayKey(d.openedAt) !== dayKey(new Date().toISOString()) ? ` (${esc(dayLabel(dayKey(d.openedAt)))})` : ''} ${locked() ? '' : ` · <button class="link" data-action="day-edit-start" data-id="${d.id}">caja inicial <strong>${openingLabel(d)}</strong> ✏️</button>`}</span>
    ${locked() ? '' : `${state.sortingGrid ? '' : '<button class="btn small" data-action="sort-grid" data-on="1">↕ Ordenar</button>'}
    <button class="btn small dark" data-action="day-close-start">Finalizar día</button>`}
  </div>`;
}

function renderOpenDay() {
  if (!state.dayForm || state.dayForm.mode !== 'open') state.dayForm = { mode: 'open', text: '' };
  const f = state.dayForm;
  const last = state.days.filter(d => d.closedAt).sort((a, b) => b.closedAt.localeCompare(a.closedAt))[0];
  return `
  <div class="dayscreen">
    <div class="card">
      <h2>Empezar día nuevo</h2>
      <p class="big-q">¿Cuánto dinero hay en la caja?</p>
      <p class="hint">Cuenta el dinero que hay ahora en la caja antes de vender. No es de nadie ni cuenta como ingreso: al hacer caja al final del día se descuenta.
        ${last ? `<br>Al cerrar la última jornada se contaron <strong>${formatEuros(last.countedCents)}</strong>.` : ''}</p>
      <div class="amount-box active"><span class="ab-label">Dinero en caja al empezar</span>
        <span class="ab-value"><span id="dayVal">${esc(f.text)}</span>${f.text ? ' €' : '<span class="ph">0,00 €</span>'}</span></div>
      ${renderKeypad()}
      <button id="dayConfirm" class="btn primary big full" data-action="day-open" ${parseEuros(f.text) === null ? 'disabled' : ''}>Empezar día${parseEuros(f.text) !== null ? ' con ' + formatEuros(parseEuros(f.text)) : ''}</button>
      <button class="btn full skip-open" data-action="day-open-skip">Empezar sin contar la caja</button>
      <p class="hint">Si empezáis sin contarla, la caja inicial cuenta como 0 € y al hacer caja al final se comparará solo con lo vendido en efectivo.</p>
    </div>
  </div>`;
}

function openingLabel(d) { return d.openingSkipped ? 'sin contar' : formatEuros(d.openingCents); }
async function openDay(skip = false) {
  const f = state.dayForm || (state.dayForm = { mode: 'open', text: '' });
  const cents = skip ? 0 : parseEuros(f.text);
  if (cents === null) { toast('Indica cuánto dinero hay en la caja (puede ser 0).', 'error'); return; }
  if (currentDay()) { state.dayForm = null; render(); return; }       // ya abierta: no duplicar
  if (f.saving) return;
  f.saving = true;
  const day = { id: 'd-' + uuid(), openedAt: new Date().toISOString(), openingCents: cents, closedAt: null, ...(skip ? { openingSkipped: true } : {}) };
  state.days.push(day);
  try { await saveDays(); state.dayForm = null; toast(skip ? 'Día empezado sin contar la caja.' : `Día empezado con ${formatEuros(cents)} en caja.`); }
  catch (err) { state.days = state.days.filter(d => d !== day); f.saving = false; showError('No se ha podido empezar el día: ' + err.message); }
  render();
}

/** Resumen de una jornada a partir de sus ventas válidas. */
export function daySummary(day, sales, expenses = []) {
  const own = sales.filter(s => s.dayId === day.id);
  const valid = own.filter(s => s.status !== 'void');
  const pays = valid.flatMap(s => paymentsOf(s));
  const cash = pays.filter(p => p.method === 'cash');
  const card = pays.filter(p => p.method === 'card');
  const cashInCents = cash.reduce((a, p) => a + (p.cashGivenCents - p.changeCents), 0);   // lo que se queda en caja
  const sum = (list, f) => list.reduce((a, s) => a + f(s), 0);
  const cashOutCents = expenses.filter(e => e.partnerId === CAJA && e.dayId === day.id && e.status !== 'void').reduce((a, e) => a + e.amountCents, 0);
  return {
    salesCount: valid.filter(s => !s.adjust).length, voidCount: own.filter(s => s.status === 'void' && !s.adjust).length,
    productsCents: sum(valid.filter(s => !s.adjust), s => s.totalCents),
    cashSalesCents: sum(cash, p => p.amountCents), cashTipsCents: sum(cash, p => p.tipCents || 0), cashCount: cash.length,
    cardSalesCents: sum(card, p => p.amountCents), cardCount: card.length,
    cashInCents,
    cashOutCents,
    expectedCashCents: day.openingCents + cashInCents - cashOutCents,
  };
}

async function startCloseDay() {
  const d = currentDay(); if (!d) return;
  if (state.draft.lines.length) {
    state.modal = { title: 'Hay un pedido abierto', html: '<p>Cobra o cancela el pedido en curso antes de finalizar el día.</p>', confirmLabel: 'Entendido', noCancel: true, onConfirm: () => { state.modal = null; render(); } };
    render(); return;
  }
  try {
    const sales = await db.getAllSales();
    state.dayForm = { mode: 'close', text: '', note: '', summary: daySummary(d, sales, state.expenses), saving: false };
  } catch (err) { showError('No se han podido leer las ventas: ' + err.message); return; }
  render();
}

function diffText(diff) {
  if (diff === 0) return '<span class="ok-text">✓ La caja cuadra</span>';
  return diff > 0 ? `<span class="warn-text">Sobran ${formatEuros(diff)}</span>` : `<span class="warn-text">Faltan ${formatEuros(-diff)}</span>`;
}

function renderCloseDay() {
  const d = currentDay(); const f = state.dayForm; const sm = f.summary;
  const counted = parseEuros(f.text);
  return `
  <div class="dayscreen">
    <div class="card">
      <div class="detail-head"><h2>Finalizar día · hacer caja</h2><button class="btn ghost" data-action="day-close-cancel">← Volver</button></div>
      <p class="muted">Jornada abierta ${esc(fullLabel(d.openedAt))}</p>
      <dl class="cash-sum">
        <div><dt>Caja al empezar</dt><dd>${d.openingSkipped ? 'Sin contar (cuenta como 0 €)' : formatEuros(d.openingCents)}</dd></div>
        <div><dt>Ventas en efectivo (${sm.cashCount})</dt><dd>${formatEuros(sm.cashSalesCents)}</dd></div>
        <div><dt>Propinas en efectivo</dt><dd>${formatEuros(sm.cashTipsCents)}</dd></div>
        ${sm.cashOutCents ? `<div><dt>Gastos pagados con la caja</dt><dd>− ${formatEuros(sm.cashOutCents)}</dd></div>` : ''}
        <div class="change"><dt>Debería haber en caja</dt><dd id="expectedCash">${formatEuros(sm.expectedCashCents)}</dd></div>
      </dl>
      <p class="hint">Tarjeta: ${sm.cardCount} ventas · <strong>${formatEuros(sm.cardSalesCents)}</strong>. Compáralo con el cierre del datáfono (no está en la caja).
        ${sm.voidCount ? `<br>${sm.voidCount} venta(s) anulada(s) no cuentan.` : ''}</p>
      <div class="amount-box active"><span class="ab-label">Dinero contado en la caja</span>
        <span class="ab-value"><span id="dayVal">${esc(f.text)}</span>${f.text ? ' €' : '<span class="ph">0,00 €</span>'}</span></div>
      <p class="diff-line" id="dayDiff">${counted === null ? 'Cuenta el dinero y escríbelo.' : diffText(counted - sm.expectedCashCents)}</p>
      ${renderKeypad()}
      <label class="field"><span>Nota (opcional)</span><input id="dayNote" type="text" value="${esc(f.note || '')}" placeholder="Ej.: faltan 2 € de un cambio mal dado"></label>
      <button id="dayConfirm" class="btn primary big full" data-action="day-close-confirm" ${counted === null || f.saving ? 'disabled' : ''}>Cerrar día</button>
    </div>
  </div>`;
}

async function confirmCloseDay() {
  const f = state.dayForm; const d = currentDay();
  if (!f || !d || f.saving) return;                 // evita doble pulsación
  const counted = parseEuros(f.text);
  if (counted === null) { toast('Escribe el dinero contado.', 'error'); return; }
  f.saving = true;
  const btn = document.getElementById('dayConfirm'); if (btn) { btn.disabled = true; btn.textContent = 'Cerrando…'; }
  try {
    const sales = await db.getAllSales();          // recalcula con los datos más recientes
    const sm = daySummary(d, sales, state.expenses);
    Object.assign(d, { closedAt: new Date().toISOString(), countedCents: counted, expectedCents: sm.expectedCashCents,
      diffCents: counted - sm.expectedCashCents, note: (f.note || '').trim(), summary: sm });
    await saveDays();
    state.dayForm = { mode: 'closed', day: d };
  } catch (err) {
    Object.assign(d, { closedAt: null });
    f.saving = false;
    showError('No se ha podido cerrar el día: ' + err.message);
  }
  render();
}

function renderClosedResult() {
  const d = state.dayForm.day;
  return `
  <div class="dayscreen">
    <div class="card center">
      <div class="ok-icon">✓</div>
      <h2>Día cerrado</h2>
      <p class="diff-big">${diffText(d.diffCents)}</p>
      <dl class="cash-sum">
        <div><dt>Debería haber</dt><dd>${formatEuros(d.expectedCents)}</dd></div>
        <div><dt>Contado</dt><dd>${formatEuros(d.countedCents)}</dd></div>
        <div><dt>Ventas válidas</dt><dd>${d.summary.salesCount} · ${formatEuros(d.summary.productsCents)}</dd></div>
        <div><dt>Tarjeta (comparar con datáfono)</dt><dd>${formatEuros(d.summary.cardSalesCents)}</dd></div>
      </dl>
      ${d.note ? `<p class="muted">Nota: ${esc(d.note)}</p>` : ''}
      <button class="btn primary big full" data-action="day-closed-ok">Aceptar</button>
      ${locked() ? '' : `<button class="btn full" data-action="day-edit-start" data-id="${d.id}">✏️ Editar este cierre</button>`}
    </div>
  </div>`;
}

/** Editar un cierre ya hecho: dinero contado, nota y (opcional) recalcular lo esperado. Se guarda el valor anterior. */
function startEditDay(id) {
  const d = state.days.find(x => x.id === id); if (!d) return;
  if (d.closedAt && state.draft.lines.length) { toast('Cobra o cancela el pedido en curso antes de editar un cierre.', 'error'); return; }
  state.dayForm = { mode: 'edit', dayId: d.id, text: null, cardText: null, openText: d.openingSkipped ? '' : euText(d.openingCents),
    field: d.closedAt ? 'cash' : 'opening', note: d.note || '', saving: false };
  render();
  if (!state.salesLoaded) loadSales().then(() => { if (state.dayForm && state.dayForm.mode === 'edit') render(); });
}
const euText = c => (c / 100).toFixed(2).replace('.', ',').replace(/,00$/, '');
/** Totales de efectivo y tarjeta de una jornada: según las ventas y como están ahora (con ajustes). */
function dayMoney(d) {
  const real = daySummary(d, state.sales.filter(x => !x.adjust), state.expenses);
  const adj = m => { const a = state.sales.find(x => x.id === adjId(d.id, m) && x.status !== 'void'); return a ? a.totalCents : 0; };
  return { real, cashSales: real.cashSalesCents, cardSales: real.cardSalesCents, cashNow: real.cashSalesCents + adj('cash'), cardNow: real.cardSalesCents + adj('card') };
}
function renderEditDay() {
  const f = state.dayForm; const d = state.days.find(x => x.id === f.dayId);
  if (!d) return '';
  if (!state.salesLoaded) return '<div class="loading">Cargando…</div>';
  const opening = f.openText ? parseEuros(f.openText) : 0;
  const openBox = `
      <h3 class="edit-sub">🪙 Caja al empezar el día</h3>
      <button class="amount-box ${f.field === 'opening' ? 'active' : ''}" data-action="day-edit-field" data-f="opening"><span class="ab-label">Dinero con el que se empezó</span>
        <span class="ab-value">${f.openText ? esc(f.openText) + ' €' : '<span class="ph">0,00 € (sin contar)</span>'}</span></button>`;
  if (!d.closedAt) return `
  <div class="dayscreen">
    <div class="card">
      <div class="detail-head"><h2>Caja inicial</h2><button class="btn ghost" data-action="day-edit-cancel">← Volver</button></div>
      <p class="muted">Jornada abierta desde ${esc(fullLabel(d.openedAt))}</p>
      ${openBox}
      ${renderKeypad()}
      <p class="hint">Cuando finalices el día podrás editar también el efectivo y la tarjeta.</p>
      <button id="dayConfirm" class="btn primary big full" data-action="day-edit-save" ${opening === null || f.saving ? 'disabled' : ''}>Guardar</button>
    </div>
  </div>`;
  const mo = dayMoney(d);
  if (f.text === null) f.text = euText(mo.cashNow);
  if (f.cardText === null) f.cardText = euText(mo.cardNow);
  const cash = parseEuros(f.text), card = parseEuros(f.cardText);
  const vs = (v, base) => v === null ? '' : v === base ? '<span class="ok-text">✓ Igual que las ventas</span>'
    : `<span class="warn-text">${v > base ? '+' : '−'}${formatEuros(Math.abs(v - base))} respecto a las ventas</span>`;
  const inBox = cash === null || opening === null ? null : opening + cash + mo.real.cashTipsCents - mo.real.cashOutCents;
  return `
  <div class="dayscreen">
    <div class="card">
      <div class="detail-head"><h2>Editar efectivo y tarjeta</h2><button class="btn ghost" data-action="day-edit-cancel">← Volver</button></div>
      <p class="muted">Jornada ${esc(dayLabel(dayKey(d.openedAt)))} · ${timeLabel(d.openedAt)}–${timeLabel(d.closedAt)}</p>
      <p class="hint">Lo que escribas aquí es lo que saldrá en el historial, los datos y el Excel de este día.</p>
      ${openBox}
      <h3 class="edit-sub">💶 Cobrado en efectivo</h3>
      <button class="amount-box ${f.field !== 'card' ? 'active' : ''}" data-action="day-edit-field" data-f="cash"><span class="ab-label">Efectivo de este día (sin la caja inicial)</span>
        <span class="ab-value"><span id="dayVal">${esc(f.text)}</span>${f.text ? ' €' : '<span class="ph">0,00 €</span>'}</span></button>
      <p class="diff-line">Según las ventas: ${formatEuros(mo.cashSales)} · ${vs(cash, mo.cashSales)}</p>
      <button class="btn small" data-action="day-add-expense" data-id="${d.id}">+ Apuntar un gasto pagado con esta caja</button>
      ${inBox !== null ? `<p class="hint">Con la caja inicial (${formatEuros(opening)})${mo.real.cashOutCents ? ` y los gastos pagados de la caja (−${formatEuros(mo.real.cashOutCents)})` : ''}, en la caja tendría que haber <strong>${formatEuros(inBox)}</strong>.</p>` : ''}
      <h3 class="edit-sub">💳 Cobrado con tarjeta</h3>
      <button class="amount-box ${f.field === 'card' ? 'active' : ''}" data-action="day-edit-field" data-f="card"><span class="ab-label">Tarjeta de este día (lo que dice el datáfono)</span>
        <span class="ab-value">${f.cardText ? esc(f.cardText) + ' €' : '<span class="ph">0,00 €</span>'}</span></button>
      <p class="diff-line">Según las ventas: ${formatEuros(mo.cardSales)} · ${vs(card, mo.cardSales)}</p>
      ${renderKeypad()}
      <label class="field"><span>Nota (opcional)</span><input id="dayNote" type="text" value="${esc(f.note || '')}" placeholder="Ej.: sobraban 20 € de una propina"></label>
      <button id="dayConfirm" class="btn primary big full" data-action="day-edit-save" ${cash === null || card === null || opening === null || f.saving ? 'disabled' : ''}>Guardar cambios</button>
    </div>
  </div>`;
}

/** Ajustes de cierre: ventas especiales (sin productos) que llevan la diferencia de efectivo o tarjeta,
 *  para que lo contado de verdad cuadre en el historial, los datos y el Excel. */
const adjId = (dayId, m) => `ajuste-${dayId}-${m}`;
async function setAdjustment(d, method, cents) {
  const id = adjId(d.id, method);
  const cur = state.sales.find(x => x.id === id);
  const fields = { status: 'valid', voidedAt: null, voidReason: null, method, totalCents: cents, tipCents: 0,
    items: [{ productId: 'ajuste', name: method === 'cash' ? 'Ajuste de cierre (efectivo)' : 'Ajuste de cierre (tarjeta)', qty: 1, unitPriceCents: cents, lineTotalCents: cents, unitCostCents: 0 }],
    cashGivenCents: method === 'cash' ? cents : null, changeCents: method === 'cash' ? 0 : null, payments: null, updatedAt: new Date().toISOString() };
  if (cur) {
    if (!cents && cur.status === 'void') return;
    const patch = cents ? fields : { status: 'void', voidedAt: new Date().toISOString(), voidReason: 'Ajuste quitado' };
    const u = await db.patchSale(id, () => patch);
    const i = state.sales.findIndex(x => x.id === id); if (i >= 0) state.sales[i] = u && u.id ? u : { ...cur, ...patch };
    return;
  }
  if (!cents) return;
  const sale = { id, adjust: true, dayId: d.id, createdAt: d.closedAt || new Date().toISOString(), by: currentProfile() ? currentProfile().name : null, ...fields };
  await db.saveSaleAndClearDraft(sale, JSON.parse(JSON.stringify(state.draft)));
  state.sales.push(sale);
}
async function saveEditDay() {
  const f = state.dayForm; if (!f || f.mode !== 'edit' || f.saving) return;
  const d = state.days.find(x => x.id === f.dayId); if (!d) return;
  const opening = f.openText ? parseEuros(f.openText) : 0;
  if (opening === null) { toast('Revisa la caja inicial.', 'error'); return; }
  if (!d.closedAt) {
    const prev = { openingCents: d.openingCents, openingSkipped: d.openingSkipped };
    Object.assign(d, { openingCents: opening, openingSkipped: !f.openText, openingEditedAt: new Date().toISOString() });
    try { await saveDays(); state.dayForm = null; toast(`Caja inicial: ${formatEuros(opening)}.`); }
    catch (err) { Object.assign(d, prev); showError('No se ha podido guardar: ' + err.message); }
    render(); return;
  }
  const cash = parseEuros(f.text), card = parseEuros(f.cardText);
  if (cash === null || card === null) { toast('Escribe el efectivo y la tarjeta.', 'error'); return; }
  f.note = (document.getElementById('dayNote')?.value ?? f.note) || '';
  f.saving = true;
  const btn = document.getElementById('dayConfirm'); if (btn) { btn.disabled = true; btn.textContent = 'Guardando…'; }
  const before = { ...d };
  try {
    state.sales = await db.getAllSales(); state.salesLoaded = true;   // datos frescos antes de tocar los ajustes
    Object.assign(d, { openingCents: opening, openingSkipped: !f.openText });
    const base = daySummary(d, state.sales.filter(x => !x.adjust), state.expenses);   // lo que dicen las ventas
    const cashAdj = cash - base.cashSalesCents, cardAdj = card - base.cardSalesCents;
    await setAdjustment(d, 'cash', cashAdj);
    await setAdjustment(d, 'card', cardAdj);
    const sm = daySummary(d, state.sales, state.expenses);
    const entry = { at: new Date().toISOString(), countedCents: d.countedCents, expectedCents: d.expectedCents, diffCents: d.diffCents, note: d.note || '', cashAdjCents: d.cashAdjCents || 0, cardAdjCents: d.cardAdjCents || 0 };
    Object.assign(d, { countedCents: sm.expectedCashCents, expectedCents: sm.expectedCashCents, diffCents: 0, note: f.note.trim(), summary: sm,
      cardCountedCents: card, cardDiffCents: 0, cashAdjCents: cashAdj, cardAdjCents: cardAdj,
      editedAt: entry.at, history: [...(d.history || []), entry] });
    await saveDays();
    state.dayForm = null;
    toast(`Guardado: efectivo ${formatEuros(cash)} · tarjeta ${formatEuros(card)}.`);
  } catch (err) {
    Object.assign(d, before);
    f.saving = false;
    showError('No se ha podido guardar: ' + err.message);
  }
  render();
}
/** Desde el historial: abre el cierre de la jornada de ese día. */
function editDayFromHistory(dateKey) {
  if (locked()) return;
  const ds = state.days.filter(d => dayKey(d.openedAt) === dateKey || state.sales.some(x => x.dayId === d.id && dayKey(x.createdAt) === dateKey));
  const closed = ds.filter(d => d.closedAt).sort((a, b) => b.closedAt.localeCompare(a.closedAt))[0];
  if (closed) { startEditDay(closed.id); return; }
  const op = ds.find(d => !d.closedAt); if (op) { startEditDay(op.id); return; }
  toast('No hay ningún cierre de caja para este día.');
}

function renderDaysHistory() {
  const closed = state.days.filter(d => d.closedAt).sort((a, b) => b.closedAt.localeCompare(a.closedAt));
  const open = currentDay();
  if (!closed.length && !open) return '';
  return `
  <section class="day">
    <h3 class="day-head">Cierres de caja</h3>
    <ul class="sales">
      ${open ? `<li class="close-row open ${locked() ? '' : 'clickable'}" ${locked() ? '' : `data-action="day-edit-start" data-id="${open.id}" role="button" tabindex="0"`}><span><strong>Jornada abierta</strong> desde ${esc(fullLabel(open.openedAt))}</span><span>Caja inicial ${openingLabel(open)}${locked() ? '' : ' · <span class="link">✏️ Editar</span>'}</span></li>` : ''}
      ${closed.map(d => `
      <li class="close-row ${locked() ? '' : 'clickable'}" ${locked() ? '' : `data-action="day-edit-start" data-id="${d.id}" role="button" tabindex="0"`}>
        <span><strong>${esc(dayLabel(dayKey(d.openedAt)))}</strong> · ${timeLabel(d.openedAt)}–${timeLabel(d.closedAt)}</span>
        <span>💶 Efectivo <strong>${formatEuros(d.summary ? d.summary.cashSalesCents : 0)}</strong> · 💳 Tarjeta <strong>${formatEuros(d.summary ? d.summary.cardSalesCents : 0)}</strong> · en caja ${formatEuros(d.countedCents)}</span>
        ${d.cashAdjCents || d.cardAdjCents ? `<span class="e-edited">Ajustado a mano:${d.cashAdjCents ? ` efectivo ${d.cashAdjCents > 0 ? '+' : '−'}${formatEuros(Math.abs(d.cashAdjCents))}` : ''}${d.cardAdjCents ? ` · tarjeta ${d.cardAdjCents > 0 ? '+' : '−'}${formatEuros(Math.abs(d.cardAdjCents))}` : ''}</span>` : `<span>Inicial ${openingLabel(d)} · esperado ${formatEuros(d.expectedCents)} · ${diffText(d.diffCents)}${d.note ? ` · ${esc(d.note)}` : ''}</span>`}
        <span hidden>💳 Tarjeta: app ${formatEuros(d.summary ? d.summary.cardSalesCents : 0)}${d.cardCountedCents !== null && d.cardCountedCents !== undefined ? ` · datáfono ${formatEuros(d.cardCountedCents)} · ${d.cardDiffCents === 0 ? '<span class="ok-text">✓ cuadra</span>' : `<span class="warn-text">${d.cardDiffCents > 0 ? 'sobran' : 'faltan'} ${formatEuros(Math.abs(d.cardDiffCents))}</span>`}` : ''}</span>
        ${d.editedAt ? `<span class="e-edited">Editado ${esc(dayLabel(dayKey(d.editedAt)))} · ${timeLabel(d.editedAt)}${d.history && d.history.length ? ` · antes: contado ${formatEuros(d.history[d.history.length - 1].countedCents)}` : ''}</span>` : ''}
        ${locked() ? '' : '<span class="e-acts"><span class="link e-edit">✏️ Editar</span></span>'}
      </li>`).join('')}
    </ul>
    <p class="hint">Toca un cierre para cambiar el efectivo que hay en la caja y lo cobrado con tarjeta. Se guarda en el historial, los datos y el Excel.</p>
  </section>`;
}

// ---------- Gastos de los socios ----------
function newExpenseForm() {
  const me = state.partners.some(p => p.id === state.me) ? state.me : null;
  return { partnerId: me, text: '', concept: '', saving: false };
}
/** Quién paga un gasto: un socio, la caja, o nadie todavía (pendiente). */
function payerOf(id) {
  if (id === CAJA) return { id: CAJA, name: 'Caja' };
  if (id === PEND) return { id: PEND, name: 'Pendiente' };
  return state.partners.find(p => p.id === id);
}
function expenseFormValid() {
  const f = state.expenseForm;
  if (!f) return false;
  const c = parseEuros(f.text);
  return !!f.partnerId && (f.partnerId === CAJA || f.partnerId === PEND || state.partners.some(p => p.id === f.partnerId)) && c !== null && c > 0 && f.concept.trim().length > 0;
}
async function saveExpense() {
  const f = state.expenseForm;
  if (!f || f.saving) return;                          // evita doble pulsación
  if (!expenseFormValid()) { toast('Indica quién ha pagado (o si está pendiente), el importe y de qué es el gasto.', 'error'); return; }
  f.saving = true;
  const btn = document.getElementById('expSave'); if (btn) { btn.disabled = true; btn.textContent = 'Guardando…'; }
  const partner = payerOf(f.partnerId);
  const exp = { id: 'g-' + uuid(), partnerId: partner.id, partnerName: partner.name, amountCents: parseEuros(f.text),
    concept: f.concept.trim(), createdAt: new Date().toISOString(), status: 'valid', voidedAt: null, voidReason: '',
    dayId: partner.id === CAJA ? (expenseDayId(f) || null) : null };
  state.expenses.push(exp);
  try {
    await db.kvSet('expenses', state.expenses);
    await refreshClosedDay(exp.dayId);
    if (partner.id !== CAJA) { state.me = partner.id; db.kvSet('me', state.me).catch(() => {}); }
    state.expenseForm = { partnerId: partner.id === CAJA ? (state.me || null) : partner.id, text: '', concept: '', saving: false };
    toast(partner.id === CAJA
      ? `Gasto de caja guardado: ${formatEuros(exp.amountCents)} · ${exp.concept}${exp.dayId ? (state.days.find(d => d.id === exp.dayId)?.closedAt ? ' · cierre de esa jornada actualizado' : ' (se descontará al hacer caja)') : ''}`
      : `Gasto guardado: ${partner.name} · ${formatEuros(exp.amountCents)} · ${exp.concept}`);
  } catch (err) {
    state.expenses = state.expenses.filter(x => x !== exp);
    f.saving = false;
    showError('NO se ha guardado el gasto: ' + err.message);
  }
  render();
}
/** Jornada a la que va un gasto pagado con la caja: la abierta por defecto, o una ya cerrada. */
function expenseDayId(f) {
  if (f.dayId && state.days.some(d => d.id === f.dayId)) return f.dayId;
  return currentDay()?.id || null;
}
function renderExpenseDayPick(f) {
  const ds = [...state.days].sort((a, b) => b.openedAt.localeCompare(a.openedAt));
  const sel = expenseDayId(f);
  if (!ds.length) return '<p class="notice caja-notice">No hay ninguna jornada: este gasto resta del beneficio, pero no se descontará de ningún cierre de caja.</p>';
  const d = ds.find(x => x.id === sel);
  return `<p class="sub">¿De qué caja ha salido?</p>
      <div class="who day-pick">${ds.map(x => `<button class="who-btn ${x.id === sel ? 'sel' : ''}" data-action="exp-day" data-id="${x.id}">${esc(dayLabel(dayKey(x.openedAt)).split(',')[0])} ${new Date(x.openedAt).getDate()}${x.closedAt ? ' · cerrada' : ' · abierta'}</button>`).join('')}</div>
      <p class="notice caja-notice">${!d ? 'No hay ninguna jornada abierta: si el dinero salió de la caja de un día ya cerrado, elige ese día; si no, solo restará del beneficio.' : d.closedAt ? 'Jornada ya cerrada: al guardar se recalcula su cierre de caja (lo que debería haber) y se descuenta del beneficio.' : 'Pagado con dinero de la caja: se descontará de lo que debería haber al finalizar el día.'}</p>`;
}
/** Tras añadir o cambiar un gasto de caja de una jornada cerrada, recalcula su cierre. */
async function refreshClosedDay(dayId) {
  const d = dayId && state.days.find(x => x.id === dayId && x.closedAt); if (!d) return;
  if (!state.salesLoaded) { state.sales = await db.getAllSales(); state.salesLoaded = true; }
  const sm = daySummary(d, state.sales, state.expenses);
  const adjusted = d.cashAdjCents !== undefined;                 // editado a mano: el efectivo ya está fijado
  Object.assign(d, { summary: sm, expectedCents: sm.expectedCashCents,
    countedCents: adjusted ? sm.expectedCashCents : d.countedCents,
    diffCents: (adjusted ? sm.expectedCashCents : d.countedCents) - sm.expectedCashCents });
  await saveDays();
}
function askVoidExpense(id) {
  const e = state.expenses.find(x => x.id === id);
  if (!e || e.status === 'void') { toast('Este gasto ya está anulado.'); return; }
  state.modal = {
    title: '¿Anular este gasto?', danger: true, confirmLabel: 'Sí, anular',
    html: `<p><strong>${formatEuros(e.amountCents)}</strong> · ${esc(e.concept)} · pagado por ${esc(partnerName(e))}</p>
      <p class="hint">Se conserva marcado como anulado y deja de contar en el reparto.</p>`,
    onConfirm: async () => {
      if (state.voiding) return; state.voiding = true;
      const cur = state.expenses.find(x => x.id === id);
      if (cur && cur.status !== 'void') {
        const prev = { ...cur };
        Object.assign(cur, { status: 'void', voidedAt: new Date().toISOString() });
        try { await db.kvSet('expenses', state.expenses); await refreshClosedDay(cur.dayId); toast('Gasto anulado.'); }
        catch (err) { Object.assign(cur, prev); showError('No se ha podido anular: ' + err.message); }
      }
      state.voiding = false; state.modal = null; render();
    },
  };
  render();
}
const partnerName = e => e.partnerId === PEND ? '⏳ Pendiente de pago' : e.partnerId === CAJA ? '💰 Caja' : (state.partners.find(p => p.id === e.partnerId)?.name || `${e.partnerName} (ya no es socio)`);

function renderExpenses() {
  if (!state.expenseForm) state.expenseForm = newExpenseForm();
  const f = state.expenseForm;
  const valid = expenseFormValid();
  const list = [...state.expenses].sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  const active = list.filter(e => e.status !== 'void');
  const totalExp = active.reduce((a, e) => a + e.amountCents, 0);
  return `
  <div class="expenses">
    <section class="card">
      <h2>Apuntar un gasto</h2>
      <p class="hint">Si lo ha pagado un socio de su bolsillo, se le devuelve en el reparto. Si se ha pagado con dinero de la caja, no se devuelve a nadie y se descuenta al hacer caja.</p>
      <p class="sub">¿Está pagado? ¿Quién lo ha pagado?</p>
      <div class="who">${state.partners.map(p => `<button class="who-btn ${f.partnerId === p.id ? 'sel' : ''}" data-action="exp-who" data-id="${p.id}">${esc(p.name)}</button>`).join('')}
        <button class="who-btn caja ${f.partnerId === CAJA ? 'sel' : ''}" data-action="exp-who" data-id="${CAJA}">💰 Caja</button>
        <button class="who-btn pend ${f.partnerId === PEND ? 'sel' : ''}" data-action="exp-who" data-id="${PEND}">⏳ Pendiente de pago</button></div>
      ${f.partnerId === PEND ? '<p class="notice caja-notice">Todavía no se ha pagado. Cuenta como gasto y en el reparto se aparta ese dinero para pagarlo. Cuando se pague, toca «Marcar como pagado» en la lista y elige quién lo pagó.</p>' : ''}
      ${f.partnerId === CAJA ? renderExpenseDayPick(f) : ''}
      <div class="amount-box active"><span class="ab-label">Importe</span>
        <span class="ab-value"><span id="expVal">${esc(f.text)}</span>${f.text ? ' €' : '<span class="ph">0,00 €</span>'}</span></div>
      ${renderKeypad()}
      <label class="field"><span>¿De qué es?</span><input id="expConcept" type="text" value="${esc(f.concept)}" placeholder="Ej.: hielo y vasos, alquiler del puesto…" maxlength="120"></label>
      <button id="expSave" class="btn primary big full" data-action="exp-save" ${valid && !f.saving ? '' : 'disabled'}>Guardar gasto</button>
    </section>
    <section class="card">
      <h2>Gastos apuntados</h2>
      ${active.some(e => e.partnerId === PEND) ? `<p class="pend-total">⏳ Pendiente de pagar: <strong>${formatEuros(active.filter(e => e.partnerId === PEND).reduce((a, e) => a + e.amountCents, 0))}</strong> (${active.filter(e => e.partnerId === PEND).length})</p>` : ''}
      <p class="sub">Total: <strong>${formatEuros(totalExp)}</strong> · ${[...state.partners, { id: CAJA, name: '💰 Caja' }, { id: PEND, name: '⏳ Pendiente' }].map(p => `${esc(p.name)} ${formatEuros(active.filter(e => e.partnerId === p.id).reduce((a, e) => a + e.amountCents, 0))}`).join(' · ')}</p>
      ${list.length ? `<ul class="sales">${list.map(e => `
        <li class="exp-row ${e.status === 'void' ? 'is-void' : ''}">
          <span class="e-main"><strong>${esc(partnerName(e))}</strong> · ${esc(e.concept)}</span>
          <span class="e-amt">${formatEuros(e.amountCents)}</span>
          <span class="e-date">${esc(dayLabel(dayKey(e.createdAt)))} · ${timeLabel(e.createdAt)}</span>
          ${e.status !== 'void' && e.partnerId === PEND ? '<span class="tag pend">PENDIENTE</span>' : ''}
          ${e.status === 'void' ? '<span class="tag void">ANULADO</span>' : `<span class="e-acts">${e.partnerId === PEND ? `<button class="link e-paid" data-action="exp-mark-paid" data-id="${e.id}">✓ Marcar como pagado</button>` : ''}<button class="link e-edit" data-action="exp-edit" data-id="${e.id}">Editar</button><button class="link e-void" data-action="exp-void" data-id="${e.id}">Anular</button></span>`}
          ${e.editedAt ? `<span class="e-edited">Editado ${esc(dayLabel(dayKey(e.editedAt)))} · ${timeLabel(e.editedAt)}${e.history && e.history.length ? ` · antes: ${esc(e.history[e.history.length - 1].prevLabel)}` : ''}</span>` : ''}
        </li>`).join('')}</ul>` : '<p class="empty">Todavía no hay gastos.</p>'}
    </section>
    ${renderSettlement()}
  </div>`;
}

function renderPartnerDetail() {
  const p = state.partnerDetail === CAJA ? { id: CAJA, name: 'la caja' } : state.partners.find(x => x.id === state.partnerDetail);
  if (!p) { state.partnerDetail = null; return ''; }
  const list = state.expenses.filter(e => e.partnerId === p.id).sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  const active = list.filter(e => e.status !== 'void');
  const total = active.reduce((a, e) => a + e.amountCents, 0);
  return `
  <div class="overlay">
    <div class="detail" role="dialog" aria-label="Gastos de ${esc(p.name)}">
      <div class="detail-head"><h2>Gastos de ${esc(p.name)}</h2><button class="btn ghost" data-action="partner-detail-close">Cerrar ✕</button></div>
      <p class="sub">${active.length} gasto(s) válidos · total <strong>${formatEuros(total)}</strong> ${p.id === CAJA ? '(no se devuelve a nadie; resta del beneficio)' : '(se le devuelve en el reparto)'}</p>
      ${list.length ? `<ul class="sales">${list.map(e => `
        <li class="exp-row ${e.status === 'void' ? 'is-void' : ''}">
          <span class="e-main">${esc(e.concept)}</span>
          <span class="e-amt">${formatEuros(e.amountCents)}</span>
          <span class="e-date">${esc(dayLabel(dayKey(e.createdAt)))} · ${timeLabel(e.createdAt)}</span>
          ${e.status === 'void' ? '<span class="tag void">ANULADO</span>' : `<span class="e-acts"><button class="link e-edit" data-action="exp-edit" data-id="${e.id}">Editar</button><button class="link e-void" data-action="exp-void" data-id="${e.id}">Anular</button></span>`}
          ${e.editedAt ? `<span class="e-edited">Editado ${esc(dayLabel(dayKey(e.editedAt)))} · ${timeLabel(e.editedAt)}${e.history && e.history.length ? ` · antes: ${esc(e.history[e.history.length - 1].prevLabel)}` : ''}</span>` : ''}
        </li>`).join('')}</ul>` : '<p class="empty">Este socio no ha apuntado ningún gasto.</p>'}
    </div>
  </div>`;
}

// ---------- Editar un gasto ----------
function dayAt(iso) {
  return state.days.find(d => d.openedAt <= iso && (!d.closedAt || iso <= d.closedAt)) || null;
}
function startEditExpense(id) {
  const e = state.expenses.find(x => x.id === id);
  if (!e || e.status === 'void') { toast('Este gasto está anulado: no se puede editar.'); return; }
  state.expenseEdit = { id, partnerId: e.partnerId, text: centsToInput(e.amountCents), concept: e.concept, saving: false };
  render();
}
function editValid() {
  const f = state.expenseEdit; if (!f) return false;
  const c = parseEuros(f.text);
  return (f.partnerId === CAJA || f.partnerId === PEND || state.partners.some(p => p.id === f.partnerId)) && c !== null && c > 0 && f.concept.trim().length > 0;
}
function expenseLabel(partnerId, amountCents, concept) {
  const who = partnerId === PEND ? 'Pendiente de pago' : partnerId === CAJA ? 'Caja' : (state.partners.find(p => p.id === partnerId)?.name || 'socio eliminado');
  return `${who} · ${formatEuros(amountCents)} · ${concept}`;
}
function renderExpenseEdit() {
  const f = state.expenseEdit;
  const e = state.expenses.find(x => x.id === f.id);
  if (!e) { state.expenseEdit = null; return ''; }
  const changed = f.partnerId !== e.partnerId || parseEuros(f.text) !== e.amountCents || f.concept.trim() !== e.concept;
  const d = f.partnerId === CAJA ? (e.dayId ? state.days.find(x => x.id === e.dayId) : dayAt(e.createdAt)) : null;
  return `
  <div class="overlay edit-layer">
    <div class="detail" role="dialog" aria-label="Editar gasto">
      <div class="detail-head"><h2>${f.markPaid ? 'Marcar como pagado' : 'Editar gasto'}</h2><button class="btn ghost" data-action="exp-edit-cancel">Cancelar</button></div>
      <p class="muted">Apuntado ${esc(dayLabel(dayKey(e.createdAt)))} · ${timeLabel(e.createdAt)}. Ahora: ${esc(expenseLabel(e.partnerId, e.amountCents, e.concept))}</p>
      <p class="sub">${f.markPaid ? '¿Quién lo ha pagado?' : '¿Está pagado? ¿Quién lo ha pagado?'}</p>
      <div class="who">${state.partners.map(p => `<button class="who-btn ${f.partnerId === p.id ? 'sel' : ''}" data-action="exp-edit-who" data-id="${p.id}">${esc(p.name)}</button>`).join('')}
        <button class="who-btn caja ${f.partnerId === CAJA ? 'sel' : ''}" data-action="exp-edit-who" data-id="${CAJA}">💰 Caja</button>
        ${f.markPaid ? '' : `<button class="who-btn pend ${f.partnerId === PEND ? 'sel' : ''}" data-action="exp-edit-who" data-id="${PEND}">⏳ Pendiente de pago</button>`}</div>
      ${f.partnerId === CAJA && e.partnerId === PEND ? '<p class="notice">Se descontará de la caja de la jornada abierta (si no hay ninguna abierta, solo del reparto).</p>' : ''}
      ${d && d.closedAt ? '<p class="notice">Este gasto es de una jornada ya cerrada: al guardar se recalcula su cierre de caja.</p>' : ''}
      <div class="amount-box active"><span class="ab-label">Importe</span>
        <span class="ab-value"><span id="editVal">${esc(f.text)}</span>${f.text ? ' €' : '<span class="ph">0,00 €</span>'}</span></div>
      ${renderKeypad()}
      <label class="field"><span>¿De qué es?</span><input id="editConcept" type="text" value="${esc(f.concept)}" maxlength="120"></label>
      <button id="editSave" class="btn primary big full" data-action="exp-edit-save" ${editValid() && changed && !f.saving ? '' : 'disabled'}>${changed ? 'Guardar cambios' : 'Sin cambios'}</button>
    </div>
  </div>`;
}
async function saveEditExpense() {
  const f = state.expenseEdit;
  if (!f || f.saving) return;                       // evita doble pulsación
  if (!editValid()) { toast('Indica quién ha pagado (o si está pendiente), el importe y de qué es el gasto.', 'error'); return; }
  const e = state.expenses.find(x => x.id === f.id);
  if (!e || e.status === 'void') { state.expenseEdit = null; render(); return; }
  const amount = parseEuros(f.text), concept = f.concept.trim();
  if (f.partnerId === e.partnerId && amount === e.amountCents && concept === e.concept) { state.expenseEdit = null; render(); return; }
  f.saving = true;
  const prev = { ...e, history: [...(e.history || [])] };
  const now = new Date().toISOString();
  const entry = { at: now, prev: { partnerId: e.partnerId, amountCents: e.amountCents, concept: e.concept }, prevLabel: expenseLabel(e.partnerId, e.amountCents, e.concept) };
  const partner = payerOf(f.partnerId);
  const wasPending = e.partnerId === PEND;
  Object.assign(e, {
    partnerId: partner.id, partnerName: partner.name, amountCents: amount, concept, editedAt: now, updatedAt: now,
    history: [...(e.history || []), entry],
    dayId: partner.id === CAJA ? (wasPending ? (currentDay()?.id || null) : (e.dayId || dayAt(e.createdAt)?.id || null)) : partner.id === PEND ? null : e.dayId || null,
    ...(wasPending && partner.id !== PEND ? { paidAt: now } : {}),
  });
  try {
    await db.kvSet('expenses', state.expenses);
    await refreshClosedDay(e.dayId);
    state.expenseEdit = null;
    toast(f.markPaid ? `Marcado como pagado (${partner.id === CAJA ? 'con la caja' : partner.name}).` : 'Gasto actualizado.');
  } catch (err) {
    Object.assign(e, prev);
    f.saving = false;
    showError('NO se ha guardado el cambio: ' + err.message);
  }
  render();
}

/** Para cuadrar el dinero contado con el reparto: separa efectivo y tarjeta, avisa de cajas iniciales y de ventas de días raros. */
function renderMoneyCheck(r) {
  const valid = state.sales.filter(s => s.status !== 'void');
  const pays = valid.flatMap(s => paymentsOf(s));
  const sumM = (m, f) => pays.filter(p => p.method === m).reduce((a, p) => a + f(p), 0);
  const cashSales = sumM('cash', p => p.amountCents), cashTips = sumM('cash', p => p.tipCents || 0);
  const cardSales = sumM('card', p => p.amountCents), cardTips = sumM('card', p => p.tipCents || 0);
  const cashShould = cashSales + cashTips - r.cashBoxCents;
  const cardShould = cardSales + cardTips;
  const daysSorted = [...state.days].sort((a, b) => a.openedAt.localeCompare(b.openedAt));
  const lastDay = daysSorted[daysSorted.length - 1];
  const lastOpening = lastDay && !lastDay.openingSkipped ? lastDay.openingCents : 0;
  // Ventas por fecha, para descubrir días de prueba o ventas sueltas
  const byDate = new Map();
  for (const s of valid) {
    const k = dayKey(s.createdAt);
    const g = byDate.get(k) || { k, n: 0, cash: 0, card: 0, noDay: 0 };
    for (const p of paymentsOf(s)) { if (p.method === 'cash') g.cash += p.amountCents + (p.tipCents || 0); else g.card += p.amountCents + (p.tipCents || 0); }
    if (!s.adjust) g.n += 1;
    if (!s.dayId || !state.days.some(d => d.id === s.dayId)) g.noDay += 1;
    byDate.set(k, g);
  }
  const dates = [...byDate.values()].sort((a, b) => a.k.localeCompare(b.k));
  const noDay = dates.reduce((a, g) => a + g.noDay, 0);
  const small = dates.filter(g => g.n > 0 && g.n < 15);
  return `
    <div class="money-check">
      <h3>¿Cómo cuadrar el dinero contado con el reparto?</h3>
      <p class="hint">El reparto (${formatEuros(r.totalToShare)}) es la suma de dos sitios distintos:</p>
      <dl class="cash-sum">
        <div><dt>💶 Efectivo que debería haber (sin cajas iniciales)</dt><dd>${formatEuros(cashShould)}</dd></div>
        <div class="sub-row"><dt>ventas en efectivo ${formatEuros(cashSales)}${cashTips ? ` + propinas ${formatEuros(cashTips)}` : ''}${r.cashBoxCents ? ` − gastos pagados con la caja ${formatEuros(r.cashBoxCents)}` : ''}</dt><dd></dd></div>
        <div><dt>💳 Tarjeta (en el datáfono / banco)</dt><dd>${formatEuros(cardShould)}</dd></div>
        ${r.pendingCents ? `<div><dt>⏳ Hay que guardar para pagos pendientes</dt><dd>− ${formatEuros(r.pendingCents)}</dd></div>` : ''}
        <div class="change"><dt>Total = reparto</dt><dd>${formatEuros(cashShould + cardShould - r.pendingCents)}</dd></div>
      </dl>
      <ul class="check-list">
        <li><strong>La tarjeta no está en la caja.</strong> Al contar billetes y monedas compara con ${formatEuros(cashShould)}, no con ${formatEuros(r.totalToShare)}. Los ${formatEuros(cardShould)} de tarjeta los ingresa SumUp en el banco, quitando su comisión (por eso llega algo menos).</li>
        ${lastOpening ? `<li><strong>Caja inicial:</strong> si en lo contado está el cambio con el que se empezó (el último día, ${formatEuros(lastOpening)}), réstalo: ese dinero no es de la feria.</li>` : ''}
        ${r.partnerExpensesCents ? `<li><strong>Gastos pagados por los socios</strong> (${formatEuros(r.partnerExpensesCents)}): ese dinero no salió de la caja; en el reparto se les devuelve a ellos.</li>` : ''}
        ${noDay ? `<li class="warn-text">Hay ${noDay} venta(s) que no son de ninguna jornada. Pueden ser pruebas: míralas en el Historial.</li>` : ''}
        ${small.length ? `<li class="warn-text">Días con muy pocas ventas (¿pruebas?): ${small.map(g => `${esc(dayLabel(g.k))} (${g.n})`).join(', ')}. Si eran pruebas, anula esas ventas para que no cuenten.</li>` : ''}
      </ul>
      <table class="by-date"><thead><tr><th>Día</th><th>Ventas</th><th>Efectivo</th><th>Tarjeta</th></tr></thead><tbody>
        ${dates.map(g => `<tr><td>${esc(dayLabel(g.k))}</td><td>${g.n}</td><td>${formatEuros(g.cash)}</td><td>${formatEuros(g.card)}</td></tr>`).join('')}
      </tbody></table>
    </div>`;
}
/** El historial no enseña los totales del día ni los cierres hasta que se pide (por si hay gente delante). */
function totalsToggle() {
  return `<button class="btn totals-toggle ${state.histTotals ? '' : 'off'}" data-action="hist-totals">${state.histTotals ? '🙈 Ocultar totales y cierres de caja' : '👁 Ver totales y cierres de caja'}</button>`;
}
function renderSettlement() {
  if (!state.salesLoaded) return '<section class="card"><h2>Reparto final</h2><p class="empty">Calculando…</p></section>';
  const r = settle(state.partners, state.sales, state.expenses);
  const descuadre = state.days.filter(d => d.closedAt).reduce((a, d) => a + (d.diffCents || 0), 0);
    return `
  <section class="card" id="settlement">
    <h2>Reparto final</h2>
    ${currentDay() ? '<p class="notice">Hay una jornada abierta: el reparto cambiará con las próximas ventas y gastos.</p>' : ''}
    <dl class="cash-sum">
      <div><dt>Ventas (${r.salesCount})</dt><dd>${formatEuros(r.productsCents)}</dd></div>
      ${r.tipsCents ? `<div><dt>Propinas</dt><dd>+ ${formatEuros(r.tipsCents)}</dd></div>` : ''}
      ${r.cashBoxCents ? `<div><dt>Gastos pagados con dinero de la caja</dt><dd>− ${formatEuros(r.cashBoxCents)}</dd></div>` : ''}
      ${r.pendingCents ? `<div><dt>⏳ Apartado para gastos pendientes de pago (${r.pendingCount})</dt><dd>− ${formatEuros(r.pendingCents)}</dd></div>` : ''}
      <div class="change"><dt>Dinero a repartir</dt><dd class="${r.totalToShare < 0 ? 'neg' : ''}">${formatEuros(r.totalToShare)}</dd></div>
    </dl>
    <p class="hint">Es el dinero que tenéis (efectivo + tarjeta)${r.pendingCents ? `, quitando los ${formatEuros(r.pendingCents)} que hay que guardar para pagar lo pendiente` : ''}. Se reparte así:</p>
    <dl class="cash-sum">
      <div><dt>1. Se devuelve a cada socio lo que pagó de su bolsillo</dt><dd>${formatEuros(r.partnerExpensesCents)}</dd></div>
      <div><dt>2. ${r.profitCents >= 0 ? 'Beneficio: se reparte por porcentajes' : 'Pérdida: se reparte por porcentajes'}</dt><dd class="${r.profitCents < 0 ? 'neg' : ''}">${formatEuros(r.profitCents)}</dd></div>
      <div class="change"><dt>Total que os lleváis</dt><dd>${formatEuros(r.partnerExpensesCents + r.profitCents)}</dd></div>
    </dl>
    ${r.cashBoxCents || state.expenses.some(e => e.partnerId === CAJA) ? `<button class="settle-row caja-row" data-action="partner-detail" data-id="${CAJA}"><div class="sr-head"><strong>💰 Gastos de caja</strong><span class="sr-more">Ver gastos ›</span></div><div class="sr-break">${formatEuros(r.cashBoxCents)} pagados con dinero de la caja: restan del beneficio, no se devuelven a nadie.</div></button>` : ''}
    <div class="settle-list">${r.rows.map(x => `
      <button class="settle-row" data-action="partner-detail" data-id="${x.id}" aria-label="Ver los gastos de ${esc(x.name)}">
        <div class="sr-head"><strong>${esc(x.name)}</strong> <span class="muted">${pctLabel(x.pctBp)}</span><span class="sr-more">Ver gastos ›</span></div>
        <div class="sr-total ${x.receivesCents < 0 ? 'neg' : ''}">${x.receivesCents < 0 ? 'Tiene que poner' : 'Se lleva'} <strong>${formatEuros(Math.abs(x.receivesCents))}</strong></div>
        <div class="sr-break">Recupera lo que pagó ${formatEuros(x.paidCents)} · ${x.profitShareCents >= 0 ? 'beneficio' : 'pérdida'} ${formatEuros(x.profitShareCents)} · propinas ${formatEuros(x.tipShareCents)}</div>
        <div class="sr-gain">Gana en total: <strong>${formatEuros(x.gainCents)}</strong></div>
      </button>`).join('')}
    </div>
    <p class="${r.check ? 'ok-text' : 'warn-text'}">${r.check ? `✓ Cuadra al céntimo: entre todos os lleváis ${formatEuros(r.totalToShare - r.orphanCents)} = ventas + propinas${r.cashBoxCents ? ' − gastos pagados con la caja' : ''}${r.orphanCents ? ' − gastos de socios eliminados' : ''}.` : '⚠ El reparto no cuadra: revisa los datos.'}</p>
    ${renderMoneyCheck(r)}
    ${r.orphanExpenses.length ? `<p class="warn-text">Hay ${r.orphanExpenses.length} gasto(s) de personas que ya no están en la lista de socios (${formatEuros(r.orphanCents)}). No se reparten: vuelve a añadir al socio en Ajustes o anula esos gastos.</p>` : ''}
    <p class="hint">Beneficio = ventas + propinas − todos los gastos (los pagados por socios y los pagados con la caja). Cada socio recupera lo que pagó de su bolsillo y se lleva su porcentaje del beneficio (o asume su porcentaje de la pérdida).
      Los céntimos que no se pueden dividir exacto se asignan para que la suma cuadre.
      ${descuadre ? `<br>Los cierres de caja acumulan un descuadre de ${descuadre > 0 ? '+' : '−'}${formatEuros(Math.abs(descuadre))}: el reparto usa lo registrado en las ventas, no lo contado.` : ''}</p>
  </section>`;
}

// ---------- Exportar a Excel ----------
const EXCELJS_URL = 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';
function loadExcelJS() {
  if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
  return new Promise((resolve, reject) => {
    const sc = document.createElement('script');
    sc.src = EXCELJS_URL;
    sc.onload = () => (window.ExcelJS ? resolve(window.ExcelJS) : reject(new Error('librería no disponible')));
    sc.onerror = () => reject(new Error('no se ha podido cargar la librería de Excel (¿hay conexión?)'));
    document.head.appendChild(sc);
  });
}
async function exportExcel(editionId) {
  if (state.exporting) return;
  state.exporting = true; render();
  try {
    const ed = editionId ? state.editions.find(e => e.id === editionId) : null;
    const [ExcelJS, liveSales] = await Promise.all([loadExcelJS(), ed ? Promise.resolve(null) : db.getAllSales()]);
    const src = ed ? ed : { name: state.edition.name, sales: liveSales, expenses: state.expenses, partners: state.partners, days: state.days, products: state.products };
    const wb = buildWorkbook(ExcelJS, {
      products: src.products, sales: src.sales, expenses: src.expenses, partners: src.partners, days: src.days, editionName: src.name,
      settlement: settle(src.partners, src.sales, src.expenses), appVersion: APP_VERSION, generatedAt: new Date().toISOString(),
    });
    const slug = src.name.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9]+/g, '-').replace(/^-|-$/g, '').toLowerCase() || 'feria';
    state.excelPreview = { wb, sheet: 0, filename: `caja-${slug}-${dayKey(new Date().toISOString())}.xlsx`, downloading: false };
  } catch (err) {
    showError('No se ha podido crear el Excel: ' + err.message);
  } finally {
    state.exporting = false; render();
  }
}

async function downloadExcel() {
  const xp = state.excelPreview;
  if (!xp || xp.downloading) return;
  xp.downloading = true; render();
  try {
    const buffer = await xp.wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const downloads = window.claude && window.claude.use ? await window.claude.use('downloads') : null;
    if (downloads) {
      try { await downloads.save({ filename: xp.filename, data: blob }); toast('Excel descargado.'); }
      catch (err) { if (err && err.code === 'declined') toast('Descarga cancelada.'); else showError('No se ha podido descargar: ' + (err?.message || err?.code || err)); }
    } else {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a'); a.href = url; a.download = xp.filename; document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10000);
      toast('Excel descargado.');
    }
  } catch (err) {
    showError('No se ha podido descargar: ' + err.message);
  } finally {
    if (state.excelPreview) state.excelPreview.downloading = false;
    render();
  }
}

// Vista previa: se pinta a partir del MISMO libro que se descarga.
const pad2 = n => String(n).padStart(2, '0');
function xlCellText(ws, cell) {
  let v = cell.value;
  if (v && typeof v === 'object' && 'formula' in v) {
    const m = /SUBTOTAL\(109,([A-Z]+)(\d+):[A-Z]+(\d+)\)/.exec(v.formula);
    if (!m) return '';
    let sum = 0;
    for (let r = +m[2]; r <= +m[3]; r++) { const x = ws.getCell(`${m[1]}${r}`).value; if (typeof x === 'number') sum += x; }
    v = sum;
  }
  if (v === null || v === undefined) return '';
  const fmt = cell.numFmt || '';
  if (v instanceof Date) {
    const d = `${pad2(v.getUTCDate())}/${pad2(v.getUTCMonth() + 1)}/${v.getUTCFullYear()}`, t = `${pad2(v.getUTCHours())}:${pad2(v.getUTCMinutes())}`;
    if (fmt.includes('dd') && fmt.includes('hh')) return `${d} ${t}`;
    if (fmt.includes('hh')) return t;
    return d;
  }
  if (typeof v === 'number') {
    if (fmt.includes('€')) return formatEuros(Math.round(v * 100));
    if (fmt.includes('%')) return (v * 100).toFixed(2).replace('.', ',') + ' %';
    return String(v).replace('.', ',');
  }
  return String(v);
}
function renderExcelPreview() {
  const xp = state.excelPreview;
  const sheets = xp.wb.worksheets;
  const ws = sheets[xp.sheet] || sheets[0];
  const cols = Math.max(1, ws.columnCount);
  const MAX = 300;
  const lastRow = ws.rowCount;
  let rowsHtml = '';
  for (let r = 1; r <= Math.min(lastRow, MAX); r++) {
    const row = ws.getRow(r);
    const isHeader = row.getCell(1).fill?.fgColor?.argb === 'FF1F6F43';
    const isTotal = row.getCell(1).fill?.fgColor?.argb === 'FFE3F1E8';
    const isGrey = row.getCell(1).font?.color?.argb === 'FF8A8A8A' && r > 3;
    const isTitle = r <= 2 && !isHeader && [...Array(cols - 1)].every((_, k) => { const v = row.getCell(k + 2).value; return v === null || v === undefined || v === ''; });
    const cells = [];
    for (let c = 1; c <= cols; c++) {
      const cell = row.getCell(c);
      const txt = xlCellText(ws, cell);
      const num = typeof cell.value === 'number' || (cell.value && typeof cell.value === 'object' && 'formula' in cell.value);
      const neg = num && txt.trim().startsWith('-');
      cells.push(`<${isHeader ? 'th' : 'td'} class="${num ? 'num' : ''}${neg ? ' neg' : ''}"${isTitle && c === 1 ? ` colspan="${cols}"` : ''}>${esc(txt)}</${isHeader ? 'th' : 'td'}>`);
      if (isTitle && c === 1) break;
    }
    rowsHtml += `<tr class="${isHeader ? 'xl-h' : ''}${isTotal ? ' xl-t' : ''}${isGrey ? ' xl-g' : ''}${isTitle ? (r === 1 ? ' xl-title' : ' xl-sub') : ''}">${cells.join('')}</tr>`;
  }
  return `
  <div class="overlay xl-overlay">
    <div class="xl-preview" role="dialog" aria-label="Vista previa del Excel">
      <div class="detail-head">
        <h2>Vista previa del Excel</h2>
        <button class="btn ghost" data-action="xl-close">Cerrar ✕</button>
      </div>
      <p class="muted small-np">${esc(xp.filename)} · ${sheets.length} hojas. Toca una pestaña para ver cada hoja.</p>
      <div class="xl-tabs">${sheets.map((s, i) => `<button class="chip-btn ${i === xp.sheet ? 'sel' : ''}" data-action="xl-sheet" data-i="${i}">${esc(s.name)}</button>`).join('')}</div>
      <div class="xl-table-wrap"><table class="xl-table">${rowsHtml}</table>
        ${lastRow > MAX ? `<p class="hint">Se muestran las primeras ${MAX} filas de ${lastRow}. El archivo descargado las incluye todas.</p>` : ''}</div>
      <div class="xl-actions">
        <button class="btn" data-action="xl-close">Volver</button>
        <button id="xlDownload" class="btn primary big" data-action="xl-download" ${xp.downloading ? 'disabled' : ''}>${xp.downloading ? 'Preparando…' : '⬇ Descargar Excel'}</button>
      </div>
    </div>
  </div>`;
}

// ---------- Dividir la cuenta ----------
function methodButtons() {
  const d = state.draft;
  return `
        <div class="methods" role="radiogroup" aria-label="Método de pago">
          <button class="method ${d.method === 'card' ? 'sel' : ''}" role="radio" aria-checked="${d.method === 'card'}" data-action="method" data-m="card">💳 Tarjeta</button>
          <button class="method ${d.method === 'cash' ? 'sel' : ''}" role="radio" aria-checked="${d.method === 'cash'}" data-action="method" data-m="cash">💶 Efectivo</button>
        </div>`;
}
function askSplit() {
  const total = order().totalCents;
  state.modal = {
    title: '¿Entre cuántas personas?',
    html: `<p>Total ${formatEuros(total)}. Se reparte a partes iguales (los céntimos sobrantes van a las primeras partes).</p>
      <div class="split-n">${[2, 3, 4, 5, 6, 7, 8].map(n => `<button class="btn big" data-action="split-n" data-n="${n}">${n}<small>${formatEuros(Math.floor(total / n))}${total % n ? '+' : ''}</small></button>`).join('')}</div>`,
    confirmLabel: 'Cancelar', noCancel: true, onConfirm: () => { state.modal = null; render(); },
  };
  render();
}
function startSplit(n) {
  const total = order().totalCents;
  state.draft.split = { n, forTotal: total, parts: splitEqual(total, n).map(amountCents => ({ amountCents, payment: null })), active: 0 };
  state.draft.method = null; state.draft.cash = emptyCash(); state.draft.notice = null;
  state.modal = null;
  saveDraft(); render();
}
function removeSplit() {
  if (paidParts()) { toast('Deshaz antes las partes cobradas.', 'error'); return; }
  state.draft.split = null; state.draft.method = null; state.draft.cash = emptyCash();
  saveDraft(); render();
}
function selectPart(i) {
  const sp = state.draft.split; if (!sp || sp.parts[i].payment) return;
  sp.active = i; state.draft.method = null; state.draft.cash = emptyCash();
  saveDraft(); render();
}
function payPart() {
  const sp = state.draft.split; if (!sp || sp.active === null) return;
  const part = sp.parts[sp.active];
  if (part.payment) return;                         // ya cobrada (doble pulsación)
  const m = state.draft.method; if (!m) return;
  let pay;
  if (m === 'cash') {
    const r = cashCalc(part.amountCents);
    if (!r.valid) { toast(r.error, 'error'); return; }
    pay = { method: 'cash', amountCents: part.amountCents, tipCents: r.tipCents, cashGivenCents: r.givenCents, changeCents: r.changeCents };
  } else {
    pay = { method: 'card', amountCents: part.amountCents, tipCents: 0, cashGivenCents: null, changeCents: null };
  }
  part.payment = pay;
  const idx = sp.active + 1;
  const next = sp.parts.findIndex(p => !p.payment);
  sp.active = next === -1 ? null : next;
  state.draft.method = null; state.draft.cash = emptyCash();
  saveDraft(); render();
  toast(`Parte ${idx} cobrada${pay.method === 'cash' ? ` · devolver ${formatEuros(pay.changeCents)}` : ' con tarjeta'}.`);
}
function undoPart(i) {
  const sp = state.draft.split; if (!sp || !sp.parts[i].payment) return;
  const p = sp.parts[i];
  state.modal = {
    title: `¿Deshacer la parte ${i + 1}?`, danger: true, confirmLabel: 'Sí, deshacer',
    html: `<p>${p.payment.method === 'card' ? 'Tarjeta' : 'Efectivo'} · ${formatEuros(p.amountCents)}</p><p class="warn-box">Si ya se había cobrado, devuelve ese dinero al cliente${p.payment.method === 'card' ? ' (o anula la operación en el datáfono)' : ''}.</p>`,
    onConfirm: () => { p.payment = null; sp.active = i; state.draft.method = null; state.draft.cash = emptyCash(); state.modal = null; saveDraft(); render(); },
  };
  render();
}
function renderSplit(o) {
  const d = state.draft, sp = d.split;
  const allPaid = sp.parts.every(p => p.payment);
  const active = sp.active !== null ? sp.parts[sp.active] : null;
  const paidTotal = sp.parts.filter(p => p.payment).reduce((a, p) => a + p.amountCents, 0);
  return `
    <div class="split-head">
      <strong>Cuenta dividida entre ${sp.n}</strong>
      ${paidParts() ? '' : '<button class="link" data-action="split-remove">Quitar división</button>'}
    </div>
    <div class="parts">${sp.parts.map((p, i) => `
      <div class="part ${p.payment ? 'paid' : ''} ${sp.active === i ? 'active' : ''}">
        <button class="part-main" data-action="split-part" data-i="${i}" ${p.payment ? 'disabled' : ''}>
          <span>Parte ${i + 1}</span><strong>${formatEuros(p.amountCents)}</strong>
          <span class="part-st">${p.payment ? `✓ ${p.payment.method === 'card' ? '💳 Tarjeta' : `💶 Efectivo · cambio ${formatEuros(p.payment.changeCents)}${p.payment.tipCents ? ` · propina ${formatEuros(p.payment.tipCents)}` : ''}`}` : sp.active === i ? 'Cobrando ahora…' : 'Pendiente'}</span>
        </button>
        ${p.payment ? `<button class="link" data-action="split-undo" data-i="${i}">Deshacer</button>` : ''}
      </div>`).join('')}</div>
    <p class="hint">Cobrado ${formatEuros(paidTotal)} de ${formatEuros(o.totalCents)}. La venta se guarda al confirmar, cuando estén todas las partes cobradas.</p>
    ${active ? `
      <h3 class="sub-h">Parte ${sp.active + 1}: ${formatEuros(active.amountCents)}</h3>
      ${methodButtons()}
      ${d.method === 'card' ? renderCard({ totalCents: active.amountCents }, { action: 'split-pay', label: `Cobrar parte ${sp.active + 1}`, part: true })
        : d.method === 'cash' ? renderCash({ totalCents: active.amountCents }, { action: 'split-pay', label: `Cobrar parte ${sp.active + 1}` })
        : '<p class="empty">Elige cómo paga esta parte.</p>'}` : ''}
    ${allPaid ? `
      <div class="co-confirm">
        <button id="confirmBtn" class="btn primary big full" data-action="confirm">Confirmar cobro · ${sp.n} partes · ${formatEuros(o.totalCents)}</button>
      </div>` : ''}`;
}

// ---------- Precio especial / descuento de una línea del pedido ----------
function startLinePrice(productId) {
  const line = state.draft.lines.find(l => l.productId === productId); if (!line) return;
  state.linePrice = { productId, text: line.priceOverride !== undefined && line.priceOverride !== null ? centsToInput(line.priceOverride) : '' };
  render();
}
function setLinePrice(cents) {
  const lp = state.linePrice; if (!lp) return;
  const line = state.draft.lines.find(l => l.productId === lp.productId);
  if (line) { if (cents === null) delete line.priceOverride; else line.priceOverride = cents; }
  state.linePrice = null;
  saveDraft(); render();
  toast(cents === null ? 'Precio normal.' : cents === 0 ? 'Invitación: 0,00 €.' : `Precio especial: ${formatEuros(cents)} / ud.`);
}
function saveLinePrice() {
  const c = parseEuros(state.linePrice?.text);
  if (c === null) { toast('Escribe el precio por unidad.', 'error'); return; }
  setLinePrice(c);
}
function renderLinePrice() {
  const lp = state.linePrice;
  const p = state.products.find(x => x.id === lp.productId);
  const line = state.draft.lines.find(l => l.productId === lp.productId);
  if (!p || !line) { state.linePrice = null; return ''; }
  const c = parseEuros(lp.text);
  const list = p.priceCents;
  return `
  <div class="overlay edit-layer">
    <div class="detail" role="dialog" aria-label="Precio especial">
      <div class="detail-head"><h2>Precio especial</h2><button class="btn ghost" data-action="lp-cancel">Cancelar</button></div>
      <p><strong>${line.qty} × ${esc(p.name)}</strong> · precio normal ${list === null ? 'pendiente' : formatEuros(list)}</p>
      <p class="hint">Solo para este pedido; la carta no cambia. El descuento queda registrado en la venta y en las estadísticas.</p>
      <div class="amount-box active"><span class="ab-label">Precio por unidad en este pedido</span>
        <span class="ab-value"><span id="lpVal">${esc(lp.text)}</span>${lp.text ? ' €' : '<span class="ph">0,00 €</span>'}</span></div>
      ${c !== null ? `<p class="hint">Total de la línea: <strong>${formatEuros(c * line.qty)}</strong>${list !== null && c < list ? ` · descuento ${formatEuros((list - c) * line.qty)}` : ''}${list !== null && c > list ? ' · más caro que el precio normal' : ''}</p>` : ''}
      ${renderKeypad()}
      <div class="lp-quick">
        ${list !== null ? `<button class="btn" data-action="lp-normal">Precio normal (${formatEuros(list)})</button>` : ''}
        <button class="btn" data-action="lp-free">Invitación (0 €)</button>
      </div>
      <button class="btn primary big full" data-action="lp-save" ${c === null ? 'disabled' : ''}>Aplicar${c !== null ? ' ' + formatEuros(c) + ' / ud.' : ''}</button>
    </div>
  </div>`;
}

// ---------- Combos: qué lleva cada producto ----------
function compSummary(p) {
  const nameOf = id => state.products.find(x => x.id === id)?.name || '?';
  return [
    ...(p.components || []).map(c => `${c.qty}× ${nameOf(c.productId)}`),
    ...(p.choices || []).map(g => `${g.label || 'Elige'}: ${g.options.map(nameOf).join(' / ')}`),
  ].join(', ');
}
function componentsSnapshot(productId, choice = null) {
  const p = state.products.find(x => x.id === baseId(productId));
  if (!p) return null;
  const nameOf = id => state.products.find(x => x.id === id)?.name || '?';
  const list = (p.components || []).map(c => ({ productId: c.productId, name: nameOf(c.productId), qty: c.qty }));
  if (choice && choice.ids) for (const id of choice.ids) {
    const ex = list.find(c => c.productId === id);
    if (ex) ex.qty += 1; else list.push({ productId: id, name: nameOf(id), qty: 1 });
  }
  return list.length ? list : null;
}
function startCompEdit(id) {
  const p = state.products.find(x => x.id === id); if (!p) return;
  state.compEdit = { productId: id, comps: Object.fromEntries((p.components || []).map(c => [c.productId, c.qty])),
    groups: (p.choices || []).map(g => ({ id: g.id, label: g.label || '', opts: [...g.options] })) };
  render();
}
function renderCompEdit() {
  const ce = state.compEdit;
  const p = state.products.find(x => x.id === ce.productId);
  if (!p) { state.compEdit = null; return ''; }
  const others = state.products.filter(x => x.id !== p.id && !(x.components && x.components.length) && !(x.choices && x.choices.length));
  const total = Object.values(ce.comps).reduce((a, b) => a + b, 0);
  const groupsHtml = ce.groups.map((g, gi) => `
    <div class="choice-group">
      <div class="cg-head">
        <label class="fld"><span>Elección ${gi + 1}: nombre (por ejemplo «Bebida»)</span><input type="text" id="cgl-${g.id}" value="${esc(g.label)}" placeholder="Bebida" maxlength="30"></label>
        <button class="btn small danger" data-action="cg-del" data-g="${g.id}">Quitar</button>
      </div>
      <p class="hint">Toca las opciones entre las que puede elegir el cliente (una por combo):</p>
      <div class="cg-opts">${others.map(o => `<button class="chip-opt ${g.opts.includes(o.id) ? 'on' : ''}" data-action="cg-opt" data-g="${g.id}" data-id="${o.id}">${g.opts.includes(o.id) ? '✓ ' : ''}${esc(o.name)}</button>`).join('')}</div>
    </div>`).join('');
  return `
  <div class="overlay edit-layer">
    <div class="detail" role="dialog" aria-label="Qué lleva ${esc(p.name)}">
      <div class="detail-head"><h2>¿Qué lleva «${esc(p.name)}»?</h2><button class="btn ghost" data-action="comp-cancel">Cancelar</button></div>
      <p class="hint">Solo para contar unidades servidas (por ejemplo, cuántas cervezas en total). El dinero sigue contando para «${esc(p.name)}». Déjalo todo a 0 si no es un combo. Los cambios valen para las ventas nuevas.</p>
      <div class="comp-list">${others.map(o => `
        <div class="comp-row ${ce.comps[o.id] ? 'on' : ''}">
          <span>${esc(o.name)}</span>
          <div class="qty">
            <button class="qbtn" data-action="comp-qty" data-id="${o.id}" data-d="-1" aria-label="Quitar">−</button>
            <span class="qnum">${ce.comps[o.id] || 0}</span>
            <button class="qbtn" data-action="comp-qty" data-id="${o.id}" data-d="1" aria-label="Añadir">+</button>
          </div>
        </div>`).join('')}</div>
      <h3 class="sub-h">Opciones a elegir</h3>
      <p class="hint">Si el combo es «una cosa u otra» (por ejemplo, cerveza o refresco), crea una elección: al venderlo, la app preguntará qué quiere el cliente. El precio es el del combo.</p>
      ${groupsHtml}
      <button class="btn full" data-action="cg-add">+ Añadir elección</button>
      <button class="btn primary big full" data-action="comp-save">${total || ce.groups.some(g => g.opts.length) ? 'Guardar combo' : 'Guardar: no es un combo'}</button>
    </div>
  </div>`;
}
async function saveCompEdit() {
  const ce = state.compEdit; const p = state.products.find(x => x.id === ce.productId);
  if (!p) { state.compEdit = null; render(); return; }
  syncGroupLabels();
  const comps = Object.entries(ce.comps).filter(([, q]) => q > 0).map(([productId, qty]) => ({ productId, qty }));
  const choices = ce.groups.filter(g => g.opts.length).map(g => ({ id: g.id, label: g.label.trim() || 'Elige', options: g.opts }));
  p.components = comps.length ? comps : undefined;
  p.choices = choices.length ? choices : undefined;
  state.compEdit = null;
  await saveProducts();
  toast(comps.length || choices.length ? `«${p.name}» lleva: ${compSummary(p)}` : `«${p.name}» ya no es un combo.`);
  render();
}

// ---------- Ediciones: finalizar la feria ----------
function renderEditionCard() {
  return `
  <section class="card">
    <h2>Feria</h2>
    <p>Edición en curso: <strong>${esc(state.edition.name)}</strong></p>
    <p class="hint">Cuando acabe la feria, pulsa «Finalizar feria»: se archiva todo (ventas, gastos, cierres de caja y reparto) para consultarlo y compararlo el año que viene, y la app queda limpia para la siguiente. La carta, los precios, los costes y los socios se mantienen.</p>
    <button class="btn full" data-action="edition-finish">🏁 Finalizar feria…</button>
    ${state.editions.length ? `
    <h3 class="sub-h">Ferias archivadas</h3>
    <ul class="sales">${[...state.editions].reverse().map(e => `
      <li class="close-row"><span><strong>${esc(e.name)}</strong> · archivada el ${esc(fullLabel(e.archivedAt))}</span>
        <span>${e.summary.count} ventas · ${formatEuros(e.summary.income)} · beneficio ${formatEuros(e.summary.profit)}</span>
        <button class="link" data-action="edition-excel" data-id="${e.id}">👁 Ver Excel de ${esc(e.name)}</button></li>`).join('')}</ul>` : ''}
  </section>`;
}

function askFinishEdition() {
  if (currentDay()) {
    state.modal = { title: 'Hay una jornada abierta', html: '<p>Finaliza el día (haz caja) antes de finalizar la feria.</p>', confirmLabel: 'Entendido', noCancel: true, onConfirm: () => { state.modal = null; render(); } };
    render(); return;
  }
  if (state.draft.lines.length) {
    state.modal = { title: 'Hay un pedido abierto', html: '<p>Cobra o cancela el pedido en curso antes de finalizar la feria.</p>', confirmLabel: 'Entendido', noCancel: true, onConfirm: () => { state.modal = null; render(); } };
    render(); return;
  }
  const next = 'Feria ' + (parseInt((state.edition.name.match(/\d{4}/) || [new Date().getFullYear()])[0], 10) + 1);
  state.modal = {
    title: `¿Finalizar «${state.edition.name}»?`, danger: true, confirmLabel: 'Sí, finalizar y archivar',
    editionName: next,
    html: `<p>Se archivarán <strong>todas las ventas, gastos, cierres de caja y el reparto</strong> de esta feria. Podréis consultarlos y descargar su Excel, pero ya no se podrán modificar.</p>
      <p>Se mantienen la carta, los precios, los costes y los socios.</p>
      <p class="warn-box">Antes, revisa el reparto y descarga el Excel por si acaso.</p>
      <label class="field"><span>Nombre de la próxima edición</span><input id="editionName" type="text" value="${esc(next)}"></label>`,
    onConfirm: () => finishEdition(),
  };
  render();
}

async function finishEdition() {
  if (state.finishing) return;                     // evita doble pulsación
  state.finishing = true;
  const btn = document.getElementById('modalConfirm'); if (btn) { btn.disabled = true; btn.textContent = 'Archivando…'; }
  const nextName = ((state.modal && state.modal.editionName) || '').trim() || 'Feria ' + (new Date().getFullYear() + 1);
  try {
    const sales = await db.getAllSales();
    const r = settle(state.partners, sales, state.expenses);
    const ed = {
      id: 'e-' + uuid(), name: state.edition.name, archivedAt: new Date().toISOString(),
      sales, expenses: state.expenses, days: state.days, partners: state.partners, products: state.products,
      summary: { count: r.salesCount, income: r.productsCents, tips: r.tipsCents, expenses: r.expensesCents, profit: r.profitCents },
    };
    const editions = [...state.editions, ed];
    await db.kvSet('editions', editions);            // 1) primero se guarda el archivo
    state.editions = editions;
    await db.clearSales();                           // 2) después se limpia la edición en curso
    await db.kvSet('expenses', []); await db.kvSet('days', []);
    state.expenses = []; state.days = []; state.sales = []; state.salesCount = 0;
    state.edition = { name: nextName }; await db.kvSet('edition', state.edition);
    state.modal = null;
    toast(`«${ed.name}» archivada. Empieza «${nextName}».`);
  } catch (err) {
    state.modal = null;
    showError('No se ha podido finalizar la feria: ' + err.message + '. Revisa «Ferias archivadas» antes de repetir.');
  } finally {
    state.finishing = false;
    render();
  }
}

function renderCompare(st) {
  if (!state.editions.length) return '';
  const ed = state.editions.find(e => e.id === state.compareWith) || state.editions[state.editions.length - 1];
  const old = computeStats(ed.sales, ed.expenses, ed.products, ed.days, null);
  const oldProfit = settle(ed.partners, ed.sales, ed.expenses).profitCents;
  const nowProfit = settle(state.partners, state.sales, state.expenses).profitCents;
  const delta = (a, b) => { if (b === null || b === undefined || a === null || a === undefined || b === 0) return ''; const d = Math.round(((a - b) / Math.abs(b)) * 100); return `<span class="delta ${d >= 0 ? 'up' : 'down'}">${d >= 0 ? '▲' : '▼'} ${Math.abs(d)} %</span>`; };
  const row = (label, a, b, fmt = v => v) => `<tr><th>${label}</th><td>${a === null || a === undefined ? '—' : fmt(a)}</td><td>${b === null || b === undefined ? '—' : fmt(b)}</td><td>${delta(a, b)}</td></tr>`;
  const top = s => [...s.productRows].sort((x, y) => y.income - x.income).slice(0, 3).map(p => esc(p.name)).join(', ') || '—';
  return `
  <section class="card">
    <h2>Comparar con otra feria</h2>
    ${state.editions.length > 1 ? `<div class="day-filter">${state.editions.map(e => `<button class="chip-btn ${e.id === ed.id ? 'sel' : ''}" data-action="compare-with" data-id="${e.id}">${esc(e.name)}</button>`).join('')}</div>` : ''}
    <div class="cmp-wrap"><table class="cmp">
      <thead><tr><th></th><th>${esc(state.edition.name)}</th><th>${esc(ed.name)}</th><th>Cambio</th></tr></thead>
      <tbody>
        ${row('Ingresos por productos', st.income, old.income, formatEuros)}
        ${row('Ventas válidas', st.count, old.count)}
        ${row('Importe medio', st.avg, old.avg, formatEuros)}
        ${row('Propinas', st.tips, old.tips, formatEuros)}
        ${row('Beneficio real', nowProfit, oldProfit, formatEuros)}
        ${row('% en efectivo', st.income ? Math.round(st.cash.income / st.income * 100) : null, old.income ? Math.round(old.cash.income / old.income * 100) : null, v => v + ' %')}
        <tr><th>Más vendidos</th><td>${top(st)}</td><td>${top(old)}</td><td></td></tr>
      </tbody>
    </table></div>
    <p class="hint">Se compara toda la feria en curso con la feria archivada. ${state.statsScope ? 'El filtro de jornada no se aplica a esta tabla.' : ''}</p>
  </section>`;
}

function renderServed(st) {
  if (!st.servedRows.length) return '';
  const max = Math.max(...st.servedRows.map(r => r.total), 1);
  return `
  <section class="card">
    <h2>Unidades servidas (contando combos)</h2>
    <p class="hint">Sueltas + las que van dentro de los combos. Sirve para saber cuánto género preparar.</p>
    <div class="hbars">${st.servedRows.map(r => `
      <div class="hrow" data-tip="${esc(r.name)}: ${r.loose} sueltas + ${r.inCombos} en combos = ${r.total}">
        <span class="hname">${esc(r.name)}</span>
        <div class="htrack"><div class="hbar" style="width:${(r.total / max) * 100}%"></div></div>
        <span class="hval">${r.total} ud.<small>${r.loose} sueltas · ${r.inCombos} en combos</small></span>
      </div>`).join('')}</div>
  </section>`;
}

// ---------- Estadísticas ----------
const madridHourF = new Intl.DateTimeFormat('en-GB', { timeZone: 'Europe/Madrid', hour: '2-digit', hourCycle: 'h23' });
const madridHour = iso => parseInt(madridHourF.format(new Date(iso)), 10) % 24;
const CMP_COLORS = ['#2f7d55', '#3b6fd8', '#e07b28', '#9b4dca', '#c23b5a', '#1b9aaa', '#7a6a2f', '#555'];
function hourModeToggle() {
  const cum = state.hourCum;
  return `<div class="seg hour-seg" role="group" aria-label="Cómo ver las ventas por hora">
    <button class="seg-btn ${state.hourMode !== 'cmp' ? 'sel' : ''}" data-action="hour-mode" data-m="one">Un día</button>
    <button class="seg-btn ${state.hourMode === 'cmp' ? 'sel' : ''}" data-action="hour-mode" data-m="cmp">Comparar días</button>
    ${state.hourMode === 'cmp' ? `<span class="seg-gap"></span>
    <button class="seg-btn ${!cum ? 'sel' : ''}" data-action="hour-cum" data-on="0">Por hora</button>
    <button class="seg-btn ${cum ? 'sel' : ''}" data-action="hour-cum" data-on="1">Acumulado</button>` : ''}
  </div>`;
}
/** Comparar días: una línea por jornada, euros por hora (o acumulados a lo largo del día). */
function renderHourCompare() {
  const days = [...state.days].filter(d => state.sales.some(s => s.dayId === d.id && s.status !== 'void' && !s.adjust))
    .sort((a, b) => a.openedAt.localeCompare(b.openedAt));
  const colorOf = d => CMP_COLORS[days.indexOf(d) % CMP_COLORS.length];
  if (!state.cmpDays) state.cmpDays = days.slice(-3).map(d => d.id);
  const sel = days.filter(d => state.cmpDays.includes(d.id));
  const order = [...Array(24).keys()].map(i => (i + 6) % 24);
  const series = sel.map(d => {
    const byH = Array(24).fill(0);
    for (const s of state.sales) if (s.dayId === d.id && s.status !== 'void' && !s.adjust) byH[madridHour(s.createdAt)] += s.totalCents;
    return { d, byH };
  });
  const usedIdx = series.flatMap(x => order.map((h, i) => x.byH[h] ? i : -1)).filter(i => i >= 0);
  const legend = days.map(d => `<button class="cmp-chip ${state.cmpDays.includes(d.id) ? 'on' : ''}" data-action="cmp-day" data-id="${d.id}">
      <span class="dot" style="background:${colorOf(d)}"></span>${esc(dayLabel(dayKey(d.openedAt)).split(',')[0])} ${new Date(d.openedAt).getDate()}</button>`).join('');
  let chart = '<p class="empty">Elige al menos un día.</p>';
  if (series.length && usedIdx.length) {
    const hrs = order.slice(Math.min(...usedIdx), Math.max(...usedIdx) + 1);
    // Cada línea acaba en la última hora con ventas de ese día (un día a medias no cae a 0)
    const vals = series.map(x => { let acc = 0; const last = Math.max(...hrs.map((h, i) => x.byH[h] ? i : -1));
      return hrs.map((h, i) => i > last ? null : state.hourCum ? (acc += x.byH[h]) : x.byH[h]); });
    const max = Math.max(...vals.flat().filter(v => v !== null), 1);
    const W = 700, H = 280, L = 52, R = 14, T = 14, B = 34;
    const xOf = i => hrs.length === 1 ? (L + W - R) / 2 : L + i * (W - L - R) / (hrs.length - 1);
    const yOf = v => T + (H - T - B) * (1 - v / max);
    const ticks = [0, 0.5, 1].map(f => Math.round(max * f));
    chart = `<svg class="cmp-svg" viewBox="0 0 ${W} ${H}" role="img" aria-label="Ventas por hora, comparando días">
      ${ticks.map(t => `<line x1="${L}" x2="${W - R}" y1="${yOf(t)}" y2="${yOf(t)}" class="grid"/><text x="${L - 6}" y="${yOf(t) + 4}" text-anchor="end" class="ax">${Math.round(t / 100)}€</text>`).join('')}
      ${hrs.map((h, i) => (hrs.length <= 14 || i % 2 === 0) ? `<text x="${xOf(i)}" y="${H - 10}" text-anchor="middle" class="ax">${pad2(h)}h</text>` : '').join('')}
      ${series.map((x, si) => `<polyline fill="none" stroke="${colorOf(x.d)}" stroke-width="3" stroke-linejoin="round" stroke-linecap="round" points="${vals[si].map((v, i) => v === null ? '' : `${xOf(i)},${yOf(v)}`).join(' ')}"/>`).join('')}
      ${series.map((x, si) => vals[si].map((v, i) => v === null ? '' : `<circle cx="${xOf(i)}" cy="${yOf(v)}" r="9" fill="${colorOf(x.d)}" fill-opacity="0" stroke="none" data-tip="${esc(dayLabel(dayKey(x.d.openedAt)).split(',')[0])} ${new Date(x.d.openedAt).getDate()} · ${pad2(hrs[i])}:00–${pad2((hrs[i] + 1) % 24)}:00 · ${state.hourCum ? 'acumulado ' : ''}${formatEuros(v)}"/><circle cx="${xOf(i)}" cy="${yOf(v)}" r="4" fill="${colorOf(x.d)}" stroke="#fff" stroke-width="2" pointer-events="none"/>`).join('')).join('')}
    </svg>`;
  }
  const rows = series.map(x => { const tot = x.byH.reduce((a, b) => a + b, 0); const pk = x.byH.indexOf(Math.max(...x.byH));
    return `<li><span class="dot" style="background:${colorOf(x.d)}"></span>${esc(dayLabel(dayKey(x.d.openedAt)))}: <strong>${formatEuros(tot)}</strong>${tot ? ` · hora punta ${pad2(pk)}:00` : ''}</li>`; }).join('');
  return `
    <section class="card">
      <h2>Ventas por hora</h2>
      ${hourModeToggle()}
      <p class="hint">${state.hourCum ? 'Lo que se llevaba facturado a cada hora: así ves si hoy vas por delante o por detrás de otros días.' : 'Ingresos de cada hora en cada día.'} Toca los días para enseñarlos u ocultarlos, y un punto para ver la cifra.</p>
      <div class="cmp-legend">${legend}</div>
      ${chart}
      ${rows ? `<ul class="cmp-tot">${rows}</ul>` : ''}
    </section>`;
}
/** Fecha y hora local en el formato de <input type="datetime-local">. */
function localInput(ms) { const d = new Date(ms); const p = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}`; }
function quickPeriod(h) {
  const now = Date.now();
  if (h === 'today') { const d = new Date(); d.setHours(0, 0, 0, 0); const e = new Date(d); e.setDate(e.getDate() + 1); return { from: localInput(d), to: localInput(e) }; }
  return { from: localInput(now - (+h) * 3600000), to: localInput(now + 60000) };
}
/** Por defecto: la jornada elegida (o la abierta) de principio a fin, en horas enteras. */
function defaultPeriod() {
  const d = (state.statsScope && state.days.find(x => x.id === state.statsScope)) || currentDay() || [...state.days].sort((a, b) => b.openedAt.localeCompare(a.openedAt))[0];
  if (!d) return quickPeriod('today');
  const from = new Date(d.openedAt); from.setMinutes(0, 0, 0);
  const end = d.closedAt ? Date.parse(d.closedAt) : Date.now();
  const to = new Date(end); to.setMinutes(0, 0, 0); to.setHours(to.getHours() + 1);
  return { from: localInput(from), to: localInput(to) };
}
function renderStats() {
  if (!state.salesLoaded) return '<div class="loading">Calculando…</div>';
  const days = [...state.days].sort((a, b) => a.openedAt.localeCompare(b.openedAt));
  if (state.statsScope && !days.some(d => d.id === state.statsScope)) state.statsScope = null;
  const per = state.statsPeriod;
  const scope = !per && state.statsScope ? { dayId: state.statsScope } : null;
  const perFrom = per ? Date.parse(per.from) : 0, perTo = per ? Date.parse(per.to) : 0;
  const inPer = s => { const t = Date.parse(s.createdAt); return t >= perFrom && t < perTo; };
  const st = per ? computeStats(state.sales.filter(inPer), [], state.products, state.days, null)
    : computeStats(state.sales, state.expenses, state.products, state.days, scope);
  const limited = !!(scope || per);
  const dayName = d => `Jornada ${days.indexOf(d) + 1} · ${dayLabel(dayKey(d.openedAt)).split(',')[0]}`;
  const pct = (a, b) => (b ? Math.round((a / b) * 100) : 0);
  const filters = `
    <div class="day-filter stats-filter">
      <button class="chip-btn ${!scope && !per ? 'sel' : ''}" data-action="stats-scope" data-id="">Toda la feria</button>
      ${days.map(d => `<button class="chip-btn ${scope && scope.dayId === d.id ? 'sel' : ''}" data-action="stats-scope" data-id="${d.id}">${esc(dayName(d))}${d.closedAt ? '' : ' (abierta)'}</button>`).join('')}
      <button class="chip-btn ${per ? 'sel' : ''}" data-action="stats-period">🕒 Elegir horas</button>
    </div>
    ${per ? `<div class="period-box">
      <label><span>Desde</span><input type="datetime-local" id="perFrom" value="${esc(per.from)}" step="60"></label>
      <label><span>Hasta</span><input type="datetime-local" id="perTo" value="${esc(per.to)}" step="60"></label>
      <div class="period-quick">
        <button class="btn small" data-action="period-quick" data-h="1">Última hora</button>
        <button class="btn small" data-action="period-quick" data-h="2">Últimas 2 h</button>
        <button class="btn small" data-action="period-quick" data-h="today">Hoy</button>
      </div>
      ${perTo <= perFrom ? '<p class="warn-text">«Hasta» tiene que ser después de «Desde».</p>' : ''}
    </div>` : ''}`;
  if (!st.count) return `<div class="stats">${filters}<p class="empty">${per ? 'No hay ventas válidas en esas horas.' : `Todavía no hay ventas válidas${scope ? ' en esta jornada' : ''} en «${esc(state.edition.name)}».`}</p>${renderCompare(st)}</div>`;

  const tile = (label, value, sub = '') => `<div class="kpi"><span class="kpi-l">${label}</span><span class="kpi-v">${value}</span>${sub ? `<span class="kpi-s">${sub}</span>` : ''}</div>`;
  const kpis = `
    <div class="kpis">
      ${tile(st.adjustCents ? 'Ingresos' : 'Ingresos por productos', formatEuros(st.income), st.adjustCents ? `sin propinas · incluye ajustes de cierre ${st.adjustCents > 0 ? '+' : '−'}${formatEuros(Math.abs(st.adjustCents))}` : 'sin propinas')}
      ${tile('Ventas válidas', st.count, `${st.units} productos vendidos`)}
      ${tile('Importe medio por pedido', formatEuros(st.avg), `mediana ${formatEuros(st.median)} · ${st.itemsPerOrder.toFixed(1).replace('.', ',')} productos/pedido`)}
      ${tile('Propinas', formatEuros(st.tips), 'aparte de los ingresos')}
      ${tile('Hora punta', st.peak ? `${pad2(st.peak.h)}–${pad2((st.peak.h + 1) % 24)} h` : '—', st.peak ? `${formatEuros(st.peak.income)} en ${st.peak.n} ${st.peak.n === 1 ? 'venta' : 'ventas'}` : '')}
      ${tile('Anuladas', st.voidCount, st.voidCount ? `${formatEuros(st.voidAmount)} que no cuentan` : 'ninguna')}
      ${tile('Descuentos e invitaciones', formatEuros(st.discount), st.discountedUnits ? `${st.discountedUnits} producto(s) con precio especial${st.freeUnits ? ` · ${st.freeUnits} invitado(s)` : ''}` : 'ninguno')}
    </div>`;

  // Efectivo vs tarjeta: barra 100 % con etiquetas
  const cp = pct(st.cash.income, st.income), kp = 100 - cp;
  const methods = `
    <section class="card">
      <h2>Efectivo y tarjeta</h2>
      <div class="split-bar" role="img" aria-label="Efectivo ${cp} %, tarjeta ${kp} %">
        ${st.cash.income ? `<div class="sb pay-cash" style="flex:${st.cash.income}" data-tip="Efectivo: ${formatEuros(st.cash.income)} · ${st.cash.n} ventas · ${cp} %"></div>` : ''}
        ${st.card.income ? `<div class="sb pay-card" style="flex:${st.card.income}" data-tip="Tarjeta: ${formatEuros(st.card.income)} · ${st.card.n} ventas · ${kp} %"></div>` : ''}
      </div>
      <div class="split-legend">
        <span><i class="sw pay-cash"></i>💶 Efectivo <strong>${formatEuros(st.cash.income)}</strong> · ${cp} % · ${st.cash.n} ${st.cash.n === 1 ? 'pago' : 'pagos'}</span>
        <span><i class="sw pay-card"></i>💳 Tarjeta <strong>${formatEuros(st.card.income)}</strong> · ${kp} % · ${st.card.n} ${st.card.n === 1 ? 'pago' : 'pagos'}</span>
      </div>
      ${st.splitCount ? `<p class="hint">${st.splitCount} cuenta(s) dividida(s): cada parte cuenta en su método. Por eso el número de pagos puede ser mayor que el de ventas.</p>` : ''}
    </section>`;

  // Ventas por hora: barras verticales (un color: magnitud)
  const maxH = Math.max(...st.hours.map(h => h.income), 1);
  const cmpOn = state.hourMode === 'cmp';
  const hoursChart = cmpOn ? renderHourCompare() : `
    <section class="card">
      <h2>Ventas por hora</h2>
      ${hourModeToggle()}
      <p class="hint">Ingresos por franja horaria (hora de España). Toca una barra para ver el detalle.</p>
      <div class="vbars" role="img" aria-label="Ingresos por hora">
        ${st.hours.map(h => `
          <div class="vcol" data-tip="${pad2(h.h)}:00–${pad2((h.h + 1) % 24)}:00 · ${formatEuros(h.income)} · ${h.n} ${h.n === 1 ? 'venta' : 'ventas'}">
            <span class="vval">${h.income ? Math.round(h.income / 100) + '€' : ''}</span>
            <div class="vbar ${st.peak && h.h === st.peak.h ? 'peak' : ''}" style="height:${h.income ? Math.max(4, (h.income / maxH) * 100) : 0}%"></div>
            <span class="vlab">${pad2(h.h)}h</span>
          </div>`).join('')}
      </div>
    </section>`;

  // Por jornada (solo toda la feria)
  const dayRows = st.byDay.filter(d => d.count || d.closedAt);
  const maxD = Math.max(...dayRows.map(d => d.income), 1);
  const byDay = !limited && dayRows.length ? `
    <section class="card">
      <h2>Ventas por jornada</h2>
      <div class="hbars">
        ${dayRows.map(d => `
          <div class="hrow" data-tip="Jornada ${d.n}: ${formatEuros(d.income)} · ${d.count} ventas · efectivo ${formatEuros(d.cash)} · tarjeta ${formatEuros(d.card)}">
            <span class="hname">Jornada ${d.n} · ${esc(dayLabel(dayKey(d.openedAt)).split(',')[0])}</span>
            <div class="htrack"><div class="hbar" style="width:${(d.income / maxD) * 100}%"></div></div>
            <span class="hval">${formatEuros(d.income)} <small>${d.count} ventas${d.diff !== null && d.diff !== 0 ? ` · caja ${d.diff > 0 ? '+' : '−'}${formatEuros(Math.abs(d.diff))}` : ''}</small></span>
          </div>`).join('')}
      </div>
    </section>` : '';

  // Productos: ranking
  const sortKey = state.statsSort;
  const rows = [...st.productRows].sort((a, b) => sortKey === 'units' ? b.units - a.units : sortKey === 'margin' ? (b.margin ?? -Infinity) - (a.margin ?? -Infinity) : b.income - a.income);
  const metric = r => sortKey === 'units' ? r.units : sortKey === 'margin' ? (r.margin ?? 0) : r.income;
  const maxP = Math.max(...rows.map(r => Math.max(0, metric(r))), 1);
  const products = `
    <section class="card">
      <h2>Productos</h2>
      <div class="seg" role="radiogroup" aria-label="Ordenar productos">
        <button class="${sortKey === 'income' ? 'sel' : ''}" data-action="stats-sort" data-s="income">Por ingresos</button>
        <button class="${sortKey === 'units' ? 'sel' : ''}" data-action="stats-sort" data-s="units">Por unidades</button>
        <button class="${sortKey === 'margin' ? 'sel' : ''}" data-action="stats-sort" data-s="margin">Por margen</button>
      </div>
      <div class="hbars">
        ${rows.map((r, i) => `
          <div class="hrow" data-tip="${esc(r.name)}: ${r.units} ud. · ${formatEuros(r.income)} · ${Math.round(r.share * 100)} % de los ingresos${r.margin !== null ? ` · margen ${formatEuros(r.margin)}` : ' · falta el coste'}">
            <span class="hname">${i + 1}. ${esc(r.name)}</span>
            <div class="htrack"><div class="hbar" style="width:${Math.max(0, metric(r)) / maxP * 100}%"></div></div>
            <span class="hval">${sortKey === 'units' ? `${r.units} ud.` : sortKey === 'margin' ? (r.margin !== null ? formatEuros(r.margin) : '<small>falta coste</small>') : formatEuros(r.income)}
              <small>${sortKey === 'units' ? formatEuros(r.income) : `${r.units} ud. · ${Math.round(r.share * 100)} %`}</small></span>
          </div>`).join('')}
      </div>
      ${st.notSold.length ? `<p class="hint">Sin ventas${per ? ' en esas horas' : scope ? ' en esta jornada' : ''}: ${esc(st.notSold.join(', '))}.</p>` : ''}
    </section>`;

  // Costes y beneficio
  const c = st.cost;
  const costs = `
    <section class="card">
      <h2>Costes y beneficio</h2>
      <dl class="cash-sum">
        <div><dt>Ingresos por productos</dt><dd>${formatEuros(st.income)}</dd></div>
        <div><dt>Coste estimado de lo vendido</dt><dd>${c.complete ? '− ' + formatEuros(c.known) : `<span class="warn-text">incompleto</span>`}</dd></div>
        <div><dt>Margen bruto estimado</dt><dd>${c.grossMargin !== null ? formatEuros(c.grossMargin) : '—'}</dd></div>
      </dl>
      ${c.complete ? '' : `<p class="warn-box">Falta el coste por unidad de: <strong>${esc(st.productRows.filter(p => p.missingCostUnits).map(p => p.name).join(', '))}</strong>. Sin él, el margen no se puede calcular entero. Ponlos en Ajustes → Carta (solo cuenta para ventas nuevas).</p>`}
      ${per ? '<p class="hint">Por horas no se restan los gastos: son de la jornada o de toda la feria.</p>' : `<dl class="cash-sum">
        <div><dt>${scope ? 'Gastos de caja de esta jornada' : 'Gastos reales apuntados (socios + caja)'}</dt><dd>− ${formatEuros(st.realExpenses)}</dd></div>
        ${scope ? '' : `<div class="change"><dt>Beneficio real (con propinas)</dt><dd class="${st.income + st.tips - st.realExpenses < 0 ? 'neg' : ''}">${formatEuros(st.income + st.tips - st.realExpenses)}</dd></div>`}
      </dl>`}
      <p class="hint">El <strong>beneficio real</strong> (el del reparto) usa los gastos apuntados en «Gastos». El <strong>coste por unidad</strong> solo sirve para ver qué productos dejan más margen: no se resta otra vez, para no contar dos veces lo mismo.${scope ? ' Los gastos de los socios son de toda la feria y no se asignan a una jornada.' : ''}</p>
    </section>`;

  return `<div class="stats">${filters}${kpis}${methods}${hoursChart}${byDay}${products}${renderServed(st)}${costs}${renderCompare(computeStats(state.sales, state.expenses, state.products, state.days, null))}</div>`;
}

// Tooltip para las gráficas (ratón o toque)
function showTip(el) {
  const tip = document.getElementById('tip'); if (!tip) return;
  tip.textContent = el.dataset.tip;
  const r = el.getBoundingClientRect();
  tip.classList.add('show');
  const tw = tip.offsetWidth;
  tip.style.left = Math.max(8, Math.min(window.innerWidth - tw - 8, r.left + r.width / 2 - tw / 2)) + 'px';
  tip.style.top = Math.max(8, r.top - tip.offsetHeight - 8) + 'px';
}
function hideTip() { document.getElementById('tip')?.classList.remove('show'); }
let tipShownAt = 0;
document.addEventListener('pointerover', e => { const el = e.target.closest('[data-tip]'); if (el) { showTip(el); tipShownAt = Date.now(); } });
document.addEventListener('pointerout', e => { if (e.pointerType === 'mouse' && e.target.closest('[data-tip]')) hideTip(); });
document.addEventListener('click', e => { const el = e.target.closest('[data-tip]'); if (el) { showTip(el); tipShownAt = Date.now(); } else hideTip(); }, true);
document.addEventListener('scroll', () => { if (Date.now() - tipShownAt > 400) hideTip(); }, true);

// ---------- Historial y anulaciones ----------
async function loadSales() {
  try {
    state.sales = await db.getAllSales();
    state.salesLoaded = true;
    state.salesCount = state.sales.length;
    if (state.view === 'history' || onExpenses() || state.view === 'stats' || state.view === 'kitchen' || state.view === 'recent') { kitchenNoteSeen(); render(); }
  } catch (err) { showError('No se ha podido leer el historial: ' + err.message); }
}

const methodLabel = m => m === 'card' ? 'Tarjeta' : m === 'cash' ? 'Efectivo' : m === 'split' ? 'Cuenta dividida' : m;
const shortId = id => id.slice(0, 8).toUpperCase();

function renderHistory() {
  if (!state.salesLoaded) return '<div class="loading">Cargando historial…</div>';
  const sales = [...state.sales].sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  if (!sales.length) return `<div class="history">${totalsToggle()}${state.histTotals ? renderDaysHistory() : ''}<p class="empty">Todavía no hay ventas registradas.</p></div>`;
  const days = [...new Set(sales.map(s => dayKey(s.createdAt)))];
  if (state.histDay && !days.includes(state.histDay)) state.histDay = null;
  const shownDays = state.histDay ? [state.histDay] : days;
  const m = state.histMethod;
  const sumOf = (list, f) => list.reduce((a, s) => a + f(s), 0);
  const groups = shownDays.map(day => {
    const all = sales.filter(s => dayKey(s.createdAt) === day);
    const list = m === 'all' ? all : all.filter(s => paymentsOf(s).some(p => p.method === m));
    const amt = (s, mm) => paymentsOf(s).filter(p => p.method === mm).reduce((a, p) => a + p.amountCents, 0);
    if (!list.length) return '';
    const valid = list.filter(s => s.status !== 'void');
    const validReal = valid.filter(s => !s.adjust);
    const income = m === 'all' ? sumOf(valid, s => s.totalCents) : sumOf(valid, s => amt(s, m));
    const tips = sumOf(valid, s => s.tipCents || 0);
    const cardV = validReal.filter(s => paymentsOf(s).some(p => p.method === 'card')), cashV = validReal.filter(s => paymentsOf(s).some(p => p.method === 'cash'));
    const voided = list.filter(s => s.status === 'void' && !s.adjust).length;
    return `
    <section class="day">
      <h3 class="day-head">${esc(dayLabel(day))}</h3>
      ${!state.histTotals ? '' : `<div class="day-totals ${locked() ? '' : 'clickable'}" ${locked() ? '' : `data-action="hist-edit-day" data-day="${esc(day)}" role="button" tabindex="0" aria-label="Editar efectivo y tarjeta de este día"`}>
        <div class="dt-main"><span>${validReal.length} ${validReal.length === 1 ? 'venta' : 'ventas'} ${m === 'card' ? 'con tarjeta' : m === 'cash' ? 'en efectivo' : (valid.length === 1 ? 'válida' : 'válidas')}</span><strong>${formatEuros(income)}</strong></div>
        ${m === 'all' ? `
        <div class="dt-split">
          <span class="mbadge cash">💶 Efectivo ${cashV.length} · <b>${formatEuros(sumOf(valid, s => amt(s, 'cash')))}</b></span>
          <span class="mbadge card">💳 Tarjeta ${cardV.length} · <b>${formatEuros(sumOf(valid, s => amt(s, 'card')))}</b></span>
        </div>` : ''}
        <div class="dt-extra">Propinas ${formatEuros(tips)}${voided ? ` · <span class="void-txt">${voided} anulada(s), no cuentan</span>` : ''}${locked() ? '' : ' · <span class="link">✏️ Editar</span>'}</div>
      </div>`}
      <ul class="sales">${list.map(s => `
        <li><button class="sale-row ${s.status === 'void' ? 'is-void' : ''}" data-action="open-sale" data-id="${esc(s.id)}">
          <span class="s-time">${s.orderNo ? `<b class="s-no">#${s.orderNo}</b> ` : ''}${timeLabel(s.createdAt)}</span>
          <span class="s-items">${esc(s.items.map(i => `${i.qty}× ${i.name}`).join(', '))}</span>
          <span class="s-meth">${s.method === 'split' ? `<span class="mbadge split">➗ Dividida ${s.payments.length}</span>${['cash', 'card'].map(mm => { const n = s.payments.filter(p => p.method === mm).length; return n ? `<span class="mbadge ${mm}">${mm === 'card' ? '💳' : '💶'} ${n}</span>` : ''; }).join('')}` : `<span class="mbadge ${s.method}">${s.method === 'card' ? '💳 Tarjeta' : '💶 Efectivo'}</span>`}${s.tipCents ? ` +${formatEuros(s.tipCents)} propina` : ''}</span>
          <span class="s-total">${formatEuros(s.totalCents)}</span>
          ${s.status === 'void' ? '<span class="tag void">ANULADA</span>' : ''}
        </button></li>`).join('')}
      </ul>
    </section>`;
  }).join('');
  return `
  <div class="history">
    <div class="method-filter" role="radiogroup" aria-label="Filtrar por método de pago">
      <button class="mf ${m === 'all' ? 'sel' : ''}" data-action="hist-method" data-m="all">Todas</button>
      <button class="mf card ${m === 'card' ? 'sel' : ''}" data-action="hist-method" data-m="card">💳 Tarjeta</button>
      <button class="mf cash ${m === 'cash' ? 'sel' : ''}" data-action="hist-method" data-m="cash">💶 Efectivo</button>
    </div>
    <div class="day-filter">
      <button class="chip-btn ${!state.histDay ? 'sel' : ''}" data-action="hist-day" data-day="">Todos los días</button>
      ${days.map(d => `<button class="chip-btn ${state.histDay === d ? 'sel' : ''}" data-action="hist-day" data-day="${d}">${esc(dayLabel(d))}</button>`).join('')}
    </div>
    <p class="hint">Toca una venta para ver el detalle o anularla. Las ventas anuladas se conservan, marcadas, y no cuentan en totales ni estadísticas.</p>
    ${groups.trim() ? groups : `<p class="empty">No hay ventas ${m === 'card' ? 'con tarjeta' : 'en efectivo'}${state.histDay ? ' ese día' : ''}.</p>`}
    ${totalsToggle()}
    ${state.histTotals ? renderDaysHistory() : ''}
  </div>`;
}

function renderSaleDetail() {
  const s = state.sales.find(x => x.id === state.openSaleId);
  if (!s) { state.openSaleId = null; return ''; }
  const isVoid = s.status === 'void';
  return `
  <div class="overlay">
    <div class="detail" role="dialog" aria-label="Detalle de la venta">
      <div class="detail-head">
        <h2>${s.orderNo ? `Pedido ${s.orderNo}` : `Venta ${shortId(s.id)}`}${s.invoiceNo ? ` <small class="inv-no">Factura ${esc(s.invoiceNo)}</small>` : ''}</h2>
        <button class="btn ghost" data-action="close-sale">Cerrar ✕</button>
      </div>
      ${isVoid ? `<p class="void-banner">ANULADA el ${esc(fullLabel(s.voidedAt))}${s.voidReason ? `<br>Motivo: ${esc(s.voidReason)}` : ''}<br>No cuenta en totales ni estadísticas.</p>` : '<p class="ok-banner">Venta válida</p>'}
      <p class="muted">${esc(fullLabel(s.createdAt))}${s.by ? ` · cobró <strong>${esc(s.by)}</strong>` : ''}</p>
      <table class="items">
        <thead><tr><th>Producto</th><th>Cant.</th><th>Precio</th><th>Importe</th></tr></thead>
        <tbody>${s.items.map(i => `<tr><td>${esc(i.name)}${i.special ? ` <small class="special">precio especial${i.listPriceCents !== null && i.listPriceCents !== undefined && i.listPriceCents !== i.unitPriceCents ? ` (normal ${formatEuros(i.listPriceCents)})` : ''}</small>` : ''}</td><td>${i.qty}</td><td>${formatEuros(i.unitPriceCents)}</td><td>${formatEuros(i.lineTotalCents)}</td></tr>`).join('')}</tbody>
      </table>
      <dl class="cash-sum">
        ${s.discountCents ? `<div><dt>Descuentos aplicados</dt><dd>− ${formatEuros(s.discountCents)}</dd></div>` : ''}
        <div><dt>Total productos</dt><dd>${formatEuros(s.totalCents)}</dd></div>
        <div><dt>Método de pago</dt><dd>${methodLabel(s.method)}${s.methodFix ? ` <small>(cambiado: antes ${methodLabel(s.methodFix.from)})</small>` : ''}</dd></div>
        ${s.method === 'split' ? s.payments.map((p, i) => `<div><dt>Parte ${i + 1} · ${methodLabel(p.method)}</dt><dd>${formatEuros(p.amountCents)}${p.method === 'cash' ? ` <small>(entregó ${formatEuros(p.cashGivenCents)}, cambio ${formatEuros(p.changeCents)})</small>` : ''}</dd></div>`).join('') : ''}
        ${s.method === 'cash' ? `
        <div><dt>Efectivo entregado</dt><dd>${formatEuros(s.cashGivenCents)}</dd></div>
        <div><dt>Cambio devuelto</dt><dd>${formatEuros(s.changeCents)}</dd></div>` : ''}
        <div><dt>Propina</dt><dd>${formatEuros(s.tipCents || 0)}</dd></div>
      </dl>
      <p class="muted small">Identificador: ${esc(s.id)}</p>
      ${state.printing.enabled && !s.adjust ? `<button class="btn full" data-action="reprint" data-id="${esc(s.id)}">🖨 Imprimir ticket${saleNeedsTicket(s) ? '' : ' (no lleva comida)'}</button>` : ''}
      ${s.adjust ? '<p class="hint">Es un ajuste de cierre de caja. Para cambiarlo, edita el cierre de ese día.</p>' : ''}
      ${!s.adjust && !isVoid && !locked() && (s.method === 'cash' || s.method === 'card') ? `<button class="btn full" data-action="sale-method" data-id="${esc(s.id)}">${s.method === 'card' ? '💶 Se pagó en efectivo: cambiar a efectivo' : '💳 Se pagó con tarjeta: cambiar a tarjeta'}</button>` : ''}
      ${isVoid ? '' : `<button class="btn danger full" data-action="void-sale" data-id="${esc(s.id)}">Anular esta venta</button>`}
    </div>
  </div>`;
}

function renderModal(m) {
  return `
  <div class="overlay modal-layer">
    <div class="modal" role="alertdialog" aria-label="${esc(m.title)}">
      <h2>${esc(m.title)}</h2>
      ${m.html}
      <div class="modal-btns ${m.noCancel ? 'single' : ''}">
        ${m.noCancel ? '' : `<button class="btn" data-action="modal-cancel">${esc(m.cancelLabel || 'Volver')}</button>`}
        <button id="modalConfirm" class="btn ${m.danger ? 'danger' : 'primary'}" data-action="modal-confirm">${esc(m.confirmLabel || 'Aceptar')}</button>
      </div>
    </div>
  </div>`;
}

/** Corrige cómo se pagó una venta (efectivo ↔ tarjeta). Solo encargado. */
function askChangeMethod(id) {
  const s = state.sales.find(x => x.id === id);
  if (!s || s.status === 'void' || locked()) return;
  const to = s.method === 'card' ? 'cash' : 'card';
  state.modal = { title: `¿Cambiar a ${methodLabel(to).toLowerCase()}?`, confirmLabel: 'Sí, cambiar',
    html: `<p>Pedido ${s.orderNo ?? shortId(s.id)} · <strong>${formatEuros(s.totalCents + (s.tipCents || 0))}</strong> · ${timeLabel(s.createdAt)}</p>
      <p>Pasará de <strong>${methodLabel(s.method)}</strong> a <strong>${methodLabel(to)}</strong>. Cambian los totales de efectivo y tarjeta del día, los datos y el Excel.</p>
      ${to === 'card' ? '<p class="hint">Solo es un apunte: no cobra nada en el datáfono.</p>' : ''}`,
    onConfirm: async () => {
      state.modal = null;
      const fix = { from: s.method, at: new Date().toISOString(), by: currentProfile() ? currentProfile().name : null };
      const total = s.totalCents + (s.tipCents || 0);
      const patch = to === 'cash' ? { method: 'cash', payments: null, cashGivenCents: total, changeCents: 0, methodFix: fix }
        : { method: 'card', payments: null, cashGivenCents: null, changeCents: null, methodFix: fix };
      try {
        const u = await db.patchSale(id, () => patch);
        const i = state.sales.findIndex(x => x.id === id);
        if (i >= 0) state.sales[i] = u && u.id ? u : { ...state.sales[i], ...patch };
        // Si la jornada ya está cerrada, recalcula lo esperado y el descuadre
        const d = state.days.find(x => x.id === s.dayId);
        if (d && d.closedAt) {
          const sm = daySummary(d, state.sales, state.expenses);
          Object.assign(d, { expectedCents: sm.expectedCashCents, diffCents: d.countedCents - sm.expectedCashCents, summary: sm });
          await saveDays();
        }
        render(); toast(`Cambiado a ${methodLabel(to).toLowerCase()}.`);
      } catch (err) { showError('No se ha podido cambiar: ' + err.message); render(); }
    } };
  render();
}
function askVoid(id) {
  const s = state.sales.find(x => x.id === id);
  if (!s || s.status === 'void') { toast('Esta venta ya está anulada.'); return; }
  state.modal = {
    title: '¿Anular esta venta?',
    danger: true,
    confirmLabel: 'Sí, anular',
    html: `
      <p><strong>${formatEuros(s.totalCents)}</strong> · ${methodLabel(s.method)} · ${timeLabel(s.createdAt)}</p>
      <p class="warn-box">Anular <strong>solo marca el registro</strong> como no válido para que no cuente.
        <strong>No devuelve dinero</strong> al cliente${paymentsOf(s).some(p => p.method === 'card') ? ' ni <strong>revierte el cobro en el datáfono</strong>: si hay que devolverlo, hazlo desde el datáfono' : ': si hay que devolver efectivo, hazlo a mano'}.</p>
      <p class="hint">No confundir con «Cancelar pedido», que solo vacía un pedido que aún no se ha cobrado.</p>
      <label class="field"><span>Motivo (opcional)</span><input id="voidReason" type="text" placeholder="Ej.: me equivoqué de producto"></label>`,
    onConfirm: () => doVoid(id),
  };
  render();
}

async function doVoid(id) {
  if (state.voiding) return;          // evita doble pulsación
  state.voiding = true;
  const btn = document.getElementById('modalConfirm');
  if (btn) { btn.disabled = true; btn.textContent = 'Anulando…'; }
  const reason = (document.getElementById('voidReason')?.value || '').trim();
  try {
    const r = await db.voidSale(id, reason, null);
    state.modal = null;
    if (r.notFound) toast('No se ha encontrado la venta.', 'error');
    else {
      const i = state.sales.findIndex(x => x.id === id);
      if (i >= 0 && r.sale) state.sales[i] = r.sale;
      toast(r.already ? 'Esta venta ya estaba anulada.' : 'Venta anulada. No se ha devuelto dinero automáticamente.');
    }
  } catch (err) {
    state.modal = null;
    showError('No se ha podido anular: ' + err.message);
  } finally {
    state.voiding = false;
    render();
  }
}

// ---------- Eventos ----------
async function onClick(e) {
  const el = e.target.closest('[data-action]');
  if (!el || el.disabled) return;
  const a = el.dataset.action;
  if (a === 'dismiss-success') {
    if (el.classList.contains('overlay') && e.target !== el) return; // solo fondo o botón
    state.lastSale = null; render(); return;
  }
  switch (a) {
    case 'add': addToOrder(el.dataset.id); break;
    case 'inc': changeQty(el.dataset.id, 1); break;
    case 'dec': changeQty(el.dataset.id, -1); break;
    case 'remove': removeLine(el.dataset.id); break;
    case 'cancel-order': cancelOrder(); break;
    case 'checkout': goCheckout(); break;
    case 'back': backToOrder(); break;
    case 'method': selectMethod(el.dataset.m); break;
    case 'quick': {
      state.draft.cash.givenText = centsToInput(parseInt(el.dataset.v, 10));
      state.draft.cash.forTotal = payTotal();
      if (state.draft.cash.tipMode === 'partial') state.draft.cash.target = 'tip';
      saveDraft(); render(); break;
    }
    case 'tipmode': {
      state.draft.cash.tipMode = el.dataset.t;
      if (el.dataset.t !== 'partial') state.draft.cash.tipText = '';
      state.draft.cash.target = el.dataset.t === 'partial' && state.draft.cash.givenText ? 'tip' : 'given';
      saveDraft(); render();
      break;
    }
    case 'cash-target': state.draft.cash.target = el.dataset.t; saveDraft(); render(); break;
    case 'key': cashKey(el.dataset.k); break;
    case 'day-open': openDay(); break;
    case 'day-add-expense': if (locked()) break; state.dayForm = null; state.view = 'settings'; state.setSec = 'gastos';
      state.expenseForm = { ...newExpenseForm(), partnerId: CAJA, dayId: el.dataset.id }; loadSales(); render(); break;
    case 'exp-day': if (!state.expenseForm) state.expenseForm = newExpenseForm(); state.expenseForm.dayId = el.dataset.id; render(); break;
    case 'exp-who': if (!state.expenseForm) state.expenseForm = newExpenseForm(); state.expenseForm.partnerId = el.dataset.id; render(); break;
    case 'exp-save': saveExpense(); break;
    case 'export-excel': exportExcel(); break;
    case 'set-sec': state.setSec = el.dataset.sec; if (state.setSec === 'gastos') loadSales(); render(); break;
    case 'print-enable': setPrinting(el.dataset.on === '1'); break;
    case 'print-connect': connectPrinter(el.dataset.mode); break;
    case 'print-pref-conn': printer.setPrefs({ conn: el.dataset.v }); render(); break;
    case 'fiscal-enable': saveFiscal({ enabled: el.dataset.on === '1' }); break;
    case 'fiscal-edit': { const f = state.fiscal || {}; state.fiscalForm = { tradeName: f.tradeName || '', name: f.name || '', nif: f.nif || '', address: f.address || '', vat: Number.isInteger(f.vatBp) ? String(f.vatBp / 100).replace('.', ',') : '' }; render(); break; }
    case 'fiscal-cancel': state.fiscalForm = null; render(); break;
    case 'fiscal-save': submitFiscal(); break;
    case 'print-forget': printer.setPrefs({ hasPrinter: false }); toast('Este aparato ya no intentará imprimir.'); render(); break;
    case 'print-pref-width': printer.setPrefs({ width: +el.dataset.v }); render(); break;
    case 'print-pref-plain': printer.setPrefs({ plain: el.dataset.v === '1' }); render(); break;
    case 'print-test': testPrint(); break;
    case 'tt-edit': if (locked()) break; state.ticketTextForm = { ...(state.ticketText || {}) }; render(); break;
    case 'tt-cancel': state.ticketTextForm = null; render(); break;
    case 'tt-save': if (locked()) break; saveTicketText(); break;
    case 'reprint': { const s = state.sales.find(x => x.id === el.dataset.id) || (state.lastSale && state.lastSale.id === el.dataset.id ? state.lastSale : null); if (s) printSale(s, false); break; }
    case 'hour-mode': state.hourMode = el.dataset.m; render(); break;
    case 'hour-cum': state.hourCum = el.dataset.on === '1'; render(); break;
    case 'cmp-day': { const ids = new Set(state.cmpDays || []); if (ids.has(el.dataset.id)) ids.delete(el.dataset.id); else ids.add(el.dataset.id); state.cmpDays = [...ids]; render(); break; }
    case 'stats-scope': state.statsScope = el.dataset.id || null; state.statsPeriod = null; render(); break;
    case 'stats-period': if (state.statsPeriod) { state.statsPeriod = null; render(); break; } state.statsPeriod = defaultPeriod(); render(); break;
    case 'period-quick': state.statsPeriod = quickPeriod(el.dataset.h); render(); break;
    case 'comp-edit': startCompEdit(el.dataset.id); break;
    case 'line-price': startLinePrice(el.dataset.id); break;
    case 'open-biz': openBusiness(el.dataset.id); break;
    case 'switch-biz': if (locked()) { askPin(() => switchBusiness()); break; } switchBusiness(); break;
    case 'biz-rename': { const b = state.businesses.find(x => x.id === el.dataset.id); state.bizEdit = { id: b.id, name: b.name }; render(); document.getElementById('bizName')?.select(); break; }
    case 'biz-add': state.bizEdit = { id: null, name: '' }; render(); document.getElementById('bizName')?.focus(); break;
    case 'biz-cancel': state.bizEdit = null; render(); break;
    case 'biz-save': {
      const name = (document.getElementById('bizName')?.value || '').trim();
      if (!name) { toast('Escribe un nombre.', 'error'); break; }
      if (state.businesses.some(x => x.name.toLowerCase() === name.toLowerCase() && x.id !== state.bizEdit.id)) { toast('Ya hay un negocio con ese nombre.', 'error'); break; }
      if (state.bizEdit.id) {
        const b = state.businesses.find(x => x.id === state.bizEdit.id);
        if (CLOUD) {
          await loadCloud();
          if (!(await cloud.currentUser(b.id))) { toast('Para renombrarlo, entra antes en el negocio con su código.', 'error'); break; }
          cloud.renameInDirectory(b.id, name).catch(err => toast('No se ha podido guardar el nombre: ' + err.message, 'error'));
        }
        b.name = name; delete b.provisional;
      } else { const id = 'n-' + uuid().slice(0, 8); state.businesses.push({ id, name, dbName: 'caja-' + id, claimed: false }); }
      saveRegistry(); state.bizEdit = null; render(); toast('Negocio guardado.');
      break;
    }
    case 'pin': pinKey(el.dataset.k); break;
    case 'custom-open': openCustom(); break;
    case 'wipe-ask': askWipe(); break;
    case 'err-clear': try { localStorage.removeItem(ERR_KEY); } catch { /* nada */ } alerts.clear(); drawAlerts(); render(); break;
    case 'err-copy': { const t = errLog().map(e => `${e.at} · ${e.kind} · ${e.text}\n${e.detail}\n${e.version} · ${e.ua}`).join('\n\n'); try { await navigator.clipboard.writeText(t); toast('Errores copiados: pégalos en un mensaje.'); } catch { toast('No se ha podido copiar. Haz una captura de pantalla.', 'error'); } break; }
    case 'health-test': reportError('prueba', 'Esto es un aviso de prueba: así se verá si algo falla.', new Error('Prueba del sistema de avisos'), 'warn'); break;
    case 'pick-opt': state.choicePick.picks[el.dataset.g] = el.dataset.id; render(); break;
    case 'pick-add': pickAdd(); break;
    case 'pick-cancel': state.choicePick = null; render(); break;
    case 'cg-add': syncGroupLabels(); state.compEdit.groups.push({ id: 'g' + uuid().slice(0, 6), label: '', opts: [] }); render(); break;
    case 'cg-del': syncGroupLabels(); state.compEdit.groups = state.compEdit.groups.filter(g => g.id !== el.dataset.g); render(); break;
    case 'cg-opt': { syncGroupLabels(); const g = state.compEdit.groups.find(x => x.id === el.dataset.g); if (g) { const id = el.dataset.id; g.opts = g.opts.includes(id) ? g.opts.filter(x => x !== id) : [...g.opts, id]; } render(); break; }
    case 'sort-grid': if (locked()) { state.sortingGrid = false; render(); break; } state.sortingGrid = el.dataset.on === '1'; render(); break;
    case 'day-open-skip': openDay(true); break;
    case 'code-back': state.codeForm = null; switchBusiness(); break;
    case 'code-mode': state.codeForm = { mode: el.dataset.m, text: '', first: null, error: null, busy: false }; render(); break;
    case 'biz-logout': askLogout(); break;
    case 'split-start': askSplit(); break;
    case 'split-n': startSplit(parseInt(el.dataset.n, 10)); break;
    case 'split-remove': removeSplit(); break;
    case 'split-part': selectPart(parseInt(el.dataset.i, 10)); break;
    case 'split-pay': payPart(); break;
    case 'split-undo': undoPart(parseInt(el.dataset.i, 10)); break;
    case 'lp-save': saveLinePrice(); break;
    case 'lp-normal': setLinePrice(null); break;
    case 'lp-free': setLinePrice(0); break;
    case 'lp-cancel': state.linePrice = null; render(); break;
    case 'comp-qty': { syncGroupLabels(); const c = state.compEdit; const id = el.dataset.id; c.comps[id] = Math.max(0, Math.min(20, (c.comps[id] || 0) + parseInt(el.dataset.d, 10))); render(); break; }
    case 'comp-save': saveCompEdit(); break;
    case 'comp-cancel': state.compEdit = null; render(); break;
    case 'edition-finish': askFinishEdition(); break;
    case 'edition-excel': exportExcel(el.dataset.id); break;
    case 'compare-with': state.compareWith = el.dataset.id || null; render(); break;
    case 'stats-sort': state.statsSort = el.dataset.s; render(); break;
    case 'xl-sheet': state.excelPreview.sheet = parseInt(el.dataset.i, 10); render(); document.querySelector('.xl-table-wrap')?.scrollTo(0, 0); break;
    case 'xl-close': state.excelPreview = null; render(); break;
    case 'xl-download': downloadExcel(); break;
    case 'exp-void': askVoidExpense(el.dataset.id); break;
    case 'exp-edit': startEditExpense(el.dataset.id); break;
    case 'exp-mark-paid': startEditExpense(el.dataset.id); if (state.expenseEdit) { state.expenseEdit.markPaid = true; state.expenseEdit.partnerId = null; render(); } break;
    case 'exp-edit-who': state.expenseEdit.partnerId = el.dataset.id; render(); break;
    case 'exp-edit-save': saveEditExpense(); break;
    case 'exp-edit-cancel': state.expenseEdit = null; render(); break;
    case 'partner-detail': state.partnerDetail = el.dataset.id; render(); break;
    case 'partner-detail-close': state.partnerDetail = null; render(); break;
    case 'day-close-start': if (locked()) break; startCloseDay(); break;
    case 'unlock': askPin(() => { toast(`${currentProfile().name}: ya puedes verlo todo.`); render(); }); break;
    case 'change-profile': changeProfile(); break;
    case 'pick-profile': pickProfile(el.dataset.id); break;
    case 'prof-first': if (profilesOn()) break; askProfileForm(null, true); break;
    case 'prof-add': if (locked()) break; askProfileForm(); break;
    case 'prof-edit': if (locked()) break; askProfileForm(state.profiles.find(p => p.id === el.dataset.id)); break;
    case 'prof-pin': if (locked()) break; askProfilePin(el.dataset.id); break;
    case 'prof-del': if (locked()) break; askProfileDelete(el.dataset.id); break;
    case 'prof-off': if (locked()) break; askProfilesOff(); break;
    case 'pinpad': pinPadKey(el.dataset.k); break;
    case 'pinpad-cancel': state.pinPad = null; render(); break;

    case 'day-close-confirm': confirmCloseDay(); break;
    case 'day-close-cancel': state.dayForm = null; render(); break;
    case 'day-closed-ok': state.dayForm = null; render(); break;
    case 'day-edit-start': if (locked()) break; startEditDay(el.dataset.id); break;
    case 'hist-totals': state.histTotals = !state.histTotals; render(); break;
    case 'hist-edit-day': editDayFromHistory(el.dataset.day); break;
    case 'day-edit-cancel': state.dayForm = null; render(); break;
    case 'day-edit-save': saveEditDay(); break;
    case 'day-edit-field': if (state.dayForm && state.dayForm.mode === 'edit') { state.dayForm.field = el.dataset.f; render(); } break;
    case 'day-edit-recalc': if (state.dayForm && state.dayForm.mode === 'edit') { state.dayForm.recalc = !state.dayForm.recalc; render(); } break;
    case 'confirm': confirmSale(); break;
    case 'sheet': state.sheetOpen = el.dataset.open === '1'; render(); break;
    case 'view':
      if (locked() && !LOCKED_VIEWS.includes(el.dataset.view)) { askPin(() => { state.view = el.dataset.view; if (['history', 'stats'].includes(state.view)) loadSales(); render(); }); break; }
      state.view = el.dataset.view; state.sheetOpen = false;
      if (state.view === 'recent') loadSales();
      if (state.view === 'expenses') { state.view = 'settings'; state.setSec = 'gastos'; }
      if (state.view === 'settings') refreshStorageInfo();
      if (state.view === 'history' || onExpenses() || state.view === 'stats' || state.view === 'kitchen') loadSales();
      kitchenWatch();
      render(); break;
    case 'ticket-toggle': { state.draft.ticket = !ticketWanted(order()); saveDraft(); render(); break; }
    case 'print-always': setPrinting(true, el.dataset.on === '1'); break;
    case 'kitchen-enable': setKitchen(el.dataset.on === '1'); break;
    case 'k-line': kitchenToggleLine(el.dataset.id, +el.dataset.i); break;
    case 'k-all': kitchenAllDone(el.dataset.id); break;
    case 'k-undo': kitchenUndo(el.dataset.id); break;
    case 'k-sound': enableSound(); break;
    case 'k-station': setMyStation(el.dataset.st); break;
    case 'st-add': if (locked()) break; askStationName(); break;
    case 'st-rename': if (locked()) break; askStationName((state.kitchen.stations || []).find(x => x.id === el.dataset.id)); break;
    case 'st-del': if (locked()) break; askStationDelete(el.dataset.id); break;
    case 'k-only': setKitchenOnly(el.dataset.on === '1'); break;
    case 'hist-day': state.histDay = el.dataset.day || null; render(); break;
    case 'hist-method': state.histMethod = el.dataset.m; render(); break;
    case 'open-sale': {
      // En modo caja solo se pueden abrir las 5 últimas ventas
      if (locked()) { const last5 = state.sales.filter(x => !x.adjust).sort((a, b) => b.createdAt.localeCompare(a.createdAt)).slice(0, 5).map(x => x.id); if (!last5.includes(el.dataset.id)) break; }
      state.openSaleId = el.dataset.id; render(); break;
    }
    case 'close-sale': state.openSaleId = null; render(); break;
    case 'void-sale': askVoid(el.dataset.id); break;
    case 'sale-method': askChangeMethod(el.dataset.id); break;
    case 'modal-cancel': state.modal = null; render(); break;
    case 'modal-confirm': { const m = state.modal; if (m && m.onConfirm) m.onConfirm(); break; }
    case 'partner-add': case 'partner-remove': case 'partner-equal': case 'partner-discard': case 'partner-save': partnerAction(a, el); break;
    case 'move': moveProduct(el.dataset.id, parseInt(el.dataset.dir, 10)); break;
    case 'add-product': addProduct(); break;
    case 'delete-product': deleteProduct(el.dataset.id); break;
    case 'explain-browser':
      state.modal = {
        title: 'Abierta en el navegador',
        html: '<p>Para la feria, añádela a la pantalla de inicio (Compartir → «Añadir a pantalla de inicio») y ábrela <strong>siempre desde ese icono</strong>.</p><p>Los datos guardados en Safari y en el icono son independientes.</p>',
        confirmLabel: 'Entendido', noCancel: true,
        onConfirm: () => { state.modal = null; render(); },
      };
      render();
      break;
  }
}

function onInput(e) {
  const t = e.target;
  if (t.id === 'dayNote' && state.dayForm) { state.dayForm.note = t.value; return; }
  if (t.id === 'editionName') { if (state.modal) state.modal.editionName = t.value; return; }
  if (t.id === 'editConcept' && state.expenseEdit) {
    state.expenseEdit.concept = t.value;
    const b = document.getElementById('editSave'); if (b) b.disabled = !editValid();
    return;
  }
  if (t.id === 'expConcept') {
    if (!state.expenseForm) state.expenseForm = newExpenseForm();
    state.expenseForm.concept = t.value;
    const b = document.getElementById('expSave'); if (b) b.disabled = !expenseFormValid();
    return;
  }
  if (t.dataset.pform) {
    if (!state.partnersForm) state.partnersForm = partnersFormFromSaved();
    const row = state.partnersForm[parseInt(t.dataset.i, 10)];
    if (row) { if (t.dataset.pform === 'name') row.name = t.value; else row.pctText = t.value; }
    updatePartnersStatus();
    return;
  }
  if (t.dataset.input === 'given' || t.dataset.input === 'tip') {
    if (t.dataset.input === 'given') state.draft.cash.givenText = t.value;
    else state.draft.cash.tipText = t.value;
    state.draft.cash.forTotal = order().totalCents;
    state.draft.notice = null;
    saveDraft();
    updateCashUI();
  }
}

function onChange(e) {
  const t = e.target;
  if ((t.id === 'perFrom' || t.id === 'perTo') && state.statsPeriod) { if (t.value) state.statsPeriod = { ...state.statsPeriod, [t.id === 'perFrom' ? 'from' : 'to']: t.value }; render(); return; }
  if (t.classList && t.classList.contains('st-main')) {
    if (!locked()) { const h = new Set(state.kitchen.mainHide || []); if (t.checked) h.delete(t.dataset.pid); else h.add(t.dataset.pid); state.kitchen.mainHide = [...h]; saveKitchenCfg(); }
    return;
  }
  if (t.classList && t.classList.contains('st-prod')) { if (!locked()) toggleStationProduct(t.dataset.st, t.dataset.pid, t.checked); return; }
  if (t.dataset.field && t.dataset.id) {
    updateProductField(t.dataset.id, t.dataset.field, t.type === 'checkbox' ? t.checked : t.value, t);
  }
}

async function refreshStorageInfo() {
  try {
    state.salesCount = await db.countSales();
    state.estimate = await db.storageEstimate();
    if (state.view === 'settings') {
      // repinta solo si no se está escribiendo en un campo
      if (!document.activeElement || document.activeElement.tagName !== 'INPUT') render();
    }
  } catch (e) { /* sin datos */ }
}

// ---------- Arranque ----------
// ---------- Negocios: elegir al abrir ----------
function renderChooser() {
  const be = state.bizEdit;
  return `
  ${window.__CAJA_PREVIEW ? `<div class="preview-bar">Vista previa · datos solo en este navegador</div>` : ''}
  <div class="chooser">
    <h1>¿Con qué negocio trabajas?</h1>
    <p class="hint">Cada negocio guarda sus datos por separado: carta, ventas, socios, gastos y caja.</p>
    <div class="biz-list">${state.businesses.map(b => `
      <div class="biz">
        <button class="biz-btn" data-action="open-biz" data-id="${b.id}"><span class="biz-name">${esc(b.name)}</span>${b.provisional ? '<span class="pending-tag">nombre provisional</span>' : ''}<span class="biz-go">Entrar ›</span></button>
        <button class="link" data-action="biz-rename" data-id="${b.id}">✎ Renombrar</button>
      </div>`).join('')}
    </div>
    <button class="btn" data-action="biz-add">+ Añadir negocio</button>
  </div>
  ${be ? `
  <div class="overlay edit-layer"><div class="detail" role="dialog" aria-label="Nombre del negocio">
    <div class="detail-head"><h2>${be.id ? 'Renombrar negocio' : 'Nuevo negocio'}</h2><button class="btn ghost" data-action="biz-cancel">Cancelar</button></div>
    <label class="field"><span>Nombre</span><input id="bizName" type="text" value="${esc(be.name)}" maxlength="60"></label>
    ${be.id ? '' : '<p class="hint">Empezará vacío: sin productos, sin ventas y con un solo socio al 100 % (se cambia en Ajustes).</p>'}
    <button class="btn primary big full" data-action="biz-save">Guardar</button>
  </div></div>` : ''}
  <div id="toast" class="toast" role="status" aria-live="polite"></div>`;
}

function saveRegistry() { db.registrySet({ businesses: state.businesses }); }

function resetBusinessState() {
  Object.assign(state, {
    ready: false, fatal: null, view: 'sell', products: [], draft: newDraft(), sheetOpen: false, saving: false, lastSale: null,
    salesCount: 0, sales: [], salesLoaded: false, histDay: null, histMethod: 'all', openSaleId: null, modal: null, voiding: false,
    exporting: false, partnerDetail: null, excelPreview: null, statsScope: null, statsSort: 'income', edition: null, editions: [],
    compEdit: null, choicePick: null, compareWith: null, linePrice: null, partners: [], partnersForm: null, days: [], dayForm: null, expenses: [],
    me: null, expenseForm: null, expenseEdit: null, codeForm: null, syncPending: false, sortingGrid: false, fiscal: null, fiscalForm: null, profiles: [], profileId: null, pinPad: null, ticketText: null, ticketTextForm: null, printing: { enabled: false, always: false }, printStatus: null, printBusy: false, kitchen: { enabled: false }, kitchenOnly: false,
  });
}

async function openBusiness(id) {
  const b = state.businesses.find(x => x.id === id); if (!b) return;
  resetBusinessState();
  state.business = b;
  rememberBusiness(b.id);
  db.setDbName(b.dbName);
  render();
  if (CLOUD) {
    try {
      await loadCloud();
      const user = await cloud.currentUser(b.id);
      if (!user) { state.codeForm = { mode: b.claimed ? 'login' : 'create', text: '', first: null, error: null, busy: false }; render(); return; }
      connectCloud(b);
    } catch (err) { state.fatal = 'No se ha podido conectar con la nube: ' + err.message; render(); return; }
  }
  await loadBusiness();
}
function connectCloud(b) {
  const store = cloud.openStore(b.id, {
    onChange: () => scheduleRemoteRefresh(),
    onError: e => reportCloudError(e),
  });
  db.setRemote(store, cloud.SHARED_KEYS);
}
function disconnectCloud() {
  const r = db.getRemote(); if (r) { try { r.close(); } catch { /* nada */ } }
  db.setRemote(null);
}

// ---------- Código del negocio (nube) ----------
function renderCodeScreen() {
  const f = state.codeForm, b = state.business;
  const creating = f.mode === 'create';
  const title = creating ? (f.first === null ? 'Crea el código de este negocio' : 'Repite el código') : 'Código del negocio';
  const dots = Array.from({ length: 6 }, (_, i) => `<span class="pin-dot ${i < f.text.length ? 'on' : ''}"></span>`).join('');
  return `
  <div class="chooser codescreen">
    <button class="btn ghost" data-action="code-back">← Negocios</button>
    <h1>${esc(b.name)}</h1>
    <p class="big-q">${title}</p>
    <p class="hint">${creating ? (f.first === null ? 'Elegid entre vosotros 6 cifras fáciles de recordar (no 123456 ni fechas). Solo quien tenga el código podrá ver y tocar los datos de este negocio.' : 'Escríbelo otra vez para comprobarlo.') : 'Escribe las 6 cifras. Solo se pide la primera vez en este aparato.'}</p>
    <div class="pin-dots" aria-label="${f.text.length} de 6 cifras">${dots}</div>
    ${f.error ? `<p class="warn-text">${esc(f.error)}</p>` : ''}
    ${f.busy ? '<p class="hint">Comprobando…</p>' : ''}
    <div class="keypad pinpad">
      ${['1', '2', '3', '4', '5', '6', '7', '8', '9'].map(k => `<button class="key" data-action="pin" data-k="${k}" ${f.busy ? 'disabled' : ''}>${k}</button>`).join('')}
      <button class="key fn" data-action="pin" data-k="clear" ${f.busy ? 'disabled' : ''}>Borrar</button>
      <button class="key" data-action="pin" data-k="0" ${f.busy ? 'disabled' : ''}>0</button>
      <button class="key fn" data-action="pin" data-k="back" aria-label="Borrar último" ${f.busy ? 'disabled' : ''}>⌫</button>
    </div>
    ${!creating ? '' : '<p class="hint">Si este negocio ya tiene código en otro aparato, pulsa «Ya tiene código».</p><button class="link" data-action="code-mode" data-m="login">Ya tiene código</button>'}
    ${creating ? '' : '<button class="link" data-action="code-mode" data-m="create">Es la primera vez: crear código</button>'}
  </div>
  <div id="toast" class="toast" role="status" aria-live="polite"></div>`;
}
async function pinKey(k) {
  const f = state.codeForm; if (!f || f.busy) return;
  if (k === 'clear') f.text = ''; else if (k === 'back') f.text = f.text.slice(0, -1);
  else if (f.text.length < 6) f.text += k;
  f.error = null;
  render();
  if (f.text.length < 6) return;
  const b = state.business;
  if (f.mode === 'create' && f.first === null) { f.first = f.text; f.text = ''; render(); return; }
  if (f.mode === 'create' && f.text !== f.first) { f.first = null; f.text = ''; f.error = 'Los dos códigos no coinciden. Empieza otra vez.'; render(); return; }
  f.busy = true; render();
  const r = f.mode === 'create' ? await cloud.createCode(b.id, f.text, b.name) : await cloud.signIn(b.id, f.text);
  if (!state.codeForm) return;
  if (!r.ok) { f.busy = false; f.text = ''; if (f.mode === 'create') f.first = null; f.error = r.error; render(); return; }
  b.claimed = true; saveRegistry();
  state.codeForm = null;
  connectCloud(b);
  render();
  await loadBusiness();
  toast(f.mode === 'create' ? 'Código creado. Pásalo solo a quien tenga que entrar.' : 'Dentro. Este aparato ya no te lo volverá a pedir.');
}

function askLogout() {
  const r = db.getRemote();
  const pending = r && r.hasPending();
  state.modal = {
    title: 'Cerrar sesión en este aparato',
    html: `<p>Este aparato dejará de ver «${esc(state.business.name)}» hasta que se vuelva a poner el código. Los datos no se borran: siguen en la nube.</p>
      ${pending ? '<p class="warn-text">⚠ Aún hay cambios sin subir. Espera a tener conexión y a que ponga «En la nube» antes de cerrar sesión.</p>' : ''}`,
    confirmLabel: 'Cerrar sesión', danger: true,
    onConfirm: async () => { const id = state.business.id; state.modal = null; disconnectCloud(); await cloud.logout(id); switchBusiness(); },
  };
  render();
}

// ---------- Avisos de error y diagnóstico ----------
// Barra de avisos fija arriba (fuera de la app, para que se vea aunque una pantalla falle).
const ERR_KEY = 'caja-errores';
const alerts = new Map();           // id → { level: 'error'|'warn', text, detail }
function errLog() { try { return JSON.parse(localStorage.getItem(ERR_KEY) || '[]'); } catch { return []; } }
function reportError(kind, text, err, level = 'error') {
  const detail = err ? String(err.code ? `[${err.code}] ` : '') + String(err.stack || err.message || err) : '';
  const entry = { id: 'e-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), at: new Date().toISOString(), kind, text, detail: detail.slice(0, 1500),
    version: APP_VERSION, business: state.business ? state.business.id : null, view: state.view, online: navigator.onLine, ua: navigator.userAgent.slice(0, 160) };
  const log = [entry, ...errLog()].slice(0, 40);
  try { localStorage.setItem(ERR_KEY, JSON.stringify(log)); } catch { /* sin almacenamiento */ }
  const r = db.getRemote(); if (r && r.logError) r.logError(entry);
  showAlert('err-' + kind, level, text, detail);
  console.error('[Caja]', text, err);
}
function showAlert(id, level, text, detail = '') { alerts.set(id, { level, text, detail }); drawAlerts(); }
function clearAlert(id) { if (alerts.delete(id)) drawAlerts(); }
function drawAlerts() {
  let bar = document.getElementById('alertBar');
  if (!bar) { bar = document.createElement('div'); bar.id = 'alertBar'; bar.setAttribute('role', 'alert'); document.body.prepend(bar); }
  bar.innerHTML = [...alerts.entries()].map(([id, a]) => `
    <div class="alert ${a.level}">
      <span class="alert-text">${a.level === 'error' ? '⚠' : 'ℹ'} ${esc(a.text)}</span>
      ${a.detail ? `<button class="alert-btn" data-alert-detail="${esc(id)}">Detalle</button>` : ''}
      <button class="alert-btn" data-alert-close="${esc(id)}" aria-label="Cerrar aviso">✕</button>
    </div>`).join('');
  // Deja hueco arriba para que el aviso no tape las pestañas ni los botones
  document.documentElement.style.setProperty('--alert-h', bar.offsetHeight + 'px');
}
document.addEventListener('click', e => {
  const c = e.target.closest('[data-alert-close]'); if (c) { clearAlert(c.dataset.alertClose); return; }
  const d = e.target.closest('[data-alert-detail]');
  if (d) {
    const a = alerts.get(d.dataset.alertDetail); if (!a) return;
    state.modal = { title: 'Detalle del error', html: `<p>${esc(a.text)}</p><pre class="err-detail">${esc(a.detail)}</pre><p class="hint">Si se repite, haz una captura de esto y mándasela a quien mantiene la app. También queda guardado en Ajustes → Datos → Estado de la app.</p>`,
      confirmLabel: 'Cerrar', noCancel: true, onConfirm: () => { state.modal = null; render(); } };
    render();
  }
});
/** Traduce los fallos de la nube a algo entendible y qué hacer. */
function reportCloudError(e) {
  const code = String(e.code || '');
  let text;
  if (code.includes('permission-denied') || code.includes('unauthenticated')) text = 'La nube no deja guardar: puede que se haya cerrado la sesión de este negocio. Ve a Ajustes → Datos, cierra sesión y vuelve a poner el código.';
  else if (code.includes('resource-exhausted')) text = 'Se ha superado el límite gratuito diario de la nube. Seguid cobrando: todo se guarda en este aparato y se subirá cuando se renueve el límite.';
  else if (code.includes('unavailable') || code.includes('deadline')) text = 'No hay conexión con la nube. Seguid cobrando: se guarda en este aparato y se subirá al volver la conexión.';
  else text = `Problema con la nube al ${e.where || 'sincronizar'}. Seguid cobrando: se guarda en este aparato.`;
  reportError('nube', text, e, code.includes('unavailable') ? 'warn' : 'error');
}
window.addEventListener('error', ev => {
  if (!ev.error && /ResizeObserver|Script error/.test(ev.message || '')) return;   // avisos sin importancia del navegador
  reportError('app', 'Ha fallado algo en la app. Si no responde, recárgala: los datos están guardados.', ev.error || ev.message);
});
window.addEventListener('unhandledrejection', ev => {
  reportError('app', 'Ha fallado una operación de la app. Si algo no se ha guardado, repítelo.', ev.reason);
});
// Vigilancia continua: conexión, cambios sin subir, jornadas duplicadas.
let offlineSince = null, pendingSince = null;
function healthCheck() {
  const now = Date.now();
  if (!navigator.onLine) {
    offlineSince = offlineSince || now;
    if (now - offlineSince >= 10000) showAlert('offline', 'warn', 'Sin conexión a internet. Seguid cobrando: todo se guarda en este aparato y se subirá solo al volver la conexión.');
  } else { offlineSince = null; clearAlert('offline'); }
  const r = db.getRemote();
  if (r && r.hasPending() && navigator.onLine) {
    pendingSince = pendingSince || now;
    const min = Math.floor((now - pendingSince) / 60000);
    if (min >= 2) showAlert('pending', 'error', `Hay cambios sin subir a la nube desde hace ${min} min aunque hay internet. Los demás aparatos no los ven. Comprueba la conexión (prueba a abrir otra web) o recarga la app.`);
  } else { pendingSince = null; clearAlert('pending'); }
  if (state.ready) {
    const open = (state.days || []).filter(d => !d.closedAt);
    if (open.length > 1) showAlert('days2', 'error', `Hay ${open.length} jornadas abiertas a la vez (seguramente se abrió el día en dos aparatos). Cierra la que sobre en Vender → Finalizar día.`);
    else clearAlert('days2');
  }
}
setInterval(healthCheck, 5000);
window.addEventListener('online', healthCheck); window.addEventListener('offline', () => { healthCheck(); setTimeout(healthCheck, 10500); });
// Aviso cuando hay una versión nueva de la app
if ('serviceWorker' in navigator) {
  let hadController = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (hadController) showAlert('update', 'warn', 'Hay una versión nueva de la app. Recarga cuando no estés cobrando (cierra y vuelve a abrir la app).');
    hadController = true;
  });
}
/** Comprobaciones de los datos para la tarjeta de estado. */
function dataChecks() {
  const out = [];
  const today = dayKey(new Date().toISOString());
  const todays = state.sales.filter(s => dayKey(s.createdAt) === today);
  const dupOrder = todays.map(s => s.orderNo).filter((n, i, a) => n && a.indexOf(n) !== i);
  if (dupOrder.length) out.push(`Números de pedido repetidos hoy: ${[...new Set(dupOrder)].join(', ')} (se cobró a la vez en dos aparatos). No afecta al dinero.`);
  const inv = state.sales.map(s => s.invoiceNo).filter(Boolean);
  const dupInv = inv.filter((n, i, a) => a.indexOf(n) !== i);
  if (dupInv.length) out.push(`Números de factura repetidos: ${[...new Set(dupInv)].join(', ')}. Para evitarlo, que cobre un solo aparato.`);
  const open = (state.days || []).filter(d => !d.closedAt);
  if (open.length > 1) out.push(`Hay ${open.length} jornadas abiertas a la vez.`);
  const noPrice = state.products.filter(p => p.visible && p.priceCents === null).length;
  if (noPrice) out.push(`${noPrice} producto(s) visibles sin precio: no se pueden vender.`);
  if (state.printing.enabled && !state.products.some(p => isFood(p.id))) out.push('Tickets activados pero ningún producto marcado como comida: no se imprimirá ningún ticket.');
  return out;
}
function renderHealthCard() {
  const r = db.getRemote();
  const pf = printer.getPrefs();
  const log = errLog();
  const checks = state.salesLoaded ? dataChecks() : [];
  const row = (label, value, ok) => `<li><span>${label}</span><strong class="${ok === false ? 'bad' : ok ? 'good' : ''}">${value}</strong></li>`;
  return `
    <section class="card health-card">
      <h2>🩺 Estado de la app</h2>
      <ul class="health">
        ${row('Versión', esc(APP_VERSION))}
        ${row('Internet', navigator.onLine ? 'Conectado' : 'Sin conexión', navigator.onLine)}
        ${r ? row('Nube', r.hasPending() ? 'Subiendo cambios…' : 'Todo subido ✓', !r.hasPending()) : row('Nube', CLOUD ? 'No conectada' : 'Solo este aparato (demo)', CLOUD ? false : undefined)}
        ${state.printing.enabled ? row('Impresora de este aparato', !pf.hasPrinter ? 'Este aparato no imprime' : printer.isConnected() ? esc(printer.printerName()) + ' ✓' : 'Desconectada', !pf.hasPrinter ? undefined : printer.isConnected()) : ''}
        ${row('Hora de este aparato', esc(fullLabel(new Date().toISOString())))}
      </ul>
      ${checks.length ? `<p class="sub-q"><strong>Revisar:</strong></p><ul class="checks">${checks.map(c => `<li>⚠ ${esc(c)}</li>`).join('')}</ul>` : (state.salesLoaded ? '<p class="hint">✓ No se ha encontrado ningún problema en los datos.</p>' : '')}
      <p class="sub-q"><strong>Últimos errores</strong> ${log.length ? `(${log.length})` : ''}</p>
      ${log.length ? `<ul class="errlog">${log.slice(0, 10).map(e => `<li><span>${esc(fullLabel(e.at))}</span> ${esc(e.text)}${e.detail ? `<small>${esc(e.detail.split('\n')[0].slice(0, 140))}</small>` : ''}</li>`).join('')}</ul>
        <div class="btn-row"><button class="btn" data-action="err-copy">Copiar errores</button><button class="btn" data-action="err-clear">Borrar la lista</button></div>` : '<p class="hint">Ninguno. Si algo falla, saldrá un aviso arriba y quedará apuntado aquí.</p>'}
      <button class="btn full" data-action="health-test">Probar el aviso de error</button>
    </section>`;
}

// ---------- Borrar datos de prueba ----------
function askWipe() {
  const n = { sales: state.salesCount, exp: state.expenses.length, days: state.days.length, ed: state.editions.length };
  const box = (id, label, on) => `<label class="flag wipe-opt"><input type="checkbox" id="${id}" ${on ? 'checked' : ''}><span>${label}</span></label>`;
  state.modal = {
    title: '🗑 Borrar datos de prueba', danger: true, confirmLabel: 'Borrar definitivamente',
    html: `<p>Elige qué quieres borrar de <strong>${esc(state.business.name)}</strong>:</p>
      ${box('wp_sales', `Ventas, pedidos y comandas (${n.sales})`, true)}
      ${box('wp_exp', `Gastos (${n.exp})`, true)}
      ${box('wp_days', `Jornadas y cierres de caja (${n.days})`, true)}
      ${box('wp_ed', `Ferias archivadas (${n.ed})`, false)}
      <p class="hint">También vuelven a empezar el número de pedido y el número de factura (F…-000001).</p>
      <p class="warn-box">Esto no se puede deshacer y se borra en todos los aparatos. Si quieres guardar algo, descarga antes el Excel.</p>
      <label class="fld"><span>Escribe <strong>BORRAR</strong> para confirmar</span><input id="wp_confirm" type="text" autocomplete="off" autocapitalize="characters"></label>
      <p id="wp_err" class="warn-text" hidden></p>`,
    onConfirm: doWipe,
  };
  render();
}
async function doWipe() {
  const chk = id => !!(document.getElementById(id) || {}).checked;
  const opt = { sales: chk('wp_sales'), exp: chk('wp_exp'), days: chk('wp_days'), ed: chk('wp_ed') };
  const err = msg => { const e = document.getElementById('wp_err'); if (e) { e.textContent = msg; e.hidden = false; } };
  if (((document.getElementById('wp_confirm') || {}).value || '').trim().toUpperCase() !== 'BORRAR') { err('Escribe BORRAR para confirmar.'); return; }
  if (!Object.values(opt).some(Boolean)) { err('Marca al menos una cosa para borrar.'); return; }
  if (opt.days === false && opt.sales && currentDay()) { /* se puede: la jornada abierta se queda sin ventas */ }
  try {
    if (opt.sales) {
      await db.clearSales();
      state.sales = []; state.salesCount = 0; state.lastSale = null; state.openSaleId = null;
      await db.kvSet('orderSeq', null);
      await db.kvSet('invoiceSeq', null);
      state.draft = newDraft(); await db.kvSet('draft', state.draft);
    }
    if (opt.exp) { state.expenses = []; await db.kvSet('expenses', []); }
    if (opt.days) { state.days = []; state.dayForm = null; await db.kvSet('days', []); }
    if (opt.ed) { state.editions = []; await db.kvSet('editions', []); }
    state.modal = null;
    render();
    toast('Datos de prueba borrados.');
  } catch (e) { err('No se ha podido borrar: ' + e.message); }
}

// ---------- Cambios que llegan de otros aparatos ----------
let refreshTimer = null, renderPending = false;
function scheduleRemoteRefresh() {
  clearTimeout(refreshTimer);
  refreshTimer = setTimeout(refreshFromRemote, 120);
}
function refreshFromRemote() {
  const r = db.getRemote(); if (!r || !state.ready) return;
  const v = k => r.kvGet(k);
  if (Array.isArray(v('products'))) state.products = v('products');
  if (Array.isArray(v('partners')) && v('partners').length) state.partners = v('partners');
  state.expenses = v('expenses') || [];
  state.days = v('days') || [];
  if (v('edition')) state.edition = v('edition');
  state.editions = v('editions') || [];
  const pr = v('printing'); state.printing = { enabled: !!(pr && pr.enabled), always: !!(pr && pr.always) };
  const kc = v('kitchen'); state.kitchen = { enabled: !!(kc && kc.enabled), stations: (kc && kc.stations) || [], mainHide: (kc && kc.mainHide) || [] };
  state.fiscal = v('fiscal') || null;
  state.profiles = v('profiles') || [];
  state.ticketText = v('ticketText') || null;
  if (state.profileId && !currentProfile()) state.profileId = null;
  if (locked() && !LOCKED_VIEWS.includes(state.view)) state.view = 'sell';
  if (!state.kitchen.enabled && state.view === 'kitchen') { state.view = 'sell'; state.kitchenOnly = false; }
  state.sales = r.getAllSales(); state.salesLoaded = true; state.salesCount = state.sales.length;
  kitchenNoteSeen();
  safeRender();
}
/** Repinta salvo si alguien está escribiendo en un campo: entonces espera a que lo deje. */
function safeRender() {
  const a = document.activeElement;
  if (a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName) && $app().contains(a)) { renderPending = true; return; }
  render();
}
document.addEventListener('focusout', () => { if (renderPending) { renderPending = false; setTimeout(() => { const a = document.activeElement; if (a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName)) { renderPending = true; return; } render(); }, 0); } });
setInterval(() => { const r = db.getRemote(); if (r) { const p = r.hasPending(); if (p !== state.syncPending) { state.syncPending = p; updateNetChip(); } } }, 1500);

// Último negocio abierto en este aparato: al recargar se vuelve directo a él (a la pantalla de vender)
const LAST_BIZ = 'caja-ultimo-negocio';
function rememberBusiness(id) { try { id ? localStorage.setItem(LAST_BIZ, id) : localStorage.removeItem(LAST_BIZ); } catch { /* nada */ } }
function switchBusiness() {
  rememberBusiness(null);
  state.business = null;
  resetBusinessState();
  disconnectCloud();
  kitchenSeen = null; kitchenWatch();
  render();
}

async function loadBusiness() {
  const isFeria = state.business.id === 'feria';
  try {
    const [products, draft, count] = await Promise.all([db.kvGet('products'), db.kvGet('draft'), db.countSales()]);
    state.products = Array.isArray(products) ? products : (isFeria ? initialProducts() : []);
    if (isFeria) {
      const catVer = (await db.kvGet('catalogVersion')) || (Array.isArray(products) ? 1 : CATALOG_VERSION);
      if (catVer < CATALOG_VERSION) {
        for (const add of CATALOG_ADDITIONS.filter(x => x.version > catVer)) {
          for (const [pid, name] of add.products) {
            if (!state.products.some(p => p.id === pid || p.name === name)) state.products.push({ id: pid, name, priceCents: null, costCents: null, visible: true });
          }
        }
      }
      if (!Array.isArray(products) || catVer < CATALOG_VERSION) await db.kvSet('products', state.products);
      if (catVer !== CATALOG_VERSION) await db.kvSet('catalogVersion', CATALOG_VERSION);
    } else if (!Array.isArray(products)) await db.kvSet('products', state.products);
    if (draft && Array.isArray(draft.lines)) state.draft = { ...newDraft(), ...draft, cash: { ...emptyCash(), ...(draft.cash || {}) } };
    state.salesCount = count;
    state.edition = (await db.kvGet('edition')) || { name: (isFeria ? 'Feria ' : state.business.name + ' ') + new Date().getFullYear() };
    const eds = await db.kvGet('editions'); state.editions = Array.isArray(eds) ? eds : [];
    const expenses = await db.kvGet('expenses');
    state.expenses = Array.isArray(expenses) ? expenses : [];
    state.me = (await db.kvGet('me')) || null;
    const pr = await db.kvGet('printing');
    state.printing = { enabled: !!(pr && pr.enabled), always: !!(pr && pr.always) };
    state.fiscal = (await db.kvGet('fiscal')) || null;
    state.profiles = (await db.kvGet('profiles')) || [];
    state.ticketText = (await db.kvGet('ticketText')) || null;
    state.profileId = null;     // con perfiles, al abrir siempre se elige quién está
    const kc = await db.kvGet('kitchen');
    state.kitchen = { enabled: !!(kc && kc.enabled), stations: (kc && kc.stations) || [], mainHide: (kc && kc.mainHide) || [] };
    state.kitchenOnly = state.kitchen.enabled && localGet('caja-cocina-' + state.business.id) === '1';
    if (state.kitchenOnly) state.view = 'kitchen';
    const days = await db.kvGet('days');
    state.days = Array.isArray(days) ? days : [];
    const partners = await db.kvGet('partners');
    state.partners = Array.isArray(partners) && partners.length ? partners : (isFeria ? defaultPartners() : [{ id: 's1', name: 'Socio 1', pctBp: 10000 }]);
    let renamed = false;
    if (isFeria) {
      // Cambia los nombres genéricos antiguos («Socio 1»…) por los reales, sin tocar nombres ya escritos.
      state.partners.forEach(p => { const m = /^Socio ([1-5])$/.exec(p.name); if (m && p.id === 's' + m[1]) { p.name = PARTNER_NAMES[+m[1] - 1]; renamed = true; } });
      // Si los porcentajes siguen siendo los iniciales (20 % cada uno), aplica los acordados.
      if (state.partners.length === 5 && state.partners.every((p, i) => p.id === 's' + (i + 1) && p.name === PARTNER_NAMES[i] && p.pctBp === 2000)) {
        state.partners.forEach((p, i) => { p.pctBp = PARTNER_PCTS[i]; }); renamed = true;
      }
    }
    if (!Array.isArray(partners) || renamed) await db.kvSet('partners', state.partners);
    if (isFeria && window.__CAJA_PREVIEW && !(await db.kvGet('demoPricesApplied'))) {
      state.products.forEach(p => { if (p.priceCents === null && DEMO_PRICES[p.name] !== undefined) p.priceCents = DEMO_PRICES[p.name]; });
      await db.kvSet('products', state.products);
      await db.kvSet('demoPricesApplied', true);
    }
    state.ready = true;
    if (state.view === 'kitchen') { loadSales(); kitchenWatch(); }
  } catch (err) {
    state.fatal = 'No se puede acceder al almacenamiento del dispositivo: ' + err.message;
  }
  render();
  if (state.ready && state.draft.lines.length) toast('Se ha recuperado el pedido que estaba en curso.');
  state.persisted = await db.requestPersistence();
  if (state.ready && state.printing.enabled) { try { if (await printer.reconnect()) render(); } catch { /* sin impresora */ } }
}

async function start() {
  const reg = db.registryGet();
  state.businesses = reg && Array.isArray(reg.businesses) && reg.businesses.length ? reg.businesses : DEFAULT_BUSINESSES();
  if (!reg) saveRegistry();
  // Al recargar: entrar directamente en el último negocio usado en este aparato
  let last = null; try { last = localStorage.getItem(LAST_BIZ); } catch { /* nada */ }
  if (last && !/[?&]elegir\b/.test(location.search) && state.businesses.some(b => b.id === last)) openBusiness(last);
  else render();
  if (CLOUD) {
    try {
      await loadCloud();
      cloud.watchDirectory(list => {
        // Los negocios con código (de la nube) mandan sobre los nombres guardados en este aparato
        for (const d of list) {
          const b = state.businesses.find(x => x.id === d.id);
          if (b) { if (d.name) b.name = d.name; b.claimed = !!d.claimed; delete b.provisional; }
          else state.businesses.push({ id: d.id, name: d.name || d.id, dbName: 'caja-' + d.id, claimed: !!d.claimed });
        }
        saveRegistry();
        if (!state.business) render();
      }, err => console.warn('Directorio', err));
    } catch (err) { console.warn('Nube no disponible', err); }
  }
}

document.addEventListener('click', onClick);
// En ordenador también se puede escribir el efectivo con el teclado físico.
document.addEventListener('keydown', e => {
  const dayEntry = state.dayForm && ['open', 'close', 'edit'].includes(state.dayForm.mode);
  if (state.modal || state.lastSale) return;
  if (onExpenses() || state.expenseEdit || state.linePrice) {
    if (e.target && e.target.tagName === 'INPUT') return;
    if (/^\d$/.test(e.key)) cashKey(e.key);
    else if (e.key === ',' || e.key === '.') cashKey(',');
    else if (e.key === 'Backspace') { e.preventDefault(); cashKey('back'); }
    return;
  }
  if (state.view !== 'sell' && !(state.dayForm && state.dayForm.mode === 'edit')) return;
  if (!dayEntry && (state.draft.screen !== 'checkout' || state.draft.method !== 'cash')) return;
  if (e.target && e.target.tagName === 'INPUT') return;
  if (/^\d$/.test(e.key)) cashKey(e.key);
  else if (e.key === ',' || e.key === '.') cashKey(',');
  else if (e.key === 'Backspace') { e.preventDefault(); cashKey('back'); }
  else if (e.key === 'Enter') { const b = document.getElementById(dayEntry ? 'dayConfirm' : 'confirmBtn'); if (b && !b.disabled) b.click(); }
});
document.addEventListener('input', onInput);
document.addEventListener('change', onChange);
function updateNetChip() {
  const chip = document.getElementById('netChip');
  if (!chip) return;
  const online = navigator.onLine;
  chip.className = 'chip ' + (online ? (state.syncPending ? 'warn' : 'ok') : 'off');
  chip.textContent = netChipText();
}
function netChipText() {
  const online = navigator.onLine;
  if (!db.getRemote()) return online ? 'Con conexión' : '⚠ Sin conexión';
  if (!online) return '⚠ Sin conexión · se guarda aquí';
  return state.syncPending ? 'Subiendo…' : '☁ En la nube';
}
window.addEventListener('online', updateNetChip);
window.addEventListener('offline', updateNetChip);

if ('serviceWorker' in navigator && location.protocol !== 'file:') {
  navigator.serviceWorker.register('./sw.js').catch(err => console.warn('Service worker no registrado', err));
}

// Exposición mínima para pruebas automáticas
window.__caja = { state, APP_VERSION };

start();
