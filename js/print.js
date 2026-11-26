// Impresión de tickets en impresora térmica (ESC/POS) por USB, con WebUSB.
// Funciona en Chrome para Android y en Chrome de ordenador. NO funciona en iPhone/iPad
// ni dentro de la vista previa (el navegador lo bloquea).

const LINE = 48;   // caracteres por línea en papel de 80 mm (fuente A)

export function usbSupported() {
  return typeof navigator !== 'undefined' && !!navigator.usb && window.isSecureContext;
}

// --- Texto: tabla de caracteres PC858 (español + €) ---
const CP858 = {
  'Ç': 0x80, 'ü': 0x81, 'é': 0x82, 'â': 0x83, 'ä': 0x84, 'à': 0x85, 'ç': 0x87, 'ê': 0x88, 'è': 0x8a, 'ï': 0x8b,
  'î': 0x8c, 'ì': 0x8d, 'Ä': 0x8e, 'É': 0x90, 'ô': 0x93, 'ö': 0x94, 'ò': 0x95, 'û': 0x96, 'ù': 0x97, 'Ö': 0x99,
  'Ü': 0x9a, 'á': 0xa0, 'í': 0xa1, 'ó': 0xa2, 'ú': 0xa3, 'ñ': 0xa4, 'Ñ': 0xa5, 'ª': 0xa6, 'º': 0xa7, '¿': 0xa8,
  '¡': 0xad, 'Á': 0xb5, 'À': 0xb7, '€': 0xd5, 'Í': 0xd6, 'Ó': 0xe0, 'Ú': 0xe9, '·': 0xfa, '×': 0x78,
};
export function encode(text) {
  const out = [];
  for (const ch of String(text).normalize('NFC')) {
    const c = ch.codePointAt(0);
    if (c >= 0x20 && c < 0x7f) out.push(c);
    else if (ch === '\n') out.push(0x0a);
    else if (CP858[ch] !== undefined) out.push(CP858[ch]);
    else if (c === 0xa0) out.push(0x20);                 // espacio duro de los importes
    else out.push(0x3f);                                 // «?» para lo que no existe
  }
  return out;
}

const ESC = 0x1b, GS = 0x1d;
const cmd = {
  init: [ESC, 0x40],
  codepage: [ESC, 0x74, 19],                 // PC858 (con €)
  align: n => [ESC, 0x61, n],                // 0 izq · 1 centro · 2 der
  bold: on => [ESC, 0x45, on ? 1 : 0],
  size: (w, h) => [GS, 0x21, ((w - 1) << 4) | (h - 1)],
  feed: n => [ESC, 0x64, n],
  cut: [GS, 0x56, 66, 3],                    // avanza un poco y corta
};

const money = c => (c / 100).toFixed(2).replace('.', ',') + ' €';
const pad2 = (left, right, width = LINE) => {
  const l = String(left), r = String(right);
  const space = width - l.length - r.length;
  return space >= 1 ? l + ' '.repeat(space) + r : l.slice(0, width - r.length - 1) + ' ' + r;
};
const madrid = iso => new Intl.DateTimeFormat('es-ES', { timeZone: 'Europe/Madrid', day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }).format(new Date(iso));

/** Construye los bytes del ticket de una venta. */
export function buildTicket(sale, { title }) {
  const b = [];
  const add = arr => { for (const x of arr) b.push(x); };
  const text = t => add(encode(t));
  add(cmd.init); add(cmd.codepage);
  add(cmd.align(1)); add(cmd.bold(true)); text((title || '').toUpperCase() + '\n'); add(cmd.bold(false));
  text(madrid(sale.createdAt) + '\n');
  add(cmd.align(0)); text('-'.repeat(LINE) + '\n');
  if (sale.orderNo) {
    add(cmd.align(1)); text('PEDIDO\n');
    add(cmd.size(4, 4)); add(cmd.bold(true)); text(String(sale.orderNo) + '\n'); add(cmd.bold(false)); add(cmd.size(1, 1));
    add(cmd.align(0)); text('-'.repeat(LINE) + '\n');
  }
  add(cmd.size(1, 2));                          // productos en doble alto, fáciles de leer en cocina
  for (const i of sale.items) text(pad2(`${i.qty} x ${i.name}`, money(i.lineTotalCents)) + '\n');
  add(cmd.size(1, 1));
  for (const i of sale.items) if (i.components && i.components.length) {
    text(`  ${i.name}: ${i.components.map(c => `${c.qty * i.qty} ${c.name}`).join(', ')}\n`);
  }
  text('-'.repeat(LINE) + '\n');
  add(cmd.bold(true)); add(cmd.size(1, 2)); text(pad2('TOTAL', money(sale.totalCents)) + '\n'); add(cmd.size(1, 1)); add(cmd.bold(false));
  const meth = sale.method === 'split' ? `Pagado entre ${sale.payments.length}` : sale.method === 'card' ? 'Pagado con tarjeta' : 'Pagado en efectivo';
  text(meth + '\n');
  add(cmd.align(1)); text('\n¡Gracias!\n');
  add(cmd.feed(3)); add(cmd.cut);
  return new Uint8Array(b);
}

export function buildTestTicket({ title }) {
  return buildTicket({
    createdAt: new Date().toISOString(), orderNo: 0, totalCents: 0, method: 'cash',
    items: [{ qty: 1, name: 'Ticket de prueba · ñ á é í ó ú €', lineTotalCents: 0 }],
  }, { title });
}

// --- Conexión USB ---
let device = null, outEp = null, ifaceNo = null;

async function open(d) {
  if (!d.opened) await d.open();
  if (d.configuration === null) await d.selectConfiguration(1);
  for (const iface of d.configuration.interfaces) {
    const alt = iface.alternates[0];
    const ep = alt.endpoints.find(e => e.direction === 'out' && e.type === 'bulk');
    if (ep) {
      if (!iface.claimed) await d.claimInterface(iface.interfaceNumber);
      device = d; outEp = ep.endpointNumber; ifaceNo = iface.interfaceNumber;
      return true;
    }
  }
  throw new Error('La impresora no tiene una salida de datos USB reconocible.');
}

/** Intenta reconectar sin preguntar a una impresora ya autorizada antes. */
export async function reconnect() {
  if (!usbSupported()) return false;
  if (device && device.opened) return true;
  const list = await navigator.usb.getDevices();
  for (const d of list) { try { await open(d); return true; } catch { /* sigue */ } }
  return false;
}

/** Pide al usuario elegir la impresora (necesita un toque en un botón). */
export async function connect() {
  if (!usbSupported()) throw new Error('Este navegador no puede usar impresoras USB. Usad Chrome en una tablet Android.');
  const d = await navigator.usb.requestDevice({ filters: [] });
  await open(d);
  return d.productName || 'Impresora USB';
}

export function printerName() { return device ? (device.productName || 'Impresora USB') : null; }
export function isConnected() { return !!(device && device.opened); }

export async function send(bytes) {
  if (!isConnected() && !(await reconnect())) throw new Error('No hay ninguna impresora conectada a este aparato.');
  try {
    await device.transferOut(outEp, bytes);
  } catch (e) {
    device = null;                                   // se ha desconectado: reintenta una vez
    if (await reconnect()) await device.transferOut(outEp, bytes);
    else throw new Error('Se ha perdido la conexión con la impresora.');
  }
}

if (typeof navigator !== 'undefined' && navigator.usb) {
  navigator.usb.addEventListener('disconnect', ev => { if (ev.device === device) { device = null; } });
}
export { ifaceNo as _ifaceNo };
