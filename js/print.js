// Impresión de tickets en impresora térmica (ESC/POS) por cable USB (WebUSB) o por Bluetooth
// (Web Bluetooth, o Bluetooth clásico con Web Serial si el navegador lo permite).
// Funciona en Chrome para Android y de ordenador. NO funciona en iPhone/iPad ni en la vista previa.

// Preferencias de impresora de ESTE aparato (la impresora está físicamente junto a él)
const PREF_KEY = 'caja-impresora';
export function getPrefs() {
  let p = {};
  try { p = JSON.parse(localStorage.getItem(PREF_KEY) || '{}'); } catch { p = {}; }
  return { conn: p.conn === 'bt' ? 'bt' : 'usb', width: p.width === 58 ? 58 : 80, plain: !!p.plain, hasPrinter: !!p.hasPrinter };
}
export function setPrefs(patch) {
  const p = { ...getPrefs(), ...patch };
  try { localStorage.setItem(PREF_KEY, JSON.stringify(p)); } catch { /* sin almacenamiento */ }
  return p;
}
const lineWidth = w => (w === 58 ? 32 : 48);   // caracteres por línea (fuente A)

const secure = () => typeof navigator !== 'undefined' && window.isSecureContext;
export function usbSupported() { return secure() && !!navigator.usb; }
export function bleSupported() { return secure() && !!navigator.bluetooth; }
export function serialSupported() { return secure() && !!navigator.serial; }
export function supported(conn) { return conn === 'bt' ? (bleSupported() || serialSupported()) : usbSupported(); }

// --- Texto: tabla de caracteres PC858 (español + €) ---
const CP858 = {
  'Ç': 0x80, 'ü': 0x81, 'é': 0x82, 'â': 0x83, 'ä': 0x84, 'à': 0x85, 'ç': 0x87, 'ê': 0x88, 'è': 0x8a, 'ï': 0x8b,
  'î': 0x8c, 'ì': 0x8d, 'Ä': 0x8e, 'É': 0x90, 'ô': 0x93, 'ö': 0x94, 'ò': 0x95, 'û': 0x96, 'ù': 0x97, 'Ö': 0x99,
  'Ü': 0x9a, 'á': 0xa0, 'í': 0xa1, 'ó': 0xa2, 'ú': 0xa3, 'ñ': 0xa4, 'Ñ': 0xa5, 'ª': 0xa6, 'º': 0xa7, '¿': 0xa8,
  '¡': 0xad, 'Á': 0xb5, 'À': 0xb7, '€': 0xd5, 'Í': 0xd6, 'Ó': 0xe0, 'Ú': 0xe9, '·': 0xfa, '×': 0x78,
};
/** Quita acentos para impresoras que no tienen la tabla de caracteres española. */
function plainText(t) {
  return String(t).replace(/€/g, 'EUR').replace(/ñ/g, 'n').replace(/Ñ/g, 'N').replace(/[¿¡]/g, '').replace(/[ºª·]/g, '.')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}
export function encode(text, plain = false) {
  const out = [];
  for (const ch of String(plain ? plainText(text) : text).normalize('NFC')) {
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
const pad2 = (left, right, width) => {
  const l = String(left), r = String(right);
  const space = width - l.length - r.length;
  if (space >= 1) return l + ' '.repeat(space) + r;
  // No cabe en una línea (papel estrecho): el nombre entero arriba y el importe a la derecha debajo
  return l + '\n' + ' '.repeat(Math.max(0, width - r.length)) + r;
};
const dateOnly = iso => new Intl.DateTimeFormat('es-ES', { timeZone: 'Europe/Madrid', weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }).format(new Date(iso));
const hourOnly = iso => new Intl.DateTimeFormat('es-ES', { timeZone: 'Europe/Madrid', hour: '2-digit', minute: '2-digit' }).format(new Date(iso));
const madrid = iso => new Intl.DateTimeFormat('es-ES', { timeZone: 'Europe/Madrid', day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }).format(new Date(iso));

/** Construye los bytes del ticket de una venta. */
export function buildTicket(sale, { title, width = getPrefs().width, plain = getPrefs().plain, fiscal = sale.fiscal || null, header = null } = {}) {
  const LINE = lineWidth(width);
  const b = [];
  const add = arr => { for (const x of arr) b.push(x); };
  const text = t => add(encode(t, plain));
  add(cmd.init); if (!plain) add(cmd.codepage);
  add(cmd.align(1));
  if (fiscal) {
    // Nombre del restaurante como título: letra doble de ancho y alto (más grande si cabe en una línea)
    const head = (fiscal.tradeName || fiscal.name).toUpperCase();
    const big = head.length <= Math.floor(LINE / 3) ? 3 : 2;
    add(cmd.bold(true)); add(cmd.size(big, big)); text(head + '\n'); add(cmd.size(1, 1)); add(cmd.bold(false));
    add(cmd.feed(1));
    if (fiscal.tradeName) text(fiscal.name + '\n');
    text('NIF: ' + fiscal.nif + '\n');
    if (fiscal.address) text(fiscal.address + '\n');
    add(cmd.align(0)); text('-'.repeat(LINE) + '\n'); add(cmd.align(1));
    add(cmd.bold(true)); text(sale.invoiceNo ? 'FACTURA SIMPLIFICADA\n' + 'N.\u00ba ' + sale.invoiceNo + '\n' : 'JUSTIFICANTE DE PEDIDO\n'); add(cmd.bold(false));
  } else {
    const head = ((header && header.title) || title || '').toUpperCase();
    const big = head.length <= Math.floor(LINE / 3) ? 3 : 2;
    add(cmd.bold(true)); add(cmd.size(big, big)); text(head + '\n'); add(cmd.size(1, 1)); add(cmd.bold(false));
    const extra = header && header.lines ? header.lines.split('\n').map(x => x.trim()).filter(Boolean) : [];
    if (extra.length) { add(cmd.feed(1)); for (const l of extra) text(l + '\n'); }
    text('Justificante de pedido\n');
  }
  text(dateOnly(sale.createdAt) + '\n');
  add(cmd.align(0)); text('-'.repeat(LINE) + '\n');
  add(cmd.align(1));
  if (sale.orderNo) {
    text('PEDIDO\n');
    add(cmd.size(4, 4)); add(cmd.bold(true)); text(String(sale.orderNo) + '\n'); add(cmd.bold(false)); add(cmd.size(1, 1));
  }
  // Hora bien visible
  add(cmd.bold(true)); add(cmd.size(2, 2)); text(hourOnly(sale.createdAt) + '\n'); add(cmd.size(1, 1)); add(cmd.bold(false));
  add(cmd.align(0)); text('-'.repeat(LINE) + '\n');
  add(cmd.size(1, 2));                          // productos en doble alto, fáciles de leer en cocina
  for (const i of sale.items) text(pad2(`${i.qty} x ${i.name}`, money(i.lineTotalCents), LINE) + '\n');
  add(cmd.size(1, 1));
  for (const i of sale.items) if (i.components && i.components.length) {
    text(`  ${i.name}: ${i.components.map(c => `${c.qty * i.qty} ${c.name}`).join(', ')}\n`);
  }
  text('-'.repeat(LINE) + '\n');
  add(cmd.bold(true)); add(cmd.size(1, 2)); text(pad2('TOTAL', money(sale.totalCents), LINE) + '\n'); add(cmd.size(1, 1)); add(cmd.bold(false));
  if (fiscal && Number.isInteger(fiscal.vatBp)) {
    const base = Math.round(sale.totalCents * 10000 / (10000 + fiscal.vatBp));
    const pct = (fiscal.vatBp / 100).toLocaleString('es-ES');
    text(`IVA incluido (${pct} %)\n`);
    text(pad2(`Base imponible`, money(base), LINE) + '\n');
    text(pad2(`Cuota IVA ${pct} %`, money(sale.totalCents - base), LINE) + '\n');
  }
  const meth = sale.method === 'split' ? `Pagado entre ${sale.payments.length}` : sale.method === 'card' ? 'Pagado con tarjeta' : 'Pagado en efectivo';
  text(meth + '\n');
  add(cmd.align(1)); text('\n' + ((header && header.footer) || (fiscal && fiscal.footer) || '¡Gracias!') + '\n');
  add(cmd.feed(3)); add(cmd.cut);
  return new Uint8Array(b);
}

export function buildTestTicket({ title, width, plain, header } = {}) {
  const p = getPrefs();
  return buildTicket({
    createdAt: new Date().toISOString(), orderNo: 0, totalCents: 0, method: 'cash',
    items: [{ qty: 1, name: 'Prueba ñ á é í ó ú €', lineTotalCents: 0 }],
  }, { title, width: width ?? p.width, plain: plain ?? p.plain, header });
}

// --- Conexión ---
let link = null;   // { kind, name, write(bytes), isOpen() }

// USB
async function openUsb(d) {
  if (!d.opened) await d.open();
  if (d.configuration === null) await d.selectConfiguration(1);
  for (const iface of d.configuration.interfaces) {
    const alt = iface.alternates[0];
    const ep = alt.endpoints.find(e => e.direction === 'out' && e.type === 'bulk');
    if (ep) {
      if (!iface.claimed) await d.claimInterface(iface.interfaceNumber);
      link = { kind: 'usb', name: d.productName || 'Impresora USB', isOpen: () => d.opened, write: bytes => d.transferOut(ep.endpointNumber, bytes), dev: d };
      return true;
    }
  }
  throw new Error('La impresora no tiene una salida de datos USB reconocible.');
}

// Bluetooth de bajo consumo (BLE): servicios habituales de las impresoras térmicas baratas
const BLE_SERVICES = [
  '000018f0-0000-1000-8000-00805f9b34fb', 'e7810a71-73ae-499d-8c15-faa9aef0c3f2', '49535343-fe7d-4ae5-8fa9-9fafd205e455',
  '0000ff00-0000-1000-8000-00805f9b34fb', '0000ffe0-0000-1000-8000-00805f9b34fb', '0000fee7-0000-1000-8000-00805f9b34fb',
  '0000ae30-0000-1000-8000-00805f9b34fb', '0000ff12-0000-1000-8000-00805f9b34fb',
];
const sleep = ms => new Promise(r => setTimeout(r, ms));
async function openBle(device) {
  const server = device.gatt.connected ? device.gatt : await device.gatt.connect();
  let ch = null;
  const services = await server.getPrimaryServices();
  for (const sv of services) {
    let chars = [];
    try { chars = await sv.getCharacteristics(); } catch { continue; }
    ch = chars.find(c => c.properties.writeWithoutResponse) || chars.find(c => c.properties.write);
    if (ch) break;
  }
  if (!ch) throw new Error('Esta impresora no deja enviarle datos por Bluetooth de bajo consumo.');
  let chunk = 180;
  const writeOne = async part => {
    if (ch.properties.writeWithoutResponse && ch.writeValueWithoutResponse) { await ch.writeValueWithoutResponse(part); await sleep(25); }
    else await (ch.writeValueWithResponse ? ch.writeValueWithResponse(part) : ch.writeValue(part));
  };
  link = {
    kind: 'bt', name: device.name || 'Impresora Bluetooth', dev: device,
    isOpen: () => device.gatt.connected,
    async write(bytes) {
      for (let i = 0; i < bytes.length;) {
        const part = bytes.slice(i, i + chunk);
        try { await writeOne(part); i += part.length; }
        catch (e) { if (chunk > 20) { chunk = 20; continue; } throw e; }   // paquetes más pequeños si no los acepta
      }
    },
  };
  device.addEventListener('gattserverdisconnected', () => { /* se reconecta al imprimir */ }, { once: true });
  return true;
}

// Bluetooth clásico (puerto serie), si Chrome lo permite en este aparato
const SPP = '00001101-0000-1000-8000-00805f9b34fb';
async function openSerial(port) {
  if (!port.writable) await port.open({ baudRate: 9600 });
  link = {
    kind: 'serial', name: 'Impresora Bluetooth', dev: port,
    isOpen: () => !!port.writable,
    async write(bytes) { const w = port.writable.getWriter(); try { await w.write(bytes); } finally { w.releaseLock(); } },
  };
  return true;
}

/** Reconecta sin preguntar a la impresora ya autorizada en este aparato (si el navegador lo permite). */
export async function reconnect() {
  if (link && link.isOpen()) return true;
  const { conn } = getPrefs();
  try {
    if (link && link.kind === 'bt') return await openBle(link.dev);
    if (link && link.kind === 'serial') return await openSerial(link.dev);
    if (conn === 'usb' && usbSupported()) {
      for (const d of await navigator.usb.getDevices()) { try { return await openUsb(d); } catch { /* sigue */ } }
    }
    if (conn === 'bt' && bleSupported() && navigator.bluetooth.getDevices) {
      for (const d of await navigator.bluetooth.getDevices()) { try { return await openBle(d); } catch { /* sigue */ } }
    }
    if (conn === 'bt' && serialSupported()) {
      for (const p of await navigator.serial.getPorts()) { try { return await openSerial(p); } catch { /* sigue */ } }
    }
  } catch { /* nada */ }
  return false;
}

/** Pide al usuario elegir la impresora (necesita un toque en un botón). mode: 'usb' | 'bt' | 'serial' */
export async function connect(mode = getPrefs().conn) {
  if (mode === 'usb') {
    if (!usbSupported()) throw new Error('Este navegador no puede usar impresoras USB. Usad Chrome en una tablet Android.');
    const d = await navigator.usb.requestDevice({ filters: [] });
    await openUsb(d);
  } else if (mode === 'serial') {
    if (!serialSupported()) throw new Error('Este navegador no permite el Bluetooth clásico.');
    const port = await navigator.serial.requestPort({ allowedBluetoothServiceClassIds: [SPP], filters: [{ bluetoothServiceClassId: SPP }] });
    await openSerial(port);
  } else {
    if (!bleSupported()) throw new Error('Este navegador no puede usar Bluetooth. Usad Chrome en una tablet Android con el Bluetooth activado.');
    const device = await navigator.bluetooth.requestDevice({ acceptAllDevices: true, optionalServices: BLE_SERVICES });
    await openBle(device);
  }
  setPrefs({ hasPrinter: true });           // este aparato es el que imprime
  return link.name;
}

export function printerName() { return link ? link.name : null; }
export function isConnected() { return !!(link && link.isOpen()); }

export async function send(bytes) {
  if (!isConnected() && !(await reconnect())) throw new Error('No hay ninguna impresora conectada a este aparato. Pulsa «Conectar impresora» en Ajustes.');
  try {
    await link.write(bytes);
  } catch (e) {
    if (await reconnect()) await link.write(bytes);     // se había desconectado: reintenta una vez
    else throw new Error('Se ha perdido la conexión con la impresora.');
  }
}

if (typeof navigator !== 'undefined' && navigator.usb) {
  navigator.usb.addEventListener('disconnect', ev => { if (link && ev.device === link.dev) link = null; });
}
