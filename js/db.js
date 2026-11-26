// Almacenamiento en el propio dispositivo (IndexedDB, la base de datos del navegador).
// Dos "cajones": 'kv' (carta, pedido en curso, ajustes) y 'sales' (ventas confirmadas).

let DB_NAME = 'caja-feria';   // cada negocio tiene su propia base de datos
const DB_VERSION = 1;
let dbPromise = null;

// Solo en la vista previa: si el navegador no deja guardar, se trabaja en memoria (se pierde al recargar).
export let memoryMode = false;

// Si hay nube (Firebase), las claves compartidas y las ventas van allí; el resto se queda en el aparato.
let remote = null, remoteKeys = new Set();
export function setRemote(store, sharedKeys) { remote = store; remoteKeys = sharedKeys || new Set(); }
export function getRemote() { return remote; }
const mem = { kv: new Map(), sales: new Map() };
const clone = v => (v === undefined ? v : JSON.parse(JSON.stringify(v)));
async function ensure() {
  if (memoryMode) return null;
  try { return await open(); }
  catch (e) {
    if (window.__CAJA_PREVIEW) { memoryMode = true; return null; }
    throw e;
  }
}

function open() {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    if (!('indexedDB' in window)) { reject(new Error('Este navegador no permite guardar datos.')); return; }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv');
      if (!db.objectStoreNames.contains('sales')) {
        const s = db.createObjectStore('sales', { keyPath: 'id' });
        s.createIndex('createdAt', 'createdAt');
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
    req.onblocked = () => reject(new Error('La base de datos está bloqueada por otra pestaña abierta.'));
  });
  return dbPromise;
}

function done(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error || new Error('Operación cancelada'));
  });
}

/** Cambia de negocio: a partir de ahora se lee y escribe en la base de datos de ese negocio. */
export function setDbName(name) {
  if (name === DB_NAME) return;
  DB_NAME = name; dbPromise = null; mem.kv = new Map(); mem.sales = new Map();
}

// Lista de negocios de este dispositivo (nombre y base de datos de cada uno)
let memRegistry = null;
export function registryGet() {
  try { const v = localStorage.getItem('caja-negocios'); if (v) return JSON.parse(v); } catch (e) { /* sin almacenamiento */ }
  return memRegistry;
}
export function registrySet(value) {
  memRegistry = value;
  try { localStorage.setItem('caja-negocios', JSON.stringify(value)); } catch (e) { /* sin almacenamiento */ }
}

export async function kvGet(key) {
  if (remote && remoteKeys.has(key)) { await remote.ready; return remote.kvGet(key); }
  const db = await ensure();
  if (!db) return clone(mem.kv.get(key));
  return new Promise((resolve, reject) => {
    const r = db.transaction('kv').objectStore('kv').get(key);
    r.onsuccess = () => resolve(r.result);
    r.onerror = () => reject(r.error);
  });
}

export async function kvSet(key, value) {
  if (remote && remoteKeys.has(key)) { remote.kvSet(key, value); return; }
  const db = await ensure();
  if (!db) { mem.kv.set(key, clone(value)); return; }
  const tx = db.transaction('kv', 'readwrite');
  tx.objectStore('kv').put(value, key);
  return done(tx);
}

/** Guarda una venta y, en la MISMA operación, vacía el pedido en curso.
 *  Si ya existe una venta con ese identificador, no la duplica. */
export async function saveSaleAndClearDraft(sale, emptyDraft) {
  if (remote) {
    if (remote.hasSale(sale.id)) return { duplicate: true };
    remote.saveSale(sale);
    await kvSet('draft', emptyDraft);
    return { duplicate: false };
  }
  const db = await ensure();
  if (!db) {
    if (mem.sales.has(sale.id)) return { duplicate: true };
    mem.sales.set(sale.id, clone(sale)); mem.kv.set('draft', clone(emptyDraft));
    return { duplicate: false };
  }
  const tx = db.transaction(['sales', 'kv'], 'readwrite');
  let duplicate = false;
  const salesStore = tx.objectStore('sales');
  const check = salesStore.get(sale.id);
  check.onsuccess = () => {
    if (check.result) { duplicate = true; return; }
    salesStore.add(sale);
    tx.objectStore('kv').put(emptyDraft, 'draft');
  };
  await done(tx);
  return { duplicate };
}

/** Anula una venta: la conserva marcada como anulada. Si ya estaba anulada, no hace nada. */
export async function voidSale(id, reason, deviceLabel) {
  if (remote) {
    const s = remote.getAllSales().find(x => x.id === id);
    if (!s) return { ok: false, already: false, notFound: true, sale: null };
    if (s.status === 'void') return { ok: false, already: true, notFound: false, sale: s };
    const now = new Date().toISOString();
    const u = remote.patchSale(id, () => ({ status: 'void', voidedAt: now, voidReason: reason || '', voidedBy: deviceLabel || null, updatedAt: now }));
    return { ok: true, already: false, notFound: false, sale: u };
  }
  const db = await ensure();
  if (!db) {
    const s = mem.sales.get(id);
    if (!s) return { ok: false, already: false, notFound: true, sale: null };
    if (s.status === 'void') return { ok: false, already: true, notFound: false, sale: clone(s) };
    const now = new Date().toISOString();
    const u = { ...s, status: 'void', voidedAt: now, voidReason: reason || '', voidedBy: deviceLabel || null, updatedAt: now };
    mem.sales.set(id, u);
    return { ok: true, already: false, notFound: false, sale: clone(u) };
  }
  const tx = db.transaction('sales', 'readwrite');
  const store = tx.objectStore('sales');
  let result = { ok: false, already: false, notFound: false, sale: null };
  const r = store.get(id);
  r.onsuccess = () => {
    const s = r.result;
    if (!s) { result.notFound = true; return; }
    if (s.status === 'void') { result.already = true; result.sale = s; return; }
    const now = new Date().toISOString();
    const updated = { ...s, status: 'void', voidedAt: now, voidReason: reason || '', voidedBy: deviceLabel || null, updatedAt: now };
    store.put(updated);
    result = { ok: true, already: false, notFound: false, sale: updated };
  };
  await done(tx);
  return result;
}

/** Vacía las ventas (solo al empezar una feria nueva, después de archivarlas). */
export async function clearSales() {
  if (remote) { remote.clearSales(); return; }
  const db = await ensure();
  if (!db) { mem.sales.clear(); return; }
  const tx = db.transaction('sales', 'readwrite');
  tx.objectStore('sales').clear();
  return done(tx);
}

export async function getAllSales() {
  if (remote) { await remote.ready; return remote.getAllSales(); }
  const db = await ensure();
  if (!db) return [...mem.sales.values()].map(clone).sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  return new Promise((resolve, reject) => {
    const r = db.transaction('sales').objectStore('sales').getAll();
    r.onsuccess = () => resolve(r.result.sort((a, b) => a.createdAt.localeCompare(b.createdAt)));
    r.onerror = () => reject(r.error);
  });
}

export async function countSales() {
  if (remote) { await remote.ready; return remote.countSales(); }
  const db = await ensure();
  if (!db) return mem.sales.size;
  return new Promise((resolve, reject) => {
    const r = db.transaction('sales').objectStore('sales').count();
    r.onsuccess = () => resolve(r.result);
    r.onerror = () => reject(r.error);
  });
}

/** Pide al sistema que no borre los datos. En iPhone/iPad puede responder "no":
 *  por eso siempre hacen falta copias de seguridad. */
export async function requestPersistence() {
  try {
    if (navigator.storage && navigator.storage.persisted) {
      if (await navigator.storage.persisted()) return true;
      if (navigator.storage.persist) return await navigator.storage.persist();
    }
  } catch (e) { /* sin soporte */ }
  return false;
}

export async function storageEstimate() {
  try {
    if (navigator.storage && navigator.storage.estimate) return await navigator.storage.estimate();
  } catch (e) { /* sin soporte */ }
  return null;
}

/** Cambia campos de una venta (p. ej. el estado de la comanda en cocina). `fn` recibe la venta y devuelve los cambios. */
export async function patchSale(id, fn) {
  if (remote) return remote.patchSale(id, fn);
  const db = await ensure();
  if (!db) {
    const s = mem.sales.get(id);
    if (!s) return null;
    const u = { ...s, ...fn(clone(s)) };
    mem.sales.set(id, u);
    return clone(u);
  }
  const tx = db.transaction('sales', 'readwrite');
  const store = tx.objectStore('sales');
  let result = null;
  const r = store.get(id);
  r.onsuccess = () => {
    const s = r.result;
    if (!s) return;
    result = { ...s, ...fn(s) };
    store.put(result);
  };
  await done(tx);
  return result;
}
