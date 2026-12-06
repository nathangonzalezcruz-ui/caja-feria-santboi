// Nube (Firebase): cada negocio tiene su propio espacio y su propio código de 6 cifras.
// Los datos se guardan primero en el aparato (funciona sin cobertura) y se suben cuando hay conexión.
import { initializeApp } from '../vendor/firebase/firebase-app.js';
import { getAuth, signInWithEmailAndPassword, createUserWithEmailAndPassword, signOut, onAuthStateChanged } from '../vendor/firebase/firebase-auth.js';
import {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager,
  doc, collection, setDoc, deleteDoc, onSnapshot, writeBatch,
} from '../vendor/firebase/firebase-firestore.js';
import { firebaseConfig } from './firebase-config.js';
import { dayKey } from './time.js';

const EMAIL_DOMAIN = 'negocios.caja-feria-santboi.app';
export const emailFor = bizId => `${bizId}@${EMAIL_DOMAIN}`;

// Claves que se comparten con los demás aparatos. El resto (pedido en curso, etc.) se queda en el aparato.
export const SHARED_KEYS = new Set(['products', 'partners', 'expenses', 'days', 'edition', 'editions', 'printing', 'kitchen', 'catalogVersion', 'orderSeq', 'fiscal', 'invoiceSeq', 'profiles', 'ticketText']);
const COLLECTION_KEYS = { expenses: 'expenses', days: 'days' };   // listas guardadas elemento a elemento
const CHUNK = 250;                                               // ventas por documento al archivar una feria

const clone = v => (v === undefined ? undefined : JSON.parse(JSON.stringify(v)));
const strip = v => JSON.parse(JSON.stringify(v ?? null));        // Firestore no admite undefined

// ---------- Directorio de negocios (visible sin código: solo nombres) ----------
let dirApp = null, dirDb = null;
function directoryDb() {
  if (!dirDb) {
    dirApp = initializeApp(firebaseConfig, 'directorio');
    dirDb = initializeFirestore(dirApp, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) });
  }
  return dirDb;
}
/** Escucha la lista de negocios. cb([{id, name, claimed}]) */
export function watchDirectory(cb, onErr) {
  return onSnapshot(collection(directoryDb(), 'directory'),
    snap => cb(snap.docs.map(d => ({ id: d.id, ...d.data() }))),
    err => onErr && onErr(err));
}

// ---------- Un negocio ----------
const apps = new Map();
function bizApp(bizId) {
  if (!apps.has(bizId)) {
    const app = initializeApp(firebaseConfig, 'negocio-' + bizId);
    const fs = initializeFirestore(app, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) });
    apps.set(bizId, { app, auth: getAuth(app), fs });
  }
  return apps.get(bizId);
}

/** ¿Este aparato ya tiene el código de este negocio? (espera a que Firebase lo compruebe) */
export function currentUser(bizId) {
  const { auth } = bizApp(bizId);
  return new Promise(resolve => {
    const off = onAuthStateChanged(auth, u => { off(); resolve(u && u.email === emailFor(bizId) ? u : null); });
  });
}

const authError = e => {
  const c = e && e.code || '';
  if (c.includes('invalid-credential') || c.includes('wrong-password') || c.includes('user-not-found') || c.includes('invalid-login')) return 'Código incorrecto.';
  if (c.includes('too-many-requests')) return 'Demasiados intentos. Espera unos minutos y vuelve a probar.';
  if (c.includes('network-request-failed')) return 'Sin conexión. Para entrar la primera vez hace falta internet.';
  if (c.includes('email-already-in-use')) return 'Este negocio ya tiene código: usa «Entrar con código».';
  if (c.includes('weak-password')) return 'El código tiene que tener 6 cifras.';
  return 'No se ha podido entrar: ' + (e && e.message || c);
};

export async function signIn(bizId, code) {
  try { await signInWithEmailAndPassword(bizApp(bizId).auth, emailFor(bizId), code); return { ok: true }; }
  catch (e) { return { ok: false, error: authError(e) }; }
}
/** Crea el código de un negocio nuevo (o de uno que aún no tenía) y lo apunta en el directorio. */
export async function createCode(bizId, code, name) {
  try {
    await createUserWithEmailAndPassword(bizApp(bizId).auth, emailFor(bizId), code);
    await setDoc(doc(bizApp(bizId).fs, 'directory', bizId), { name, claimed: true, createdAt: new Date().toISOString() });
    return { ok: true };
  } catch (e) { return { ok: false, error: authError(e) }; }
}
export async function renameInDirectory(bizId, name) {
  const { fs } = bizApp(bizId);
  return setDoc(doc(fs, 'directory', bizId), { name, claimed: true }, { merge: true });
}
export async function logout(bizId) { try { await signOut(bizApp(bizId).auth); } catch { /* nada */ } }

/**
 * Abre los datos de un negocio y los mantiene al día.
 * Devuelve un almacén con la misma forma que db.js para las claves compartidas y las ventas.
 */
export function openStore(bizId, { onChange, onError } = {}) {
  const { fs } = bizApp(bizId);
  const base = ['businesses', bizId];
  const kv = new Map();                 // clave → valor
  const lists = { expenses: new Map(), days: new Map() };
  // Lo último que la app ha visto de cada elemento: así solo se sube lo que la app ha cambiado,
  // y nunca se pisa ni se borra lo que otro aparato haya guardado mientras tanto.
  const seen = { expenses: new Map(), days: new Map() };
  const sales = new Map();
  const editionMeta = new Map(), editionChunks = new Map();
  let pending = { kv: false, sales: false, expenses: false, days: false };
  const ready = { kv: false, sales: false, expenses: false, days: false, editions: false, chunks: false };
  let resolveReady; const readyP = new Promise(r => { resolveReady = r; });
  const markReady = k => { ready[k] = true; if (Object.values(ready).every(Boolean)) resolveReady(); };
  const changed = kind => { if (Object.values(ready).every(Boolean)) onChange && onChange(kind); };
  const fail = (what) => err => onError && onError({ where: 'leer ' + what, code: err.code || '', message: err.message || String(err) });
  const col = name => collection(fs, ...base, name);
  const ref = (name, id) => doc(fs, ...base, name, id);

  const unsubs = [
    onSnapshot(col('kv'), { includeMetadataChanges: true }, snap => {
      snap.docChanges().forEach(ch => { if (ch.type === 'removed') kv.delete(ch.doc.id); else kv.set(ch.doc.id, ch.doc.data().v); });
      pending.kv = snap.metadata.hasPendingWrites; markReady('kv'); changed('kv');
    }, fail('Ajustes')),
    onSnapshot(col('sales'), { includeMetadataChanges: true }, snap => {
      snap.docChanges().forEach(ch => { if (ch.type === 'removed') sales.delete(ch.doc.id); else sales.set(ch.doc.id, ch.doc.data()); });
      pending.sales = snap.metadata.hasPendingWrites; markReady('sales'); changed('sales');
    }, fail('Ventas')),
    ...['expenses', 'days'].map(name => onSnapshot(col(name), { includeMetadataChanges: true }, snap => {
      snap.docChanges().forEach(ch => { if (ch.type === 'removed') lists[name].delete(ch.doc.id); else lists[name].set(ch.doc.id, ch.doc.data()); });
      pending[name] = snap.metadata.hasPendingWrites; markReady(name); changed(name);
    }, fail(name === 'days' ? 'Jornadas' : 'Gastos'))),
    onSnapshot(col('editions'), snap => {
      snap.docChanges().forEach(ch => { if (ch.type === 'removed') editionMeta.delete(ch.doc.id); else editionMeta.set(ch.doc.id, ch.doc.data()); });
      markReady('editions'); changed('editions');
    }, fail('Ferias archivadas')),
    onSnapshot(col('editionSales'), snap => {
      snap.docChanges().forEach(ch => { if (ch.type === 'removed') editionChunks.delete(ch.doc.id); else editionChunks.set(ch.doc.id, ch.doc.data()); });
      markReady('chunks'); changed('editions');
    }, fail('Ferias archivadas')),
  ];

  // Escribir sin esperar al servidor: sin cobertura la escritura queda guardada y se sube después.
  const write = (p, what) => { p.catch(err => onError && onError({ where: 'subir ' + what, code: err.code || '', message: err.message || String(err) })); };

  function listValue(name) {
    const sortKey = name === 'days' ? 'openedAt' : 'createdAt';
    const arr = [...lists[name].values()].map(clone).sort((a, b) => String(a[sortKey]).localeCompare(String(b[sortKey])));
    seen[name] = new Map(arr.map(x => [x.id, JSON.stringify(x)]));
    return arr;
  }
  function editionsValue() {
    return [...editionMeta.values()].sort((a, b) => a.archivedAt.localeCompare(b.archivedAt)).map(m => {
      const parts = [...editionChunks.values()].filter(c => c.editionId === m.id).sort((a, b) => a.n - b.n);
      return { ...clone(m), sales: parts.flatMap(p => p.sales) };
    });
  }

  return {
    ready: readyP,
    hasPending: () => Object.values(pending).some(Boolean),
    close: () => unsubs.forEach(u => u()),

    kvGet(key) {
      if (COLLECTION_KEYS[key]) return listValue(key);
      if (key === 'editions') return editionsValue();
      if (key === 'orderSeq') {
        // El número de pedido sale de las ventas de hoy (de todos los aparatos)
        const today = dayKey(new Date().toISOString());
        const n = [...sales.values()].filter(s => dayKey(s.createdAt) === today).reduce((m, s) => Math.max(m, s.orderNo || 0), 0);
        return { day: today, n };
      }
      return clone(kv.get(key));
    },
    kvSet(key, value) {
      if (key === 'orderSeq') return;
      if (COLLECTION_KEYS[key]) {
        const map = lists[key], saw = seen[key];
        const batch = writeBatch(fs);
        let ops = 0;
        if (!value || !value.length) {
          // Lista vacía = borrar todo (solo al finalizar la feria)
          for (const id of [...map.keys()]) { batch.delete(ref(key, id)); map.delete(id); ops++; }
          saw.clear();
        } else {
          for (const item of value) {
            const js = JSON.stringify(item);
            if (saw.get(item.id) === js) continue;                 // la app no lo ha tocado
            batch.set(ref(key, item.id), strip(item)); map.set(item.id, clone(item)); saw.set(item.id, js); ops++;
          }
        }
        if (ops) write(batch.commit(), key === 'days' ? 'la jornada' : 'el gasto');
        return;
      }
      if (key === 'editions') {
        if (!value || !value.length) {             // borrar todas las ferias archivadas
          const batch = writeBatch(fs); let ops = 0;
          for (const id of [...editionMeta.keys()]) { batch.delete(ref('editions', id)); editionMeta.delete(id); ops++; }
          for (const id of [...editionChunks.keys()]) { batch.delete(ref('editionSales', id)); editionChunks.delete(id); ops++; }
          if (ops) write(batch.commit(), 'el borrado de ferias archivadas');
          return;
        }
        for (const ed of value || []) {
          if (editionMeta.has(ed.id)) continue;
          const { sales: edSales = [], ...meta } = ed;
          editionMeta.set(ed.id, clone(meta));
          const batch = writeBatch(fs);
          batch.set(ref('editions', ed.id), strip(meta));
          for (let i = 0, n = 0; i < Math.max(1, edSales.length); i += CHUNK, n++) {
            const part = { editionId: ed.id, n, sales: edSales.slice(i, i + CHUNK) };
            editionChunks.set(`${ed.id}__${n}`, clone(part));
            batch.set(ref('editionSales', `${ed.id}__${n}`), strip(part));
          }
          write(batch.commit(), 'la feria archivada');
        }
        return;
      }
      kv.set(key, clone(value));
      write(setDoc(ref('kv', key), { v: strip(value), updatedAt: new Date().toISOString() }), 'los ajustes');
    },

    /** Guarda un error en la nube para poder revisarlo después (no bloquea nada). */
    logError(entry) { setDoc(ref('errors', entry.id), strip(entry)).catch(() => { /* si falla, se queda solo en el aparato */ }); },
    pendingSince: null,
    getAllSales() { return [...sales.values()].map(clone); },
    countSales() { return sales.size; },
    hasSale(id) { return sales.has(id); },
    saveSale(sale) {
      sales.set(sale.id, clone(sale));
      write(setDoc(ref('sales', sale.id), strip(sale)), 'la venta');
    },
    patchSale(id, fn) {
      const s = sales.get(id); if (!s) return null;
      const u = { ...s, ...fn(clone(s)) };
      sales.set(id, clone(u));
      write(setDoc(ref('sales', id), strip(u)), 'el cambio de la venta');
      return clone(u);
    },
    clearSales() {
      const ids = [...sales.keys()];
      for (let i = 0; i < ids.length; i += 400) {
        const batch = writeBatch(fs);
        ids.slice(i, i + 400).forEach(id => { batch.delete(ref('sales', id)); sales.delete(id); });
        write(batch.commit(), 'el cierre de la feria');
      }
    },
  };
}
