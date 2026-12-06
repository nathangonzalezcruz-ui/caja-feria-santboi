// Service worker: guarda una copia de los archivos de la app para que abra SIN conexión.
// Al publicar una versión nueva, cambia CACHE para que el dispositivo descargue los archivos nuevos.
const CACHE = 'caja-v0.34.0';
const FILES = [
  './', './index.html', './css/app.css', './js/app.js', './js/money.js', './js/db.js', './js/time.js', './js/settle.js', './js/excel.js', './js/stats.js', './js/print.js', './js/cloud.js', './js/firebase-config.js', './vendor/firebase/firebase-app.js', './vendor/firebase/firebase-auth.js', './vendor/firebase/firebase-firestore.js',
  './manifest.webmanifest', './icons/icon-180.png', './icons/icon-192.png', './icons/icon-512.png',
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Solo los archivos de la propia app (nunca las conexiones con la nube).
// Se sirve la copia guardada (rápido y sin cobertura) y, a la vez, se descarga la versión nueva para la próxima vez.
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  e.respondWith(caches.open(CACHE).then(async cache => {
    const hit = await cache.match(e.request, { ignoreSearch: true });
    const net = fetch(e.request).then(res => { if (res && res.ok) cache.put(e.request, res.clone()); return res; }).catch(() => null);
    if (hit) { e.waitUntil(net); return hit; }
    return (await net) || (await cache.match('./index.html')) || Response.error();
  }));
});
