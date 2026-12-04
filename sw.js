/* Service worker de Mapa de clientes.
   - La app (index.html) se pide siempre a internet primero, así cada cambio publicado llega al recargar;
     sin señal, abre la última versión guardada.
   - Las partes del mapa (teselas) y las fuentes se guardan a medida que se ven, para que el mapa funcione sin señal.
   - La planilla, el sistema, las rutas y los buscadores nunca se guardan: siempre van a internet. */
var APP = 'app-v3', MAPA = 'mapa-v1', MAX_TESELAS = 3000;
var BASICOS = ['./', './index.html', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png'];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(APP).then(function (c) { return c.addAll(BASICOS); }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (ks) {
    return Promise.all(ks.filter(function (k) { return k !== APP && k !== MAPA; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});

function recortar(cache) {
  return cache.keys().then(function (ks) {
    if (ks.length <= MAX_TESELAS) return;
    return Promise.all(ks.slice(0, ks.length - MAX_TESELAS).map(function (k) { return cache.delete(k); }));
  });
}

self.addEventListener('fetch', function (e) {
  var req = e.request;
  if (req.method !== 'GET') return;
  var url = new URL(req.url);

  // La app: primero internet, si no hay, lo guardado
  if (req.mode === 'navigate' || (url.origin === location.origin && /\/(index\.html)?$/.test(url.pathname))) {
    // cache:'no-cache' evita que el navegador use una copia vieja de la app (GitHub Pages la guarda 10 minutos)
    var guardada = function () { return caches.match('./index.html').then(function (r) { return r || caches.match('./'); }); };
    e.respondWith(fetch(req, { cache: 'no-cache' }).then(function (r) {
      if (r && r.ok) { var copia = r.clone(); caches.open(APP).then(function (c) { c.put('./index.html', copia); }); return r; }
      // GitHub respondió con error (caído o en mantenimiento): se abre la última versión guardada
      return guardada().then(function (g) { return g || r; });
    }).catch(guardada));
    return;
  }
  // Íconos y manifiesto de la propia app
  if (url.origin === location.origin) {
    e.respondWith(caches.match(req).then(function (r) { return r || fetch(req).then(function (n) {
      if (n && n.ok) { var copia = n.clone(); caches.open(APP).then(function (c) { c.put(req, copia); }); }
      return n; }); }));
    return;
  }
  // Teselas del mapa y fuentes: lo guardado primero, y se guarda lo nuevo que se ve
  if (/(^|\.)tile\.openstreetmap\.org$/.test(url.hostname) || /fonts\.(googleapis|gstatic)\.com$/.test(url.hostname)) {
    e.respondWith(caches.open(MAPA).then(function (c) {
      return c.match(req).then(function (r) {
        if (r) return r;
        return fetch(req).then(function (n) {
          if (n && (n.ok || n.type === 'opaque')) { c.put(req, n.clone()).then(function () { return recortar(c); }); }
          return n;
        });
      });
    }));
  }
  // Todo lo demás (planilla, sistema, rutas, buscadores): directo a internet, sin guardar
});
