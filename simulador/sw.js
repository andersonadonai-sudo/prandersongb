var CACHE = 'mantena-simulador-v1';
var ARQUIVOS = ['./', './index.html', './manifest.webmanifest', './icon.svg'];

self.addEventListener('install', function(e) {
  e.waitUntil(caches.open(CACHE).then(function(c) { return c.addAll(ARQUIVOS); }).then(function() { return self.skipWaiting(); }));
});

self.addEventListener('activate', function(e) {
  e.waitUntil(
    caches.keys().then(function(keys) {
      return Promise.all(keys.map(function(k) { if (k !== CACHE) return caches.delete(k); }));
    }).then(function() { return self.clients.claim(); })
  );
});

self.addEventListener('fetch', function(e) {
  if (e.request.method !== 'GET') return;
  // Rede primeiro (pega atualizações da base quando há internet); sem rede, usa a cópia guardada.
  e.respondWith(
    fetch(e.request).then(function(resp) {
      var copia = resp.clone();
      caches.open(CACHE).then(function(c) { c.put(e.request, copia); });
      return resp;
    }).catch(function() {
      return caches.match(e.request, { ignoreSearch: true }).then(function(m) {
        return m || caches.match('./index.html');
      });
    })
  );
});
