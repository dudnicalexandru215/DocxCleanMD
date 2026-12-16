// Mod offline: după prima vizită, pagina, Pyodide și codul Python vin din cache.
// Proba: python web/build_site.py, apoi python web/serve.py, deschis o dată,
// serverul oprit, pagina reîncărcată: trebuie să curețe un document.
// Fiecare build are alt nume de cache (build_site.py), cel vechi se șterge.
"use strict";

const CACHE = "docxclean-__BUILD__";

// lista tuturor fișierelor site-ului, pusă de build_site.py: Pyodide încarcă o
// parte din ele prin import din worker, înainte ca service worker-ul să preia
// pagina, așa că le punem în cache de la instalare, nu la prima cerere
const FILES = __FILES__;

self.addEventListener("install", (event) => {
  event.waitUntil(caches.open(CACHE).then((cache) => cache.addAll(FILES)));
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(caches.keys().then((keys) =>
    Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))));
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  if (event.request.method !== "GET" || !event.request.url.startsWith(self.location.origin)) return;
  event.respondWith(caches.match(event.request).then((hit) => hit || fetch(event.request).then((res) => {
    if (res.ok) {
      const copy = res.clone();
      caches.open(CACHE).then((cache) => cache.put(event.request, copy));
    }
    return res;
  })));
});
