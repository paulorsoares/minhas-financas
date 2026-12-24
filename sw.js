// Guarda as telas do app para abrir sem internet. Os dados nunca passam por aqui.
const V = 'mc-4';
const ARQS = ['./', 'index.html', 'css/app.css', 'fontes/outfit.woff2', 'fontes/figtree.woff2', 'vendor/jszip.min.js', 'js/conta-microsoft.js', 'js/planilha.js', 'js/dados.js', 'js/diario.js', 'js/google.js', 'js/app.js', 'icones/icone-512.png', 'manifest.webmanifest'];
self.addEventListener('install', (e) => { e.waitUntil(caches.open(V).then((c) => c.addAll(ARQS)).then(() => self.skipWaiting())); });
self.addEventListener('activate', (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k.startsWith('mc-') && k !== V).map((k) => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', (e) => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || u.search) return;
  e.respondWith(fetch(e.request).then((r) => { if (r.ok) { const k = r.clone(); caches.open(V).then((c) => c.put(e.request, k)); } return r; }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
