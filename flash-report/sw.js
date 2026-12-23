// Flash Report app: always try the network first so updates show at once; fall back to the last copy when offline.
// Data updates (updates.json) are kept once, without the cache-busting query.
const CACHE = 'flash-report-v105';
self.addEventListener('install', (e) => { self.skipWaiting(); e.waitUntil(caches.open(CACHE).then((c) => c.addAll(['./', 'icon-192.png', 'manifest.webmanifest']))); });
self.addEventListener('activate', (e) => e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin || url.pathname.includes('/admin')) return;
  e.respondWith(fetch(e.request).then((res) => {
    if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(url.pathname.endsWith('updates.json') ? url.origin + url.pathname : url.pathname.endsWith('/index.html') ? new URL('./', location).href : e.request, copy)); }
    return res;
  }).catch(() => caches.match(e.request, {ignoreSearch: true}).then((r) => r || caches.match(new URL('./', location).href))));
});
