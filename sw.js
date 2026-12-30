/* Service Worker — app shell only is precached (no heavy libraries; there are none).
   Bump CACHE_VERSION on every release. Same-origin GETs are cached at first use. */
const CACHE_VERSION = 'v2-3';
const CACHE_NAME = 'warehouse-stocktake-' + CACHE_VERSION;
const SHELL = ['./', 'index.html', 'style.css', 'core.js', 'xlsx.js', 'i18n.js', 'store.js', 'app.js', 'manifest.webmanifest', 'icon.svg', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png'];

self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE_NAME).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', event => {
  event.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  event.respondWith(
    caches.match(req).then(cached => cached || fetch(req).then(res => {
      const copy = res.clone();
      caches.open(CACHE_NAME).then(c => c.put(req, copy));
      return res;
    }).catch(() => caches.match('index.html')))
  );
});
