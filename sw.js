/* Service Worker — app shell only is precached (with the vendor libraries, so scanning and Excel work offline).
   Bump CACHE_VERSION on every release. Network first with a 3 s limit, so a fix reaches the phones on the next open. */
const CACHE_VERSION = 'v2-4';
const CACHE_NAME = 'warehouse-stocktake-' + CACHE_VERSION;
const SHELL = ['./', 'index.html', 'style.css', 'core.js', 'i18n.js', 'store.js', 'app.js', 'manifest.webmanifest', 'icon.svg', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png',
  'vendor/zxing.min.js', 'vendor/exceljs.min.js', 'vendor/xlsx.min.js'];

self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE_NAME).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', event => {
  event.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(k => k.startsWith('warehouse-stocktake-') && k !== CACHE_NAME).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE_NAME);
    const live = fetch(req, { cache: 'no-cache' }).then(res => { if (res.ok) cache.put(req, res.clone()); return res; });
    live.catch(() => {});
    const saved = await cache.match(req, { ignoreSearch: true }) || (req.mode === 'navigate' && await cache.match('index.html'));
    if (!saved) return live;
    return Promise.race([live.catch(() => saved), new Promise(r => setTimeout(r, 3000, saved))]);
  })()
  );
});
