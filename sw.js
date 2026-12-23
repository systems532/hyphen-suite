/* Hyphen Suite service worker.
 * The app shell and its fonts/icons open straight from the device (no waiting for the network);
 * a fresh copy is fetched in the background and used from the next open.
 * Data never comes from here — it always comes from the API. */
const CACHE = 'hyphen-suite-v2';
const SHELL = ['./', './index.html', './logo.jpg', './manifest.json', './icon-192.png'];
const CDN = /^https:\/\/(fonts\.googleapis\.com|fonts\.gstatic\.com|cdnjs\.cloudflare\.com)\//;

self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x))))); self.clients.claim(); });

async function shell(req) {
  const c = await caches.open(CACHE), key = new URL(req.url).pathname.endsWith('/') ? './index.html' : req;
  const hit = await c.match(key, { ignoreSearch: true });
  const net = fetch(req, { cache: 'no-cache' }).then(async r => {
    if (r.ok) {
      const old = hit ? await hit.clone().text() : '', body = await r.clone().text();
      await c.put(key, r.clone());
      if (hit && old !== body) (await self.clients.matchAll()).forEach(cl => cl.postMessage({ type: 'hs-update' }));
    }
    return r;
  }).catch(() => null);
  return hit || (await net) || caches.match('./index.html');
}

self.addEventListener('fetch', e => {
  const req = e.request; if (req.method !== 'GET') return;
  const u = new URL(req.url);
  if (u.origin === location.origin) {
    if (req.mode === 'navigate' || /\/(index\.html)?$/.test(u.pathname)) return e.respondWith(shell(req));
    return e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(x => x.put(req, c)); } return r; })));
  }
  if (CDN.test(req.url)) e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(r => { if (r.ok || r.type === 'opaque') { const c = r.clone(); caches.open(CACHE).then(x => x.put(req, c)); } return r; })));
});
