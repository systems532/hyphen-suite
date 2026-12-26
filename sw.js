/* Hyphen Suite service worker.
 * The app shell and its fonts/icons open straight from the device (no waiting for the network);
 * a fresh copy is fetched in the background and used from the next open.
 * Data never comes from here — it always comes from the API. */
const CACHE = 'hyphen-suite-v4';
const SHELL = ['./', './index.html', './logo.jpg', './manifest.json', './icon-192.png', './badge-96.png'];
const CDN = /^https:\/\/(fonts\.googleapis\.com|fonts\.gstatic\.com|cdnjs\.cloudflare\.com)\//;

self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' }))))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(k => self.clients.claim().then(() => k.some(Boolean) && self.clients.matchAll()).then(l => (l || []).forEach(cl => cl.postMessage({ type: 'hs-update' }))))); });

async function shell(e) {
  const req = e.request;
  const c = await caches.open(CACHE), key = new URL(req.url).pathname.endsWith('/') ? './index.html' : req;
  const hit = await c.match(key, { ignoreSearch: true });
  const mine = hit && hit.clone(); // taken now: once the page has used it, it cannot be read again
  const net = fetch(key === './index.html' ? key : req.url, { cache: 'no-cache' }).then(async r => {
    if (r.ok) {
      const old = mine ? await mine.text() : '', body = await r.clone().text();
      await c.put(key, r.clone());
      if (hit && old !== body) (await self.clients.matchAll()).forEach(cl => cl.postMessage({ type: 'hs-update' }));
    }
    return r;
  }).catch(() => null);
  // Keep the worker alive until the new copy is stored, otherwise the browser may stop it half way.
  if (hit) try { e.waitUntil(net); } catch (x) {}
  return hit || (await net) || caches.match('./index.html');
}

self.addEventListener('fetch', e => {
  const req = e.request; if (req.method !== 'GET') return;
  const u = new URL(req.url);
  if (u.origin === location.origin) {
    if (req.mode === 'navigate' || /\/(index\.html)?$/.test(u.pathname)) return e.respondWith(shell(e));
    return e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(x => x.put(req, c)); } return r; })));
  }
  if (CDN.test(req.url)) e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(r => { if (r.ok || r.type === 'opaque') { const c = r.clone(); caches.open(CACHE).then(x => x.put(req, c)); } return r; })));
});

/* ---- Phone notifications ----
 * The push itself carries no text. The phone is woken, then collects its messages from the Suite's own server. */
const API = 'https://script.google.com/macros/s/AKfycbzqYMBHZGkAA9uVxmiqjASzkHc3yeZuYQqaSLwxYbExoq3La72EsE9pT8ahRKtdTePm/exec';
async function pushShow() {
  let list = [];
  try {
    const s = await self.registration.pushManager.getSubscription();
    if (s) for (let i = 0; i < 2 && !list.length; i++) {
      try { const r = await fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'pushPull', ep: s.endpoint }) }); list = (await r.json()).list || []; break; }
      catch (x) { await new Promise(z => setTimeout(z, 2500)); }
    }
  } catch (x) {}
  if (!list.length) {
    if ((await self.registration.getNotifications()).length) return; // two wake-ups close together: the first one already showed everything
    list = [{ t: 'Hyphen Suite', b: 'Naya alert hai. Dekhne ke liye dabayein.', u: './', g: 'hs' }];
  }
  (await self.clients.matchAll({ type: 'window' })).forEach(c => c.postMessage({ type: 'hs-new' })); // an open Suite refreshes its bell list
  await Promise.all(list.map(m => self.registration.showNotification(m.t, { body: m.b, tag: m.g, renotify: true, icon: 'icon-192.png', badge: 'badge-96.png', data: { u: m.u } })));
}
self.addEventListener('push', e => e.waitUntil(pushShow()));
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const u = String((e.notification.data || {}).u || './');
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(async l => {
    const c = l.find(x => x.url.startsWith(self.registration.scope));
    if (c) { try { await c.focus(); } catch (x) {} c.postMessage({ type: 'hs-open', u }); return; }
    return self.clients.openWindow(new URL(u, self.registration.scope).href);
  }));
});
