/* Secret Ovens order app — keeps the app shell and dish photos on the phone so it opens fast.
   Orders, menu prices and order status always come live from the internet (never cached here). */
const V = 'so-order-v66';
const SHELL = ['./', './index.html', './config.js', './icons.js', './menu-fallback.js', './pay-qr.jpg', './logo-bw.png', './app-icon-192.png', './manifest.webmanifest'];
self.addEventListener('install', e => { e.waitUntil(caches.open(V).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('so-order') && k !== V).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  if (u.pathname.includes('/img/')) { /* photos: cache first */
    e.respondWith(caches.match(e.request).then(r => r || fetch(e.request).then(res => { const c = res.clone(); caches.open(V).then(x => x.put(e.request, c)); return res; })));
    return;
  }
  /* app files: open the saved copy instantly (no waiting on a weak signal) and fetch the fresh copy
     in the background — a new version shows from the next open. First visit / nothing saved: network. */
  const net = fetch(e.request).then(res => { if (res.ok){ const c = res.clone(); caches.open(V).then(x => x.put(e.request, c)); } return res; });
  e.waitUntil(net.catch(() => {}));
  e.respondWith(caches.match(e.request).then(r => r || net.catch(() => caches.match('./index.html'))));
});
