/* Secret Ovens rider app — keeps the app shell on the phone. Orders always come live from the internet. */
const V = 'so-rider-v25';
const SHELL = ['./', './index.html', './manifest.webmanifest', './icon-192.png', '../order/config.js', '../order/icons.js', '../order/logo-bw.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(V).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('so-rider') && k !== V).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request).then(res => { const c = res.clone(); caches.open(V).then(x => x.put(e.request, c)); return res; }).catch(() => caches.match(e.request).then(r => r || caches.match('./index.html'))));
});
self.addEventListener('notificationclick', e => { e.notification.close(); e.waitUntil(self.clients.matchAll({ type: 'window' }).then(cs => cs.length ? cs[0].focus() : self.clients.openWindow('./'))); });

/* order alert from the restaurant (works when the app is closed) */
self.addEventListener('push', e => {
  let d = {}; try { d = e.data ? e.data.json() : {}; } catch (x) {}
  e.waitUntil(Promise.all([
    self.registration.showNotification('🔔 New delivery — Token ' + (d.kot || ''), { body: (d.addr || 'Open the app') + (d.km ? ' · ' + d.km + ' km' : ''), icon: 'icon-192.png', badge: 'icon-192.png', tag: 'neworder', renotify: true, requireInteraction: true, vibrate: [600, 200, 600, 200, 600, 200, 900], data: d }),
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(cs => cs.forEach(c => c.postMessage({ t: 'job' })))
  ]));
});
