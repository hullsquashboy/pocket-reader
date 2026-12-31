// Pocket Bible Reader offline support: keeps the app (and its fonts) on the device so it opens without a connection.
// When online, it quietly fetches the newest version of the app for next time.
const CACHE = 'pocket-reader-3.12.3';
const SHELL = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './icon-maskable-512.png', './apple-touch-icon.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const keep = res => { if (res && res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); } return res; };
  // book files and the NAS book list always come straight from the network, and are never kept twice
  if (url.origin === self.location.origin && /\.zip$|\/(books|latest)\.json$/i.test(url.pathname)) return;
  if (url.origin === self.location.origin) {
    // the app itself: newest when online, saved copy when offline
    e.respondWith(fetch(req).then(keep).catch(() => caches.match(req).then(m => m || caches.match('./index.html'))));
  } else if (/(^|\.)fonts\.(googleapis|gstatic)\.com$/.test(url.hostname)) {
    // fonts: saved copy first
    e.respondWith(caches.match(req).then(m => m || fetch(req).then(keep)));
  }
});
