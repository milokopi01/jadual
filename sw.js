// Service worker Jadual Ganti Pro — kulit app sahaja.
// Parser fail jadual dan enjin relief TIDAK ada dalam frontend; kedua-duanya
// berjalan di pelayan dan tidak dicache di peranti pengguna.
const CACHE = 'jadual-ganti-pro-v4-3-1';
const ASET = ['./', './index.html', './404.html', './manifest.json', './icon-192.png', './icon-512.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE)
    .then(c => Promise.allSettled(ASET.map(a => c.add(new Request(a, { cache: 'reload' })))))
    .then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k
      .filter(n => (n.startsWith('relief-guru-') || n.startsWith('relef-guru-') || n.startsWith('jadual-ganti-pro-')) && n !== CACHE)
      .map(n => caches.delete(n))))
    .then(() => self.clients.claim())
    .then(() => self.clients.matchAll({ type: 'window', includeUncontrolled: true }))
    .then(clients => clients.forEach(c => c.postMessage({ jenis: 'JGP_VERSI_BAHARU', versi: CACHE }))));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  if (req.mode === 'navigate') {
    e.respondWith(fetch(req.url, { cache: 'no-store', credentials: 'same-origin' })
      .then(r => { const copy = r.clone(); caches.open(CACHE).then(c => c.put(req, copy)).catch(() => {}); return r; })
      .catch(() => caches.match(req).then(r => r || caches.match('./index.html'))));
    return;
  }
  if (new URL(req.url).origin !== self.location.origin) return;
  e.respondWith(fetch(req, { cache: 'no-store' }).then(r => {
    if (r.ok) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return r;
  }).catch(() => caches.match(req)));
});
