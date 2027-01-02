// Chalkline offline support: always try the network first (so updates show at once),
// and fall back to the last saved copy when there is no connection.
const CACHE = 'chalkline-v1';
const SHELL = ['./', 'index.html', 'manifest.webmanifest', 'pen.mjs', 'vendor/perfect-freehand.mjs', 'vendor/fonts/fonts.css', 'icons/icon-192.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(self.clients.claim()); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request).then(r => {
    if (r.ok) { const copy = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); }
    return r;
  }).catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('index.html'))));
});
