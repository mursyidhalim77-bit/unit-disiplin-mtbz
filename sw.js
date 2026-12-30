/* Simpan paparan aplikasi supaya boleh dibuka tanpa internet. Naikkan VERSI setiap kali fail berubah. */
const VERSI = 'v8';
const FAIL = ['./', 'index.html', 'tetapan.js', 'jsQR.js', 'fon.woff2', 'arab.woff2', 'logo.webp', 'manifest.webmanifest', 'ikon-180.png', 'ikon-192.png', 'ikon-512.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(VERSI).then(c => c.addAll(FAIL)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== VERSI).map(x => caches.delete(x)))).then(() => self.clients.claim())));
/* rangkaian dahulu supaya kemas kini cepat sampai, simpanan jika tiada internet */
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(fetch(e.request).then(r => {
    if (r.ok) { const s = r.clone(); caches.open(VERSI).then(c => c.put(e.request, s)); }
    return r;
  }).catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('./'))));
});
