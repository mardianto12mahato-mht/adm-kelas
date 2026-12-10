/* Service Worker Adm Kelas v1.1.0 — Cache aset statis saja; API GAS tidak pernah di-cache SW */
const SW_VER = 'adm-kelas-v1.1.0';
const ASET = [
  './',
  './index.html',
  './manifest.json',
  './css/style.css?v=1.1.0',
  './js/config.js?v=1.1.0',
  './js/ikon.js?v=1.1.0',
  './js/excel.js?v=1.1.0',
  './js/logika-admkelas.js?v=1.1.0',
  './js/demo.js?v=1.1.0',
  './js/api.js?v=1.1.0',
  './js/app.js?v=1.1.0'
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(SW_VER).then((c) => c.addAll(ASET)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== SW_VER).map((k) => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (e) => {
  const url = e.request.url || '';
  if (e.request.method !== 'GET' || url.includes('script.google.com') || url.includes('script.googleusercontent.com')) {
    return;
  }
  if (e.request.mode === 'navigate') {
    e.respondWith(fetch(e.request).catch(() => caches.match('./index.html')));
    return;
  }
  e.respondWith(
    caches.match(e.request).then((hit) => {
      const net = fetch(e.request).then((res) => {
        if (res && res.ok && res.type === 'basic') {
          const clone = res.clone();
          caches.open(SW_VER).then((c) => c.put(e.request, clone));
        }
        return res;
      }).catch(() => hit);
      return hit || net;
    })
  );
});
