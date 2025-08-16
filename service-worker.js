self.addEventListener('install', (e) => {
  e.waitUntil((async () => {
    const cache = await caches.open('timetable-scheduler-v3');
    await cache.addAll([
      './','./index.html','./styles.css','./app.js','./manifest.webmanifest',
      './icons/icon-192.png','./icons/icon-512.png','./icons/maskable-512.png',
      'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js'
    ]);
  })());
  self.skipWaiting();
});
self.addEventListener('activate', (e) => { e.waitUntil(self.clients.claim()); });
self.addEventListener('fetch', (e) => {
  e.respondWith((async () => {
    const cached = await caches.match(e.request);
    if (cached) return cached;
    try {
      const fresh = await fetch(e.request);
      const cache = await caches.open('timetable-scheduler-v3');
      cache.put(e.request, fresh.clone());
      return fresh;
    } catch { return cached || Response.error(); }
  })());
});
