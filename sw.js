// Keeps the app openable without signal (warehouse). Network first with a short
// timeout so updates still arrive; falls back to the cached copy when offline.
const CACHE = 'qr-stock-count-v3';
const ASSETS = ['./index.html', './compare.html', './vendor/xlsx.full.min.js'];
const TIMEOUT_MS = 4000;

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (e) => {
  const req = e.request;
  const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return; // API calls go straight to the network
  // one cache entry per page/file, ignoring ?query (the supervisor link carries ?api=&key=)
  url.search = '';
  if (url.pathname.endsWith('/')) url.pathname += 'index.html';
  const key = url.href;
  e.respondWith((async () => {
    const cache = await caches.open(CACHE);
    try {
      const res = await Promise.race([
        fetch(req),
        new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), TIMEOUT_MS))
      ]);
      if (res && res.ok && res.type === 'basic') cache.put(key, res.clone());
      return res;
    } catch (err) {
      const hit = await cache.match(key);
      if (hit) return hit;
      throw err;
    }
  })());
});
