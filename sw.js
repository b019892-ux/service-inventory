const CACHE = 'itpro-inv-v2';
const URLS = ['index.html', 'manifest.json'];

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(CACHE).then(c => c.addAll(URLS)).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  // Skip Google Apps Script URLs - always fetch from network
  if (url.hostname.includes('script.google.com') || url.hostname.includes('google.com')) {
    e.respondWith(fetch(e.request).catch(() => new Response('{}', {status:503})));
    return;
  }
  if (e.request.method !== 'GET') return;
  e.respondWith(
    fetch(e.request)
      .then(r => (caches.open(CACHE).then(c => c.put(e.request, r.clone())), r))
      .catch(() => caches.match(e.request))
  );
});
