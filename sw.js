/* Service worker: keeps the portfolio working on slow or lost connections.
   Pages: network first, but fall back to the saved copy after 3 seconds (or offline).
   Photos, logos and fonts: saved copy first, refreshed quietly in the background. */
const VERSION = 'v2';
const CORE = ['/', '/assets/gabriel-mugisha.webp', '/logo-badge-black.svg'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
function timeout(ms) { return new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), ms)); }
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.protocol !== 'http:' && url.protocol !== 'https:') return; // ignore browser-extension and other schemes
  if (url.hostname.indexOf('script.google') >= 0) return; // never cache the booking service
  const isPage = req.mode === 'navigate';
  if (isPage) {
    e.respondWith((async () => {
      const cache = await caches.open(VERSION);
      const fetching = fetch(req).then(res => { if (res && res.ok) cache.put('/', res.clone()).catch(() => {}); return res; });
      try { return await Promise.race([fetching, timeout(3000)]); }
      catch (err) { const hit = await cache.match('/'); return hit || fetching; }
    })());
    return;
  }
  e.respondWith((async () => {
    const cache = await caches.open(VERSION);
    const hit = await cache.match(req);
    const refresh = fetch(req).then(res => { if (res && (res.ok || res.type === 'opaque')) cache.put(req, res.clone()).catch(() => {}); return res; }).catch(() => hit);
    return hit || refresh;
  })());
});
