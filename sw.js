// The Pyramid Principle — network-first service worker (fresh online, works offline). Bump CACHE to force refresh.
const CACHE = 'pyramid-principle-v1';
const ASSETS = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './icon.svg'];
self.addEventListener('install', e => e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k=>k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  if (new URL(e.request.url).origin !== self.location.origin) return;
  e.respondWith(fetch(e.request).then(res => { const c=res.clone(); caches.open(CACHE).then(x=>x.put(e.request,c)).catch(()=>{}); return res; }).catch(()=>caches.match(e.request).then(h=>h||caches.match('./index.html'))));
});
