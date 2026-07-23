/**
 * Service worker for Infrastructure Map.
 *
 * IMPORTANT - to stop the "I updated index.html but the phone/browser still
 * shows the old version" problem: every time you upload a new index.html,
 * also bump the CACHE_VERSION number below (e.g. 'v1' -> 'v2'). That gives
 * this file a new cache name, so browsers automatically throw away the old
 * cached copy and fetch fresh files - no manual "clear site data" needed.
 */
const CACHE_VERSION = 'v2';
const CACHE_NAME = 'infra-map-' + CACHE_VERSION;

const CORE_ASSETS = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png',
  './icon-512.png',
  './icon-512-maskable.png'
];

// Install: pre-cache the core app shell, then activate immediately
// (skipWaiting) instead of waiting for all tabs to close.
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(CORE_ASSETS))
      .then(() => self.skipWaiting())
  );
});

// Activate: delete any caches from older versions, then take control of
// open tabs right away (clients.claim) instead of waiting for a reload.
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((key) => key !== CACHE_NAME).map((key) => caches.delete(key))
      ))
      .then(() => self.clients.claim())
  );
});

// Fetch strategy: network-first for the HTML page itself (so you always get
// the latest version when online), falling back to cache when offline.
// Everything else (icons, manifest) is cache-first for speed.
self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const isHTML = req.mode === 'navigate' || (req.headers.get('accept') || '').includes('text/html');

  if (isHTML) {
    event.respondWith(
      fetch(req)
        .then((res) => {
          const resClone = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, resClone));
          return res;
        })
        .catch(() => caches.match(req).then((cached) => cached || caches.match('./index.html')))
    );
    return;
  }

  event.respondWith(
    caches.match(req).then((cached) => {
      if (cached) return cached;
      return fetch(req).then((res) => {
        const resClone = res.clone();
        caches.open(CACHE_NAME).then((cache) => cache.put(req, resClone));
        return res;
      });
    })
  );
});
