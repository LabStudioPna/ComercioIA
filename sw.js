/* ==========================================================================
   ComercioIA — Offline-First Service Worker (Network-First + Offline Cache)
   Always serves fresh updates when online, and guarantees 100% offline POS
   when internet drops.
   ========================================================================== */

const CACHE_NAME = 'comercioia-fisco-light-v15';
const CORE_ASSETS = [
  './',
  './index.html',
  './app.html',
  './fisco-style-mobile.css',
  './fisco-style-mobile.js',
  './saas-gate.js',
  './guia-completa.html',
  './manifest.json',
  './favicon.ico',
  './apple-touch-icon.png',
  './icon.svg',
  './icon-192.png',
  './icon-512.png',
  './hero-store.jpg',
  './tokens.css',
  './landing.css',
  './app.css',
  './store-presets.js',
  './promo-engine.js',
  './ai-engine.js',
  './excel-engine.js',
  './barcode-scanner.js',
  './landing.js',
  './app.js',
  './tracker.js'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => Promise.allSettled(CORE_ASSETS.map((u) => cache.add(u).catch(() => {}))))
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const url = new URL(event.request.url);
  const isSameOrigin = url.origin === self.location.origin;
  const isAllowedCdn = url.hostname === 'cdn.jsdelivr.net' || url.hostname === 'unpkg.com';
  if (!isSameOrigin && !isAllowedCdn) return;

  // Network-first with automatic cache refresh & instant offline fallback
  event.respondWith(
    fetch(event.request)
      .then((response) => {
        if (response && (response.status === 200 || response.type === 'opaque')) {
          const copy = response.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
        }
        return response;
      })
      .catch(() => caches.match(event.request, { ignoreSearch: true }))
  );
});
