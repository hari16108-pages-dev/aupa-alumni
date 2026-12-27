/**
 * AUPA Alumni Network - Progressive Web App Service Worker
 * Department of Physics, CEG, Anna University
 * Patron: Prof. Dr. R. Asokamani
 */

const CACHE_NAME = 'aupa-alumni-cache-v2.2.4';

const PRECACHE_ASSETS = [
  './',
  './index.html',
  './style.css',
  './memories.css',
  './jobs.css',
  './research-hub.css',
  './universal-search.css',
  './app.js',
  './memories.js',
  './jobs.js',
  './research-hub.js',
  './universal-search.js',
  './job-ace-micromatic-metallurgist.jpg',
  './job-hle-glascoat-walkin.jpg',
  './job-midhani-backlog-recruitment-2026.jpg',
  './job-ming-chi-phd-electrochemical-2026.jpg',
  './job-barc-oces-dgfs-recruitment-2027.jpg',
  './job-ttk-prestige-head-maintenance-hosur-2026.jpg',
  './job-ttk-prestige-shift-supervisor-hosur-2026.jpg',
  './job-tnpsc-combined-technical-2026.jpg',
  './memory-aupa-book-donation-velraj.jpg',
  './pwa.js',
  './manifest.webmanifest',
  './manifest.json',
  './og-preview.png',
  './og-preview-square.png',
  './icons/icon.svg',
  './icons/favicon.svg',
  './icons/icon-72.png',
  './icons/icon-96.png',
  './icons/icon-128.png',
  './icons/icon-144.png',
  './icons/icon-152.png',
  './icons/icon-180.png',
  './icons/icon-192.png',
  './icons/icon-384.png',
  './icons/icon-512.png',
  './icons/icon-maskable-192.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png'
];

// Install Event - Pre-cache core application shell
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      // Use addAll with error resilience
      return Promise.allSettled(
        PRECACHE_ASSETS.map((url) =>
          cache.add(url).catch((err) => {
            console.warn(`[PWA SW] Failed to pre-cache ${url}:`, err);
          })
        )
      );
    }).then(() => {
      // Activate immediately without waiting for old tabs to close
      return self.skipWaiting();
    })
  );
});

// Activate Event - Clean up outdated cache versions
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((cacheNames) => {
      return Promise.all(
        cacheNames.map((name) => {
          if (name !== CACHE_NAME) {
            console.log(`[PWA SW] Deleting obsolete cache: ${name}`);
            return caches.delete(name);
          }
        })
      );
    }).then(() => {
      // Claim control over all open clients immediately
      return self.clients.claim();
    })
  );
});

// Fetch Event - Hybrid Caching Strategy
self.addEventListener('fetch', (event) => {
  const req = event.request;
  const url = new URL(req.url);

  // Skip non-GET requests
  if (req.method !== 'GET') {
    return;
  }

  // 1. Navigation Requests (HTML pages) -> Network first with cache fallback
  if (req.mode === 'navigate') {
    event.respondWith(
      fetch(req, { cache: 'no-cache' })
        .then((networkResponse) => {
          if (networkResponse && networkResponse.status === 200) {
            const clone = networkResponse.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, clone));
          }
          return networkResponse;
        })
        .catch(async () => {
          // If offline, return cached index.html
          const cachedResponse = await caches.match(req);
          if (cachedResponse) return cachedResponse;
          return caches.match('./index.html') || caches.match('/');
        })
    );
    return;
  }

  // 2. App Code Assets (same-origin JS & CSS) -> Network first with cache fallback so mobile always gets latest UI/voting updates
  const isSameOriginCode =
    url.origin === self.location.origin &&
    (url.pathname.endsWith('.js') || url.pathname.endsWith('.css'));

  if (isSameOriginCode) {
    event.respondWith(
      fetch(req, { cache: 'no-cache' })
        .then((networkResponse) => {
          if (networkResponse && networkResponse.status === 200) {
            const clone = networkResponse.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, clone));
          }
          return networkResponse;
        })
        .catch(() => caches.match(req))
    );
    return;
  }

  // 3. Other Static Assets (Images, Icons, CDN Fonts) -> Cache First / Stale While Revalidate
  const isStaticAsset =
    url.origin === self.location.origin ||
    url.hostname.includes('cdnjs.cloudflare.com') ||
    url.hostname.includes('fonts.googleapis.com') ||
    url.hostname.includes('fonts.gstatic.com');

  if (isStaticAsset) {
    event.respondWith(
      caches.match(req).then((cachedResponse) => {
        const fetchPromise = fetch(req)
          .then((networkResponse) => {
            if (networkResponse && networkResponse.status === 200) {
              const clone = networkResponse.clone();
              caches.open(CACHE_NAME).then((cache) => cache.put(req, clone));
            }
            return networkResponse;
          })
          .catch(() => cachedResponse);

        return cachedResponse || fetchPromise;
      })
    );
    return;
  }

  // Default: Network with cache fallback
  event.respondWith(
    fetch(req).catch(() => caches.match(req))
  );
});

// Listen for messages from web pages
self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});
