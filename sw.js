const CACHE_NAME = 'gvm-cache-v3';
const OFFLINE_URL = '/';

// Assets to cache immediately on install
const PRECACHE_URLS = [
  '/',
  '/manifest.json',
  '/icon-192.svg',
  '/icon-512.svg'
];

// Install: cache essential assets
self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => {
        return cache.addAll(PRECACHE_URLS).catch(err => {
          console.log('Precache failed (non-critical):', err);
          // Try caching just the main page
          return cache.add(OFFLINE_URL).catch(() => {});
        });
      })
  );
  self.skipWaiting();
});

// Activate: clean old caches
self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys().then(cacheNames => {
      return Promise.all(
        cacheNames
          .filter(name => name !== CACHE_NAME)
          .map(name => caches.delete(name))
      );
    })
  );
  self.clients.claim();
});

// Fetch: Network-first with cache fallback
self.addEventListener('fetch', event => {
  // Only handle GET requests
  if (event.request.method !== 'GET') return;

  // Skip cross-origin requests (except icon service)
  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin && !url.hostname.includes('ui-avatars.com')) {
    return;
  }

  // For navigation requests, use network-first
  if (event.request.mode === 'navigate') {
    event.respondWith(
      fetch(event.request)
        .then(response => {
          if (response && response.status === 200) {
            const clone = response.clone();
            caches.open(CACHE_NAME).then(cache => {
              cache.put(event.request, clone).catch(() => {});
            });
          }
          return response;
        })
        .catch(() => {
          return caches.match(OFFLINE_URL).then(cached => {
            return cached || new Response(
              '<html><body style="font-family:sans-serif;text-align:center;padding:50px"><h1>📱 GVM</h1><p>Vous êtes hors ligne.</p><p>Veuillez vérifier votre connexion internet.</p><button onclick="location.reload()" style="padding:10px 30px;font-size:16px;cursor:pointer">🔄 Réessayer</button></body></html>',
              { headers: { 'Content-Type': 'text/html; charset=utf-8' } }
            );
          });
        })
    );
    return;
  }

  // For other requests: network-first with cache fallback
  event.respondWith(
    fetch(event.request)
      .then(response => {
        if (response && response.status === 200 && response.type !== 'opaque') {
          const clone = response.clone();
          caches.open(CACHE_NAME).then(cache => {
            cache.put(event.request, clone).catch(() => {});
          });
        }
        return response;
      })
      .catch(() => {
        return caches.match(event.request).then(cached => {
          return cached || new Response('', { status: 408 });
        });
      })
  );
});

// Handle messages from the main app
self.addEventListener('message', event => {
  if (event.data === 'skipWaiting') {
    self.skipWaiting();
  }
});
