// A.C. Carpi — Service Worker
// Bump this version string whenever you update any cached file,
// otherwise users will keep seeing the old cached version.
const CACHE_NAME = 'ac-carpi-v7';

const APP_SHELL = [
  './',
  './index.html',
  './gps-dashboard.html',
  './strength-dashboard.html',
  './team-public.html',
  './players%20database.html',
  './training-log.html',
  './theme.js',
  './manifest.json',
  './icon-192.png',
  './icon-512.png'
];

// Install: pre-cache the app shell
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(APP_SHELL))
  );
  self.skipWaiting();
});

// Activate: clean up old caches
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      )
    )
  );
  self.clients.claim();
});

// Fetch: network-first for HTML (so data stays fresh),
// cache-first for everything else (icons, fonts, etc.)
self.addEventListener('fetch', (event) => {
  const req = event.request;

  // Non gestire richieste non-GET (es. Firestore usa POST) né le API Google/Firebase:
  // vanno sempre direttamente in rete, senza passare dalla cache.
  if (req.method !== 'GET') return;
  const host = new URL(req.url).hostname;
  if (/(googleapis\.com|firebaseio\.com|firebaseapp\.com|google\.com|gstatic\.com\/firebasejs)$/.test(host) ||
      host.endsWith('googleapis.com') || host.endsWith('firebaseio.com') || host.endsWith('firebaseapp.com')) return;

  if (req.mode === 'navigate' || (req.method === 'GET' && req.headers.get('accept')?.includes('text/html'))) {
    event.respondWith(
      fetch(req, { cache: 'no-store' })
        .then((res) => {
          if (res.ok) { const resClone = res.clone(); caches.open(CACHE_NAME).then((cache) => cache.put(req, resClone)); }
          return res;
        })
        .catch(() => caches.match(req).then((res) => res || caches.match('./index.html')))
    );
    return;
  }

  event.respondWith(
    caches.match(req).then((cached) => {
      return (
        cached ||
        fetch(req).then((res) => {
          if (res.ok && res.type !== 'opaque') { const resClone = res.clone(); caches.open(CACHE_NAME).then((cache) => cache.put(req, resClone)); }
          return res;
        })
      );
    })
  );
});
