/* CV Builder v4.2 Native PWA Service Worker
   - Instant deploy updates via SKIP_WAITING message
   - Network-first for HTML/CSS/JS shell; Cache-first for Word lib, icons & fonts
   - Full offline functionality (editor, ATS matcher, cover letter, Word .docx & PDF print) */
const CACHE = 'cvbuilder-v4-3';
const STATIC = 'cvbuilder-static-v3';
const PRECACHE = [
  './',
  './index.html',
  './styles.css?v=43',
  './app.js?v=43',
  './enhance.js?v=43',
  './v3-tools.js?v=43',
  './pwa-native.js?v=43',
  './shield.js?v=43',
  './manifest.webmanifest',
  './lib/docx.umd.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/favicon-32.png',
  './icons/apple-touch-icon.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE).then((cache) => cache.addAll(PRECACHE)).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE && k !== STATIC).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // Fonts, heavy immutable Word lib, and icons: cache-first
  if (
    url.hostname === 'fonts.googleapis.com' ||
    url.hostname === 'fonts.gstatic.com' ||
    (url.origin === self.location.origin && (
      url.pathname.includes('/lib/') ||
      url.pathname.includes('/icons/')
    ))
  ) {
    event.respondWith(
      caches.open(STATIC).then((cache) =>
        cache.match(req).then((hit) => hit || fetch(req).then((res) => {
          if (res && (res.ok || res.type === 'opaque')) cache.put(req, res.clone());
          return res;
        }).catch(() => hit))
      )
    );
    return;
  }

  if (url.origin !== self.location.origin) return;

  // App shell (HTML/CSS/JS): network-first so updates show immediately, seamless offline fallback
  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res && res.ok) caches.open(CACHE).then((c) => c.put(req, res.clone()));
        return res;
      })
      .catch(() =>
        caches.open(CACHE).then((c) =>
          c.match(req, { ignoreSearch: true }).then((hit) =>
            hit || (req.mode === 'navigate' ? c.match('./index.html') : Response.error())
          )
        )
      )
  );
});
