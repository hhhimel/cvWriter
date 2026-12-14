/* CV Builder v3 Service Worker — instant deploy updates + rock-solid offline Word/PDF generation */
const CACHE = 'cvbuilder-v4-1';
const STATIC = 'cvbuilder-static-v2';
const PRECACHE = [
  './',
  './index.html',
  './styles.css?v=41',
  './app.js?v=41',
  './enhance.js?v=41',
  './v3-tools.js?v=41',
  './shield.js?v=41',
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

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // Fonts & heavy immutable DOCX lib / icons: cache-first
  if (
    url.hostname === 'fonts.googleapis.com' ||
    url.hostname === 'fonts.gstatic.com' ||
    (url.origin === self.location.origin && (/^\/lib\//.test(url.pathname) || /^\/icons\//.test(url.pathname) || url.pathname.endsWith('/lib/docx.umd.js')))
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

  // App shell (HTML/CSS/JS): network-first so updates arrive immediately, with instant offline fallback
  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res && res.ok) caches.open(CACHE).then((c) => c.put(req, res.clone()));
        return res;
      })
      .catch(() =>
        caches.open(CACHE).then((c) =>
          c.match(req, { ignoreSearch: true }).then((hit) => hit || (req.mode === 'navigate' ? c.match('./index.html') : Response.error()))
        )
      )
  );
});
