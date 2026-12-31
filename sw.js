/* ============================================================================
 * SOCCERTRAINING PWA — SERVICE WORKER MULTIPLATAFORMA (iOS / Android / PC / Mac)
 * Estrategia segura:
 *  - Network-First para navegaciones HTML (siempre obtiene la última versión y
 *    respalda offline sin quedar atrapado en caché).
 *  - Bypass total para Google Apps Script (script.google.com / googleusercontent)
 *    y métodos POST para que NUNCA bloquee lecturas ni guardados en Sheets.
 *  - Cache-First ligero para íconos y manifest locales.
 * ============================================================================ */
const ST_CACHE_VERSION = 'soccertraining-pwa-v4.2';
const ST_STATIC_ASSETS = [
  './',
  './index.html',
  './manifest.json',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png',
  './icons/logo-soccertraining.png',
  './icons/favicon-32.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(ST_CACHE_VERSION)
      .then((cache) => cache.addAll(ST_STATIC_ASSETS).catch(() => null))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((k) => k !== ST_CACHE_VERSION).map((k) => caches.delete(k))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);
  // Nunca interceptar llamadas a Google Apps Script, Google Drive ni APIs externas dinámicas
  if (
    url.origin !== self.location.origin ||
    url.hostname.includes('google.com') ||
    url.hostname.includes('googleusercontent.com')
  ) {
    return;
  }

  // Navegación HTML: Network-First con respaldo en caché para funcionar incluso offline
  if (req.mode === 'navigate' || (req.headers.get('accept') || '').includes('text/html')) {
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.status === 200) {
            const copy = res.clone();
            caches.open(ST_CACHE_VERSION).then((c) => c.put(req, copy)).catch(() => null);
          }
          return res;
        })
        .catch(() => caches.match(req).then((r) => r || caches.match('./index.html')))
    );
    return;
  }

  // Assets estáticos locales (íconos, manifest): Cache-First con actualización silenciosa
  event.respondWith(
    caches.match(req).then((cached) => {
      const netFetch = fetch(req).then((res) => {
        if (res && res.status === 200) {
          const copy = res.clone();
          caches.open(ST_CACHE_VERSION).then((c) => c.put(req, copy)).catch(() => null);
        }
        return res;
      }).catch(() => cached);
      return cached || netFetch;
    })
  );
});
