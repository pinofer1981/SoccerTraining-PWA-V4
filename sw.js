/* ============================================================================
 * SOCCERTRAINING PWA — SERVICE WORKER OFFLINE COMPLETO (v4.3)
 * Estrategias:
 *  - App Shell (index.html, manifest.json, icons/*): Pre-cache en install + Network-First
 *    para HTML con respaldo offline instantáneo (funciona con o sin internet).
 *  - CDN estáticos (Font Awesome, Google Fonts, Chart.js, pdf-lib): Stale-While-Revalidate
 *    para que los íconos, fuentes y gráficas funcionen 100% en modo OFF LINE.
 *  - Google Apps Script (script.google.com / googleusercontent.com): Bypass total
 *    (la caché de datos reales y cola de guardado offline la gestiona IndexedDB en
 *    OfflineEngineScript.html sin bloquear nunca las peticiones a Sheets).
 * ============================================================================ */
const ST_CACHE_SHELL = 'soccertraining-shell-v4.3';
const ST_CACHE_CDN = 'soccertraining-cdn-v4.3';
const ST_VALID_CACHES = [ST_CACHE_SHELL, ST_CACHE_CDN];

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

const ST_CDN_HOSTS = [
  'fonts.googleapis.com',
  'fonts.gstatic.com',
  'cdnjs.cloudflare.com',
  'cdn.jsdelivr.net'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(ST_CACHE_SHELL)
      .then((cache) => cache.addAll(ST_STATIC_ASSETS).catch(() => null))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((k) => !ST_VALID_CACHES.includes(k)).map((k) => caches.delete(k))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);

  // Nunca interceptar Google Apps Script ni Drive
  if (url.hostname.includes('script.google.com') || url.hostname.includes('googleusercontent.com')) {
    return;
  }

  // 1. Recursos CDN estáticos (Font Awesome, Google Fonts, Chart.js, pdf-lib): Cache-First / Stale-While-Revalidate
  if (ST_CDN_HOSTS.some((h) => url.hostname === h || url.hostname.endsWith('.' + h))) {
    event.respondWith(
      caches.open(ST_CACHE_CDN).then((cache) =>
        cache.match(req).then((cached) => {
          const networkPromise = fetch(req).then((res) => {
            if (res && (res.status === 200 || res.type === 'opaque')) {
              cache.put(req, res.clone()).catch(() => null);
            }
            return res;
          }).catch(() => cached);
          return cached || networkPromise;
        })
      )
    );
    return;
  }

  // Ignorar otros orígenes externos desconocidos
  if (url.origin !== self.location.origin) {
    return;
  }

  // 2. Navegación HTML: Network-First con respaldo offline inmediato
  if (req.mode === 'navigate' || (req.headers.get('accept') || '').includes('text/html')) {
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.status === 200) {
            const copy = res.clone();
            caches.open(ST_CACHE_SHELL).then((c) => c.put('./index.html', copy)).catch(() => null);
          }
          return res;
        })
        .catch(() => caches.match(req).then((r) => r || caches.match('./index.html') || caches.match('./')))
    );
    return;
  }

  // 3. Assets locales (íconos, manifest): Cache-First con actualización silenciosa
  event.respondWith(
    caches.open(ST_CACHE_SHELL).then((cache) =>
      cache.match(req).then((cached) => {
        const netFetch = fetch(req).then((res) => {
          if (res && res.status === 200) {
            cache.put(req, res.clone()).catch(() => null);
          }
          return res;
        }).catch(() => cached);
        return cached || netFetch;
      })
    )
  );
});
