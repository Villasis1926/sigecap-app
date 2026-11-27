const CACHE_VERSION = "sigecap-offline-v5";
const APP_SHELL_URLS = [
  "/",
  "/manifest.json",
  "/surexport.png",
  "/pob.png",
  "/empresario_login.png"
];

const CDN_HOSTS = [
  "cdn.tailwindcss.com",
  "cdnjs.cloudflare.com",
  "unpkg.com"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_VERSION).then((cache) => {
      return Promise.allSettled(
        APP_SHELL_URLS.map((url) => cache.add(url))
      );
    }).then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((k) => k !== CACHE_VERSION)
          .map((k) => caches.delete(k))
      )
    ).then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);

  // Nunca interceptar llamadas API (las maneja IndexedDB desde la app)
  if (url.pathname.startsWith("/api/") || url.pathname === "/health") {
    return;
  }

  // Navegación principal ("/"): Network-first con respaldo inmediato en caché offline
  if (req.mode === "navigate" || url.pathname === "/") {
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.ok) {
            const copy = res.clone();
            caches.open(CACHE_VERSION).then((c) => c.put("/", copy));
          }
          return res;
        })
        .catch(() => caches.match("/") || caches.match(req))
    );
    return;
  }

  // Recursos estáticos propios y librerías CDN: Cache-first con actualización en segundo plano
  const esMismoOrigen = url.origin === self.location.origin;
  const esCdnConocido = CDN_HOSTS.some((h) => url.hostname.includes(h));

  if (esMismoOrigen || esCdnConocido) {
    event.respondWith(
      caches.match(req).then((cached) => {
        const netPromise = fetch(req)
          .then((res) => {
            if (res && (res.ok || res.type === "opaque")) {
              const copy = res.clone();
              caches.open(CACHE_VERSION).then((c) => c.put(req, copy));
            }
            return res;
          })
          .catch(() => cached);
        return cached || netPromise;
      })
    );
  }
});
