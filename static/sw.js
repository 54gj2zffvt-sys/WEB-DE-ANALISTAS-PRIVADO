const CACHE_NAME = "smart-ventas-v1";
const APP_SHELL = [
  "/static/style.css",
  "/static/interactive.js",
  "/static/manifest.json",
  "/offline",
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(APP_SHELL)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches
      .keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Rutas que nunca deben guardarse ni servirse desde la cache: login/logout
// (siempre deben pasar por el servidor) y exportacion de PDF (binario grande,
// se descarga aparte).
const NUNCA_CACHEAR = ["/login", "/logout", "/export/", "/pdf-viewer"];

self.addEventListener("fetch", (event) => {
  const { request } = event;
  if (request.method !== "GET") return;

  const url = new URL(request.url);
  if (url.origin !== self.location.origin) return;
  if (NUNCA_CACHEAR.some((p) => url.pathname.startsWith(p))) return;

  if (url.pathname.startsWith("/static/")) {
    // Archivos estaticos (CSS/JS/iconos): de la cache primero, se renuevan en
    // segundo plano.
    event.respondWith(
      caches.match(request).then((cached) => {
        const fetchPromise = fetch(request)
          .then((resp) => {
            const copy = resp.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(request, copy));
            return resp;
          })
          .catch(() => cached);
        return cached || fetchPromise;
      })
    );
    return;
  }

  // Paginas del dashboard: intenta la red primero (datos frescos); si no hay
  // conexion, muestra la ultima version que se guardo de esa misma pagina.
  event.respondWith(
    fetch(request)
      .then((resp) => {
        if (resp.ok) {
          const copy = resp.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(request, copy));
        }
        return resp;
      })
      .catch(() =>
        caches.match(request).then((cached) => cached || caches.match("/offline"))
      )
  );
});
