// ─── SERVICE WORKER — Nugalma Bio PWA ────────────────────────────────────────
const CACHE_NAME = "nugalma-bio-v2";
const BASE = "/nugalma-agent";
const ASSETS = [
  BASE + "/",
  BASE + "/index.html",
  BASE + "/manifest.json",
  BASE + "/icon-192.png",
  BASE + "/icon-512.png",
];

// Installation : mise en cache des ressources statiques
self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      console.log("[SW] Mise en cache des ressources");
      return cache.addAll(ASSETS).catch(() => {
        // Ignore les erreurs d'icônes manquantes
        return cache.addAll([BASE + "/"]);
      });
    })
  );
  self.skipWaiting();
});

// Activation : suppression de l'ancien cache
self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((k) => k !== CACHE_NAME)
          .map((k) => {
            console.log("[SW] Suppression ancien cache :", k);
            return caches.delete(k);
          })
      )
    )
  );
  self.clients.claim();
});

// Fetch : Cache-First pour les assets, Network-First pour le reste
self.addEventListener("fetch", (event) => {
  // Ignorer les requêtes non-GET et les API externes
  if (event.request.method !== "GET") return;
  if (event.request.url.includes("anthropic.com")) return;

  event.respondWith(
    caches.match(event.request).then((cached) => {
      if (cached) return cached;

      return fetch(event.request)
        .then((response) => {
          // Mettre en cache les ressources statiques
          if (
            response.ok &&
            (event.request.url.includes(".js") ||
              event.request.url.includes(".css") ||
              event.request.url.includes(".html") ||
              event.request.url.endsWith("/"))
          ) {
            const clone = response.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
          }
          return response;
        })
        .catch(() => {
          // Hors-ligne : retourner la page principale en cache
          return caches.match(BASE + "/") || caches.match(BASE + "/index.html");
        });
    })
  );
});