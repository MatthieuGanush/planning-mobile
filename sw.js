// Planning Goulard mobile : rend l'appli installable et accélère le démarrage.
// Fichiers de l'appli : réseau d'abord (mises à jour immédiates), copie locale si hors ligne.
// Moteur Pyodide (adresses versionnées, ne changent jamais) : copie locale d'abord.
const CACHE = "planning-v1";

self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys()
    .then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.hostname === "cdn.jsdelivr.net" && url.pathname.startsWith("/pyodide/")) {
    e.respondWith(caches.open(CACHE).then(async (c) => {
      const vu = await c.match(req);
      if (vu) return vu;
      const r = await fetch(req);
      if (r.ok) c.put(req, r.clone());
      return r;
    }));
  } else if (url.origin === location.origin) {
    e.respondWith(fetch(req).then((r) => {
      if (r.ok) { const copie = r.clone(); caches.open(CACHE).then((c) => c.put(req, copie)); }
      return r;
    }).catch(() => caches.match(req, { ignoreSearch: true })));
  }
});
