// OFFIC8 Secretary: keeps the page shell for opening offline. Videos and /api calls always go to the network.
const CACHE = "offic8-m-v2";
self.addEventListener("install", e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(["/m/", "/m/manifest.webmanifest", "/m/icon-192.png", "/m/themes/index.json"])).then(() => self.skipWaiting())); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET" || u.origin !== location.origin || e.request.mode !== "navigate" || !u.pathname.startsWith("/m")) return;
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(x => x.put("/m/", c)); return r; }).catch(() => caches.match("/m/")));
});
