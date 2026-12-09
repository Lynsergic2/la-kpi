// Guarda só os ficheiros da própria app (a «moldura»), para abrir depressa.
// Os dados (OneDrive / Microsoft) nunca ficam em cache aqui.
const CACHE = "kpi-app-v1";
const FICHEIROS = ["./", "index.html", "app.js", "config.js", "msal-browser.min.js", "manifest.webmanifest", "icon-192.png", "icon-512.png"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FICHEIROS)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET" || u.origin !== self.location.origin || u.pathname.endsWith("redirect.html") || u.search) return;
  // Rede primeiro (para apanhar versões novas), cache se estiver sem rede.
  e.respondWith(
    fetch(e.request).then(r => {
      if (r.ok) { const c = r.clone(); caches.open(CACHE).then(k => k.put(e.request, c)); }
      return r;
    }).catch(() => caches.match(e.request, { ignoreSearch: true }))
  );
});
