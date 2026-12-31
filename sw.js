// THIEN AN AI (bản điện thoại) — offline app shell. Requests to the AI services are never touched.
const CACHE = "thienan-1.3.0-myax3nh7";
const SHELL = ["./","index.html","style.css","markdown.js","core.js","tools.js","skills.js","app.js","manifest.webmanifest","licenses.txt","icons/icon-192.png","icons/icon-512.png","icons/apple-touch-icon.png","icons/icon-maskable.png"];
const LAZY = ["vendor/docx.js", "vendor/exceljs.min.js", "vendor/pptxgen.bundle.js", "vendor/jszip.min.js"];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then(async (c) => {
    await c.addAll(SHELL);
    c.addAll(LAZY).catch(() => {});           // big libraries: best effort, else cached on first use
  }));
  self.skipWaiting();
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith("thienan-") && k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET" || u.origin !== self.location.origin) return;
  e.respondWith(caches.open(CACHE).then(async (c) => {
    const hit = await c.match(e.request, { ignoreSearch: true });
    if (hit) return hit;
    const r = await fetch(e.request);
    if (r.ok && r.type === "basic") c.put(e.request, r.clone());
    return r;
  }).catch(() => caches.match("index.html")));
});
