// Naikkan versi kalau daftar FILES berubah, supaya cache lama dibuang.
const CACHE = "laporan-v12";
const FILES = ["./", "index.html", "laporan.js", "jspdf.umd.min.js", "jspdf.plugin.autotable.min.js", "pdf-lib.min.js",
  "pdf.min.js", "pdf.worker.min.js", "libur.js",
  "manifest.webmanifest", "icon-192.png", "icon-512.png"];

self.addEventListener("install", (e) => {
  self.skipWaiting(); // versi baru langsung aktif, tidak menunggu semua tab ditutup
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES)));
});
self.addEventListener("activate", (e) => e.waitUntil(caches.keys().then((keys) =>
  Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())));
// Jaringan dulu supaya selalu dapat versi terbaru; cache hanya untuk saat offline.
self.addEventListener("fetch", (e) => {
  if (e.request.method !== "GET") return;
  e.respondWith(fetch(e.request).then((r) => {
    const salinan = r.clone();
    caches.open(CACHE).then((c) => c.put(e.request, salinan));
    return r;
  }).catch(() => caches.match(e.request)));
});
