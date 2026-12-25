const CACHE_PREFIX = "al-walidayni-4-pwa-";
const CACHE_NAME = CACHE_PREFIX + "v11";
// Harus sama dengan alamat Chart.js di index.html
const CHART_JS_URL = "https://cdn.jsdelivr.net/npm/chart.js@4.6.4/dist/chart.umd.min.js";
const STATIC_ASSETS = [
  "./",
  "./manifest.json",
  "./icon-192.png",
  "./icon-512.png"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) =>
      Promise.all([
        cache.addAll(STATIC_ASSETS.map((url) => new Request(url, { cache: "reload" }))),
        // Gangguan CDN tidak boleh menggagalkan pemasangan
        cache.add(CHART_JS_URL).catch(() => {})
      ])
    )
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          // Hanya hapus cache lama milik aplikasi ini, bukan milik situs lain di domain yang sama
          .filter((key) => key.startsWith(CACHE_PREFIX) && key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      )
    ).then(() => self.clients.claim())
  );
});

async function saveToCache(key, response) {
  const cache = await caches.open(CACHE_NAME);
  await cache.put(key, response);
}

// Halaman: utamakan versi terbaru dari internet, pakai cache hanya saat offline
async function networkFirstPage(event) {
  try {
    const res = await fetch(event.request);
    if (res.ok) event.waitUntil(saveToCache("./", res.clone()));
    return res;
  } catch (err) {
    const cached = await caches.match("./");
    if (cached) return cached;
    throw err;
  }
}

// Ikon, manifest, Chart.js: cache dulu agar cepat
async function cacheFirst(event) {
  const cached = await caches.match(event.request);
  if (cached) return cached;
  const res = await fetch(event.request);
  if (res.ok) event.waitUntil(saveToCache(event.request, res.clone()));
  return res;
}

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  if (req.mode === "navigate") {
    event.respondWith(networkFirstPage(event));
    return;
  }

  // Permintaan lain (termasuk data absensi dari Google Apps Script) langsung ke internet
  const isOwnFile = new URL(req.url).origin === self.location.origin;
  if (isOwnFile || req.url === CHART_JS_URL) {
    event.respondWith(cacheFirst(event));
  }
});
