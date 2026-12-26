// Offline support for the Hugger workroom.
// Keeps a copy of the app's pages, styles, scripts, logo, fonts and libraries on this device,
// so the system opens and works with no internet. Data itself is saved by app.js (offline copy + outbox).
// Bump VERSION when the list below changes.
const VERSION = "hugger-offline-20261226e";

const APP_FILES = [
  "./", "index.html", "app.html", "styles.css", "app.js", "excel-report.js", "website.js",
  "supabase-config.js", "logo.jpg", "logo.ico", "day.html", "day.js"
];
const LIBRARIES = [
  "https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2.120.0/dist/umd/supabase.js",
  "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js",
  "https://fonts.googleapis.com/css2?family=Oswald:wght@500;600;700&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap",
  "https://fonts.googleapis.com/css2?family=Oswald:wght@500;600;700&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap"
];
// Pinned, never-changing files: served from the copy first.
const STATIC_HOSTS = ["cdn.jsdelivr.net", "cdnjs.cloudflare.com", "fonts.googleapis.com", "fonts.gstatic.com"];

self.addEventListener("install", (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(VERSION);
    // One missing file must not stop the rest from being saved.
    await Promise.allSettled([
      ...APP_FILES.map((url) => cache.add(new Request(url, { cache: "reload" }))),
      ...LIBRARIES.map((url) => cache.add(new Request(url, { mode: "cors", credentials: "omit" })))
    ]);
    await self.skipWaiting();
  })());
});

self.addEventListener("activate", (event) => {
  event.waitUntil((async () => {
    for (const key of await caches.keys()) if (key !== VERSION) await caches.delete(key);
    await self.clients.claim();
  })());
});

async function fromNetwork(request, timeoutMs) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(request, { signal: controller.signal });
  } finally {
    clearTimeout(timer);
  }
}

// App files: newest from the internet when it answers quickly, otherwise the saved copy.
async function networkFirst(request) {
  const cache = await caches.open(VERSION);
  try {
    const response = await fromNetwork(request, 5000);
    if (response.ok) cache.put(request, response.clone());
    return response;
  } catch {
    const saved = await cache.match(request) || await cache.match(request, { ignoreSearch: true })
      || (request.mode === "navigate" ? await cache.match("app.html") : null);
    return saved || Response.error();
  }
}

// Libraries and fonts: saved copy first; fetch and keep it if missing.
async function cacheFirst(request) {
  const cache = await caches.open(VERSION);
  const saved = await cache.match(request);
  if (saved) return saved;
  const response = await fetch(request);
  if (response.ok || response.type === "opaque") cache.put(request, response.clone());
  return response;
}

self.addEventListener("fetch", (event) => {
  const { request } = event;
  if (request.method !== "GET") return;
  const url = new URL(request.url);
  if (url.origin === self.location.origin) {
    event.respondWith(networkFirst(request));
  } else if (STATIC_HOSTS.includes(url.hostname)) {
    event.respondWith(cacheFirst(request));
  }
  // Everything else (Supabase data, sign-in, photos) goes straight to the internet.
});
