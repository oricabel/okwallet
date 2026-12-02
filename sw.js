// OKwallet service worker: keeps a copy of everything the app needs, so it opens with no internet.
//
// Your own files (index.html, app.py, icons) are fetched fresh when online, so a new app.py reaches the
// phone on the next online start; offline, the saved copy is used. stlite, Python and the packages never
// change for a pinned version, so they are served from the saved copy first.
//
// Raise this number only to force every phone to throw away all saved files (e.g. after changing the stlite version).
const CACHE = "okwallet-v1";
const CORE = ["./", "./index.html", "./app.py", "./manifest.webmanifest", "./icons/icon-192.png", "./icons/favicon.png"];
const RUNTIME_HOSTS = ["cdn.jsdelivr.net", "pypi.org", "files.pythonhosted.org"];
const NETWORK_TIMEOUT_MS = 4000;

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE).then((cache) => cache.addAll(CORE)).then(() => self.skipWaiting()),
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim()),
  );
});

function withTimeout(promise, ms) {
  return new Promise((resolve, reject) => {
    const t = setTimeout(() => reject(new Error("timeout")), ms);
    promise.then((v) => { clearTimeout(t); resolve(v); }, (e) => { clearTimeout(t); reject(e); });
  });
}

// Own files: fresh copy when online (and save it), saved copy when offline or slow
async function networkFirst(request) {
  const cache = await caches.open(CACHE);
  try {
    const res = await withTimeout(fetch(request, { cache: "no-cache" }), NETWORK_TIMEOUT_MS);
    if (res && res.ok) cache.put(request, res.clone());
    return res;
  } catch (err) {
    const hit = await cache.match(request, { ignoreSearch: true });
    if (hit) return hit;
    throw err;
  }
}

// stlite, Python, packages: saved copy first, download (and save) only when missing
async function cacheFirst(request) {
  const cache = await caches.open(CACHE);
  const hit = await cache.match(request);
  if (hit) return hit;
  const res = await fetch(request);
  if (res && (res.ok || res.type === "opaque")) cache.put(request, res.clone());
  return res;
}

self.addEventListener("fetch", (event) => {
  const request = event.request;
  if (request.method !== "GET") return;
  const url = new URL(request.url);
  if (url.origin === self.location.origin) {
    event.respondWith(networkFirst(request));
  } else if (RUNTIME_HOSTS.includes(url.hostname)) {
    event.respondWith(cacheFirst(request));
  }
});
