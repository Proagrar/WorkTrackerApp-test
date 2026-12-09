const CACHE = 'worktracker-v4.205';
const SHELL = [
  './index.html',
  './app.html',
  './style.css',
  './config.js',
  './auth.js',
  './app.js',
  './planning.js',
  './fertilization.js',
  './fert-calc.js',
  './kartica-kmeta.js',
  './shipping.js',
  './predict.js',
  './manifest.json',
  './icons/icon.svg',
  './icons/Proagrar_LOGO.png',
  './icons/Proagrar_icon.png',
];

self.addEventListener('install', (e) => {
  e.waitUntil(
    caches.open(CACHE).then((c) => c.addAll(SHELL))
  );
  self.skipWaiting();
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (e) => {
  const url = e.request.url;

  // Always network-first for Supabase and CDN. cache: 'no-store' bypasses
  // the browser's own HTTP cache (not just ours) — without it, a plain
  // fetch() can let the browser reuse a cached REST/RPC response under
  // normal HTTP caching rules. Bit us 2026-11-10: a transient PostgREST
  // schema-cache error (PGRST201, since fixed server-side) got cached by
  // the browser for one exact query URL and kept being replayed from
  // disk cache long after the server was fixed — only an Incognito
  // window (no disk cache) or a manual cache-clear showed the real,
  // already-working response.
  // cdn.sheetjs.com serves xlsx.mjs — doesn't match the .js/.css check below
  // (".mjs" doesn't end with ".js"), so it used to fall through to the
  // cache-first branch meant for static icons, which has no real network
  // fallback on a transient fetch failure (Matej, 2026-11-11: "Failed to
  // fetch dynamically imported module" on the Izračun gnojila Excel export).
  if (url.includes('supabase.co') || url.includes('cdn.jsdelivr.net') || url.includes('cdn.sheetjs.com')) {
    e.respondWith(fetch(e.request, { cache: 'no-store' }).catch(() => caches.match(e.request)));
    return;
  }

  // Network-first for HTML, JS and CSS — always picks up code changes when
  // online. CSS used to be cache-first, but a deploy routinely changes app.js
  // markup and style.css layout together (e.g. a new grid column added to
  // both at once) — serving stale cached CSS against fresh JS/HTML silently
  // breaks that layout (an item overflowing into an extra implicit grid row)
  // until the user happens to hard-refresh. cache: 'no-store' bypasses the
  // browser's own HTTP cache, not just ours — otherwise a Cache-Control
  // header from GitHub Pages can make fetch() silently return a stale
  // response with no real network round-trip.
  if (url.endsWith('.html') || url.endsWith('.js') || url.endsWith('.css')) {
    e.respondWith(
      fetch(e.request, { cache: 'no-store' })
        .then(res => {
          const clone = res.clone();
          caches.open(CACHE).then(c => c.put(e.request, clone));
          return res;
        })
        .catch(() => caches.match(e.request))
    );
    return;
  }

  // Cache-first for icons, manifest — static assets that never change shape
  // together with app code, so staleness isn't a correctness risk here.
  e.respondWith(
    caches.match(e.request).then((cached) => cached ?? fetch(e.request))
  );
});
