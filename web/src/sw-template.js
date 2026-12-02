// Shopwright service worker. Built into dist/sw.js by vite.config.ts, which fills in the
// version and the list of app files. Registered by main.tsx in production builds only.
//
//  - App files (HTML/JS/CSS/icons): cached at install, served from the cache, so the app
//    opens offline. A new deploy = a new worker with a new cache; the old one is deleted.
//  - Page loads: network first (to get updates), cached page when offline.
//  - Google Fonts: cached after first use.
//  - Supabase and everything else: not touched (sync handles being offline itself).

const VERSION = '__VERSION__'
const PRECACHE = __PRECACHE__
const APP_CACHE = 'shopwright-app-' + VERSION
const FONT_CACHE = 'shopwright-fonts'

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches
      .open(APP_CACHE)
      .then((cache) => cache.addAll(PRECACHE.map((u) => new Request(u, { cache: 'reload' }))))
      .then(() => self.skipWaiting()),
  )
})

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches
      .keys()
      .then((keys) => Promise.all(keys.filter((k) => k.startsWith('shopwright-app-') && k !== APP_CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim()),
  )
})

self.addEventListener('fetch', (event) => {
  const req = event.request
  if (req.method !== 'GET') return
  const url = new URL(req.url)

  if (url.origin === self.location.origin) {
    if (req.mode === 'navigate') {
      // The app is one page: any path is index.html (cached as '/').
      event.respondWith(
        fetch(req).catch(() => caches.match('/', { cacheName: APP_CACHE }).then((r) => r || Response.error())),
      )
      return
    }
    event.respondWith(
      caches.match(req, { cacheName: APP_CACHE }).then(
        (hit) =>
          hit ||
          fetch(req).then((res) => {
            // Lazily used app files (e.g. the sql.js wasm) are kept once fetched.
            if (res.ok && url.pathname.startsWith('/assets/')) {
              const copy = res.clone()
              void caches.open(APP_CACHE).then((c) => c.put(req, copy))
            }
            return res
          }),
      ),
    )
    return
  }

  if (url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com') {
    // Stale-while-revalidate: cached copy now, refreshed in the background.
    event.respondWith(
      caches.open(FONT_CACHE).then((cache) =>
        cache.match(req).then((hit) => {
          const net = fetch(req)
            .then((res) => {
              if (res.ok || res.type === 'opaque') void cache.put(req, res.clone())
              return res
            })
            .catch(() => hit || Response.error())
          return hit || net
        }),
      ),
    )
  }
})
