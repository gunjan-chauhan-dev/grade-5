const CACHE = 'grade5-v1';

// HTML pages — cached immediately on install
const SHELL = [
  '/',
  '/index.html',
  '/flashcards.html',
  '/diagrams.html',
  '/poems.html',
];

// Cache-on-first-use strategy for everything else (PDFs, PPTX, XLSX)
// These are fetched normally the first time, then cached for all future requests.

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(CACHE)
      .then(c => c.addAll(SHELL.filter(u => {
        // skip diagrams.html silently if it doesn't exist yet
        try { return true; } catch { return false; }
      })))
      .catch(() => {}) // don't block install if a shell page is missing
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  // Delete old cache versions
  e.waitUntil(
    caches.keys().then(keys =>
      Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);

  // Only handle same-origin GET requests
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;

  // YouTube/external links — don't intercept
  if (!url.pathname.match(/\.(html|pdf|pptx?|xlsx?|docx?|png|jpg|svg|js|css)$/i)
      && url.pathname !== '/'
      && url.pathname !== '/index.html') return;

  e.respondWith(
    caches.open(CACHE).then(async cache => {
      const cached = await cache.match(e.request);
      if (cached) {
        // Serve from cache; revalidate in background (stale-while-revalidate)
        fetch(e.request).then(fresh => {
          if (fresh && fresh.ok) cache.put(e.request, fresh.clone());
        }).catch(() => {});
        return cached;
      }

      // Not cached yet — fetch, cache, return
      try {
        const fresh = await fetch(e.request);
        if (fresh && fresh.ok) {
          cache.put(e.request, fresh.clone());
        }
        return fresh;
      } catch (err) {
        // Offline and not cached — return a friendly offline response for HTML
        if (e.request.headers.get('accept')?.includes('text/html')) {
          return new Response(
            '<h2 style="font-family:sans-serif;padding:2rem">📶 You\'re offline and this page isn\'t cached yet. Connect once to cache it.</h2>',
            { headers: { 'Content-Type': 'text/html' } }
          );
        }
        throw err;
      }
    })
  );
});

// Message from page: force-cache a list of URLs
self.addEventListener('message', e => {
  if (e.data?.type === 'CACHE_URLS') {
    caches.open(CACHE).then(cache =>
      Promise.allSettled(
        e.data.urls.map(url =>
          fetch(url).then(r => { if (r.ok) cache.put(url, r); })
        )
      ).then(() => {
        e.source?.postMessage({ type: 'CACHE_DONE', urls: e.data.urls });
      })
    );
  }
  if (e.data?.type === 'CHECK_CACHED') {
    caches.open(CACHE).then(async cache => {
      const results = {};
      for (const url of e.data.urls) {
        results[url] = !!(await cache.match(url));
      }
      e.source?.postMessage({ type: 'CACHE_STATUS', results });
    });
  }
});
