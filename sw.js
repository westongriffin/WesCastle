/* Wes's Castle service worker — NETWORK-FIRST so a new index.html always
   wins; the cache only serves when offline. Cross-origin requests (the
   Firebase backend) pass through untouched. */
const CACHE = 'wes-castle-v3';
const PRECACHE = ['./', 'index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png'];

self.addEventListener('install', e => {
  // best effort: a missing file must never block the install
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(PRECACHE.map(u => c.add(u).catch(() => {})))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  // drop every older cache so an installed app never serves a stale index.html from a previous version
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || !e.request.url.startsWith(self.location.origin)) return;
  e.respondWith(
    fetch(e.request).then(res => {
      if (res.ok) { // only good answers are kept — never a 404/500 page for offline use
        const copy = res.clone();
        caches.open(CACHE).then(c => c.put(e.request, copy)).catch(() => {});
      }
      return res;
    }).catch(() => e.request.mode === 'navigate'
      // offline page load: any path/query (a tracking link, a home-screen start_url) gets the shell
      ? caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('./')).then(r => r || caches.match('index.html'))
      : caches.match(e.request))
  );
});
