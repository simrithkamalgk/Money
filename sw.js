// Money app: offline shell. Data lives in the page's own storage and syncs to Google Sheets.
const CACHE = 'money-v2.11.0';
const FONTS = 'money-fonts-v1';   // Google Sans, kept across updates so launches never wait for Google
const SHELL = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png', './apple-touch-icon.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE && k !== FONTS).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

self.addEventListener('message', e => {
  if (e.data === 'refresh') caches.delete(CACHE);
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  // the font: answer from the phone, refresh in the background
  if (url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com') {
    e.respondWith(caches.open(FONTS).then(cache => cache.match(e.request).then(hit => {
      const net = fetch(e.request).then(res => { if (res && (res.ok || res.type === 'opaque')) cache.put(e.request, res.clone()); return res; }).catch(() => hit);
      return hit || net;
    })));
    return;
  }
  // never touch calls to Google (the sheet API)
  if (url.origin !== self.location.origin || e.request.method !== 'GET') return;
  // app shell: answer from cache instantly, refresh the cache in the background
  e.respondWith(
    caches.open(CACHE).then(cache =>
      cache.match(e.request, { ignoreSearch: true }).then(hit => {
        // ask the site itself (not the phone's web cache), so a new version is picked up on the next open
        const net = fetch(new Request(e.request.url, { cache: 'no-cache', credentials: 'same-origin' })).then(res => {
          if (res && res.ok) cache.put(e.request, res.clone());
          return res;
        }).catch(() => hit || cache.match('./index.html'));
        return hit || net;
      })
    )
  );
});
