/* Wilfrieds Journal – Service Worker: hält die Oberfläche für den Start ohne Netz bereit.
   Immer zuerst aus dem Netz (damit Änderungen sofort ankommen), nur ohne Verbindung aus dem Zwischenspeicher.
   Daten (Graph, OneDrive, Wetter) laufen nicht hierüber. */
const CACHE = 'wj-oberflaeche-2';
const SHELL = ['./', 'index.html', 'app.js', 'tagebuch.js', 'styles.css', 'config.js', 'manifest.webmanifest', 'icon-64.png', 'icon-128.png', 'icon-192.png', 'icon-512.png',
  'https://alcdn.msauth.net/browser/2.35.0/js/msal-browser.min.js'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(SHELL.map(u => c.add(new Request(u, { cache: 'reload' })).catch(() => { })))));
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const r = e.request; if (r.method !== 'GET') return;
  const u = new URL(r.url);
  const own = u.origin === self.location.origin && !u.pathname.includes('/api/');
  if (!own && u.hostname !== 'alcdn.msauth.net') return;
  e.respondWith(fetch(r).then(res => {
    if (res.ok && !u.search) {   // geteilte Texte (…?text=…) nicht zwischenspeichern
      const copy = res.clone(); caches.open(CACHE).then(c => c.put(r, copy)); }
    return res;
  }).catch(() => caches.match(r, { ignoreSearch: true }).then(m => m || (r.mode === 'navigate' ? caches.match('index.html') : null)).then(m => m || Response.error())));
});
