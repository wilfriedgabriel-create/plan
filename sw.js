/* Wilfrieds Journal – Service Worker: hält die Oberfläche für den Start ohne Netz bereit.
   Immer zuerst aus dem Netz (damit Änderungen sofort ankommen), nur ohne Verbindung aus dem Zwischenspeicher.
   Daten (Graph, OneDrive, Wetter) laufen nicht hierüber. */
const CACHE = 'wj-oberflaeche-11', SHARE = 'wj-geteilt';
const SHELL = ['./', 'index.html', 'app.js', 'tagebuch.js', 'seiten.js', 'vorlagen.js', 'styles.css', 'config.js', 'manifest.webmanifest', 'icon-64.png', 'icon-128.png', 'icon-192.png', 'icon-512.png',
  'https://alcdn.msauth.net/browser/2.35.0/js/msal-browser.min.js'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(SHELL.map(u => c.add(new Request(u, { cache: 'reload' })).catch(() => { })))));
  self.skipWaiting();
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE && k !== SHARE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method === 'POST' && new URL(r.url).searchParams.has('teilen')) { e.respondWith(takeShare(r)); return; }
  if (r.method !== 'GET') return;
  const u = new URL(r.url);
  const own = u.origin === self.location.origin && !u.pathname.includes('/api/');
  if (!own && u.hostname !== 'alcdn.msauth.net') return;
  // Eigene Dateien immer beim Server nachfragen: GitHub Pages erlaubt sonst 10 Minuten lang die alte Fassung aus dem Browser-Zwischenspeicher
  e.respondWith((own ? fetch(r, { cache: 'no-cache' }) : fetch(r)).then(res => {
    if (res.ok && !u.search) {   // geteilte Texte (…?text=…) nicht zwischenspeichern
      const copy = res.clone(); caches.open(CACHE).then(c => c.put(r, copy)); }
    return res;
  }).catch(() => caches.match(r, { ignoreSearch: true }).then(m => m || (r.mode === 'navigate' ? caches.match('index.html') : null)).then(m => m || Response.error())));
});

/* Aus der Galerie oder einer anderen App geteilt (share_target im Manifest, POST mit Dateien):
   Bilder und Text im Zwischenspeicher „wj-geteilt“ ablegen, dann die App mit ?geteilt=1 öffnen (seiten.js holt sie dort ab). */
async function takeShare(r) {
  try {
    const fd = await r.formData(), files = fd.getAll('bilder').filter(f => f && typeof f !== 'string' && f.size);
    await caches.delete(SHARE);
    const c = await caches.open(SHARE), base = self.registration.scope + 'geteilt/';
    for (let i = 0; i < files.length; i++) await c.put(base + i, new Response(files[i], { headers: { 'Content-Type': files[i].type || 'image/jpeg' } }));
    const info = { n: files.length, names: files.map(f => f.name || ''), mods: files.map(f => f.lastModified || 0), title: fd.get('title') || '', text: fd.get('text') || '', url: fd.get('url') || '' };
    await c.put(base + 'info', new Response(JSON.stringify(info), { headers: { 'Content-Type': 'application/json' } }));
  } catch (e) { }
  return Response.redirect(self.registration.scope + 'index.html?geteilt=1', 303);
}
