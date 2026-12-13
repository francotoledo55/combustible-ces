/* Service worker — Combustible CES
   La app abre al instante desde el teléfono (caché) y se actualiza en segundo plano. */
const CACHE = 'ces-combustible-v15';
const SHELL = ['./', 'index.html', 'common.js', 'ticket.js', 'logo.png', 'icon-192.png', 'icon-512.png', 'manifest.webmanifest', 'topo-dark.svg', 'topo-light.svg',
  'fonts/lexend-latin-600-normal.woff2', 'fonts/lexend-latin-700-normal.woff2', 'fonts/source-sans-3-latin-400-normal.woff2', 'fonts/source-sans-3-latin-600-normal.woff2', 'fonts/source-sans-3-latin-700-normal.woff2'];
/* librerías con versión fija en la URL: nunca cambian, se guardan para siempre */
const CDN = ['cdn.jsdelivr.net', 'cdnjs.cloudflare.com', 'tessdata.projectnaptha.com'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE && k !== 'ces-cdn').map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const req = e.request, u = new URL(req.url);
  if (req.method !== 'GET') return;
  if (u.hostname.endsWith('supabase.co') || u.hostname.endsWith('tile.openstreetmap.org')) return; // datos y mapas: siempre en vivo
  if (CDN.includes(u.hostname)) { // caché primero
    e.respondWith(caches.open('ces-cdn').then(c => c.match(req).then(hit => hit || fetch(req).then(r => { if (r && (r.ok || r.type === 'opaque')) c.put(req, r.clone()); return r; }))));
    return;
  }
  if (u.origin !== location.origin) return;
  // app: responde desde caché al instante y actualiza en segundo plano
  const net = fetch(req).then(r => { if (r && r.ok) { const cp = r.clone(); caches.open(CACHE).then(c => c.put(req, cp)); } return r; });
  e.respondWith(caches.match(req, { ignoreSearch: true }).then(hit => {
    if (hit) { e.waitUntil(net.catch(() => {})); return hit; }
    return net.catch(() => req.mode === 'navigate' ? caches.match('index.html') : Response.error());
  }));
});
