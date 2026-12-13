/* Service worker — Combustible CES: funciona sin señal en la gasolinera */
const CACHE = 'ces-combustible-v9';
const SHELL = ['./', 'index.html', 'common.js', 'ticket.js', 'logo.png', 'icon-192.png', 'icon-512.png', 'manifest.webmanifest', 'topo-dark.svg', 'topo-light.svg'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.hostname.endsWith('supabase.co') || u.hostname.endsWith('tile.openstreetmap.org')) return; // API y mapas nunca se guardan // la API nunca se guarda en caché
  // red primero para la app (siempre la versión más nueva), caché si no hay señal
  e.respondWith(fetch(e.request).then(r => { if (r && (r.ok || r.type === 'opaque')) { const cp = r.clone(); caches.open(CACHE).then(c => c.put(e.request, cp)); } return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('index.html'))));
});
