// Mendiak: guarda la app para que abra sin conexión. Los datos van aparte (localStorage).
const CACHE = 'mendiak-v22';
const BASE = ['./', 'index.html', 'manifest.json', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(BASE.map(p => new Request(p, {cache:'reload'}))))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('mendiak-') && k !== CACHE).map(k => caches.delete(k)))));
  e.waitUntil(self.clients.claim());
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || (u.origin === location.origin && !u.href.startsWith(self.registration.scope)) || (u.origin !== location.origin && !['fonts.googleapis.com','fonts.gstatic.com','cdnjs.cloudflare.com'].includes(u.hostname))) return; // los datos siempre a la red
  // red primero (para recibir mejoras), caché si no hay conexión
  e.respondWith(fetch(e.request.mode === 'navigate' ? new Request(e.request, {cache:'no-store'}) : e.request).then(r => {
    if (r.ok && (u.origin === location.origin || u.hostname.includes('fonts') || u.hostname.includes('cdnjs'))) {
      const copia = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copia));
    }
    return r;
  }).catch(() => caches.open(CACHE).then(async c => (await c.match(e.request)) || (e.request.mode === 'navigate' ? await c.match('index.html') : null) || Response.error())));
});
