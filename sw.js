// Offline copy of the Castle Road page. Page = network first (3 s), then the saved copy, so a new version shows up on the next open.
// Ticks/notes/photos are queued by the page and sent to Drive when signal returns (the worker never touches those calls).
const V = 'castle-v3', OK = ['nachostax.github.io', 'cdn.jsdelivr.net', 'cdnjs.cloudflare.com', 'fonts.googleapis.com', 'fonts.gstatic.com'];
const PRE = ['./', './index.html', './manifest.webmanifest', './icon-180.png', './icon-192.png', './icon-512.png',
  'https://cdn.jsdelivr.net/npm/three@0.160.0/build/three.module.js',
  'https://cdn.jsdelivr.net/npm/three@0.160.0/examples/jsm/controls/OrbitControls.js',
  'https://cdn.jsdelivr.net/npm/three@0.160.0/examples/jsm/renderers/CSS2DRenderer.js',
  'https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js'];
self.addEventListener('install', e => { e.waitUntil(caches.open(V).then(c => Promise.all(PRE.map(u => c.add(u).catch(() => {})))).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== V).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== 'GET' || !OK.includes(u.hostname)) return;
  e.respondWith(caches.open(V).then(async c => {
    const page = r.mode === 'navigate' || u.hostname === 'nachostax.github.io';
    const hit = await c.match(r, { ignoreSearch: r.mode === 'navigate' });
    const net = () => fetch(r).then(res => { if (res && (res.ok || res.type === 'opaque')) c.put(r, res.clone()); return res; });
    if (page) {
      try { return await Promise.race([net(), new Promise((_, rej) => setTimeout(() => rej(), 3000))]); }
      catch (x) { return hit || (r.mode === 'navigate' ? await c.match('./index.html') : null) || await net().catch(() => Response.error()); }
    }
    return hit || await net().catch(() => (r.mode === 'navigate' ? c.match('./index.html') : Response.error()));
  }));
});
