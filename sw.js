// Offline copy of the Castle Road page. Page = network first (3 s), then the saved copy, so a new version shows up on the next open.
// Ticks/notes/photos are queued by the page and sent to Drive when signal returns (the worker never touches those calls).
const V = 'castle-v8', HOME = self.location.hostname, OK = [HOME, 'cdn.jsdelivr.net', 'cdnjs.cloudflare.com', 'fonts.googleapis.com', 'fonts.gstatic.com'];
const PRE = ['./index.html', './manifest.webmanifest', './icon-180.png', './icon-192.png', './icon-512.png',
  'https://cdn.jsdelivr.net/npm/three@0.160.0/build/three.module.js',
  'https://cdn.jsdelivr.net/npm/three@0.160.0/examples/jsm/controls/OrbitControls.js',
  'https://cdn.jsdelivr.net/npm/three@0.160.0/examples/jsm/renderers/CSS2DRenderer.js',
  'https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js'];
// what cannot be downloaded now (weak signal) is taken from the previous copy, which is deleted right after
self.addEventListener('install', e => { e.waitUntil(caches.open(V).then(c => Promise.all(PRE.map(u => c.add(u).catch(() => caches.match(u).then(r => r && c.put(u, r)).catch(() => {}))))).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== V).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== 'GET' || !OK.includes(u.hostname) || u.searchParams.has('_v')) return;   // ?_v= is the page asking what is live now
  const home = new URL('./', self.registration.scope).pathname, page = u.hostname === HOME && (u.pathname === home || u.pathname === home + 'index.html');
  e.respondWith(caches.open(V).then(async c => {
    const k = page ? './index.html' : r, hit = await c.match(k);   // one saved page, whichever address opened it
    const net = () => fetch(page ? new Request(u.origin + u.pathname + u.search, { cache: 'no-cache' }) : r).then(async res => { if (res && (res.ok || res.type === 'opaque')) await c.put(k, res.clone()); return res; });
    if (page || u.hostname === HOME) {
      const n = net(); n.catch(() => {});
      try { const res = await (hit ? Promise.race([n, new Promise((_, rej) => setTimeout(rej, 3000))]) : n); return res.ok || !hit ? res : hit; }
      catch (x) { return hit || Response.error(); }
    }
    return hit || net().catch(() => Response.error());
  }));
});
