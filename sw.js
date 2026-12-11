// Checkpoint — mode hors ligne.
// La page est toujours prise sur Internet quand il y a du réseau (donc toujours à jour),
// et la copie gardée sur le téléphone sert quand il n'y en a pas (sous-sol, chantier sans signal).
const CACHE = 'checkpoint-v2';
const CORE = ['./', './index.html', './checkpoint.webmanifest', './checkpoint-icon-180.png', './checkpoint-icon-192.png', './checkpoint-icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys()
      .then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return; // la synchro d'équipe (POST) passe toujours directement
  const u = new URL(r.url);
  if (u.searchParams.has('chk')) return; // vérification de version : toujours sur Internet
  if (r.mode === 'navigate') {
    if (!/\/(index\.html)?$/.test(u.pathname)) return; // autres pages (vue 3D…) : jamais gardées à la place de l'app
    e.respondWith(page(e)); return;
  }
  if (u.origin === location.origin) { e.respondWith(fresh(e)); return; }
  if (u.hostname === 'fonts.googleapis.com' || u.hostname === 'fonts.gstatic.com') { e.respondWith(keep(r)); }
});

// Page : réseau d'abord (3,5 s max), sinon la copie du téléphone.
async function page(e) {
  const c = await caches.open(CACHE);
  // no-cache : on redemande toujours au serveur s'il y a une nouvelle version (pas de vieille copie du navigateur)
  const net = fetch(e.request.url, { cache: 'no-cache' }).then(res => {
    if (res && res.ok) c.put('./index.html', res.clone());
    return res;
  });
  e.waitUntil(net.catch(() => {}));
  const wait = new Promise(ok => setTimeout(ok, 3500, null));
  try {
    const res = await Promise.race([net, wait]);
    if (res) return res;
  } catch (err) { /* hors ligne */ }
  const hit = (await c.match('./index.html')) || (await c.match('./'));
  return hit || net;
}

// Icônes et fichiers du site : la copie tout de suite, mise à jour en arrière-plan.
async function fresh(e) {
  const c = await caches.open(CACHE);
  const hit = await c.match(e.request, { ignoreSearch: true });
  const net = fetch(e.request).then(res => {
    if (res && res.ok) c.put(e.request, res.clone());
    return res;
  }).catch(() => hit);
  e.waitUntil(net);
  return hit || net;
}

// Polices : gardées une fois pour toutes.
async function keep(r) {
  const c = await caches.open(CACHE);
  const hit = await c.match(r);
  if (hit) return hit;
  try {
    const res = await fetch(r);
    if (res && (res.ok || res.type === 'opaque')) c.put(r, res.clone());
    return res;
  } catch (err) {
    return Response.error();
  }
}
