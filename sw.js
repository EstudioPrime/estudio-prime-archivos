// Service worker: app instantánea (cache + actualización en segundo plano) y recepción de archivos desde "Compartir"
const CACHE = 'ep-archivos-v12';
const ASSETS = ['./', './index.html', './app.js', './msal.js', './pdf.min.mjs', './pdf.worker.min.mjs', './manifest.json', './icon-192.png', './icon-512.png'];
const WATCH = ['index.html', 'app.js'];       // si cambian, se avisa a la app para recargar

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE && k !== 'ep-pdf').map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open('ep-inbox', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('files', { autoIncrement: true });
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
async function saveShared(request) {
  const fd = await request.formData();
  const db = await idb();
  const files = fd.getAll('files').filter(f => f && f.name);
  await new Promise((res, rej) => {
    const tx = db.transaction('files', 'readwrite');
    files.forEach(f => tx.objectStore('files').add({ name: f.name, type: f.type, blob: f, at: Date.now() }));
    tx.oncomplete = res; tx.onerror = () => rej(tx.error);
  });
  return files.length;
}

async function refresh(req, c, hit) {
  try {
    const r = await fetch(req.url, { cache: 'no-cache' });
    if (!r.ok) return;
    const key = new Request(req.url.split('?')[0]);
    let changed = false;
    if (hit && WATCH.some(w => req.url.split('?')[0].endsWith(w) || req.url.split('?')[0].endsWith('/'))) {
      const [a, b] = await Promise.all([hit.clone().text(), r.clone().text()]);
      changed = a !== b;
    }
    await c.put(key, r.clone());
    if (changed) (await self.clients.matchAll()).forEach(x => x.postMessage('nueva-version'));
  } catch (_) { /* sin red: se queda lo guardado */ }
}

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method === 'POST' && url.pathname.endsWith('/share-target')) {
    e.respondWith((async () => {
      try { await saveShared(e.request); } catch (err) { /* sigue */ }
      return Response.redirect('./?shared=1', 303);
    })());
    return;
  }
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;   // Graph y login de Microsoft nunca pasan por aquí
  e.respondWith((async () => {
    const c = await caches.open(CACHE);
    const hit = await c.match(e.request, { ignoreSearch: true });
    if (hit) { e.waitUntil(refresh(e.request, c, hit)); return hit; }              // instantáneo
    try { const r = await fetch(e.request); if (r.ok) c.put(new Request(url.origin + url.pathname), r.clone()); return r; }
    catch (_) { return Response.error(); }
  })());
});
