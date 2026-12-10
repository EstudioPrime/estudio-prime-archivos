// Service worker: cache de la app + recepción de archivos desde "Compartir" (WhatsApp, etc.)
const CACHE = 'ep-archivos-v2';
const ASSETS = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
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

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method === 'POST' && url.pathname.endsWith('/share-target')) {
    e.respondWith((async () => {
      try { await saveShared(e.request); } catch (err) { /* sigue */ }
      return Response.redirect('./?shared=1', 303);
    })());
    return;
  }
  if (e.request.method !== 'GET') return;
  // Nunca cachear Graph ni login de Microsoft
  if (url.hostname.includes('graph.microsoft.com') || url.hostname.includes('login.microsoftonline.com')) return;
  e.respondWith(fetch(e.request).then(r => { const cp = r.clone(); caches.open(CACHE).then(c => c.put(e.request, cp)); return r; }).catch(() => caches.match(e.request)));
});
