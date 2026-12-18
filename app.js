'use strict';
/* ===== Estudio Prime Archivos — versión liviana ===== */
const CONFIG = {
  clientId: '68ad2166-05a1-4344-8922-c4c8b81ce8a1',
  tenant: 'estudioprimelegal.com',
  driveId: 'b!_S-eENIzAU2oEP1YOd01Zk8HG2Gp9ZZBtO4hSnbeHcHsKrRJyj5jQ7c2lURZBoYt',
  rootPath: 'ESTUDIO PRIME',            // la app nunca sale de esta carpeta
  scopes: ['Files.ReadWrite.All'],
  user: 'gestion@estudioprimelegal.com'
};
const G = 'https://graph.microsoft.com/v1.0';
const D = `/drives/${CONFIG.driveId}`;
const SEL = 'id,name,folder,size,lastModifiedDateTime,webUrl';
const $ = id => document.getElementById(id);
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const fmt = n => n > 1e6 ? (n / 1e6).toFixed(1) + ' MB' : Math.max(1, Math.round((n || 0) / 1e3)) + ' KB';
const sleep = ms => new Promise(r => setTimeout(r, ms));
const coll = new Intl.Collator('es', { numeric: true, sensitivity: 'base' });

/* ---------- almacenamiento local (seguro ante errores/cupo) ---------- */
const LS = {
  get(k) { try { return localStorage.getItem(k); } catch (_) { return null; } },
  set(k, v) { try { localStorage.setItem(k, v); return true; } catch (_) { return false; } },
  del(k) { try { localStorage.removeItem(k); } catch (_) {} }
};
function clearCache() {
  try { Object.keys(localStorage).filter(k => k.startsWith('ep_c_') || k === 'ep_ci').forEach(k => localStorage.removeItem(k)); } catch (_) {}
  mem.clear();
}

/* ---------- caché de listados: memoria + disco (últimas 25 carpetas visitadas) ---------- */
const mem = new Map();                        // id -> { items, t }
const slim = it => ({ id: it.id, name: it.name, f: it.folder ? (it.folder.childCount || 0) : -1, size: it.size || 0, d: (it.lastModifiedDateTime || '').slice(0, 10), u: it.webUrl });
const sortItems = a => a.sort((x, y) => coll.compare(x.name, y.name));
function cget(id) {
  if (mem.has(id)) return mem.get(id);
  const s = LS.get('ep_c_' + id);
  if (!s) return null;
  try { const v = { items: JSON.parse(s), t: 0 }; mem.set(id, v); return v; } catch (_) { return null; }
}
function persist(id, items) {
  let idx; try { idx = JSON.parse(LS.get('ep_ci') || '[]'); } catch (_) { idx = []; }
  idx = idx.filter(x => x !== id); idx.unshift(id);
  while (idx.length > 25) LS.del('ep_c_' + idx.pop());
  LS.set('ep_ci', JSON.stringify(idx));
  if (!LS.set('ep_c_' + id, JSON.stringify(items))) { clearCache(); mem.set(id, { items, t: Date.now() }); }
}

/* ---------- autenticación ---------- */
const msalApp = new window.msal.PublicClientApplication({
  auth: { clientId: CONFIG.clientId, authority: 'https://login.microsoftonline.com/' + CONFIG.tenant,
          redirectUri: location.origin + location.pathname.replace(/[^/]*$/, '') },
  cache: { cacheLocation: 'localStorage' }
});
let account = null, rootId = null, path = [], items = [], selected = new Set();
let authDone; const authReady = new Promise(r => authDone = r);   // las llamadas a Graph esperan aquí
let tk = null, tkExp = 0, tkP = null;
async function token() {
  await authReady;
  if (tk && Date.now() < tkExp - 120000) return tk;
  if (tkP) return tkP;
  tkP = (async () => {
    const req = { scopes: CONFIG.scopes, account };
    try { const r = await msalApp.acquireTokenSilent(req); tk = r.accessToken; tkExp = r.expiresOn ? +new Date(r.expiresOn) : Date.now() + 3e6; return tk; }
    catch (e) { await msalApp.acquireTokenRedirect(req); return new Promise(() => {}); }
    finally { tkP = null; }
  })();
  return tkP;
}
async function g(p, opt = {}, retry = 1) {
  const t = await token();
  const r = await fetch(G + p, { ...opt, headers: { Authorization: 'Bearer ' + t, ...(opt.json ? { 'Content-Type': 'application/json' } : {}), ...(opt.headers || {}) }, body: opt.json ? JSON.stringify(opt.json) : opt.body });
  if ((r.status === 429 || r.status === 503 || r.status === 504) && retry) {
    await sleep(Math.min(5, +r.headers.get('Retry-After') || 1) * 1000);
    return g(p, opt, retry - 1);
  }
  if (!r.ok) { let m = r.status + ''; try { m = (await r.json()).error.message; } catch (_) {} throw new Error(m); }
  return r.status === 204 ? null : r.json();
}

/* ---------- listados ---------- */
async function fetchChildren(id) {
  let url = `${D}/items/${id}/children?$top=200&$select=${SEL}`, out = [];
  for (let i = 0; i < 10 && url; i++) {
    const r = await g(url);
    out.push(...r.value);
    url = r['@odata.nextLink'] ? r['@odata.nextLink'].replace(G, '') : null;
  }
  return sortItems(out.map(slim));
}
async function load(id) { const v = await fetchChildren(id); mem.set(id, { items: v, t: Date.now() }); persist(id, v); return v; }
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
/* Muestra al instante lo guardado y luego actualiza con lo de la nube */
async function listSWR(id, cb, stale) {
  const c = cget(id);
  if (c) cb(c.items, false);
  try {
    const fresh = await load(id);
    if (stale()) return fresh;
    if (!c || !same(c.items, fresh)) cb(fresh, true);
    return fresh;
  } catch (e) { if (!stale()) cb(c ? c.items : null, true, e); }
}
/* Precarga en segundo plano (1 petición por 20 carpetas) para que entrar a una carpeta sea instantáneo */
let pfN = 0;
async function prefetch(list) {
  const my = ++pfN;
  const need = list.filter(i => i.f > 0 && !(mem.get(i.id) && Date.now() - mem.get(i.id).t < 120000)).slice(0, 40);
  for (let i = 0; i < need.length; i += 20) {
    if (my !== pfN) return;
    const ch = need.slice(i, i + 20);
    try {
      const r = await g('/$batch', { method: 'POST', json: { requests: ch.map((f, k) => ({ id: String(k), method: 'GET', url: `${D}/items/${f.id}/children?$top=200&$select=${SEL}` })) } });
      r.responses.forEach(x => { if (x.status === 200 && !x.body['@odata.nextLink']) mem.set(ch[+x.id].id, { items: sortItems(x.body.value.map(slim)), t: Date.now() }); });
    } catch (_) { return; }
  }
}

function toast(t, bad) { const e = $('toast'); e.textContent = t; e.className = bad ? 'err' : ''; e.style.display = 'block'; clearTimeout(toast.t); toast.t = setTimeout(() => e.style.display = 'none', bad ? 7000 : 3000); }
const crumbsHtml = p => p.map((c, i) => `<a href="#" data-i="${i}">${i ? ' › ' : ''}${esc(c.name)}</a>`).join('');

let seq = 0;
function show() {
  const cur = path[path.length - 1], my = ++seq;
  $('crumbs').innerHTML = crumbsHtml(path);
  const stale = () => my !== seq;
  const first = cget(cur.id);
  if (!first) $('list').innerHTML = '<p style="padding:14px;color:var(--mut)">Cargando…</p>';
  return listSWR(cur.id, (v, isFresh, err) => {
    if (v === null) { $('list').innerHTML = '<p class="err" style="padding:14px">No se pudo cargar: ' + esc(err.message) + '</p>'; return; }
    if (err) toast('Sin conexión: muestro lo último guardado', true);
    items = v;
    for (const id of [...selected]) if (!items.some(i => i.id === id)) selected.delete(id);
    renderList();
  }, stale).then(fresh => { if (fresh && !stale()) setTimeout(() => prefetch(fresh), 250); });
}
function renderList() {
  const L = $('list');
  if (!items.length) { L.innerHTML = '<p style="padding:14px;color:var(--mut)">Carpeta vacía</p>'; $('btnMove').disabled = true; return; }
  L.innerHTML = items.map((it, i) =>
    `<div class="row" data-i="${i}"><input type="checkbox"${selected.has(it.id) ? ' checked' : ''}><div class="ico">${it.f >= 0 ? '📁' : '📄'}</div><div class="name">${esc(it.name)}<div class="sub">${it.f >= 0 ? it.f + ' elem.' : fmt(it.size)} · ${it.d.split('-').reverse().join('-')}</div></div></div>`).join('');
  $('btnMove').disabled = !selected.size;
}
$('list').addEventListener('change', e => {
  const row = e.target.closest && e.target.closest('.row'); if (!row || e.target.type !== 'checkbox') return;
  const it = items[+row.dataset.i];
  e.target.checked ? selected.add(it.id) : selected.delete(it.id);
  $('btnMove').disabled = !selected.size;
});
$('list').addEventListener('click', e => {
  const row = e.target.closest('.row'); if (!row || !e.target.closest('.name')) return;
  const it = items[+row.dataset.i];
  if (it.f >= 0) { path.push({ id: it.id, name: it.name }); selected.clear(); $('btnMove').disabled = true; show(); }
  else openFile(it);
});
/* Abrir archivo: enlace directo de descarga (sin la página pesada de SharePoint) */
async function openFile(it) {
  toast('Abriendo ' + it.name + '…');
  try {
    const r = await g(`${D}/items/${it.id}?$select=id,@microsoft.graph.downloadUrl`);
    const url = r['@microsoft.graph.downloadUrl'];
    if (!url) throw new Error('sin enlace');
    const a = document.createElement('a'); a.href = url; a.download = it.name; a.rel = 'noopener';
    document.body.appendChild(a); a.click(); a.remove();
    $('toast').style.display = 'none';
  } catch (e) { toast('No se pudo abrir, uso SharePoint…', true); window.open(it.u, '_blank'); }
}
$('crumbs').addEventListener('click', e => {
  const a = e.target.closest('a'); if (!a) return; e.preventDefault();
  path = path.slice(0, +a.dataset.i + 1); selected.clear(); show();
});

/* ---------- operaciones ---------- */
let busy = 0;
async function pool(list, n, fn) {
  let i = 0;
  await Promise.all(Array.from({ length: Math.min(n, list.length) }, async () => { while (i < list.length) await fn(list[i++]); }));
}
$('btnNew').onclick = async () => {
  const name = (prompt('Nombre de la nueva carpeta:') || '').trim();
  if (!name) return;
  try { await g(`${D}/items/${path[path.length - 1].id}/children`, { method: 'POST', json: { name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' } }); toast('Carpeta creada'); show(); }
  catch (e) { toast('No se creó: ' + e.message, true); }
};
async function upload(file, parentId) {                      // sin duplicados: si existe, falla y avisa
  const url = `${D}/items/${parentId}:/${encodeURIComponent(file.name)}:/content?@microsoft.graph.conflictBehavior=fail`;
  if (file.size <= 4 * 1024 * 1024) { await g(url, { method: 'PUT', body: file, headers: { 'Content-Type': file.type || 'application/octet-stream' } }); return; }
  const s = await g(`${D}/items/${parentId}:/${encodeURIComponent(file.name)}:/createUploadSession`, { method: 'POST', json: { item: { '@microsoft.graph.conflictBehavior': 'fail' } } });
  const CH = 16 * 320 * 1024; let pos = 0;                   // trozos de ~5 MB
  while (pos < file.size) {
    const end = Math.min(pos + CH, file.size);
    const r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${pos}-${end - 1}/${file.size}` }, body: file.slice(pos, end) });
    if (!r.ok && r.status !== 202) throw new Error('subida ' + r.status);
    pos = end;
  }
}
async function uploadMany(files, parentId, onOk) {
  busy++; let n = 0; const errs = [];
  try {
    await pool(files, 3, async f => {
      try { await upload(f.file, parentId); n++; if (onOk) onOk(f); toast(`Subiendo… ${n}/${files.length}`); }
      catch (er) { errs.push(f.file.name + ': ' + er.message); }
    });
  } finally { busy--; }
  toast(errs.length ? errs.join(' · ') : `Listo: ${n} archivo(s)`, !!errs.length);
  return n;
}
$('btnUp').onclick = () => $('picker').click();
$('picker').onchange = async e => {
  const files = [...e.target.files].map(file => ({ file })); e.target.value = '';
  if (!files.length) return;
  toast('Subiendo…');
  await uploadMany(files, path[path.length - 1].id);
  show();
};

/* Archivos recibidos desde "Compartir" (WhatsApp, correo…) */
function idb() { return new Promise((res, rej) => { const r = indexedDB.open('ep-inbox', 1); r.onupgradeneeded = () => r.result.createObjectStore('files', { autoIncrement: true }); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); }
async function inboxAll() { const db = await idb(); return new Promise(res => { const out = []; const q = db.transaction('files').objectStore('files').openCursor(); q.onsuccess = () => { const c = q.result; if (c) { out.push({ key: c.key, ...c.value }); c.continue(); } else res(out); }; q.onerror = () => res(out); }); }
async function inboxDel(keys) { const db = await idb(); const tx = db.transaction('files', 'readwrite'); keys.forEach(k => tx.objectStore('files').delete(k)); return new Promise(r => tx.oncomplete = r); }
async function checkInbox() {
  const list = await inboxAll(); const b = $('inboxBanner');
  if (!list.length) { b.style.display = 'none'; return; }
  b.style.display = 'block';
  b.innerHTML = `📥 ${list.length} archivo(s) recibido(s): <b>${list.map(f => esc(f.name)).join(', ')}</b><br>Entra a la carpeta destino y toca: <button id="btnPut" style="margin-top:8px">Guardar aquí</button> <button id="btnDrop" class="sec" style="margin-top:8px">Descartar</button>`;
  $('btnPut').onclick = async () => {
    const done = [];
    const files = list.map(f => ({ file: new File([f.blob], f.name, { type: f.type }), key: f.key }));
    await uploadMany(files, path[path.length - 1].id, f => done.push(f.key));
    await inboxDel(done); checkInbox(); show();
  };
  $('btnDrop').onclick = async () => { if (confirm('¿Descartar los archivos recibidos? No se subirán.')) { await inboxDel(list.map(f => f.key)); checkInbox(); } };
}

/* Mover: selector de carpeta destino dentro de ESTUDIO PRIME */
let moveSrc = [], mPath = [], mSeq = 0;
$('btnMove').onclick = () => { moveSrc = [...selected]; mPath = [path[0]]; $('modal').style.display = 'block'; mShow(); };
$('mCancel').onclick = () => $('modal').style.display = 'none';
$('mCrumbs').addEventListener('click', e => { const a = e.target.closest('a'); if (!a) return; e.preventDefault(); mPath = mPath.slice(0, +a.dataset.i + 1); mShow(); });
let mItems = [];
function mShow() {
  $('mCrumbs').innerHTML = crumbsHtml(mPath);
  const cur = mPath[mPath.length - 1], my = ++mSeq;
  if (!cget(cur.id)) $('mList').innerHTML = '<p style="padding:14px;color:var(--mut)">Cargando…</p>';
  listSWR(cur.id, (v, _f, err) => {
    if (v === null) { $('mList').innerHTML = '<p class="err" style="padding:14px">' + esc(err.message) + '</p>'; return; }
    mItems = v.filter(c => c.f >= 0 && !moveSrc.includes(c.id));
    $('mList').innerHTML = mItems.length ? mItems.map((c, i) => `<div class="row" data-i="${i}"><div class="ico">📁</div><div class="name">${esc(c.name)}</div></div>`).join('') : '<p style="padding:14px;color:var(--mut)">Sin subcarpetas aquí</p>';
  }, () => my !== mSeq).then(f => { if (f && my === mSeq) setTimeout(() => prefetch(f), 150); });
}
$('mList').addEventListener('click', e => { const row = e.target.closest('.row'); if (!row) return; const c = mItems[+row.dataset.i]; mPath.push({ id: c.id, name: c.name }); mShow(); });
$('mOk').onclick = async () => {
  const dest = mPath[mPath.length - 1], ids = moveSrc.slice();
  $('modal').style.display = 'none';
  const names = new Map(items.map(i => [i.id, i.name]));
  items = items.filter(i => !ids.includes(i.id)); selected.clear(); renderList();     // se ve al instante
  toast('Moviendo…'); busy++;
  let ok = 0; const errs = [];
  try {
    for (let i = 0; i < ids.length; i += 20) {                                         // 1 petición por 20 elementos
      const ch = ids.slice(i, i + 20);
      try {
        const r = await g('/$batch', { method: 'POST', json: { requests: ch.map((id, k) => ({ id: String(k), method: 'PATCH', url: `${D}/items/${id}`, headers: { 'Content-Type': 'application/json' }, body: { parentReference: { id: dest.id }, '@microsoft.graph.conflictBehavior': 'fail' } })) } });
        r.responses.forEach(x => { if (x.status >= 200 && x.status < 300) ok++; else errs.push((names.get(ch[+x.id]) || 'archivo') + ': ' + ((x.body && x.body.error && x.body.error.message) || x.status)); });
      } catch (e) { ch.forEach(id => errs.push((names.get(id) || 'archivo') + ': ' + e.message)); }
    }
  } finally { busy--; }
  load(dest.id).catch(() => {});
  toast(errs.length ? errs.join(' · ') : ok + ' movido(s) a ' + dest.name, !!errs.length);
  show();
};

/* ---------- arranque ---------- */
function showLogin() {
  $('bar').style.display = 'none'; $('list').innerHTML = ''; $('crumbs').innerHTML = ''; $('login').style.display = 'block';
}
async function init() {
  await msalApp.initialize();
  const res = await msalApp.handleRedirectPromise();
  account = res ? res.account : (msalApp.getAllAccounts()[0] || null);
  if (!account) { LS.del('ep_ok'); showLogin(); return; }
  if ((account.username || '').toLowerCase() !== CONFIG.user) {
    $('bar').style.display = 'none';
    $('list').innerHTML = '<div style="padding:18px"><p class="err">Entraste con ' + esc(account.username) + '. Esta app debe usarse solo con ' + CONFIG.user + '.</p><button id="btnSwitch" style="margin-top:12px">Cambiar de cuenta</button></div>';
    $('btnSwitch').onclick = () => { clearCache(); LS.del('ep_ok'); LS.del('ep_root'); msalApp.logoutRedirect({ account, postLogoutRedirectUri: location.origin + location.pathname }); };
    return;
  }
  msalApp.setActiveAccount(account);
  $('who').textContent = account.username;
  $('bar').style.display = 'flex';
  LS.set('ep_ok', '1');
  authDone();
  checkInbox().catch(() => {});
  if (!rootId) {
    try {
      const root = await g(`${D}/root:/${encodeURI(CONFIG.rootPath)}?$select=id`);
      rootId = root.id; LS.set('ep_root', rootId); path = [{ id: rootId, name: CONFIG.rootPath }];
      show();
    } catch (e) { $('list').innerHTML = '<p class="err" style="padding:14px">No pude abrir ESTUDIO PRIME: ' + esc(e.message) + '</p>'; }
  }
}
$('btnLogin').onclick = () => msalApp.loginRedirect({ scopes: CONFIG.scopes, prompt: 'select_account', loginHint: CONFIG.user });

/* Pintado inmediato con lo último guardado (antes de que termine el inicio de sesión) */
(function bootFromCache() {
  const rid = LS.get('ep_root');
  if (LS.get('ep_ok') !== '1' || !rid) return;
  rootId = rid; path = [{ id: rid, name: CONFIG.rootPath }];
  $('who').textContent = CONFIG.user; $('bar').style.display = 'flex';
  show();
})();

if ('serviceWorker' in navigator) {
  navigator.serviceWorker.register('sw.js').catch(() => {});
  navigator.serviceWorker.addEventListener('message', e => {        // el SW avisa cuando bajó una versión nueva
    if (e.data === 'nueva-version' && !busy && !selected.size && $('modal').style.display !== 'block') location.reload();
  });
}
init();
