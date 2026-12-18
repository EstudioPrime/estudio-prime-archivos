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
const slim = it => ({ id: it.id, name: it.name, f: it.folder ? (it.folder.childCount || 0) : -1, size: it.size || 0, d: (it.lastModifiedDateTime || '').slice(0, 10), m: it.lastModifiedDateTime || '', u: it.webUrl });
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
    catch (e) {
      const need = e && (e.name === 'InteractionRequiredAuthError' || /interaction_required|login_required|consent_required|no_tokens_found|no_account|invalid_grant/i.test((e.errorCode || '') + ' ' + (e.message || '')));
      if (need && navigator.onLine !== false) { await msalApp.acquireTokenRedirect(req); return new Promise(() => {}); }
      throw new Error('Sin conexión con Microsoft');
    }
    finally { tkP = null; }
  })();
  return tkP;
}
async function g(p, opt = {}, retry = 1, again = 1) {
  const t = await token();
  const r = await fetch(G + p, { ...opt, headers: { Authorization: 'Bearer ' + t, ...(opt.json ? { 'Content-Type': 'application/json' } : {}), ...(opt.headers || {}) }, body: opt.json ? JSON.stringify(opt.json) : opt.body });
  if ((r.status === 429 || r.status === 503 || r.status === 504) && retry) {
    await sleep(Math.min(5, +r.headers.get('Retry-After') || 1) * 1000);
    return g(p, opt, retry - 1, again);
  }
  if (r.status === 401 && again) { tk = null; tkExp = 0; return g(p, opt, retry, 0); }
  if (!r.ok) { let m = r.status + ''; try { m = (await r.json()).error.message; } catch (_) {} if (r.status === 409) m = 'Ya existe un elemento con ese nombre en esa carpeta'; const er = new Error(m); er.status = r.status; throw er; }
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

$('crumbs').addEventListener('click', e => { const a = e.target.closest('a'); if (!a) return; e.preventDefault(); const n = +a.dataset.i + 1; if (n >= path.length) return; path = path.slice(0, n); selected.clear(); $('btnMove').disabled = true; show(); });
let seq = 0;
function show() {
  const cur = path[path.length - 1], my = ++seq;
  $('crumbs').innerHTML = crumbsHtml(path);
  const stale = () => my !== seq;
  const first = cget(cur.id);
  if (!first) $('list').innerHTML = '<p style="padding:14px;color:var(--mut)">Cargando…</p>';
  return listSWR(cur.id, (v, isFresh, err) => {
    if (err && err.status === 404 && path.length > 1) { mem.delete(cur.id); LS.del('ep_c_' + cur.id); path.pop(); selected.clear(); toast('Esa carpeta ya no existe; volví a la anterior', true); show(); return; }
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
    `<div class="row" data-i="${i}"><input type="checkbox"${selected.has(it.id) ? ' checked' : ''}><div class="ico">${it.f >= 0 ? '📁' : '📄'}</div><div class="name">${esc(it.name)}<div class="sub">${it.f >= 0 ? it.f + ' elem.' : fmt(it.size)} · ${it.d.split('-').reverse().join('-')}${isCached(it) ? ' · ✓ en el celular' : ''}</div></div></div>`).join('');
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
/* (visor y guardado sin conexión más abajo) */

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
  if (file.size <= 240 * 1024 * 1024) { await g(url, { method: 'PUT', body: file, headers: { 'Content-Type': file.type || 'application/octet-stream' } }); return; }
  const s = await g(`${D}/items/${parentId}:/${encodeURIComponent(file.name)}:/createUploadSession`, { method: 'POST', json: { item: { '@microsoft.graph.conflictBehavior': 'fail' } } });
  const CH = 16 * 320 * 1024; let pos = 0;                   // trozos de ~5 MB
  while (pos < file.size) {
    const end = Math.min(pos + CH, file.size);
    const r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${pos}-${end - 1}/${file.size}` }, body: file.slice(pos, end) });
    if (!r.ok && r.status !== 202) throw new Error(r.status === 401 || r.status === 403 ? 'supera 240 MB: súbelo desde la app OneDrive o divídelo' : 'subida ' + r.status);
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
  let res = null;
  try { res = await msalApp.handleRedirectPromise(); } catch (e) { toast('Inicio de sesión: ' + (e.message || e), true); }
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

/* ---------- archivos guardados en el celular ("sin conexión") ---------- */
const isPdf = it => /\.pdf$/i.test(it.name);
const isImg = it => /\.(jpe?g|png|gif|webp)$/i.test(it.name);
let OFF = {}; try { OFF = JSON.parse(LS.get('ep_off') || '{}'); } catch (_) {}
const offSave = () => LS.set('ep_off', JSON.stringify(OFF));
function isCached(it) { const o = OFF[it.id]; return !!o && o.m === (it.m || it.d); }
const offReq = id => new Request(location.origin + '/ep-pdf/' + encodeURIComponent(id));
async function offGet(id) { try { const c = await caches.open('ep-pdf'); const r = await c.match(offReq(id)); return r ? new Uint8Array(await r.arrayBuffer()) : null; } catch (_) { return null; } }
async function offDel(id) { try { const c = await caches.open('ep-pdf'); await c.delete(offReq(id)); } catch (_) {} delete OFF[id]; offSave(); }
async function offEvict() {                                   // lo visto sin fijar: máx. 40 archivos / 250 MB
  const un = Object.entries(OFF).filter(([, o]) => !o.pin).sort((a, b) => a[1].t - b[1].t);
  let tot = un.reduce((s, [, o]) => s + o.size, 0);
  while (un.length && (un.length > 40 || tot > 250e6)) { const [id, o] = un.shift(); tot -= o.size; await offDel(id); }
}
async function offPut(it, bytes, pin) {
  try {
    const c = await caches.open('ep-pdf');
    await c.put(offReq(it.id), new Response(bytes, { headers: { 'Content-Type': 'application/pdf' } }));
    const old = OFF[it.id];
    OFF[it.id] = { m: it.m || it.d, size: bytes.byteLength, name: it.name, pin: (pin || (old && old.pin)) ? 1 : 0, t: Date.now() };
    offSave(); await offEvict();
    if (pin && navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  } catch (_) {}
}

/* ---------- descarga y visor ---------- */
async function dlUrl(it) {
  const K = '@microsoft.graph.downloadUrl', why = [];
  const Q = ['?$select=id,' + K, '', '?$select=id,name,size,file,' + K];
  const first = +LS.get('ep_dlq') || 0;
  for (const n of [first, ...[0, 1, 2].filter(x => x !== first)]) {
    try { const r = await g(`${D}/items/${it.id}${Q[n]}`); if (r[K]) { LS.set('ep_dlq', String(n)); return r[K]; } why.push(n + ':' + Object.keys(r).join('|')); }
    catch (e) { why.push(n + ' E:' + e.message); }
  }
  throw new Error('No se obtuvo el enlace del archivo (' + why.join(' / ').slice(0, 140) + ')');
}

/* Descarga con respaldo: primero el enlace directo (rápido); si falla o Microsoft ya no lo da (1-abr-2027), usa /content con el token de la cuenta */
async function dfetch(it, headers) {
  if (LS.get('ep_src') !== 'content') {
    try { const r = await fetch(await dlUrl(it), headers ? { headers } : undefined); if (r.ok) return r; } catch (_) {}
  }
  const t = await token();
  return fetch(`${G}${D}/items/${it.id}/content`, { headers: { Authorization: 'Bearer ' + t, ...(headers || {}) } });
}
let _tap = 0, _tapT = 0;
document.querySelector('header h1').addEventListener('click', () => {      // 5 toques al título: alterna "modo respaldo" (descarga con el token)
  const n = Date.now(); _tap = n - _tapT < 1500 ? _tap + 1 : 1; _tapT = n;
  if (_tap >= 5) { _tap = 0; const on = LS.get('ep_src') !== 'content'; on ? LS.set('ep_src', 'content') : LS.del('ep_src'); toast(on ? 'Modo respaldo ACTIVADO' : 'Modo respaldo desactivado'); }
});
function downloadAnchor(url, name) { const a = document.createElement('a'); a.href = url; a.download = name; a.rel = 'noopener'; document.body.appendChild(a); a.click(); a.remove(); }
async function downloadFallback(it) {
  toast('Abriendo ' + it.name + '…');
  try {
    const r = await dfetch(it); if (!r.ok) throw new Error('descarga ' + r.status);
    const u = URL.createObjectURL(await r.blob()); downloadAnchor(u, it.name); setTimeout(() => URL.revokeObjectURL(u), 60000); $('toast').style.display = 'none';
  } catch (e) { toast('No se pudo abrir: ' + e.message, true); }
}
let pdfP = null;
function pdfLib() { return pdfP || (pdfP = import('./pdf.min.mjs').then(m => { m.GlobalWorkerOptions.workerSrc = new URL('./pdf.worker.min.mjs', location.href).href; return m; })); }

const V = { open: false, it: null, doc: null, zoom: 1, token: 0, io: null, pages: [], ratio: 1.41, bg: false };
const pageCssWidth = () => Math.round(Math.min($('vBody').clientWidth - 16, 900) * V.zoom);
function openFile(it) { return (isPdf(it) || isImg(it)) ? openViewer(it) : downloadFallback(it); }

async function loadRemote(lib, it) {
  const get = async (b, e) => {                                  // e exclusivo; devuelve bytes (o {all} si el servidor ignora Range)
    for (let k = 0; k < 2; k++) {
      const r = await dfetch(it, { Range: `bytes=${b}-${e - 1}` });
      if (r.status === 206) return new Uint8Array(await r.arrayBuffer());
      if (r.status === 200) return { all: new Uint8Array(await r.arrayBuffer()) };
      if (k === 1) throw new Error('rango ' + r.status);
    }
  };
  if (it.size <= 1.5e6) {                                        // chico: se baja entero (más rápido que pedir trozos)
    const r = await dfetch(it); if (!r.ok) throw new Error('descarga ' + r.status);
    const bytes = new Uint8Array(await r.arrayBuffer());
    offPut(it, bytes.slice(), 0);
    return lib.getDocument({ data: bytes }).promise;
  }
  const first = await get(0, 262144);
  if (first.all) { offPut(it, first.all.slice(), 0); return lib.getDocument({ data: first.all }).promise; }
  const tr = new lib.PDFDataRangeTransport(it.size, first);
  tr.requestDataRange = (b, e) => {
    get(b, Math.min(e, it.size)).then(d => { if (d.all) { offPut(it, d.all.slice(), 0); tr.onDataRange(0, d.all); } else tr.onDataRange(b, d); })
      .catch(() => recoverFull(it));                             // si los trozos fallan: baja el archivo entero y sigue
  };
  return lib.getDocument({ range: tr, length: it.size, disableAutoFetch: true, disableStream: true }).promise;
}
let recovering = null;
async function recoverFull(it) {                                 // respaldo: el servidor no dio trozos -> descarga completa y reemplaza el documento abierto
  if (recovering) return recovering;
  const my = V.token;
  recovering = (async () => {
    try {
      const r = await dfetch(it); if (!r.ok) throw new Error('descarga ' + r.status);
      const bytes = new Uint8Array(await r.arrayBuffer());
      await offPut(it, bytes.slice(), 0);
      if (!V.open || my !== V.token || !V.it || V.it.id !== it.id) return;
      const lib = await pdfLib(); const old = V.doc;
      V.doc = await lib.getDocument({ data: bytes }).promise; if (old) old.destroy().catch(() => {});
      await buildPages(my, true);
    } catch (e) { if (V.open && my === V.token) { closeViewer(false); downloadFallback(it); } }
    finally { recovering = null; }
  })();
  return recovering;
}
async function bgFull(it) {                                      // ya con la página 1 a la vista, guarda el archivo completo para la próxima vez
  if (isCached(it) || it.size > 60e6) return;
  try {
    const r = await dfetch(it); if (!r.ok) return;
    await offPut(it, new Uint8Array(await r.arrayBuffer()), 0);
    if (V.open && V.it && V.it.id === it.id) $('vInfo').textContent = 'pág. ' + (V.cur || 1) + ' de ' + V.n + ' · ✓ guardado en el celular';
  } catch (_) {}
}
async function openViewer(it) {
  const my = ++V.token;
  V.it = it; V.zoom = 1; V.bg = false; V.n = 0;
  $('vTitle').textContent = it.name; $('vBody').innerHTML = ''; $('vInfo').textContent = 'Abriendo…';
  $('viewer').style.display = 'flex';
  if (!V.open) { V.open = true; history.pushState({ v: 1 }, ''); }
  try {
    if (isImg(it)) {
      const rr = await dfetch(it); if (!rr.ok) throw new Error('descarga ' + rr.status);
      const url = URL.createObjectURL(await rr.blob()); if (my !== V.token) return;
      const img = new Image(); img.src = url; img.style.width = '100%'; $('vBody').appendChild(img); V.img = img; $('vInfo').textContent = ''; return;
    }
    const lib = await pdfLib();
    const bytes = isCached(it) ? await offGet(it.id) : null;
    const doc = bytes ? await lib.getDocument({ data: bytes }).promise : await loadRemote(lib, it);
    if (my !== V.token) { doc.destroy(); return; }
    V.doc = doc; V.img = null;
    await buildPages(my, !!bytes);
  } catch (e) {
    if (my !== V.token) return;
    closeViewer(false); downloadFallback(it);                    // respaldo: el visor del celular
  }
}
async function buildPages(my, fromCache) {
  const body = $('vBody'); body.innerHTML = '';
  const p1 = await V.doc.getPage(1); const vp = p1.getViewport({ scale: 1 });
  if (my !== V.token) return;
  V.ratio = vp.height / vp.width; V.n = V.doc.numPages; V.pages = [];
  const w = pageCssWidth();
  for (let i = 1; i <= V.n; i++) {
    const d = document.createElement('div'); d.className = 'vpg'; d.dataset.p = i;
    d.style.width = w + 'px'; d.style.height = Math.round(w * V.ratio) + 'px';
    body.appendChild(d); V.pages.push({ el: d, rendered: false, busy: false, task: null, n: i });
  }
  if (V.io) V.io.disconnect();
  V.io = new IntersectionObserver(es => es.forEach(e => { const pg = V.pages[+e.target.dataset.p - 1]; if (pg) e.isIntersecting ? renderPage(pg, my) : freePage(pg); }), { root: body, rootMargin: '900px 0px' });
  V.pages.forEach(p => V.io.observe(p.el));
  $('vInfo').textContent = 'pág. 1 de ' + V.n + (fromCache ? ' · ✓ guardado en el celular' : '');
}
async function renderPage(pg, my) {
  if (pg.rendered || pg.busy) return; pg.busy = true;
  try {
    const page = await V.doc.getPage(pg.n); if (my !== V.token) return;
    const w = pageCssWidth(), vp0 = page.getViewport({ scale: 1 });
    const out = Math.min(w / vp0.width * Math.min(window.devicePixelRatio || 1, 2.5), 2400 / vp0.width);
    const vp = page.getViewport({ scale: out });
    const cv = document.createElement('canvas'); cv.width = Math.floor(vp.width); cv.height = Math.floor(vp.height);
    const ch = Math.round(w * vp0.height / vp0.width);
    cv.style.cssText = `width:${w}px;height:${ch}px;margin:0;display:block`;
    pg.task = page.render({ canvasContext: cv.getContext('2d'), viewport: vp });
    await pg.task.promise;
    if (my !== V.token) return;
    pg.el.style.width = w + 'px'; pg.el.style.height = ch + 'px';
    pg.el.innerHTML = ''; pg.el.appendChild(cv); pg.rendered = true;
    if (!V.bg) { V.bg = true; bgFull(V.it); }
  } catch (_) { /* cancelado */ } finally { pg.busy = false; }
}
function freePage(pg) {
  if (pg.task) { try { pg.task.cancel(); } catch (_) {} }
  if (pg.rendered) { pg.el.innerHTML = ''; pg.rendered = false; }
}
function setZoom(z) {
  V.zoom = z;
  if (V.img) { V.img.style.width = (100 * z) + '%'; return; }
  if (!V.doc) return;
  const w = pageCssWidth();
  V.pages.forEach(p => { freePage(p); p.el.style.width = w + 'px'; p.el.style.height = Math.round(w * V.ratio) + 'px'; });
  V.io.disconnect(); V.pages.forEach(p => V.io.observe(p.el));
}
function closeViewer(fromPop) {
  if (!V.open) return;
  V.open = false; V.token++; $('viewer').style.display = 'none';
  if (V.io) V.io.disconnect();
  V.pages.forEach(p => { try { p.task && p.task.cancel(); } catch (_) {} });
  if (V.doc) { V.doc.destroy().catch(() => {}); V.doc = null; }
  $('vBody').innerHTML = ''; V.pages = []; V.img = null;
  if (!fromPop) history.back();
  renderList();
}
let scT = 0;
$('vBody').addEventListener('scroll', () => {                    // contador "pág. X de N"
  if (scT || !V.pages.length) return;
  scT = requestAnimationFrame(() => {
    scT = 0; const bd = $('vBody'), ref = bd.scrollTop + bd.clientHeight / 3; let cur = 1;
    for (const p of V.pages) { if (p.el.offsetTop - bd.offsetTop <= ref) cur = p.n; else break; }
    V.cur = cur; $('vInfo').textContent = 'pág. ' + cur + ' de ' + V.n + (isCached(V.it) ? ' · ✓ guardado en el celular' : '');
  });
}, { passive: true });
window.addEventListener('popstate', () => closeViewer(true));
$('vBack').onclick = () => closeViewer(false);
$('vMinus').onclick = () => setZoom(Math.max(1, +(V.zoom - 0.5).toFixed(1)));
$('vPlus').onclick = () => setZoom(Math.min(3, +(V.zoom + 0.5).toFixed(1)));
$('vDl').onclick = () => V.it && downloadFallback(V.it);

/* Guardar / quitar los PDF de la carpeta abierta en el celular */
$('btnOff').onclick = async () => {
  const pdfs = items.filter(i => i.f < 0 && isPdf(i));
  if (!pdfs.length) { toast('No hay PDF en esta carpeta'); return; }
  const have = i => isCached(i) && OFF[i.id].pin;
  const todo = pdfs.filter(i => !have(i));
  if (!todo.length) {
    if (confirm(`¿Quitar del celular los ${pdfs.length} PDF guardados de esta carpeta? (siguen en SharePoint)`)) { for (const i of pdfs) await offDel(i.id); renderList(); toast('Espacio liberado'); }
    return;
  }
  const mb = (todo.reduce((s, i) => s + i.size, 0) / 1e6).toFixed(1);
  if (!confirm(`¿Guardar ${todo.length} PDF (${mb} MB) de esta carpeta en el celular, para abrirlos al instante y sin internet?`)) return;
  busy++; let n = 0, bad = 0;
  try {
    await pool(todo, 3, async it => {
      try { const r = await dfetch(it); if (!r.ok) throw new Error(); await offPut(it, new Uint8Array(await r.arrayBuffer()), 1); n++; } catch (_) { bad++; }
      toast(`Guardando… ${n + bad}/${todo.length}`);
    });
  } finally { busy--; }
  renderList(); toast(bad ? `Guardados ${n}, fallaron ${bad}` : `Listo: ${n} PDF guardados en el celular`, !!bad);
};
setTimeout(() => pdfLib().catch(() => {}), 3000);              // deja listo el visor en segundo plano

/* Pintado inmediato con lo último guardado (antes de que termine el inicio de sesión) */
(function bootFromCache() {
  const rid = LS.get('ep_root');
  if (LS.get('ep_ok') !== '1' || !rid) return;
  rootId = rid; path = [{ id: rid, name: CONFIG.rootPath }];
  $('who').textContent = CONFIG.user; $('bar').style.display = 'flex';
  show();
})();

const idleNow = () => !busy && !V.open && !selected.size && $('modal').style.display !== 'block';
if ('serviceWorker' in navigator) {
  navigator.serviceWorker.register('sw.js').then(reg => { reg.update().catch(() => {}); }).catch(() => {});
  let hadCtl = !!navigator.serviceWorker.controller;           // al activarse una versión nueva, recarga (una sola vez) cuando no estés usando la app
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (!hadCtl) { hadCtl = true; return; }
    const tryReload = () => { if (idleNow()) { if (!sessionStorage.getItem('ep_rl')) { sessionStorage.setItem('ep_rl', '1'); location.reload(); } } else setTimeout(tryReload, 3000); };
    tryReload();
  });
  navigator.serviceWorker.addEventListener('message', e => {        // el SW avisa cuando bajó una versión nueva
    if (e.data === 'nueva-version' && idleNow()) location.reload();
  });
}
init();
