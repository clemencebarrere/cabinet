/* Cœur partagé : application (Mac / iPhone) et complément Outlook.
   Données : listes SharePoint « Cabinet - … » ; fichiers : bibliothèque SharePoint
   <rootPath>/<Client>/<Réf - Intitulé>/<tiroirs>. */
(function () {
'use strict';
const CFG = window.CABINET_CONFIG || {};
const DEMO = !CFG.clientId;
const GRAPH = 'https://graph.microsoft.com/v1.0';
const MSAL_ESM = 'https://cdn.jsdelivr.net/npm/@azure/msal-browser@3.27.0/+esm';
const MSAL_UMD = 'https://cdn.jsdelivr.net/npm/@azure/msal-browser@3.27.0/lib/msal-browser.min.js';
const SCOPES = ['User.Read', 'Mail.ReadWrite', 'Calendars.ReadWrite', 'Files.ReadWrite.All', 'Sites.Manage.All'];
const LISTS = { contacts: 'Cabinet - Contacts', dossiers: 'Cabinet - Dossiers', evenements: 'Cabinet - Evenements', temps: 'Cabinet - Temps', mails: 'Cabinet - Mails', reglages: 'Cabinet - Reglages' };
const KINDS = Object.keys(LISTS);
const TIROIRS = ['01 Correspondance', '02 Pièces', '03 Procédure', '04 Facturation'];
const MATIERES = ['Droit du travail – salarié', 'Droit du travail – employeur', 'Prud’hommes', 'Responsabilité médicale', 'Sécurité sociale', 'Contentieux commercial', 'Droit des sociétés', 'Baux', 'Droit de la famille', 'Pénal', 'Conseil', 'Autre'];
const CATEGORIES = ['Client', 'Adversaire', 'Avocat adverse', 'Juridiction', 'Expert', 'Huissier', 'Avocat du cabinet', 'Autre'];
const ROLES = ['Adversaire', 'Avocat adverse', 'Juridiction', 'Expert', 'Huissier', 'Témoin', 'Autre'];
const TYPES_EV = ['Audience', 'Délai', 'Conclusions', 'Rendez-vous', 'Tâche', 'Expertise', 'Autre'];
const GEN = new Set(['gmail.com', 'hotmail.fr', 'hotmail.com', 'outlook.fr', 'outlook.com', 'live.fr', 'live.com', 'yahoo.fr', 'yahoo.com', 'orange.fr', 'wanadoo.fr', 'free.fr', 'sfr.fr', 'laposte.net', 'icloud.com', 'me.com', 'aol.com', 'neuf.fr', 'bbox.fr', 'gmx.fr', 'protonmail.com', 'proton.me']);

/* ---------------- utilitaires ---------------- */
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad = n => String(n).padStart(2, '0');
const ymd = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const today = () => ymd(new Date());
const addDays = (s, n) => { const d = new Date(s + 'T12:00'); d.setDate(d.getDate() + n); return ymd(d); };
const daysTo = s => Math.round((new Date(s + 'T12:00') - new Date(today() + 'T12:00')) / 864e5);
const fmtD = (s, o) => { if (!s) return ''; const d = new Date(String(s).length === 10 ? s + 'T12:00' : s); return isNaN(d) ? '' : d.toLocaleDateString('fr-FR', o || { day: 'numeric', month: 'short', year: 'numeric' }); };
const fmtDT = s => { const d = new Date(s); return isNaN(d) ? '' : d.toLocaleDateString('fr-FR', { day: 'numeric', month: 'short' }) + ' ' + d.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' }); };
const normT = s => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
const nid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const sleep = ms => new Promise(r => setTimeout(r, ms));
const safeName = s => String(s || 'sans nom').replace(/[\\/:*?"<>|#%\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').replace(/^[\s.]+|[\s.]+$/g, '').slice(0, 120) || 'sans nom';
const size = b => !b ? '' : b > 1048576 ? (b / 1048576).toFixed(1).replace('.', ',') + ' Mo' : Math.max(1, Math.round(b / 1024)) + ' Ko';
const money = n => (Math.round((+n || 0) * 100) / 100).toLocaleString('fr-FR', { style: 'currency', currency: 'EUR' });
const hm = min => { min = Math.round(+min || 0); return Math.floor(min / 60) + ' h ' + pad(min % 60); };
const safeUrl = u => typeof u === 'string' && /^https:\/\//.test(u) ? u : '';
const emailsOf = s => String(s || '').toLowerCase().split(/[\s,;]+/).filter(x => /^[^@\s]+@[^@\s]+\.[a-z]{2,}$/.test(x));

function htmlToText(h) {
  if (!h) return '';
  const d = new DOMParser().parseFromString(String(h).replace(/<(br|\/p|\/div|\/li|\/tr|\/h\d|\/blockquote)\b[^>]*>/gi, m => m + '\n'), 'text/html');
  d.querySelectorAll('style,script,head,title').forEach(n => n.remove());
  return (d.body ? d.body.textContent : '').replace(/ /g, ' ').replace(/[ \t]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
function newPart(t) {
  t = String(t || '');
  const m = t.match(/\n\s*(De ?:|From ?:|Le [^\n]{3,120}a écrit ?:|On [^\n]{3,120}wrote:|-{3,} ?Original|-{3,} ?Message d.origine|Début du message transféré)/i);
  return m ? t.slice(0, m.index) : t;
}
const MOIS = { janvier: 1, fevrier: 2, mars: 3, avril: 4, mai: 5, juin: 6, juillet: 7, aout: 8, septembre: 9, octobre: 10, novembre: 11, decembre: 12 };
function typeOf(c) {
  c = normT(c);
  if (/audience|plaidoirie|prud hom|conciliation|bureau de jugement|mise en etat|tribunal|cour d appel|refere|cph|delibere/.test(c)) return 'Audience';
  if (/conclusions/.test(c)) return 'Conclusions';
  if (/expertise|expert/.test(c)) return 'Expertise';
  if (/rendez vous|rdv|entretien|reunion|visio|rencontre|signature/.test(c)) return 'Rendez-vous';
  if (/delai|avant le|au plus tard|date limite|expir|prescription|forclusion|echeance|jusqu au|preavis/.test(c)) return 'Délai';
  return 'Autre';
}
function detectDates(text) {
  const out = []; if (!text) return out;
  const t = String(text).replace(/\s+/g, ' '), td = today(), max = addDays(td, 1100);
  const re = /\b(?:(\d{1,2})[\/.](\d{1,2})[\/.](\d{4}|\d{2})|(1er|\d{1,2})\s+(janvier|f[ée]vrier|mars|avril|mai|juin|juillet|ao[uû]t|septembre|octobre|novembre|d[ée]cembre)(?:\s+(\d{4}))?)(?![\d\/])/gi;
  let m;
  while ((m = re.exec(t)) && out.length < 20) {
    let d, mo, y;
    if (m[1]) { d = +m[1]; mo = +m[2]; y = +m[3]; if (y < 100) y += 2000; }
    else { d = m[4].toLowerCase() === '1er' ? 1 : +m[4]; mo = MOIS[normT(m[5])]; y = m[6] ? +m[6] : new Date().getFullYear(); }
    if (!(mo >= 1 && mo <= 12 && d >= 1 && d <= 31)) continue;
    let iso = y + '-' + pad(mo) + '-' + pad(d);
    const dt = new Date(iso + 'T12:00'); if (isNaN(dt) || dt.getDate() !== d) continue;
    if (!m[1] && !m[6] && iso < td) iso = (y + 1) + '-' + pad(mo) + '-' + pad(d);
    if (iso < td || iso > max) continue;
    const before = t.slice(Math.max(0, m.index - 28), m.index);
    if (/envoy|date ?:|a écrit|wrote|sent|né le|née le|naissance|fait à|du\s*$/i.test(before)) continue;
    const after = t.slice(m.index + m[0].length, m.index + m[0].length + 22);
    const h = after.match(/^\D{0,8}?(\d{1,2}) ?[hH:] ?(\d{2})?/);
    const heure = h && +h[1] < 24 ? pad(h[1]) + ':' + (h[2] || '00') : '';
    const a = Math.max(0, m.index - 140), b = Math.min(t.length, m.index + m[0].length + 140);
    let ctx = t.slice(a, b);
    const s0 = Math.max(ctx.lastIndexOf('. ', m.index - a), ctx.lastIndexOf('? ', m.index - a)); if (s0 > 0) ctx = ctx.slice(s0 + 2);
    const e0 = ctx.search(/[.?!](\s|$)/); if (e0 > 20) ctx = ctx.slice(0, e0 + 1);
    if (out.some(o => o.date === iso)) continue;
    const type = typeOf(ctx);
    out.push({ date: iso, heure, type, libelle: type === 'Autre' ? 'Date relevée dans un mail' : type, extrait: ctx.trim().slice(0, 280) });
  }
  return out;
}

/* ---------------- suggestions de dossier ---------------- */
function suggest(mail, data) {
  const addrs = [mail.from && mail.from.address, ...(mail.to || []).map(r => r.address)].filter(Boolean).map(a => a.toLowerCase());
  const txt = ' ' + normT([mail.subject, mail.preview, mail.from && mail.from.name, ...(mail.to || []).map(r => r.name)].join(' ')) + ' ';
  const subj = ' ' + normT(mail.subject) + ' ';
  const contacts = new Map(data.contacts.map(c => [c.id, c]));
  const out = [];
  const hist = {};
  for (const m of data.mails) { const a = [m.from && m.from.address, ...(m.to || []).map(x => x.address)].filter(Boolean).map(x => x.toLowerCase()); if (a.some(x => addrs.includes(x) && x !== (data.me || '').toLowerCase())) hist[m.dossierId] = (hist[m.dossierId] || 0) + 1; }
  for (const d of data.dossiers) {
    let sc = 0; const why = [];
    const client = contacts.get(d.clientId) || {};
    const inter = (d.intervenants || []).map(i => contacts.get(i.contactId)).filter(Boolean);
    const ce = emailsOf(client.emails);
    if (ce.some(e => addrs.includes(e))) { sc += 60; why.push('adresse du client'); }
    else { const doms = ce.map(e => e.split('@')[1]).filter(x => x && !GEN.has(x)); if (doms.some(dm => addrs.some(a => a.endsWith('@' + dm)))) { sc += 35; why.push('domaine du client'); } }
    for (const c of inter) { if (emailsOf(c.emails).some(e => addrs.includes(e))) { sc += 40; why.push((c.categorie || 'intervenant').toLowerCase()); break; } }
    if (hist[d.id]) { sc += Math.min(50, 30 + hist[d.id] * 5); why.push('déjà classé ici'); }
    if (d.ref && normT(d.ref).length > 2 && txt.includes(' ' + normT(d.ref) + ' ')) { sc += 80; why.push('référence'); }
    if (d.rg && normT(d.rg).length > 3 && txt.includes(' ' + normT(d.rg) + ' ')) { sc += 70; why.push('n° RG'); }
    const cn = normT(client.nom);
    if (cn.length >= 3) { if (txt.includes(' ' + cn + ' ')) { sc += 45; why.push('nom du client'); } else if (cn.split(' ').filter(p => p.length >= 4).some(p => txt.includes(' ' + p + ' '))) { sc += 25; why.push('nom du client'); } }
    for (const c of inter.filter(c => c.categorie === 'Adversaire')) { const an = normT(c.nom); if (an.length >= 3 && (txt.includes(' ' + an + ' ') || an.split(' ').filter(p => p.length >= 4).some(p => txt.includes(' ' + p + ' ')))) { sc += 20; why.push('partie adverse'); break; } }
    let k = 0; for (const w of normT(d.titre).split(' ').filter(w => w.length >= 6)) if (subj.includes(' ' + w + ' ')) k += 6;
    if (k) { sc += Math.min(k, 18); why.push('objet du mail'); }
    if (d.statut !== 'ouvert') sc -= 15;
    if (sc >= 25) out.push({ d, score: Math.min(98, sc), why: [...new Set(why)] });
  }
  return out.sort((a, b) => b.score - a.score || String(b.d.lastActivity || '').localeCompare(String(a.d.lastActivity || ''))).slice(0, 3);
}

/* ---------------- interface : toast, fenêtres, formulaires ---------------- */
let toastT;
function toast(t, stay) { let e = document.getElementById('toast'); if (!e) { e = document.createElement('div'); e.id = 'toast'; e.setAttribute('role', 'status'); document.body.appendChild(e); } e.textContent = t; e.classList.add('on'); clearTimeout(toastT); toastT = setTimeout(() => e.classList.remove('on'), stay ? 10000 : 3800); }
let mSave = null;
function ensureModal() {
  let ov = document.getElementById('ov'); if (ov) return ov;
  ov = document.createElement('div'); ov.id = 'ov'; ov.className = 'ov'; ov.innerHTML = '<div class="modal" id="modal" role="dialog" aria-modal="true"></div>'; document.body.appendChild(ov);
  ov.addEventListener('mousedown', e => { if (e.target === ov) closeModal(); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && ov.classList.contains('on')) closeModal(); });
  ov.querySelector('#modal').addEventListener('submit', async e => {
    e.preventDefault(); if (!mSave) return;
    const f = e.target, fd = {}; for (const el of f.elements) { if (!el.name) continue; fd[el.name] = el.type === 'checkbox' ? el.checked : el.value; }
    const b = f.querySelector('button[type=submit]'); if (b) { b.disabled = true; b.dataset.l = b.textContent; b.textContent = 'Enregistrement…'; }
    let ok = false; try { ok = await mSave(fd, f); } catch (err) { toast(errMsg(err)); }
    if (ok !== false) closeModal(); else if (b) { b.disabled = false; b.textContent = b.dataset.l; }
  });
  ov.addEventListener('click', e => { const b = e.target.closest('[data-close]'); if (b) closeModal(); });
  return ov;
}
function openModal(html, onSave, wide) { const ov = ensureModal(), m = ov.querySelector('#modal'); m.className = 'modal' + (wide ? ' wide' : ''); m.innerHTML = html; mSave = onSave || null; ov.classList.add('on'); const f = m.querySelector('input:not([type=hidden]):not([type=checkbox]),select,textarea'); if (f && matchMedia('(hover:hover)').matches) setTimeout(() => f.focus(), 30); return m; }
function closeModal() { const ov = document.getElementById('ov'); if (!ov) return; ov.classList.remove('on'); ov.querySelector('#modal').innerHTML = ''; mSave = null; }
function field(f, v) {
  const val = v == null ? (f.v ?? '') : v, id = 'f_' + f.n;
  const lab = `<label for="${id}">${esc(f.l)}${f.req ? ' <b class="req">*</b>' : ''}</label>`;
  let inp;
  if (f.t === 'select') inp = `<select id="${id}" name="${f.n}"${f.req ? ' required' : ''}>${(f.o || []).map(o => { const [ov, ol] = Array.isArray(o) ? o : [o, o]; return `<option value="${esc(ov)}"${String(ov) === String(val) ? ' selected' : ''}>${esc(ol)}</option>`; }).join('')}</select>`;
  else if (f.t === 'textarea') inp = `<textarea id="${id}" name="${f.n}" rows="${f.rows || 4}" placeholder="${esc(f.ph || '')}">${esc(val)}</textarea>`;
  else if (f.t === 'checkbox') return `<label class="chk ${f.w || ''}"><input type="checkbox" name="${f.n}"${val ? ' checked' : ''}> ${esc(f.l)}</label>`;
  else inp = `<input id="${id}" name="${f.n}" type="${f.t || 'text'}" value="${esc(val)}" placeholder="${esc(f.ph || '')}"${f.req ? ' required' : ''}${f.step ? ` step="${f.step}"` : ''}${f.t === 'email' || f.n.includes('mail') ? ' autocapitalize="off"' : ''} autocomplete="off">`;
  return `<div class="fld ${f.w || ''}">${lab}${inp}${f.help ? `<small>${esc(f.help)}</small>` : ''}</div>`;
}
function form(title, fields, values, onSave, opts) {
  opts = opts || {};
  return openModal(`<form novalidate><div class="mh"><h2>${esc(title)}</h2><button type="button" class="x" data-close aria-label="Fermer">×</button></div>${opts.intro ? `<p class="muted">${esc(opts.intro)}</p>` : ''}<div class="grid">${fields.map(f => f.html || field(f, values ? values[f.n] : undefined)).join('')}</div><div class="mf">${opts.extra || ''}<span class="sp"></span><button type="button" data-close>Annuler</button><button class="pri" type="submit">${esc(opts.ok || 'Enregistrer')}</button></div></form>`,
    async (fd, f) => { for (const x of fields) if (x.req && !String(fd[x.n] || '').trim()) { toast('Champ obligatoire : ' + x.l); const el = f.elements[x.n]; if (el) el.focus(); return false; } return onSave(fd); }, opts.wide);
}
function confirmBox(title, text, label, fn) { return openModal(`<form><div class="mh"><h2>${esc(title)}</h2><button type="button" class="x" data-close aria-label="Fermer">×</button></div><p>${esc(text)}</p><div class="mf"><span class="sp"></span><button type="button" data-close>Annuler</button><button class="pri dan" type="submit">${esc(label)}</button></div></form>`, async () => { await fn(); return true; }); }
function errMsg(e) {
  if (!e) return 'Erreur inconnue.';
  if (e.status === 401) return 'Votre session Microsoft a expiré : reconnectez-vous.';
  if (e.foreign) return 'Ce dossier est rangé dans le OneDrive de votre associé(e) : il faut qu’il/elle partage ce dossier (ou le dossier parent) avec vous pour y accéder.';
  if (e.status === 403) return 'Microsoft 365 refuse l’accès : vérifiez les autorisations de l’application (guide, étape 2).';
  if (e.status === 404) return 'Élément introuvable dans Microsoft 365 (déplacé ou supprimé ?).';
  if (e.status === 507) return 'Espace de stockage SharePoint plein.';
  return e.message || String(e);
}

/* ---------------- authentification Microsoft (MSAL) ---------------- */
let pca = null, isAddin = false, nested = false;
function loadScript(src) { return new Promise((ok, ko) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => ko(new Error('Chargement impossible : ' + src)); document.head.appendChild(s); }); }
async function authInit(addin) {
  isAddin = !!addin;
  if (!window.msal) { try { window.msal = await import(MSAL_ESM); } catch (e) { await loadScript(MSAL_UMD); } }
  if (!window.msal || !window.msal.PublicClientApplication) throw new Error('Impossible de charger le module de connexion Microsoft. Vérifiez la connexion internet.');
  const base = location.origin + location.pathname.replace(/[^/]*$/, '');
  const conf = { auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + (CFG.tenantId || 'organizations'), redirectUri: base + (isAddin ? 'taskpane.html' : 'index.html') }, cache: { cacheLocation: 'localStorage' } };
  if (isAddin && window.msal.createNestablePublicClientApplication) {
    try { pca = await window.msal.createNestablePublicClientApplication(conf); nested = true; } catch (e) { pca = null; }
  }
  if (!pca) { pca = new window.msal.PublicClientApplication(conf); await pca.initialize(); const r = await pca.handleRedirectPromise().catch(() => null); if (r && r.account) pca.setActiveAccount(r.account); }
  const acc = pca.getActiveAccount() || pca.getAllAccounts()[0]; if (acc) pca.setActiveAccount(acc);
  return nested || !!acc;
}
async function signIn() {
  if (isAddin) { const r = await pca.acquireTokenPopup({ scopes: SCOPES }); pca.setActiveAccount(r.account); return true; }
  await pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
}
async function signOut() { if (!pca) return; const a = pca.getActiveAccount(); localStorage.removeItem('cab-site'); if (isAddin) { location.reload(); return; } await pca.logoutRedirect({ account: a }); }
async function token() {
  const req = { scopes: SCOPES }; const a = pca.getActiveAccount(); if (a) req.account = a;
  try { const r = await pca.acquireTokenSilent(req); if (r.account) pca.setActiveAccount(r.account); return r.accessToken; }
  catch (e) {
    if (isAddin) { const r = await pca.acquireTokenPopup({ scopes: SCOPES }); if (r.account) pca.setActiveAccount(r.account); return r.accessToken; }
    await pca.acquireTokenRedirect({ scopes: SCOPES }); throw e;
  }
}
async function g(path, o) {
  o = o || {};
  const url = /^https:/.test(path) ? path : GRAPH + path;
  for (let i = 0; i < 4; i++) {
    const t = await token();
    const h = Object.assign({ Authorization: 'Bearer ' + t }, o.headers || {});
    let body = o.body;
    if (body && !(body instanceof Blob) && typeof body === 'object') { h['Content-Type'] = 'application/json'; body = JSON.stringify(body); }
    const r = await fetch(url, { method: o.method || 'GET', headers: h, body });
    if (r.status === 429 || r.status === 503 || r.status === 504) { await sleep((+r.headers.get('Retry-After') || 2 + i * 2) * 1000); continue; }
    if (!r.ok) { let msg = ''; try { const j = await r.json(); msg = j.error && j.error.message; } catch (_) { } const e = new Error(msg || 'Erreur Microsoft 365 (' + r.status + ')'); e.status = r.status; const dm = /\/drives\/([^/]+)\//.exec(path); if ((r.status === 403 || r.status === 404) && dm && (!site || dm[1] !== site.driveId) && dm[1] !== myDrive) e.foreign = true; throw e; }
    if (o.raw) return r;
    if (r.status === 204) return null;
    return (r.headers.get('content-type') || '').includes('json') ? r.json() : r.text();
  }
  throw new Error('Microsoft 365 est momentanément surchargé. Réessayez dans un instant.');
}

/* ---------------- stockage SharePoint ---------------- */
const listeners = new Set();
const S = { mode: DEMO ? 'demo' : 'graph', me: null, data: { contacts: [], dossiers: [], evenements: [], temps: [], mails: [] }, ready: false, loadedAt: null };
const notify = () => listeners.forEach(f => { try { f(); } catch (e) { console.error(e); } });
let site = null; // {siteId, driveId, rootId, lists:{kind:listId}}
const titleOf = (k, o) => k === 'reglages' ? o.cle : k === 'contacts' ? o.nom : k === 'dossiers' ? (o.ref + ' ' + o.titre) : k === 'evenements' ? (o.date + ' ' + o.type + ' ' + (o.libelle || '')) : k === 'temps' ? (o.date + ' ' + (o.description || '')) : (o.date + ' ' + (o.subject || ''));

async function ensureChild(parentId, name, driveId) {
  const dv = driveId || site.driveId;
  try { return await g(`/drives/${dv}/items/${parentId}:/${encodeURIComponent(name)}`); }
  catch (e) {
    if (e.status !== 404) throw e;
    try { return await g(`/drives/${dv}/items/${parentId}/children`, { method: 'POST', body: { name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' } }); }
    catch (e2) { if (e2.status === 409) return g(`/drives/${dv}/items/${parentId}:/${encodeURIComponent(name)}`); throw e2; }
  }
}
async function ensurePath(driveId, path) { let id = (await g(`/drives/${driveId}/root?$select=id`)).id; for (const seg of String(path).split('/').filter(Boolean)) id = (await ensureChild(id, seg, driveId)).id; return id; }
let myDrive = null;
async function myDriveId() { if (!myDrive) myDrive = (await g('/me/drive?$select=id')).id; return myDrive; }
const refOf = r => typeof r === 'string' ? { id: r, driveId: site && site.driveId } : r;
async function setup(progress) {
  progress = progress || (() => { });
  const cached = (() => { try { return JSON.parse(localStorage.getItem('cab-site') || 'null'); } catch (_) { return null; } })();
  if (cached && cached.siteUrl === CFG.siteUrl && cached.rootPath === CFG.rootPath && cached.v === 3) { site = cached; return site; }
  const u = new URL(CFG.siteUrl);
  progress('Connexion au site SharePoint…');
  const st = await g(`/sites/${u.hostname}:${u.pathname.replace(/\/$/, '')}`);
  const drives = (await g(`/sites/${st.id}/drives?$select=id,name,webUrl`)).value || [];
  const drv = drives.find(d => /\/(Shared%20Documents|Documents%20partages|Documents%20partag%C3%A9s|Shared Documents)$/i.test(d.webUrl || '')) || drives.find(d => /^(Documents|Documents partagés|Shared Documents)$/i.test(d.name)) || drives[0];
  if (!drv) throw new Error('Bibliothèque de documents introuvable sur le site.');
  site = { siteId: st.id, driveId: drv.id, lists: {} };
  progress('Recherche du dossier « ' + CFG.rootPath + ' »…');
  let id = (await g(`/drives/${drv.id}/root?$select=id`)).id;
  for (const seg of CFG.rootPath.split('/').filter(Boolean)) id = (await ensureChild(id, seg)).id;
  site.rootId = id;
  progress('Préparation des listes de l’application…');
  const ls = (await g(`/sites/${st.id}/lists?$select=id,displayName&$top=500`)).value || [];
  for (const k of KINDS) {
    let l = ls.find(x => x.displayName === LISTS[k]);
    if (!l) l = await g(`/sites/${st.id}/lists`, { method: 'POST', body: { displayName: LISTS[k], columns: [{ name: 'Data', text: { allowMultipleLines: true, linesForEditing: 6 } }], list: { template: 'genericList', hidden: false } } });
    site.lists[k] = l.id;
  }
  Object.assign(site, { siteUrl: CFG.siteUrl, rootPath: CFG.rootPath, v: 3 });
  try { localStorage.setItem('cab-site', JSON.stringify(site)); } catch (_) { }
  return site;
}
async function loadList(k) {
  let url = `/sites/${site.siteId}/lists/${site.lists[k]}/items?expand=fields(select=Title,Data)&$top=999`; const out = [];
  while (url) { const r = await g(url); for (const it of r.value || []) { try { out.push(Object.assign(JSON.parse(it.fields.Data || '{}'), { id: it.id })); } catch (_) { } } url = r['@odata.nextLink'] || null; }
  return out;
}

/* ---------------- mode démo ---------------- */
function demoData() {
  const t = today(), D = n => addDays(t, n), iso = (n, h) => D(n) + 'T' + (h || '09:12') + ':00Z';
  const c = [
    { id: 'c1', nom: 'Hélène Garnier', categorie: 'Client', forme: 'Personne physique', emails: 'helene.garnier@gmail.com', tel: '06 12 34 56 78', adresse: '12 rue des Lilas, 75011 Paris' },
    { id: 'c2', nom: 'Atelier Verrier SAS', categorie: 'Client', forme: 'Personne morale', emails: 'direction@atelier-verrier.fr', tel: '01 44 55 66 77', adresse: '4 quai de Seine, 75019 Paris', notes: 'Interlocutrice : Mme Roussel, DAF.' },
    { id: 'c3', nom: 'Karim Benali', categorie: 'Client', forme: 'Personne physique', emails: 'k.benali@outlook.fr', tel: '06 98 76 54 32' },
    { id: 'c4', nom: 'Transports Ducros', categorie: 'Adversaire', forme: 'Personne morale', emails: 'rh@transports-ducros.fr' },
    { id: 'c5', nom: 'Me Paul Lemaire', categorie: 'Avocat adverse', forme: 'Personne physique', emails: 'p.lemaire@lemaire-avocats.fr', tel: '01 42 00 11 22' },
    { id: 'c6', nom: 'Conseil de prud’hommes de Paris', categorie: 'Juridiction', forme: 'Personne morale', adresse: '27 rue Louis Blanc, 75010 Paris' },
    { id: 'c7', nom: 'Verallia Négoce', categorie: 'Adversaire', forme: 'Personne morale', emails: 'juridique@verallia-negoce.fr' },
    { id: 'c8', nom: 'Vous', categorie: 'Avocat du cabinet', emails: 'vous@cabinet.fr' },
    { id: 'c9', nom: 'Votre associé', categorie: 'Avocat du cabinet', emails: 'associe@cabinet.fr' }
  ];
  const d = [
    { id: 'd1', ref: '2026-014', titre: 'Contestation du licenciement pour faute grave', clientId: 'c1', matiere: 'Prud’hommes', statut: 'ouvert', responsable: 'vous@cabinet.fr', intervenants: [{ contactId: 'c4', role: 'Adversaire' }, { contactId: 'c5', role: 'Avocat adverse' }, { contactId: 'c6', role: 'Juridiction' }], rg: 'F 26/01234', juridiction: 'CPH de Paris', ouverture: D(-62), convention: 'Temps passé', taux: 250, lastActivity: iso(-1), notes: 'Licenciée le 3 septembre. Ancienneté 7 ans. Demande : dommages-intérêts + rappel d’heures sup.' },
    { id: 'd2', ref: '2026-015', titre: 'Litige fournisseur – livraisons non conformes', clientId: 'c2', matiere: 'Contentieux commercial', statut: 'ouvert', responsable: 'associe@cabinet.fr', intervenants: [{ contactId: 'c7', role: 'Adversaire' }], ouverture: D(-40), convention: 'Forfait', forfait: 3500, lastActivity: iso(-2) },
    { id: 'd3', ref: '2026-016', titre: 'Négociation de rupture conventionnelle', clientId: 'c3', matiere: 'Droit du travail – salarié', statut: 'ouvert', responsable: 'vous@cabinet.fr', intervenants: [], ouverture: D(-10), convention: 'Temps passé', taux: 220, lastActivity: iso(-3) },
    { id: 'd4', ref: '2025-102', titre: 'Recouvrement de factures impayées', clientId: 'c2', matiere: 'Contentieux commercial', statut: 'clos', responsable: 'associe@cabinet.fr', intervenants: [], ouverture: D(-300), convention: 'Temps passé', taux: 250, lastActivity: iso(-90) }
  ];
  const e = [
    { id: 'e1', dossierId: 'd1', date: D(9), heure: '09:30', type: 'Audience', libelle: 'Bureau de conciliation et d’orientation – CPH Paris', statut: 'a_faire', responsable: 'vous@cabinet.fr' },
    { id: 'e2', dossierId: 'd1', date: D(4), heure: '', type: 'Conclusions', libelle: 'Communication des pièces adverses attendue', statut: 'a_faire', responsable: 'vous@cabinet.fr' },
    { id: 'e3', dossierId: 'd2', date: D(2), heure: '14:00', type: 'Rendez-vous', libelle: 'Point avec Mme Roussel (visio)', statut: 'a_faire', responsable: 'associe@cabinet.fr' },
    { id: 'e4', dossierId: 'd2', date: D(21), heure: '', type: 'Délai', libelle: 'Délai', statut: 'proposee', source: { subject: 'Mise en demeure – réponse', extrait: 'Nous vous laissons jusqu’au ' + fmtD(D(21), { day: 'numeric', month: 'long', year: 'numeric' }) + ' pour régulariser la situation.' } },
    { id: 'e5', dossierId: 'd3', date: D(6), heure: '11:00', type: 'Rendez-vous', libelle: 'Entretien préalable – accompagnement du client', statut: 'a_faire', responsable: 'vous@cabinet.fr' },
    { id: 'e6', dossierId: 'd1', date: D(-1), heure: '', type: 'Tâche', libelle: 'Relancer la cliente pour les bulletins de paie', statut: 'a_faire', responsable: 'vous@cabinet.fr' }
  ];
  const tp = [
    { id: 't1', dossierId: 'd1', date: D(-20), minutes: 90, nature: 'Temps', description: 'Premier rendez-vous et analyse de la lettre de licenciement', taux: 250, auteur: 'vous@cabinet.fr' },
    { id: 't2', dossierId: 'd1', date: D(-6), minutes: 150, nature: 'Temps', description: 'Rédaction de la requête prud’homale', taux: 250, auteur: 'vous@cabinet.fr' },
    { id: 't3', dossierId: 'd1', date: D(-6), minutes: 0, nature: 'Débours', montant: 13, description: 'Frais d’envoi recommandé', auteur: 'vous@cabinet.fr' },
    { id: 't4', dossierId: 'd2', date: D(-12), minutes: 120, nature: 'Temps', description: 'Analyse des bons de livraison et du contrat cadre', taux: 0, auteur: 'associe@cabinet.fr' },
    { id: 't5', dossierId: 'd3', date: D(-3), minutes: 45, nature: 'Temps', description: 'Appel client – stratégie de négociation', taux: 220, auteur: 'vous@cabinet.fr' }
  ];
  const ml = [
    { id: 'm1', dossierId: 'd1', subject: 'Re: Convocation BCO', from: { name: 'Hélène Garnier', address: 'helene.garnier@gmail.com' }, to: [{ name: 'Vous', address: 'vous@cabinet.fr' }], date: iso(-1, '08:41'), sens: 'reçu', excerpt: 'Maître, je vous confirme ma présence à l’audience. Je vous joins mes trois derniers bulletins de paie.', attachments: [{ name: 'Bulletins sept-oct-nov.pdf', size: 412000 }], par: 'vous@cabinet.fr' },
    { id: 'm2', dossierId: 'd1', subject: 'Dossier Garnier c/ Transports Ducros', from: { name: 'Vous', address: 'vous@cabinet.fr' }, to: [{ name: 'Me Paul Lemaire', address: 'p.lemaire@lemaire-avocats.fr' }], date: iso(-5, '16:05'), sens: 'envoyé', excerpt: 'Mon cher confrère, je vous informe intervenir pour les intérêts de Mme Garnier…', attachments: [], par: 'vous@cabinet.fr' },
    { id: 'm3', dossierId: 'd2', subject: 'Mise en demeure – réponse', from: { name: 'Service juridique', address: 'juridique@verallia-negoce.fr' }, to: [{ name: 'Votre associé', address: 'associe@cabinet.fr' }], date: iso(-2, '10:20'), sens: 'reçu', excerpt: 'Nous contestons le caractère non conforme des livraisons…', attachments: [{ name: 'Courrier Verallia.pdf', size: 188000 }, { name: 'Bons de livraison.xlsx', size: 54000 }], par: 'associe@cabinet.fr' }
  ];
  const inbox = [
    { id: 'i1', subject: 'Pièces complémentaires', from: { name: 'Hélène Garnier', address: 'helene.garnier@gmail.com' }, to: [{ name: 'Vous', address: 'vous@cabinet.fr' }], date: iso(0, '08:02'), preview: 'Bonjour Maître, voici l’attestation de mon ancien collègue ainsi que le planning d’octobre.', hasAttachments: true, attachments: [{ name: 'Attestation M. Petit.pdf', size: 220000 }, { name: 'Planning octobre.pdf', size: 98000 }] },
    { id: 'i2', subject: 'Commande n°4471 – avoir', from: { name: 'Claire Roussel', address: 'c.roussel@atelier-verrier.fr' }, to: [{ name: 'Votre associé', address: 'associe@cabinet.fr' }], date: iso(0, '07:30'), preview: 'Le fournisseur propose un avoir partiel. Pouvez-vous nous dire si nous devons accepter avant le ' + fmtD(D(12), { day: 'numeric', month: 'long' }) + ' ?', hasAttachments: false },
    { id: 'i3', subject: 'Garnier c/ Ducros – communication de pièces', from: { name: 'Me Paul Lemaire', address: 'p.lemaire@lemaire-avocats.fr' }, to: [{ name: 'Vous', address: 'vous@cabinet.fr' }], date: iso(-1, '17:45'), preview: 'Mon cher confrère, vous trouverez ci-joint nos pièces 1 à 12. L’audience de conciliation est maintenue au ' + fmtD(D(9), { day: 'numeric', month: 'long', year: 'numeric' }) + ' à 9h30.', hasAttachments: true, attachments: [{ name: 'Bordereau pièces 1-12.pdf', size: 1200000 }] },
    { id: 'i4', subject: 'Votre facture Microsoft est prête', from: { name: 'Microsoft', address: 'microsoft-noreply@microsoft.com' }, to: [{ name: 'Vous', address: 'vous@cabinet.fr' }], date: iso(-1, '03:34'), preview: 'Connectez-vous pour consulter votre dernière facture.', hasAttachments: false },
    { id: 'i5', subject: 'Demande de rendez-vous – succession', from: { name: 'Marc Olivier', address: 'marc.olivier@free.fr' }, to: [{ name: 'Vous', address: 'vous@cabinet.fr' }], date: iso(-2, '12:10'), preview: 'Bonjour, je souhaiterais vous consulter au sujet de la succession de ma mère.', hasAttachments: false }
  ];
  return { contacts: c, dossiers: d, evenements: e, temps: tp, mails: ml, inbox };
}
let demo = null; const demoFiles = [];
function demoLoad() { demo = demoData(); for (const k of KINDS) S.data[k] = demo[k] || []; }

/* ---------------- API commune ---------------- */
const Store = {
  S, CFG, DEMO, TIROIRS, MATIERES, CATEGORIES, ROLES, TYPES_EV, KINDS,
  onChange(f) { listeners.add(f); return () => listeners.delete(f); },
  list(k) { return S.data[k]; },
  get(k, id) { return S.data[k].find(x => x.id === id); },
  async init(addin, progress) {
    if (DEMO) { S.me = { name: 'Vous', mail: 'vous@cabinet.fr' }; demoLoad(); S.ready = true; S.loadedAt = new Date(); notify(); return 'ready'; }
    const ok = await authInit(addin);
    if (!ok) return 'signin';
    const me = await g('/me?$select=displayName,mail,userPrincipalName');
    S.me = { name: me.displayName || '', mail: String(me.mail || me.userPrincipalName || '').toLowerCase() };
    await setup(progress);
    await Store.reload();
    S.ready = true; return 'ready';
  },
  signIn, signOut,
  async reload() {
    if (DEMO) { notify(); return; }
    const r = await Promise.all(KINDS.map(loadList));
    KINDS.forEach((k, i) => S.data[k] = r[i]); S.loadedAt = new Date(); notify();
  },
  async save(k, obj) {
    const o = Object.assign({}, obj); const id = o.id; delete o.id;
    o.modifiePar = S.me && S.me.mail; o.modifieLe = new Date().toISOString();
    let saved;
    if (DEMO) saved = Object.assign(o, { id: id || nid() });
    else {
      let data = JSON.stringify(o); if (data.length > 60000) { if (o.excerpt) o.excerpt = o.excerpt.slice(0, 500); if (o.notes) o.notes = o.notes.slice(0, 40000); data = JSON.stringify(o); }
      const fields = { Title: String(titleOf(k, o) || '').slice(0, 250), Data: data };
      if (id) { await g(`/sites/${site.siteId}/lists/${site.lists[k]}/items/${id}/fields`, { method: 'PATCH', body: fields }); saved = Object.assign(o, { id }); }
      else { const r = await g(`/sites/${site.siteId}/lists/${site.lists[k]}/items`, { method: 'POST', body: { fields } }); saved = Object.assign(o, { id: r.id }); }
    }
    const arr = S.data[k], i = arr.findIndex(x => x.id === saved.id); if (i >= 0) arr[i] = saved; else arr.push(saved);
    notify(); return saved;
  },
  async remove(k, id) {
    if (!DEMO) { try { await g(`/sites/${site.siteId}/lists/${site.lists[k]}/items/${id}`, { method: 'DELETE' }); } catch (e) { if (e.status !== 404) throw e; } }
    S.data[k] = S.data[k].filter(x => x.id !== id); notify();
  },
  /* dossier OneDrive / SharePoint du dossier, créé si besoin à l'emplacement choisi (voir Store.emplacements) */
  async folder(d) {
    if (DEMO) return { url: '', tiroirs: Object.fromEntries(TIROIRS.map(t => [t, { id: d.id + '/' + t, url: '' }])) };
    if (d.folder && d.folder.imported) return d.folder;
    const c = Store.get('contacts', d.clientId) || { nom: 'Sans client' };
    if (d.folder && d.folder.id && d.folder.tiroirs && TIROIRS.every(t => d.folder.tiroirs[t])) return d.folder;
    const em = d.emplacement || Store.emplacementPour(d.matiere);
    if (em && em.drive === 'me') {
      const dv = await myDriveId();
      const base = await ensurePath(dv, em.path);
      const adv = (d.intervenants || []).filter(i => i.role === 'Adversaire').map(i => (Store.get('contacts', i.contactId) || {}).nom).filter(Boolean)[0];
      const nom = safeName(adv ? `${c.nom} c ${adv}` : c.nom).slice(0, 100);
      const df = await ensureChild(base, nom, dv);
      for (const t of TIROIRS) await ensureChild(df.id, t, dv);
      const folder = { id: df.id, url: df.webUrl, driveId: dv, imported: true, cree: true, tiroirsOk: true, nom, owner: S.me && S.me.mail, emplacement: em.label };
      await Store.save('dossiers', Object.assign({}, d, { folder, emplacement: em })); return folder;
    }
    const cf = await ensureChild(site.rootId, safeName(c.nom));
    const df = await ensureChild(cf.id, safeName(`${d.ref} - ${d.titre}`).slice(0, 100));
    const tiroirs = {}; for (const t of TIROIRS) { const x = await ensureChild(df.id, t); tiroirs[t] = { id: x.id, url: x.webUrl, driveId: site.driveId }; }
    const folder = { id: df.id, url: df.webUrl, driveId: site.driveId, tiroirs };
    await Store.save('dossiers', Object.assign({}, d, { folder })); return folder;
  },
  /* crée dans OneDrive les 4 sous-dossiers (Correspondance, Pièces, Procédure, Facturation) d'un dossier repris */
  async creerTiroirs(d) {
    if (DEMO || !d.folder || !d.folder.imported || d.folder.tiroirsOk) return false;
    for (const t of TIROIRS) await ensureChild(d.folder.id, t, d.folder.driveId);
    await Store.save('dossiers', Object.assign({}, Store.get('dossiers', d.id) || d, { folder: Object.assign({}, d.folder, { tiroirsOk: true }) })); return true;
  },
  /* un tiroir du dossier ; pour un dossier repris, créé à l'intérieur du dossier existant seulement si besoin */
  async tiroir(d, t, create) {
    if (DEMO) return { id: d.id + '/' + t, driveId: '' };
    if (d.folder && d.folder.imported) {
      if (t === '__root') return { id: d.folder.id, driveId: d.folder.driveId, url: d.folder.url };
      if (!create) { try { const x = await g(`/drives/${d.folder.driveId}/items/${d.folder.id}:/${encodeURIComponent(t)}`); return { id: x.id, driveId: d.folder.driveId, url: x.webUrl }; } catch (e) { if (e.status === 404) return null; throw e; } }
      const x = await ensureChild(d.folder.id, t, d.folder.driveId); return { id: x.id, driveId: d.folder.driveId, url: x.webUrl };
    }
    const f = await Store.folder(d); if (t === '__root') return { id: f.id, driveId: f.driveId || site.driveId, url: f.url };
    const r = f.tiroirs[t]; return Object.assign({ driveId: site.driveId }, r);
  },
  async children(ref) {
    if (DEMO) {
      const [did, t] = String(ref.id || ref).split('/'); const out = [];
      if (t === '__root') return TIROIRS.map(x => ({ id: did + x, name: x, isFolder: true, date: today() }));
      for (const m of S.data.mails.filter(m => m.dossierId === did)) { if (t === TIROIRS[0]) out.push({ id: m.id + 'e', name: `${m.date.slice(0, 10)} ${m.sens === 'envoyé' ? '→' : '←'} ${m.sens === 'envoyé' ? (m.to[0] || {}).name : m.from.name} - ${m.subject}.eml`, size: 48000, date: m.date }); if (t === TIROIRS[1]) for (const a of m.attachments || []) out.push({ id: m.id + a.name, name: a.name, size: a.size, date: m.date }); }
      if (t === TIROIRS[2] && did === 'd1') out.push({ id: 'p1', name: 'Requête CPH – Garnier.docx', size: 64000, date: addDays(today(), -6) + 'T10:00:00Z' }, { id: 'p2', name: 'Convocation BCO.pdf', size: 120000, date: addDays(today(), -4) + 'T10:00:00Z' });
      for (const x of demoFiles.filter(x => x.ref === ref.id || x.ref === ref)) out.push(x);
      return out.sort((a, b) => String(b.date).localeCompare(String(a.date)));
    }
    if (!ref) return [];
    const r0 = refOf(ref); const base = `/drives/${r0.driveId}/items/${r0.id}/children?$select=id,name,size,webUrl,file,folder,lastModifiedDateTime&$top=500`;
    const out = []; let url = base;
    while (url) { const r = await g(url); for (const x of r.value || []) out.push({ id: x.id, name: x.name, size: x.size, url: x.webUrl, date: x.lastModifiedDateTime, isFolder: !!x.folder, driveId: r0.driveId }); url = r['@odata.nextLink'] || null; }
    return out.sort((a, b) => (b.isFolder - a.isFolder) || String(b.date).localeCompare(String(a.date)));
  },
  async upload(ref, name, blob) {
    name = safeName(name);
    if (DEMO) { await sleep(400); demoFiles.push({ ref: ref.id || ref, id: nid(), name, size: blob.size, date: new Date().toISOString() }); return { id: nid(), name, webUrl: '' }; }
    const r0 = refOf(ref);
    if (blob.size <= 3.5 * 1048576) return g(`/drives/${r0.driveId}/items/${r0.id}:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=rename`, { method: 'PUT', body: blob, headers: { 'Content-Type': blob.type || 'application/octet-stream' } });
    const s = await g(`/drives/${r0.driveId}/items/${r0.id}:/${encodeURIComponent(name)}:/createUploadSession`, { method: 'POST', body: { item: { '@microsoft.graph.conflictBehavior': 'rename' } } });
    const CH = 5242880; let pos = 0, res = null;
    while (pos < blob.size) {
      const end = Math.min(pos + CH, blob.size);
      const r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${pos}-${end - 1}/${blob.size}` }, body: blob.slice(pos, end) });
      if (!r.ok) throw new Error('Envoi interrompu pour ' + name);
      res = await r.json().catch(() => null); pos = end;
    }
    return res;
  },
  /* boîte Outlook de l'utilisateur */
  async inbox(opt) {
    opt = opt || {};
    if (DEMO) { await sleep(300); const q = normT(opt.q); return { items: demo.inbox.filter(m => !q || normT(m.subject + ' ' + m.from.name + ' ' + m.preview).includes(q)).filter(m => opt.folder !== 'sentitems'), next: null }; }
    const sel = '$select=id,subject,from,toRecipients,receivedDateTime,sentDateTime,bodyPreview,hasAttachments,internetMessageId,webLink';
    let r;
    if (opt.next) r = await g(opt.next);
    else if (opt.q) r = await g(`/me/messages?$search=${encodeURIComponent('"' + opt.q.replace(/"/g, '') + '"')}&$top=25&${sel}`);
    else r = await g(`/me/mailFolders/${opt.folder || 'inbox'}/messages?$top=25&$orderby=${opt.folder === 'sentitems' ? 'sentDateTime' : 'receivedDateTime'} desc&${sel}`);
    return { items: (r.value || []).map(mapMsg), next: r['@odata.nextLink'] || null };
  },
  async message(id) {
    if (DEMO) return demo.inbox.find(m => m.id === id) || demo.inbox[0];
    return mapMsg(await g(`/me/messages/${encodeURIComponent(id)}?$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,bodyPreview,internetMessageId,hasAttachments,webLink`));
  },
  /* agenda Outlook de l'utilisateur, en lecture (heure de Paris) */
  async outlookEvents(from, to) {
    if (DEMO) { await sleep(300); const D = n => addDays(today(), n); return [
      { id: 'o1', subject: 'Réunion d’associés', date: D(1), heure: '08:30', fin: '09:30', lieu: 'Cabinet' },
      { id: 'o2', subject: 'RDV Garnier – préparation de l’audience', date: D(3), heure: '10:00', fin: '11:00', lieu: 'Visio Teams' },
      { id: 'o3', subject: 'Déjeuner avec Me Lemaire', date: D(3), heure: '12:30', fin: '14:00', lieu: '' },
      { id: 'o4', subject: 'Dentiste', date: D(5), heure: '18:00', fin: '18:45', lieu: '' },
      { id: 'o5', subject: 'Atelier Verrier – point mensuel', date: D(8), heure: '15:00', fin: '16:00', lieu: '' },
      { id: 'o6', subject: 'Formation continue – droit social', date: D(10), heure: '', fin: '', allDay: true, lieu: 'Ordre des avocats' }]; }
    const out = []; let url = `/me/calendarView?startDateTime=${from}T00:00:00&endDateTime=${to}T23:59:59&$select=id,subject,start,end,isAllDay,location,webLink,isCancelled&$orderby=start/dateTime&$top=250`;
    while (url) { const r = await g(url, { headers: { Prefer: 'outlook.timezone="Europe/Paris"' } }); for (const e of r.value || []) { if (e.isCancelled) continue; out.push({ id: e.id, subject: e.subject || '(sans objet)', date: String(e.start.dateTime).slice(0, 10), heure: e.isAllDay ? '' : String(e.start.dateTime).slice(11, 16), fin: e.isAllDay ? '' : String(e.end.dateTime).slice(11, 16), allDay: !!e.isAllDay, lieu: (e.location && e.location.displayName) || '', webLink: e.webLink }); } url = r['@odata.nextLink'] || null; }
    return out;
  },
  classifiedIn(msgId) { return S.data.mails.filter(m => m.msgId && m.msgId === msgId); },
  /* classement d'un mail : .eml + pièces jointes d'origine + fiche + dates */
  async classify(id, d, opts, progress) {
    opts = Object.assign({ attachments: true, dates: true }, opts || {}); progress = progress || (() => { });
    const now = new Date().toISOString();
    if (DEMO) {
      const m = demo.inbox.find(x => x.id === id); progress('Enregistrement du mail…'); await sleep(500);
      if (opts.attachments) for (const a of m.attachments || []) { progress('Pièce jointe : ' + a.name); await sleep(350); }
      const rec = await Store.save('mails', { dossierId: d.id, msgId: 'demo-' + id, subject: m.subject, from: m.from, to: m.to, date: m.date, sens: 'reçu', excerpt: m.preview, attachments: opts.attachments ? m.attachments || [] : [], par: S.me.mail, at: now });
      demo.inbox = demo.inbox.filter(x => x.id !== id);
      let dates = []; if (opts.dates) for (const x of detectDates(m.preview)) { if (S.data.evenements.some(e => e.dossierId === d.id && e.date === x.date)) continue; dates.push(await Store.save('evenements', { dossierId: d.id, date: x.date, heure: x.heure, type: x.type, libelle: x.libelle, statut: 'proposee', responsable: d.responsable, source: { mailId: rec.id, subject: m.subject, extrait: x.extrait } })); }
      await Store.save('dossiers', Object.assign({}, d, { lastActivity: now }));
      return { mail: rec, atts: rec.attachments.length, failed: 0, dates };
    }
    progress('Lecture du mail…');
    const m = await g(`/me/messages/${encodeURIComponent(id)}?$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,internetMessageId,body,hasAttachments,webLink&$expand=attachments($select=id,name,contentType,size,isInline)`);
    const msgId = m.internetMessageId || m.id;
    const dup = S.data.mails.find(x => x.msgId === msgId && x.dossierId === d.id); if (dup) throw new Error('Ce mail est déjà classé dans ce dossier.');
    const fromA = (m.from && m.from.emailAddress) || {};
    const sens = String(fromA.address || '').toLowerCase() === S.me.mail ? 'envoyé' : 'reçu';
    const to = (m.toRecipients || []).map(r => ({ name: r.emailAddress.name || '', address: r.emailAddress.address || '' }));
    const dt = (sens === 'envoyé' ? m.sentDateTime : m.receivedDateTime) || now;
    progress('Préparation du dossier SharePoint…');
    const f = await Store.folder(d);
    const who = sens === 'envoyé' ? (to[0] && (to[0].name || to[0].address)) : (fromA.name || fromA.address);
    const base = safeName(`${dt.slice(0, 10)} ${sens === 'envoyé' ? 'envoi à' : 'de'} ${who || ''} - ${m.subject || 'sans objet'}`).slice(0, 140);
    progress('Enregistrement du mail…');
    const mime = await (await g(`/me/messages/${encodeURIComponent(id)}/$value`, { raw: true })).blob();
    const dest = opts.dest && opts.dest.id ? opts.dest : null;
    const mf = await Store.upload(dest || await Store.tiroir(d, TIROIRS[0], true), base + '.eml', new Blob([mime], { type: 'message/rfc822' }));
    const atts = [];
    if (opts.attachments) for (const a of (m.attachments || []).filter(a => !a.isInline)) {
      progress('Pièce jointe : ' + a.name);
      try {
        const b = await (await g(`/me/messages/${encodeURIComponent(id)}/attachments/${encodeURIComponent(a.id)}/$value`, { raw: true })).blob();
        let nm = safeName(a.name || 'pièce jointe'); if (/itemAttachment/.test(a['@odata.type'] || '') && !/\.\w{2,4}$/.test(nm)) nm += '.eml';
        const up = await Store.upload(dest || await Store.tiroir(d, TIROIRS[1], true), nm, b);
        atts.push({ name: up.name || nm, size: a.size, fileId: up.id, url: up.webUrl });
      } catch (e) { atts.push({ name: a.name, size: a.size, error: true }); }
    }
    const text = m.body && m.body.contentType === 'html' ? htmlToText(m.body.content) : String(m.body && m.body.content || '');
    let tagged = false; try { await Store.marquer(id, atts.some(a => !a.error)); tagged = true; } catch (e) { console.warn('catégorie Outlook', e); }
    const rec = await Store.save('mails', { dossierId: d.id, msgId, subject: m.subject || '(sans objet)', from: { name: fromA.name || '', address: fromA.address || '' }, to, date: dt, sens, excerpt: newPart(text).slice(0, 1500), fileId: mf.id, url: mf.webUrl, webLink: m.webLink, attachments: atts, par: S.me.mail, at: now, tagged });
    const dates = [];
    if (opts.dates) for (const x of detectDates(newPart(text))) {
      if (S.data.evenements.some(e => e.dossierId === d.id && e.date === x.date)) continue;
      dates.push(await Store.save('evenements', { dossierId: d.id, date: x.date, heure: x.heure, type: x.type, libelle: x.libelle, statut: 'proposee', responsable: d.responsable || S.me.mail, source: { mailId: rec.id, subject: m.subject, extrait: x.extrait } }));
    }
    await Store.save('dossiers', Object.assign({}, Store.get('dossiers', d.id) || d, { lastActivity: now }));
    return { mail: rec, atts: atts.filter(a => !a.error).length, failed: atts.filter(a => a.error).length, dates };
  },
  /* agenda Outlook de l'utilisateur */
  async toOutlook(ev) {
    const d = Store.get('dossiers', ev.dossierId), c = d && Store.get('contacts', d.clientId);
    const subject = `${ev.type} · ${d ? d.ref + ' ' + (c ? c.nom : '') : ''}${ev.libelle && ev.libelle !== ev.type ? ' — ' + ev.libelle : ''}`.slice(0, 250);
    let body;
    if (ev.heure) { const st = new Date(ev.date + 'T' + ev.heure + ':00'); const en = new Date(st.getTime() + (+ev.duree || 60) * 60000); const f = x => ymd(x) + 'T' + pad(x.getHours()) + ':' + pad(x.getMinutes()) + ':00'; body = { start: { dateTime: f(st), timeZone: 'Europe/Paris' }, end: { dateTime: f(en), timeZone: 'Europe/Paris' }, isAllDay: false, reminderMinutesBeforeStart: 60 }; }
    else body = { start: { dateTime: ev.date + 'T00:00:00', timeZone: 'Europe/Paris' }, end: { dateTime: addDays(ev.date, 1) + 'T00:00:00', timeZone: 'Europe/Paris' }, isAllDay: true, reminderMinutesBeforeStart: 1080 };
    Object.assign(body, { subject, body: { contentType: 'text', content: (d ? `${d.ref} · ${d.titre}` : '') + (ev.source && ev.source.extrait ? '\n\n' + ev.source.extrait : '') }, isReminderOn: true, sensitivity: 'private', categories: ['Cabinet'], location: { displayName: ev.lieu || '' } });
    const key = S.me.mail.replace(/[^a-z0-9]/g, '_'); const outlook = Object.assign({}, ev.outlook || {});
    if (!DEMO) {
      if (outlook[key]) { try { await g(`/me/events/${encodeURIComponent(outlook[key])}`, { method: 'PATCH', body }); } catch (e) { if (e.status !== 404) throw e; outlook[key] = (await g('/me/events', { method: 'POST', body })).id; } }
      else outlook[key] = (await g('/me/events', { method: 'POST', body })).id;
    } else outlook[key] = 'demo';
    return Store.save('evenements', Object.assign({}, ev, { outlook }));
  },
  inOutlook(ev) { return !!(ev.outlook && S.me && ev.outlook[S.me.mail.replace(/[^a-z0-9]/g, '_')]); },
  suggest(mail) { return suggest(mail, { contacts: S.data.contacts, dossiers: S.data.dossiers, mails: S.data.mails, me: S.me && S.me.mail }); },
  nextRef() { const y = new Date().getFullYear(); const n = S.data.dossiers.filter(d => String(d.ref || '').startsWith(y + '-')).map(d => parseInt(String(d.ref).slice(5)) || 0); return y + '-' + String((n.length ? Math.max(...n) : 0) + 1).padStart(3, '0'); },
  avocats() { const a = S.data.contacts.filter(c => c.categorie === 'Avocat du cabinet' && emailsOf(c.emails)[0]).map(c => [emailsOf(c.emails)[0], c.nom]); if (S.me && !a.some(x => x[0] === S.me.mail)) a.unshift([S.me.mail, S.me.name || S.me.mail]); return a; },
  avocatNom(mail) { if (!mail) return '—'; const a = Store.avocats().find(x => x[0] === mail); return a ? a[1] : mail.split('@')[0]; }
};
/* ---------------- Timing (web.timingapp.com) ---------------- */
const TIMING = 'https://web.timingapp.com/api/v1';
const tKey = () => { try { return localStorage.getItem('cab-timing-key') || ''; } catch (_) { return ''; } };
async function tg(path, o) {
  o = o || {}; const k = tKey();
  if (!k) throw new Error('Clé Timing manquante : renseignez-la dans Paramètres › Timing.');
  let r;
  try { r = await fetch(/^https:/.test(path) ? path : TIMING + path, { method: o.method || 'GET', headers: Object.assign({ Authorization: 'Bearer ' + k, Accept: 'application/json' }, o.body ? { 'Content-Type': 'application/json' } : {}), body: o.body ? JSON.stringify(o.body) : undefined }); }
  catch (e) { const x = new Error('Timing ne répond pas à l’application (connexion refusée par Timing ou réseau). Prévenez-moi : il faudra un petit relais.'); x.cors = true; throw x; }
  if (r.status === 401 || r.status === 403) throw new Error('Clé Timing refusée : vérifiez-la dans Paramètres › Timing.');
  if (r.status === 429) { await sleep(3000); return tg(path, o); }
  if (!r.ok) throw new Error('Erreur Timing (' + r.status + ')');
  return r.status === 204 ? null : r.json();
}
const userKey = () => (S.me && S.me.mail || 'moi').replace(/[^a-z0-9]/g, '_');
const tId = self => String(self || '').split('/').pop();
const DEMO_T = { projects: [{ self: '/projects/11', name: 'Hélène Garnier', title: 'Hélène Garnier' }, { self: '/projects/12', name: 'Atelier Verrier', title: 'Atelier Verrier' }, { self: '/projects/13', name: 'Karim Benali', title: 'Karim Benali' }, { self: '/projects/14', name: 'Administratif', title: 'Administratif' }] };
function demoEntries() { const d = n => addDays(today(), -n); return [
  { id: '901', date: d(1), minutes: 85, title: 'Analyse des pièces adverses 1 à 12', notes: 'Garnier c/ Ducros', project: '/projects/11' },
  { id: '902', date: d(2), minutes: 40, title: 'Appel cliente – préparation BCO', notes: '', project: '/projects/11' },
  { id: '903', date: d(2), minutes: 55, title: 'Courrier mise en demeure fournisseur', notes: '2026-015', project: '/projects/12' },
  { id: '904', date: d(3), minutes: 30, title: 'Relecture contrat cadre', notes: '', project: '/projects/12' },
  { id: '905', date: d(4), minutes: 50, title: 'Préparation entretien rupture conventionnelle', notes: '', project: '/projects/13' }]; }
Store.timing = {
  hasKey: () => DEMO || !!tKey(),
  setKey(k) { try { if (k) localStorage.setItem('cab-timing-key', k.trim()); else localStorage.removeItem('cab-timing-key'); } catch (_) { } },
  userKey,
  projectOf(c) { return c && c.timing && c.timing[userKey()]; },
  async projects() {
    if (DEMO) { await sleep(300); return DEMO_T.projects; }
    let url = '/projects?hide_archived=1'; const out = [];
    while (url) { const r = await tg(url); for (const p of r.data || []) out.push({ self: p.self, name: p.title || '', title: (p.title_chain && p.title_chain.length ? p.title_chain : [p.title]).join(' › ') }); url = r.links && r.links.next; }
    return out;
  },
  async entries(projects, from, to) {
    if (DEMO) { await sleep(400); return demoEntries().filter(e => projects.includes(e.project) && e.date >= from && e.date <= to); }
    if (!projects.length) return [];
    const q = new URLSearchParams({ start_date_min: from, start_date_max: to, include_child_projects: '1', is_running: '0' });
    projects.forEach(p => q.append('projects[]', p));
    let url = '/time-entries?' + q.toString(); const out = [];
    while (url) { const r = await tg(url); for (const e of r.data || []) { if (e.is_running) continue; out.push({ id: tId(e.self), date: String(e.start_date).slice(0, 10), minutes: Math.round((+e.duration || 0) / 60), title: e.title || '', notes: e.notes || '', project: e.project && e.project.self, billing: e.billing_status }); } url = r.links && r.links.next; }
    return out;
  },
  async setBilling(ids, billed) {
    if (DEMO || !ids.length) return;
    await tg('/time-entries/batch-update', { method: 'PATCH', body: { time_entries: ids.map(x => isNaN(+x) ? x : +x), data: { billing_status: billed ? 'billed' : 'billable' } } });
  }
};

/* ---------------- reprise de dossiers existants ---------------- */
const DEMO_IMPORT = ['MARTIN c TRANSPORTS DUVAL', 'Sophie LEROY - ACME CONSEIL', '_BERNARD c SOCIETE GENERALE', 'DOSSIER PETITJEAN', 'BOULANGERIE DU PARC', 'Conventions collectives', 'NGUYEN C. HOTEL DU LAC'];
/* Où sont créés les nouveaux dossiers : propre à chaque avocat.
   Par défaut : réglage du fichier config.js (emplacements par adresse e-mail), modifiable dans Paramètres (gardé sur l'appareil). */
const EMPL_DEFAUT = {
  'barrere@montjoie-avocats.com': [
    { label: 'Droit du travail', drive: 'me', path: 'BARRERE/Droit du travail/Dossiers' },
    { label: 'Responsabilité médicale', drive: 'me', path: 'BARRERE/Responsabilité médicale', matieres: ['Responsabilité médicale'] }
  ]
};
/* Réglages gardés dans la liste SharePoint « Cabinet - Reglages » : identiques sur tous les appareils */
/* Supprime un dossier de l'application (et ses dates, temps et mails classés). Les fichiers restent, sauf si corbeille = true : le dossier OneDrive/SharePoint part alors dans la corbeille (récupérable). */
Store.removeDossier = async function (d, corbeille) {
  if (corbeille && !DEMO && d.folder && d.folder.id) { try { await g(`/drives/${d.folder.driveId || site.driveId}/items/${d.folder.id}`, { method: 'DELETE' }); } catch (e) { if (e.status !== 404) throw e; } }
  for (const k of ['evenements', 'temps', 'mails']) for (const x of (S.data[k] || []).filter(x => x.dossierId === d.id)) await Store.remove(k, x.id);
  await Store.remove('dossiers', d.id);
};
/* Lecture d'un document dans l'application : contenu brut, ou converti en PDF par Microsoft (Word, Excel, PowerPoint…) */
const PDF_CONV = /\.(docx?|dotx?|odt|rtf|xlsx?|ods|csv|pptx?|ppsx?|potx?|odp)$/i;
Store.viewKind = name => /\.pdf$/i.test(name) ? 'pdf' : /\.(png|jpe?g|gif|webp|heic|bmp|svg)$/i.test(name) ? 'img' : /\.eml$/i.test(name) ? 'eml' : /\.(txt|md|json|xml|log|html?)$/i.test(name) ? 'txt' : PDF_CONV.test(name) ? 'conv' : 'other';
Store.fileBlob = async function (item, asPdf) {
  if (DEMO) throw new Error('Aperçu indisponible en démonstration.');
  const dv = item.driveId || site.driveId;
  if (asPdf) { const r = await g(`/drives/${dv}/items/${item.id}/content?format=pdf`, { raw: true }); if (!r.ok) throw new Error('Conversion impossible'); return r.blob(); }
  const it = await g(`/drives/${dv}/items/${item.id}?select=id,@microsoft.graph.downloadUrl`);
  const r = await fetch(it['@microsoft.graph.downloadUrl']); if (!r.ok) throw new Error('Téléchargement impossible (' + r.status + ')'); return r.blob();
};
/* Chemin d'un élément dans la copie synchronisée OneDrive du Mac (pour l'ouvrir dans le Finder via le raccourci « Ouvrir dans Finder ») */
Store.cheminLocal = async function (ref) {
  const dv = ref.driveId || site.driveId;
  const it = await g(`/drives/${dv}/items/${ref.id}?$select=name,parentReference`);
  const pp = decodeURIComponent(String((it.parentReference || {}).path || '').replace(/^\/drives?(\/[^/]+)?\/root:?/, '')).replace(/^\/+/, '');
  return { k: site && dv === site.driveId ? 'site' : 'me', path: pp ? pp + '/' + it.name : it.name };
};
const lancerRaccourci = (mode, c) => { location.href = 'shortcuts://run-shortcut?name=' + encodeURIComponent('Ouvrir dans Finder') + '&input=text&text=' + encodeURIComponent(mode + '|' + c.k + '|' + c.path); };
Store.ouvrirFinder = async ref => lancerRaccourci('finder', await Store.cheminLocal(ref));
/* ouvre la copie .eml d'un mail classé dans l'application Outlook du Mac */
Store.ouvrirOutlook = async ref => lancerRaccourci('outlook', await Store.cheminLocal(ref));
Store.mime = async id => g(`/me/messages/${encodeURIComponent(id)}/$value`);
/* Gestion des fichiers (identique dans OneDrive / SharePoint) */
Store.renommer = async (it, name) => g(`/drives/${it.driveId || site.driveId}/items/${it.id}`, { method: 'PATCH', body: { name: safeName(name) } });
Store.deplacer = async (it, dest) => { if ((dest.driveId || site.driveId) !== (it.driveId || site.driveId)) throw new Error('Déplacement impossible entre deux espaces de stockage différents.'); return g(`/drives/${it.driveId || site.driveId}/items/${it.id}`, { method: 'PATCH', body: { parentReference: { id: dest.id } } }); };
Store.supprimer = async it => g(`/drives/${it.driveId || site.driveId}/items/${it.id}`, { method: 'DELETE' });
Store.nouveauDossier = async (parent, name) => ensureChild(parent.id, safeName(name), parent.driveId || site.driveId);
Store.lienOffice = it => { const m = /\.(docx?|dotx?|rtf|odt)$/i.test(it.name) ? 'ms-word' : /\.(xlsx?|xlsm|csv|ods)$/i.test(it.name) ? 'ms-excel' : /\.(pptx?|ppsx?|odp)$/i.test(it.name) ? 'ms-powerpoint' : null; return m && it.url ? m + ':ofe|u|' + it.url : null; };
Store.previewUrl = async item => (await g(`/drives/${item.driveId || site.driveId}/items/${item.id}/preview`, { method: 'POST', body: {} })).getUrl;
/* Catégories Outlook posées sur les mails classés : visibles dans la liste des messages d'Outlook (Mac, web, iPhone) */
const CAT_OK = 'Classé dans un dossier', CAT_PJ = 'PJ enregistrées';
let catsOk = false;
async function categoriesMaitres() {
  if (catsOk) return; catsOk = true;
  try { const ex = ((await g('/me/outlook/masterCategories')).value || []).map(c => c.displayName);
    if (!ex.includes(CAT_OK)) await g('/me/outlook/masterCategories', { method: 'POST', body: { displayName: CAT_OK, color: 'preset4' } });
    if (!ex.includes(CAT_PJ)) await g('/me/outlook/masterCategories', { method: 'POST', body: { displayName: CAT_PJ, color: 'preset7' } });
  } catch (_) { /* sans droit sur la liste des catégories : la catégorie reste posée sur le mail */ }
}
Store.marquer = async function (msgGraphId, avecPJ) {
  if (DEMO) return; await categoriesMaitres();
  const m = await g(`/me/messages/${encodeURIComponent(msgGraphId)}?$select=categories`);
  const cats = new Set(m.categories || []); cats.add(CAT_OK); if (avecPJ) cats.add(CAT_PJ);
  await g(`/me/messages/${encodeURIComponent(msgGraphId)}`, { method: 'PATCH', body: { categories: [...cats] } });
};
/* pose la catégorie sur les mails déjà classés auparavant (une fois, en arrière-plan) */
Store.marquerAnciens = async function () {
  if (DEMO || !S.me) return 0; let n = 0;
  const todo = S.data.mails.filter(x => !x.tagged && x.par === S.me.mail && x.msgId && /^</.test(x.msgId)).slice(0, 40);
  for (const x of todo) {
    try {
      const r = await g(`/me/messages?$filter=${encodeURIComponent(`internetMessageId eq '${x.msgId.replace(/'/g, "''")}'`)}&$select=id&$top=1`);
      const it = (r.value || [])[0]; if (it) { await Store.marquer(it.id, (x.attachments || []).some(a => a.fileId)); n++; }
      await Store.save('mails', Object.assign({}, x, { tagged: true }));
    } catch (e) { console.warn(e); }
  }
  return n;
};
/* Bibliothèque d'actes : recherche plein texte (titre + contenu) via la recherche Microsoft 365 */
let biblioRef = null;
Store.biblio = {
  conf() { const r = S.me && Store.reglage('bibliotheque:' + S.me.mail); return r && r.valeur && r.valeur.path ? r.valeur : { drive: 'me', path: 'BARRERE/Modèles d’actes' }; },
  async set(c) { biblioRef = null; await Store.setReglage('bibliotheque:' + S.me.mail, c && c.path ? c : null); },
  lieu() { return Store.biblio.conf().drive === 'me' ? 'votre OneDrive' : 'le SharePoint du cabinet'; },
  async folder() {
    const c = Store.biblio.conf(), k = c.drive + '|' + c.path;
    if (!biblioRef || biblioRef.k !== k) { const dv = c.drive === 'me' ? await myDriveId() : site.driveId; const id = await ensurePath(dv, c.path); const it = await g(`/drives/${dv}/items/${id}?$select=id,webUrl`); biblioRef = { id, driveId: dv, url: it.webUrl, k }; }
    return biblioRef;
  },
  async racines(scope) {
    if (scope !== 'dossiers') return [await Store.biblio.folder()];
    const out = [];
    for (const e of Store.emplacements()) { try { const dv = e.drive === 'me' ? await myDriveId() : site.driveId; const id = await ensurePath(dv, e.path); const it = await g(`/drives/${dv}/items/${id}?$select=id,webUrl`); out.push({ id, driveId: dv, url: it.webUrl }); } catch (_) { } }
    return out;
  },
  async search(q, scope) {
    if (DEMO) return [];
    const roots = await Store.biblio.racines(scope); if (!roots.length) return [];
    const map = r => ({ id: r.id, name: r.name, url: r.webUrl, driveId: (r.parentReference || {}).driveId, date: r.lastModifiedDateTime, size: r.size, isFolder: !!r.folder });
    try {
      const paths = roots.map(r => `path:"${decodeURIComponent(r.url)}"`).join(' OR ');
      const res = await g('/search/query', { method: 'POST', body: { requests: [{ entityTypes: ['driveItem'], query: { queryString: `${q} (${paths})` }, from: 0, size: 50 }] } });
      const hits = (((res.value || [])[0] || {}).hitsContainers || [])[0]; const list = (hits && hits.hits) || [];
      return list.map(h => Object.assign(map(h.resource || {}), { extrait: h.summary || '' })).filter(x => x.id && !x.isFolder);
    } catch (e) {
      console.warn('recherche Microsoft 365 indisponible, recherche simple', e);
      const out = [];
      for (const r of roots) { const res = await g(`/drives/${r.driveId}/items/${r.id}/search(q='${encodeURIComponent(q.replace(/'/g, "''"))}')?$top=50`); for (const x of res.value || []) if (!x.folder) out.push(Object.assign(map(x), { driveId: r.driveId })); }
      return out;
    }
  },
  async copier(it, dest, name) { return g(`/drives/${it.driveId}/items/${it.id}/copy?@microsoft.graph.conflictBehavior=rename`, { method: 'POST', body: { parentReference: { driveId: dest.driveId || site.driveId, id: dest.id }, name: name || it.name } }); }
};
/* Recherche dans tout Microsoft 365 : fichiers (OneDrive + SharePoint) et mails */
Store.recherche = {
  async fichiers(q, size) {
    if (DEMO) return [];
    const res = await g('/search/query', { method: 'POST', body: { requests: [{ entityTypes: ['driveItem'], query: { queryString: q }, from: 0, size: size || 25 }] } });
    const c = (((res.value || [])[0] || {}).hitsContainers || [])[0];
    return ((c && c.hits) || []).map(h => { const r = h.resource || {}; return { type: 'fichier', id: r.id, name: r.name, url: r.webUrl, driveId: (r.parentReference || {}).driveId, date: r.lastModifiedDateTime, isFolder: !!r.folder, extrait: h.summary || '' }; }).filter(x => x.id && !x.isFolder);
  },
  async mails(q, size) {
    if (DEMO) return [];
    const res = await g('/search/query', { method: 'POST', body: { requests: [{ entityTypes: ['message'], query: { queryString: q }, from: 0, size: size || 25 }] } });
    const c = (((res.value || [])[0] || {}).hitsContainers || [])[0];
    return ((c && c.hits) || []).map(h => { const r = h.resource || {}; const f = (r.from || r.sender || {}).emailAddress || {}; return { type: 'mail', id: r.id || h.hitId, subject: r.subject || '(sans objet)', name: r.subject || '(sans objet)', from: f.name || f.address || '', date: r.sentDateTime || r.receivedDateTime, webLink: r.webLink, extrait: h.summary || r.bodyPreview || '' }; }).filter(x => x.id);
  }
};
Store.reglage = cle => (S.data.reglages || []).find(r => r.cle === cle);
Store.setReglage = async (cle, valeur) => { const r = Store.reglage(cle); if (valeur == null) { if (r) await Store.remove('reglages', r.id); return; } await Store.save('reglages', Object.assign({}, r || {}, { cle, valeur })); };
Store.emplacements = function () {
  const r = S.me && Store.reglage('emplacements:' + S.me.mail); if (r && Array.isArray(r.valeur) && r.valeur.length) return r.valeur;
  try { const o = JSON.parse(localStorage.getItem('cab-empl-' + userKey()) || 'null'); if (Array.isArray(o) && o.length) return o; } catch (_) { }
  const conf = Object.assign({}, EMPL_DEFAUT, CFG.emplacements || {});
  const mine = S.me && conf[S.me.mail];
  return mine && mine.length ? mine : [{ label: 'Dossiers communs (SharePoint du cabinet)', drive: 'site', path: CFG.rootPath }];
};
Store.setEmplacements = async list => { try { localStorage.removeItem('cab-empl-' + userKey()); } catch (_) { } if (DEMO) { if (list) localStorage.setItem('cab-empl-' + userKey(), JSON.stringify(list)); return; } await Store.setReglage('emplacements:' + S.me.mail, list && list.length ? list : null); };
Store.emplacementPour = function (matiere) { const l = Store.emplacements(); return l.find(e => (e.matieres || []).includes(matiere)) || l[0]; };
Store.importSources = () => CFG.imports || [...Store.emplacements().filter(e => e.drive === 'me').map(e => ({ label: e.label + ' — mon OneDrive', drive: 'me', path: e.path })), { label: 'Dossiers communs (SharePoint du cabinet)', drive: 'site', path: CFG.rootPath }];
Store.importList = async function (src) {
  if (DEMO) { await sleep(500); return DEMO_IMPORT.map((n, i) => ({ id: 'imp' + i, name: n, url: '', driveId: 'demo', modified: addDays(today(), -i * 9) + 'T10:00:00Z', size: (i + 1) * 4e6 })); }
  const segs = String(src.path || '').split('/').filter(Boolean).map(encodeURIComponent).join('/');
  const base = src.drive === 'me' ? '/me/drive' : `/drives/${site.driveId}`;
  const folder = await g(`${base}/root${segs ? ':/' + segs : ''}?$select=id,parentReference,webUrl`);
  const driveId = (folder.parentReference && folder.parentReference.driveId) || (src.drive === 'me' ? (await g('/me/drive?$select=id')).id : site.driveId);
  const out = []; let url = `/drives/${driveId}/items/${folder.id}/children?$select=id,name,webUrl,folder,size,lastModifiedDateTime,createdDateTime&$top=500`;
  while (url) { const r = await g(url); for (const x of r.value || []) if (x.folder) out.push({ id: x.id, name: x.name, url: x.webUrl, driveId, modified: x.lastModifiedDateTime, created: x.createdDateTime, size: x.size }); url = r['@odata.nextLink'] || null; }
  return out.sort((a, b) => a.name.localeCompare(b.name, 'fr'));
};

/* ---------------- Claude (API Anthropic) ---------------- */
const cKey = () => { try { return localStorage.getItem('cab-claude-key') || ''; } catch (_) { return ''; } };
Store.claudeKey = { has: () => DEMO || !!cKey(), set(k) { try { if (k) localStorage.setItem('cab-claude-key', k.trim()); else localStorage.removeItem('cab-claude-key'); } catch (_) { } } };
Store.claude = async function (system, prompt, maxTokens) {
  if (DEMO) { await sleep(1200); return demoClaude(prompt); }
  const k = cKey(); if (!k) throw new Error('Clé Claude manquante : renseignez-la dans Paramètres › Claude.');
  let r;
  try { r = await fetch('https://api.anthropic.com/v1/messages', { method: 'POST', headers: { 'x-api-key': k, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true', 'content-type': 'application/json' }, body: JSON.stringify({ model: CFG.claudeModel || 'claude-sonnet-5-5', max_tokens: maxTokens || 4000, system, messages: [{ role: 'user', content: prompt }] }) }); }
  catch (e) { throw new Error('Claude ne répond pas (connexion internet ?).'); }
  if (r.status === 401) throw new Error('Clé Claude refusée : vérifiez-la dans Paramètres › Claude.');
  if (r.status === 429) throw new Error('Limite d’utilisation de Claude atteinte : réessayez dans une minute.');
  if (r.status === 529 || r.status >= 500) throw new Error('Claude est momentanément surchargé : réessayez dans un instant.');
  if (!r.ok) { let m = ''; try { m = (await r.json()).error.message; } catch (_) { } throw new Error('Erreur Claude : ' + (m || r.status)); }
  const j = await r.json(); return (j.content || []).filter(b => b.type === 'text').map(b => b.text).join('').trim();
};
function demoClaude(p) {
  if (/dossierId/.test(p)) { const d = S.data.dossiers[0]; return JSON.stringify({ dossierId: d.id, confiance: 80, raison: 'Le nom de la cliente et l’adversaire apparaissent dans le mail.' }); }
  return 'OBJET : Votre dossier – point sur la procédure\n\nMadame,\n\nJe fais suite à notre dernier échange et vous informe que l’audience devant le bureau de conciliation et d’orientation du conseil de prud’hommes de Paris est fixée au [date à vérifier].\n\nAfin de préparer au mieux cette audience, je vous remercie de bien vouloir me transmettre, dans les meilleurs délais :\n- vos trois derniers bulletins de paie ;\n- tout échange écrit avec votre employeur relatif aux faits reprochés ;\n- les coordonnées des personnes susceptibles de témoigner.\n\nJe reste à votre disposition pour en échanger.\n\nJe vous prie de croire, Madame, à l’assurance de mes sentiments dévoués.\n\n(Texte de démonstration — en usage réel, il est rédigé par Claude à partir du dossier.)';
}

/* ---------------- brouillon Outlook ---------------- */
Store.outlookDraft = async function ({ subject, body, to }) {
  if (DEMO) { await sleep(400); return { webLink: '' }; }
  return g('/me/messages', { method: 'POST', body: { subject, body: { contentType: 'Text', content: body }, toRecipients: (to || []).filter(x => x.address).map(x => ({ emailAddress: { address: x.address, name: x.name || x.address } })) } });
};

/* ---------------- modèles Word (.docx) ---------------- */
let modelesRef = null;
Store.modeles = {
  conf() { const r = Store.reglage('modeles'); return r && r.valeur && r.valeur.path ? r.valeur : { drive: 'site', path: CFG.modelesPath || (CFG.rootPath + '/_Modèles') }; },
  path: () => Store.modeles.conf().path,
  lieu: () => Store.modeles.conf().drive === 'me' ? 'votre OneDrive' : 'le SharePoint du cabinet',
  async set(c) { modelesRef = null; await Store.setReglage('modeles', c && c.path ? c : null); },
  async folder() { if (DEMO) return { id: 'modeles', driveId: '' }; const c = Store.modeles.conf(), k = c.drive + '|' + c.path; if (!modelesRef || modelesRef.k !== k) { const dv = c.drive === 'me' ? await myDriveId() : site.driveId; modelesRef = { id: await ensurePath(dv, c.path), driveId: dv, k }; } return modelesRef; },
  async list() {
    if (DEMO) { const own = demoFiles.filter(x => x.ref === 'modeles'); return [{ id: 'demo-modele', name: 'Courrier MontJoie – papier à en-tête.docx', size: 14000, date: today() + 'T09:00:00Z', demo: true }, ...own]; }
    return (await Store.children(await Store.modeles.folder())).filter(x => !x.isFolder && /\.docx$/i.test(x.name));
  },
  async blob(item) {
    if (DEMO || item.demo) {
      if (!window.DEMO_DOCX_B64) { try { await loadScript('modeles/exemple-docx.js'); } catch (_) { } }
      if (window.DEMO_DOCX_B64) { const bin = atob(window.DEMO_DOCX_B64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return new Blob([u]); }
      const r = await fetch('modeles/exemple-papier-en-tete.docx'); if (!r.ok) throw new Error('Modèle d’exemple introuvable.'); return r.blob();
    }
    const it = await g(`/drives/${item.driveId || site.driveId}/items/${item.id}?select=id,@microsoft.graph.downloadUrl`);
    const r = await fetch(it['@microsoft.graph.downloadUrl']); if (!r.ok) throw new Error('Téléchargement du modèle impossible.'); return r.blob();
  }
};

/* zip minimal (lecture + écriture « stored ») pour remplir un .docx sans bibliothèque externe */
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
async function inflateRaw(u8) { const ds = new DecompressionStream('deflate-raw'); const s = new Blob([u8]).stream().pipeThrough(ds); return new Uint8Array(await new Response(s).arrayBuffer()); }
async function unzip(buf) {
  const u8 = new Uint8Array(buf), dv = new DataView(buf); let e = u8.length - 22; while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--; if (e < 0) throw new Error('Fichier Word illisible (.docx attendu).');
  const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const out = []; const td = new TextDecoder();
  for (let i = 0; i < n; i++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
    const name = td.decode(u8.subarray(p + 46, p + 46 + nl)); p += 46 + nl + xl + cl;
    const ds = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true); const raw = u8.subarray(ds, ds + csize);
    out.push({ name, data: method === 8 ? await inflateRaw(raw) : method === 0 ? raw.slice() : (() => { throw new Error('Compression non gérée dans le modèle.'); })() });
  }
  return out;
}
function zip(files) {
  const te = new TextEncoder(), parts = [], cen = []; let off = 0;
  for (const f of files) {
    const nm = te.encode(f.name), d = f.data, c = crc32(d), h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true); h.setUint32(14, c, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, nm.length, true);
    parts.push(h, nm, d);
    const ch = new DataView(new ArrayBuffer(46)); ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint32(16, c, true); ch.setUint32(20, d.length, true); ch.setUint32(24, d.length, true); ch.setUint16(28, nm.length, true); ch.setUint32(42, off, true);
    cen.push(ch, nm); off += 30 + nm.length + d.length;
  }
  const cs = cen.reduce((s, x) => s + (x.byteLength || x.length), 0), end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true); end.setUint32(12, cs, true); end.setUint32(16, off, true);
  return new Blob([...parts, ...cen, end], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', XMLNS = 'http://www.w3.org/XML/1998/namespace';
function setRunText(doc, p, text) { const ts = [...p.getElementsByTagNameNS(W, 't')]; if (!ts.length) { const r = doc.createElementNS(W, 'w:r'), t = doc.createElementNS(W, 'w:t'); r.appendChild(t); p.appendChild(r); ts.push(t); } ts[0].textContent = text; ts[0].setAttributeNS(XMLNS, 'xml:space', 'preserve'); ts.slice(1).forEach(t => { t.textContent = ''; }); }
function newPara(doc, text, opts) {
  const p = doc.createElementNS(W, 'w:p');
  if (opts && (opts.align || opts.space != null)) { const pPr = doc.createElementNS(W, 'w:pPr'); if (opts.space != null) { const sp = doc.createElementNS(W, 'w:spacing'); sp.setAttributeNS(W, 'w:after', String(opts.space)); pPr.appendChild(sp); } if (opts.align) { const jc = doc.createElementNS(W, 'w:jc'); jc.setAttributeNS(W, 'w:val', opts.align); pPr.appendChild(jc); } p.appendChild(pPr); }
  const r = doc.createElementNS(W, 'w:r');
  if (opts && opts.bold) { const rPr = doc.createElementNS(W, 'w:rPr'); rPr.appendChild(doc.createElementNS(W, 'w:b')); r.appendChild(rPr); }
  const t = doc.createElementNS(W, 'w:t'); t.setAttributeNS(XMLNS, 'xml:space', 'preserve'); t.textContent = text; r.appendChild(t); p.appendChild(r); return p;
}
function fillPart(xml, vals, corps, isBody) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml'); let found = false;
  for (const p of [...doc.getElementsByTagNameNS(W, 'p')]) {
    const full = [...p.getElementsByTagNameNS(W, 't')].map(t => t.textContent).join('');
    if (!/\{[a-z_]+\}/.test(full)) continue; found = true;
    if (full.trim() === '{corps}') { for (const line of corps) { const q = p.cloneNode(true); setRunText(doc, q, line); p.parentNode.insertBefore(q, p); } p.parentNode.removeChild(p); continue; }
    setRunText(doc, p, full.replace(/\{([a-z_]+)\}/g, (m, k) => k === 'corps' ? corps.join(' ') : (k in vals ? vals[k] : m)));
  }
  if (isBody && !found) {
    const body = doc.getElementsByTagNameNS(W, 'body')[0], sect = [...body.childNodes].filter(n => n.localName === 'sectPr').pop() || null;
    const add = (t, o) => body.insertBefore(newPara(doc, t, o), sect);
    add('');
    for (const l of String(vals.destinataire_bloc || '').split('\n').filter(Boolean)) add(l, { align: 'right', space: 0 });
    add(''); add(`${vals.ville || 'Paris'}, le ${vals.date}`, { align: 'right' });
    if (vals.reference_bloc) add(vals.reference_bloc, { space: 0 });
    if (vals.objet) add('Objet : ' + vals.objet, { bold: true });
    add('');
    for (const line of corps) add(line, { align: 'both' });
    add(''); add(vals.avocat || '', { align: 'right' });
  }
  return new XMLSerializer().serializeToString(doc);
}
Store.makeDocx = async function (templateBlob, vals, corpsText) {
  const files = await unzip(await templateBlob.arrayBuffer()); const td = new TextDecoder(), te = new TextEncoder();
  const corps = String(corpsText || '').replace(/\r/g, '').split('\n');
  for (const f of files) {
    const isBody = f.name === 'word/document.xml';
    if (isBody || /^word\/(header|footer)\d*\.xml$/.test(f.name)) f.data = te.encode(fillPart(td.decode(f.data), vals, corps, isBody));
  }
  return zip(files);
};

function mapMsg(m) {
  const fa = (m.from && m.from.emailAddress) || {};
  return { id: m.id, subject: m.subject || '(sans objet)', from: { name: fa.name || '', address: String(fa.address || '').toLowerCase() }, to: (m.toRecipients || []).map(r => ({ name: r.emailAddress.name || '', address: String(r.emailAddress.address || '').toLowerCase() })), date: m.receivedDateTime || m.sentDateTime, preview: m.bodyPreview || '', hasAttachments: !!m.hasAttachments, msgId: m.internetMessageId || m.id, webLink: m.webLink };
}

/* Choix du sous-dossier où ranger un mail (application et panneau Outlook).
   host : élément où afficher ; d : dossier ; onChange(ref|null) : null = emplacement par défaut */
function destPicker(host, d, onChange, o) {
  o = o || {}; const key = (o.key || 'cab-dest-') + d.id;
  let stack = []; try { stack = JSON.parse(localStorage.getItem(key) || '[]') || []; } catch (_) { }
  let items = null, err = null, root = null, creating = false, busy = false;
  const cur = () => stack.length ? stack[stack.length - 1] : root;
  const emit = () => { try { localStorage.setItem(key, JSON.stringify(stack)); } catch (_) { } onChange(stack.length ? stack[stack.length - 1] : null); };
  const draw = () => {
    const path = [(d.folder && d.folder.nom) || 'Dossier principal', ...stack.map(x => x.name)];
    host.innerHTML = `<div class="dp"><div class="dp-path">📂 ${path.map(esc).join(' › ')}</div>
      <div class="dp-acts">${stack.length ? '<button type="button" class="xs" data-dp="up">← Remonter</button>' : ''}${creating ? '' : '<button type="button" class="xs" data-dp="new">+ Nouveau sous-dossier</button>'}</div>
      ${creating ? `<div class="dp-new" style="display:flex;gap:6px;margin-bottom:6px"><input type="text" class="dp-nom" placeholder="Nom du sous-dossier" style="flex:1;min-width:0" autocomplete="off"${busy ? ' disabled' : ''}><button type="button" class="xs pri" data-dp="ok"${busy ? ' disabled' : ''}>${busy ? '…' : 'Créer'}</button><button type="button" class="xs" data-dp="cancel">Annuler</button></div>` : ''}
      <div class="dp-list">${err ? `<div class="sm" style="color:var(--red)">${esc(err)}</div>` : items === null ? '<div class="sm muted"><span class="spin"></span> Lecture des sous-dossiers…</div>' : items.length ? items.map((x, i) => `<button type="button" class="dp-it" data-dp="in" data-i="${i}">📁 ${esc(x.name)} <span class="muted">›</span></button>`).join('') : '<div class="sm muted">Aucun sous-dossier ici.</div>'}</div>
      <div class="sm muted" style="margin-top:4px">${!stack.length && !o.label ? 'Par défaut : le mail dans « Correspondance », les pièces jointes dans « Pièces ». Choisissez un sous-dossier pour tout y ranger.' : `${esc(o.label || 'Le mail et ses pièces jointes seront rangés dans')} « ${esc(path[path.length - 1])} ».`}</div></div>`;
  };
  const load = async () => { items = null; err = null; draw(); try { if (!root) { const f = await Store.folder(d); root = f.imported ? { id: f.id, driveId: f.driveId, name: f.nom } : { id: f.id, driveId: f.driveId || (site && site.driveId), name: d.ref }; } items = (await Store.children(cur())).filter(x => x.isFolder && !(o.exclude && o.exclude === x.id)).sort((a, b) => a.name.localeCompare(b.name, 'fr')); } catch (e) { err = errMsg(e); } draw(); };
  host.onclick = async e => {
    const b = e.target.closest('[data-dp]'); if (!b) return; e.preventDefault();
    if (b.dataset.dp === 'in') { const x = items[+b.dataset.i]; stack.push({ id: x.id, driveId: x.driveId, name: x.name }); emit(); load(); }
    else if (b.dataset.dp === 'up') { stack.pop(); emit(); load(); }
    else if (b.dataset.dp === 'new') { creating = true; draw(); const i = host.querySelector('.dp-nom'); if (i) i.focus(); }
    else if (b.dataset.dp === 'cancel') { creating = false; busy = false; draw(); }
    else if (b.dataset.dp === 'ok') creer();
  };
  /* création sans fenêtre « prompt » (bloquée dans le panneau Outlook) */
  const creer = async () => {
    const i = host.querySelector('.dp-nom'); const n = (i && i.value || '').trim(); if (!n || busy) { if (i) i.focus(); return; }
    busy = true; draw(); const i2 = host.querySelector('.dp-nom'); if (i2) i2.value = n;
    try { const c = cur(); const x = await ensureChild(c.id, safeName(n), c.driveId); stack.push({ id: x.id, driveId: c.driveId, name: x.name }); creating = false; busy = false; emit(); load(); }
    catch (er) { busy = false; err = null; draw(); const i3 = host.querySelector('.dp-nom'); if (i3) i3.value = n; toast(errMsg(er)); }
  };
  host.onkeydown = e => { if (e.target.classList && e.target.classList.contains('dp-nom')) { if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); creer(); } else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); creating = false; draw(); } } };
  if (DEMO) { host.innerHTML = '<div class="sm muted">Choix du sous-dossier : disponible avec Microsoft 365.</div>'; onChange(null); return; }
  emit(); load();
}
window.Cab = { Store, U: { esc, pad, ymd, today, addDays, daysTo, fmtD, fmtDT, normT, nid, size, money, hm, safeUrl, emailsOf, detectDates, htmlToText, newPart, sleep }, UI: { toast, openModal, closeModal, form, field, confirmBox, errMsg, destPicker } };
})();
