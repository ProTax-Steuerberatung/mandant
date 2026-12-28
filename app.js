/* ProTax Mandant – Oberfläche, Anmeldung, Speicherung (Demo / SharePoint) */
'use strict';
const VERSION = 'ProTax Mandant v.1.5.1';
const C = window.CONFIG || {}, SC = window.SCHEMA, LG = window.LOGIC;
const LIST_NAME = 'MA_Aufnahmen', LIB_NAME = 'MA_Unterlagen';

/* ================= Helfer ================= */
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const nowIso = () => new Date().toISOString();
const fmtDT = iso => iso ? new Date(iso).toLocaleString('de-DE', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '';
const fmtT = iso => iso ? new Date(iso).toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit' }) : '';
const safeName = s => String(s || '').replace(/[\\/:*?"<>|#%{}~&]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
const statusLabel = k => (SC.STATUS.find(s => s.k === k) || (k === 'abgebrochen' ? SC.STATUS_ABGEBROCHEN : { l: k })).l;
const initials = n => String(n || '?').split(/[\s.@]+/).filter(Boolean).slice(0, 2).map(x => x[0].toUpperCase()).join('');
function toast(msg, kind = '') {
  const el = document.createElement('div'); el.className = 't ' + kind; el.textContent = msg;
  $('#toast').appendChild(el); setTimeout(() => el.remove(), kind === 'err' ? 7000 : 3500);
}
const I = {
  back: '<svg class="icon" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><path d="M10 3 5 8l5 5"/></svg>',
  mail: '<svg class="icon" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><rect x="2" y="3.5" width="12" height="9" rx="1.5"/><path d="m2.5 4.5 5.5 4 5.5-4"/></svg>',
  print: '<svg class="icon" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><path d="M4 6V2h8v4M4 12H2.5V6.5h11V12H12"/><rect x="4" y="10" width="8" height="4"/></svg>',
  plus: '<svg class="icon" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.7" aria-hidden="true"><path d="M8 3v10M3 8h10"/></svg>',
  up: '<svg class="icon" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><path d="M8 11V3M5 6l3-3 3 3M3 12v1.5h10V12"/></svg>',
  file: '<svg class="icon" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true"><path d="M4 1.5h5l3 3v10H4z"/><path d="M9 1.5v3h3"/></svg>'
};

/* ================= Speicher: Demo ================= */
const Demo = {
  key: 'protax-mandant-demo-v1', mem: null, blobs: {},
  read() { try { const s = localStorage.getItem(this.key); return s ? JSON.parse(s) : null; } catch (e) { return this.mem; } },
  write(list) { this.mem = list; try { localStorage.setItem(this.key, JSON.stringify(list)); } catch (e) { } },
  async init() { if (!this.read()) this.write(demoSeed()); return true; },
  async loadAll() { return structuredClone(this.read() || []); },
  async create(rec) { const all = this.read() || []; rec.rev = 1; all.push(structuredClone(rec)); this.write(all); return rec; },
  async save(rec, force) {
    const all = this.read() || [], i = all.findIndex(r => r.id === rec.id);
    if (i >= 0 && !force && (all[i].rev || 0) !== (rec.rev || 0)) { const e = new Error('Konflikt'); e.conflict = true; throw e; }
    const next = (i >= 0 ? (all[i].rev || 0) : 0) + 1;
    const copy = structuredClone({ ...rec, rev: next });
    if (i >= 0) all[i] = copy; else all.push(copy);
    this.write(all); rec.rev = next; return rec;
  },
  async reload(rec) { return structuredClone((this.read() || []).find(r => r.id === rec.id)); },
  async deleteRec(rec) { this.write((this.read() || []).filter(r => r.id !== rec.id)); },
  async upload(rec, docKey, file) { const id = uid(); this.blobs[id] = URL.createObjectURL(file); return { id, name: file.name, size: file.size, url: '' }; },
  href(f) { return this.blobs[f.id] || f.url || ''; },
  async removeFile(f) { delete this.blobs[f.id]; return 'geloescht'; },
  async download(f) { const u = this.blobs[f.id]; if (!u) throw new Error('In der Demo ist die Datei nach dem Neuladen nicht mehr verfügbar'); return (await fetch(u)).arrayBuffer(); },
  async mailToken() { return 'demo'; },
  async createDraft() { return null; },
  async getPortalKey() { try { return JSON.parse(localStorage.getItem('protax-mandant-demo-portalkey') || 'null'); } catch (e) { return null; } },
  async putPortalKey(k) { try { localStorage.setItem('protax-mandant-demo-portalkey', JSON.stringify(k)); } catch (e) { throw new Error('Browser-Speicher nicht verfügbar'); } },
  reset() { try { localStorage.removeItem(this.key); } catch (e) { } this.mem = null; }
};

/* ================= Anmeldung (Microsoft 365) ================= */
const Auth = {
  pca: null, account: null, scopes: ['User.Read', 'Sites.ReadWrite.All', 'Sites.Manage.All'],
  redirect() { return C.redirectUri || location.href.split(/[?#]/)[0].replace(/index\.html$/, ''); },
  async init() {
    if (!window.msal) throw new Error('Anmeldebibliothek (lib/msal-browser.min.js) fehlt');
    this.pca = new msal.PublicClientApplication({
      auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenantId, redirectUri: this.redirect(), postLogoutRedirectUri: this.redirect() },
      cache: { cacheLocation: 'localStorage' }
    });
    await this.pca.initialize();
    const r = await this.pca.handleRedirectPromise();
    if (r && r.account) this.pca.setActiveAccount(r.account);
    this.account = this.pca.getActiveAccount() || this.pca.getAllAccounts()[0] || null;
    if (this.account) this.pca.setActiveAccount(this.account);
    return this.account;
  },
  /** ID-Token der Anmeldung (für den Rückkanal des Mandantenportals) */
  async idToken() {
    const exp = t => { try { return JSON.parse(atob(t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'))).exp * 1000; } catch (e) { return 0; } };
    let r = await this.pca.acquireTokenSilent({ scopes: this.scopes, account: this.account });
    if (!r.idToken || exp(r.idToken) < Date.now() + 5 * 60000) r = await this.pca.acquireTokenSilent({ scopes: this.scopes, account: this.account, forceRefresh: true });
    return r.idToken;
  },
  login() { return this.pca.loginRedirect({ scopes: this.scopes, prompt: 'select_account' }); },
  logout() { return this.pca.logoutRedirect({ account: this.account }); },
  async token(scopes) {
    const sc = scopes || this.scopes;
    try { return (await this.pca.acquireTokenSilent({ scopes: sc, account: this.account })).accessToken; }
    catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) {
        if (scopes) return (await this.pca.acquireTokenPopup({ scopes: sc, account: this.account })).accessToken;
        await this.pca.acquireTokenRedirect({ scopes: sc });
      }
      throw e;
    }
  }
};

/* ================= Speicher: SharePoint (Microsoft Graph) ================= */
const SP = {
  siteId: null, listId: null, libId: null, driveId: null, webUrl: '',
  async g(path, opt = {}) {
    const url = path.startsWith('http') ? path : 'https://graph.microsoft.com/v1.0' + path;
    const headers = { Authorization: 'Bearer ' + (opt.token || await Auth.token()), ...(opt.headers || {}) };
    let body = opt.body;
    if (opt.json !== undefined) { headers['Content-Type'] = 'application/json'; body = JSON.stringify(opt.json); }
    const r = await fetch(url, { method: opt.method || 'GET', headers, body });
    if (!r.ok) {
      let m = 'HTTP ' + r.status;
      try { const j = await r.json(); m = (j.error && j.error.message) || m; } catch (e) { }
      const err = new Error(m); err.status = r.status; throw err;
    }
    return r.status === 204 ? null : r.json();
  },
  async lists() { return (await this.g(`/sites/${this.siteId}/lists?$select=id,displayName&$top=999`)).value; },
  async init() {
    const sp = C.sharepoint || {};
    const site = await this.g(`/sites/${sp.hostname}:${sp.sitePath}?$select=id,webUrl`);
    this.siteId = site.id; this.webUrl = site.webUrl;
    const ls = await this.lists();
    const a = ls.find(l => l.displayName === LIST_NAME), b = ls.find(l => l.displayName === LIB_NAME);
    if (!a || !b) return false;
    this.listId = a.id; this.libId = b.id;
    this.driveId = (await this.g(`/sites/${this.siteId}/lists/${b.id}/drive?$select=id`)).id;
    return true;
  },
  async setup() {
    const ls = await this.lists();
    if (!ls.find(l => l.displayName === LIST_NAME)) {
      await this.g(`/sites/${this.siteId}/lists`, {
        method: 'POST', json: {
          displayName: LIST_NAME, list: { template: 'genericList' }, columns: [
            { name: 'Typ', text: {} }, { name: 'Status', text: {} }, { name: 'Vollstaendigkeit', number: {} },
            { name: 'DatevNr', text: {} }, { name: 'Rev', number: {} },
            { name: 'Daten', text: { allowMultipleLines: true, linesForEditing: 6, textType: 'plain' } }]
        }
      });
    }
    if (!ls.find(l => l.displayName === LIB_NAME)) {
      await this.g(`/sites/${this.siteId}/lists`, { method: 'POST', json: { displayName: LIB_NAME, list: { template: 'documentLibrary' } } });
    }
    return this.init();
  },
  base() { return `/sites/${this.siteId}/lists/${this.listId}/items`; },
  fromItem(it) {
    let rec; try { rec = JSON.parse(it.fields.Daten || '{}'); } catch (e) { return null; }
    if (!rec || !rec.id) return null;
    rec.spId = it.id; rec.rev = Number(it.fields.Rev) || 0; return rec;
  },
  fields(rec, rev) {
    const copy = { ...rec }; delete copy.spId; delete copy.rev;
    const json = JSON.stringify(copy);
    if (json.length > 60000) throw new Error('Datensatz zu groß für SharePoint (über 60.000 Zeichen) – bitte Notizen kürzen');
    return { Title: rec.title, Typ: rec.typ, Status: rec.status, Vollstaendigkeit: rec.pct || 0, DatevNr: rec.datevNr || '', Rev: rev, Daten: json };
  },
  async loadAll() {
    let url = `${this.base()}?expand=fields(select=Title,Typ,Status,Vollstaendigkeit,Daten,DatevNr,Rev)&$top=500`;
    const out = [];
    while (url) { const j = await this.g(url); j.value.forEach(it => { const r = this.fromItem(it); if (r) out.push(r); }); url = j['@odata.nextLink']; }
    return out;
  },
  async create(rec) { const it = await this.g(this.base(), { method: 'POST', json: { fields: this.fields(rec, 1) } }); rec.spId = it.id; rec.rev = 1; return rec; },
  async save(rec, force) {
    const cur = await this.g(`${this.base()}/${rec.spId}?expand=fields(select=Rev)`);
    const r = Number(cur.fields.Rev) || 0;
    if (!force && r !== (rec.rev || 0)) { const e = new Error('Konflikt'); e.conflict = true; throw e; }
    await this.g(`${this.base()}/${rec.spId}/fields`, { method: 'PATCH', json: this.fields(rec, r + 1) });
    rec.rev = r + 1; return rec;
  },
  async reload(rec) { return this.fromItem(await this.g(`${this.base()}/${rec.spId}?expand=fields(select=Title,Typ,Status,Vollstaendigkeit,Daten,DatevNr,Rev)`)); },
  /** Aufnahme samt Unterlagen-Ordner löschen (SharePoint-Papierkorb). Nur mit Löschrecht (Besitzer). */
  async deleteRec(rec) {
    const deny = e => { if (e.status === 403 || e.status === 401) { const x = new Error('Endgültig löschen dürfen nur Besitzer der Website (Kanzleileitung).'); x.status = 403; throw x; } throw e; };
    if (rec.folder) {
      try { await this.g(`/drives/${this.driveId}/root:/${rec.folder.split('/').map(encodeURIComponent).join('/')}`, { method: 'DELETE' }); }
      catch (e) { if (e.status !== 404) deny(e); }
    }
    try { await this.g(`${this.base()}/${rec.spId}`, { method: 'DELETE' }); }
    catch (e) { if (e.status !== 404) deny(e); }
  },
  async upload(rec, docKey, file) {
    const path = [...String(rec.folder).split('/'), `${docKey}_${safeName(file.name) || 'datei'}`].map(encodeURIComponent).join('/');
    const it = await this.g(`/drives/${this.driveId}/root:/${path}:/content?@microsoft.graph.conflictBehavior=rename`, { method: 'PUT', body: file, headers: { 'Content-Type': file.type || 'application/octet-stream' } });
    return { id: it.id, name: it.name, size: it.size, url: it.webUrl };
  },
  href(f) { return f.url || ''; },
  async download(f) {
    const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${this.driveId}/items/${f.id}/content`, { headers: { Authorization: 'Bearer ' + await Auth.token() } });
    if (!r.ok) throw new Error('Datei nicht abrufbar (HTTP ' + r.status + ')');
    return r.arrayBuffer();
  },
  /** Datei löschen (landet im SharePoint-Papierkorb). Ohne Löschrecht: als ENTFERNT umbenennen. */
  async removeFile(f) {
    if (!f.id) return 'geloescht';
    try { await this.g(`/drives/${this.driveId}/items/${f.id}`, { method: 'DELETE' }); return 'geloescht'; }
    catch (e) {
      if (e.status === 404) return 'geloescht';
      if (e.status !== 403 && e.status !== 401) throw e;
      await this.g(`/drives/${this.driveId}/items/${f.id}`, { method: 'PATCH', json: { name: 'ENTFERNT_' + f.name } });
      return 'markiert';
    }
  },
  MAIL: ['Mail.ReadWrite'],
  async mailToken() {
    try { return await Auth.token(this.MAIL); }
    catch (e) { const err = new Error('Keine Berechtigung für Outlook-Entwürfe. In Entra bei der App „Mandant ProTax“ die Berechtigung Mail.ReadWrite hinzufügen und die Administratorzustimmung erteilen.'); err.cause = e; throw err; }
  },
  async createDraft(token, m) {
    const msg = await this.g('/me/messages', { method: 'POST', token, json: {
      subject: m.subject, body: { contentType: 'HTML', content: m.html },
      toRecipients: m.to ? [{ emailAddress: { address: m.to } }] : [],
      ...(m.pdfB64 ? { attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: m.fileName, contentType: 'application/pdf', contentBytes: m.pdfB64 }] } : {})
    } });
    return msg.webLink;
  },
  KEYPATH: '_System/portal-schluessel.json',
  async getPortalKey() {
    let it;
    try { it = await this.g(`/drives/${this.driveId}/root:/${this.KEYPATH}?select=id,name`); }
    catch (e) { if (e.status === 404) return null; throw e; }
    const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${this.driveId}/items/${it.id}/content`, { headers: { Authorization: 'Bearer ' + await Auth.token() } });
    if (!r.ok) throw new Error('Schlüsseldatei nicht lesbar (HTTP ' + r.status + ')');
    return r.json();
  },
  async putPortalKey(obj) {
    await this.g(`/drives/${this.driveId}/root:/${this.KEYPATH}:/content?@microsoft.graph.conflictBehavior=fail`, { method: 'PUT', body: JSON.stringify(obj), headers: { 'Content-Type': 'application/json' } });
  }
};

/* ================= Zustand ================= */
const S = {
  store: null, user: null, recs: [], signs: [], sfilter: 'offen', sq: '', view: 'boot', id: null, sec: null, filter: 'aktiv', q: '',
  saveTimer: null, saving: false, saveAgain: false, saveState: '', conflict: false, error: ''
};
const cur = () => S.recs.find(r => r.id === S.id);

/* ================= Start ================= */
(async function start() {
  bindEvents();
  try {
    if (C.demo) {
      S.store = Demo; S.user = { name: 'Demo-Benutzer', email: 'demo@protax.de' };
      await Demo.init();
    } else {
      if (!C.tenantId || !C.clientId) { S.view = 'error'; S.error = 'config.js ist noch nicht ausgefüllt (tenantId / clientId) oder demo steht noch auf true.'; return render(); }
      const acc = await Auth.init();
      if (!acc) { S.view = 'login'; return render(); }
      S.user = { name: acc.name || acc.username, email: acc.username };
      S.store = SP;
      S.view = 'boot'; render();
      const ok = await SP.init();
      if (!ok) { S.view = 'setup'; return render(); }
    }
    await loadAll();
    route();
  } catch (e) {
    console.error(e);
    S.view = 'error';
    S.error = e.status === 403 || e.status === 401 ? 'Keine Berechtigung für die SharePoint-Website. Bitte prüfen, ob Sie Mitglied der Website „Mandant“ sind.' : e.status === 404 ? 'SharePoint-Website nicht gefunden – Adresse in config.js prüfen.' : (e.message || String(e));
    render();
  }
})();

async function loadAll() {
  const all = await S.store.loadAll();
  S.signs = all.filter(r => r.kind === 'sign');
  S.recs = all.filter(r => r.kind !== 'sign');
  S.recs.forEach(r => { r.pct = LG.evaluate(r).pct; });
  syncPortal(); cleanupSigns();
}
function syncPortal() {
  if (!window.PORTAL) return;
  PORTAL.sync().then(ch => { if (ch && (S.view === 'liste' || (S.view === 'detail' && !S.saveTimer && !S.saving))) render(); }).catch(e => console.warn(e));
}
const PREVIEW = !!window.__PREVIEW;
function route() {
  const h = PREVIEW ? (S.hash || '') : location.hash;
  const m = h.match(/^#\/a\/([^/]+)(?:\/(\w+))?/);
  if (m && S.recs.find(r => r.id === m[1])) { S.view = 'detail'; S.id = m[1]; S.sec = m[2] || S.sec; }
  else if (/^#\/u\b/.test(h)) { S.view = 'signs'; S.id = null; }
  else { S.view = 'liste'; S.id = null; }
  render();
}
function go(hash) { if (PREVIEW) { S.hash = hash; route(); window.scrollTo(0, 0); return; } if (location.hash === hash) route(); else location.hash = hash; }
window.addEventListener('hashchange', () => { if (S.store) route(); });
window.addEventListener('beforeunload', e => { if (S.saveTimer || S.saving) { e.preventDefault(); e.returnValue = ''; } });

/* ================= Rahmen ================= */
const IC = {
  liste: '<path d="M8 6h12M8 12h12M8 18h12"/><circle cx="4" cy="6" r="1"/><circle cx="4" cy="12" r="1"/><circle cx="4" cy="18" r="1"/>',
  mandant: '<rect x="3" y="5.5" width="18" height="13" rx="2"/><path d="m3.5 7 8.5 6 8.5-6"/>',
  pruef: '<path d="M9 4h6l1 2h3v14H5V6h3z"/><path d="m9 13 2 2 4-4"/>',
  check: '<circle cx="12" cy="12" r="8.5"/><path d="m8.5 12.5 2.3 2.3 4.7-5"/>',
  datev: '<ellipse cx="12" cy="6" rx="7" ry="2.5"/><path d="M5 6v12c0 1.4 3.1 2.5 7 2.5s7-1.1 7-2.5V6M5 12c0 1.4 3.1 2.5 7 2.5s7-1.1 7-2.5"/>',
  archiv: '<rect x="3.5" y="4.5" width="17" height="4" rx="1"/><path d="M5 8.5v10a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-10M10 12.5h4"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  refresh: '<path d="M19 12a7 7 0 1 1-2.05-4.95"/><path d="M19 5v4h-4"/>',
  logout: '<path d="M14 5h4a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2h-4"/><path d="M10 16l-4-4 4-4M6 12h9"/>',
  user: '<circle cx="12" cy="8.5" r="3.5"/><path d="M5 19.5c.9-3.4 3.7-5.5 7-5.5s6.1 2.1 7 5.5"/>',
  lock: '<rect x="5" y="11" width="14" height="9" rx="2"/><path d="M8 11V8a4 4 0 0 1 8 0v3"/>',
  sign: '<path d="M14.5 4.5l5 5L9 20H4v-5z"/><path d="M3 22h18"/>'
};
const ico = k => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${IC[k]}</svg>`;
const NAV = [['aktiv', 'In Arbeit', 'liste'], ['mandant', 'Beim Mandanten', 'mandant'], ['eingereicht', 'Zur Prüfung', 'pruef'], ['geprueft', 'Geprüft', 'check'], ['angelegt', 'In DATEV angelegt', 'datev'], ['abgebrochen', 'Abgebrochen', 'archiv'], ['alle', 'Alle Aufnahmen', 'liste']];
const navLabel = k => (NAV.find(n => n[0] === k) || [0, 'Aufnahmen'])[1];
function sideHtml() {
  const n = k => S.recs.filter(r => k === 'aktiv' ? AKTIV.includes(r.status) : k === 'alle' ? true : r.status === k).length;
  const cur = S.view === 'liste' ? S.filter : null;
  return `<div class="user"><div class="avatar">${esc(initials(S.user.name))}</div><div><div class="n">${esc(S.user.name)}</div><div class="r">Mandantenaufnahme</div></div></div>
    <button class="nav nav-new" data-act="new">${ico('plus')}<span>Neue Aufnahme</span></button>
    <div class="side-t">Aufnahmen</div>
    ${NAV.map(([k, l, i]) => { const c = n(k); return `<button class="nav ${cur === k ? 'on' : ''}" data-filter="${k}" ${cur === k ? 'aria-current="page"' : ''}>${ico(i)}<span>${l}</span>${c ? `<span class="cnt ${k === 'eingereicht' ? 'hot' : ''}">${c}</span>` : ''}</button>`; }).join('')}
    <div class="side-t">Dokumente</div>
    ${(() => { const on = S.view === 'signs', c = S.signs.filter(r => r.status !== 'erledigt').length; return `<button class="nav nav-sign ${on ? 'on' : ''}" data-act="signs" ${on ? 'aria-current="page"' : ''}>${ico('sign')}<span>Unterschriften</span>${c ? `<span class="cnt">${c}</span>` : ''}</button>`; })()}
    <div class="ver">${esc(VERSION)}</div>`;
}
function shell(inner, crumb) {
  const K = C.kanzlei || {};
  document.body.classList.toggle('login-mode', !S.user || !['liste', 'detail', 'signs'].includes(S.view));
  const who = S.user ? `${C.demo ? '<span class="badge b-warn">Demo</span><button class="btn sm" data-act="demo-reset">Demo zurücksetzen</button>' : ''}
    <button class="iconbtn" data-act="refresh" title="Daten neu laden" aria-label="Daten neu laden">${ico('refresh')}</button>
    ${C.demo ? '' : `<button class="iconbtn" data-act="logout" title="Abmelden" aria-label="Abmelden">${ico('logout')}</button>`}` : '';
  const side = S.user && ['liste', 'detail', 'signs'].includes(S.view);
  return `<header class="topbar"><a class="brand" href="#/" data-act="home" aria-label="Startseite"><span class="logo"><img src="${esc(C.logoHell || 'icons/logo.png')}" alt="${esc(K.name || 'ProTax Steuerberatung')}"></span></a><div class="who">${who}</div></header>
  <div class="shell">${side ? `<nav class="side" aria-label="Hauptnavigation">${sideHtml()}</nav>` : ''}
  <main>${crumb !== undefined ? `<div class="crumb">${esc(K.name || 'ProTax')}<i></i>${esc(crumb)}</div>` : ''}${inner}</main></div>`;
}
function loginCard(title, sub, body) {
  return `<div class="login"><div class="login-ico">${ico('user')}</div><h1>${title}</h1><p class="login-sub">${sub}</p>${body}<p class="login-ver">${esc(VERSION)}</p></div>`;
}

function render() {
  const app = $('#app');
  const v = S.view, K = C.kanzlei || {};
  if (v === 'boot') app.innerHTML = shell('<div class="login"><div class="empty">Verbinde mit SharePoint …</div></div>');
  else if (v === 'login') {
    const ms = '<svg viewBox="0 0 21 21" aria-hidden="true"><rect x="1" y="1" width="9" height="9" fill="#f25022"/><rect x="11" y="1" width="9" height="9" fill="#7fba00"/><rect x="1" y="11" width="9" height="9" fill="#00a4ef"/><rect x="11" y="11" width="9" height="9" fill="#ffb900"/></svg>';
    const feat = [['liste', 'Neue Mandanten im Erstgespräch erfassen'], ['mandant', 'Fehlende Angaben beim Mandanten anfordern'], ['check', 'Prüfen, Stammblatt drucken, nach DATEV übergeben']];
    app.innerHTML = shell(loginCard('Willkommen bei Mandant', `Aufnahme neuer Mandanten für ${esc(K.name || 'die Kanzlei')}`,
      `<ul class="login-feat">${feat.map(([i, t]) => `<li>${ico(i)}<span>${t}</span></li>`).join('')}</ul>
      <button class="btn primary login-btn" data-act="login">${ms}<span>Mit Microsoft anmelden</span></button>
      <p class="login-note">${ico('lock')}Anmeldung mit dem Kanzlei-Konto. Die Daten bleiben im Microsoft 365 der Kanzlei.</p>`));
  }
  else if (v === 'setup') app.innerHTML = shell(loginCard('Einrichtung nicht abgeschlossen', `In der SharePoint-Website fehlen die Liste „${LIST_NAME}“ und/oder die Bibliothek „${LIB_NAME}“. Sie werden jetzt einmalig angelegt.`,
      '<button class="btn primary login-btn" data-act="setup">Listen jetzt anlegen</button>'));
  else if (v === 'error') app.innerHTML = shell(loginCard('Hinweis', esc(S.error), '<button class="btn login-btn" data-act="reload">Neu laden</button>'));
  else if (v === 'liste') app.innerHTML = shell(viewListe(), navLabel(S.filter));
  else if (v === 'signs') app.innerHTML = shell(viewSigns(), 'Unterschriften');
  else if (v === 'detail') { app.innerHTML = shell(viewDetail(), (cur() || {}).title || ''); afterDetail(); }
}

/* ================= Liste ================= */
const AKTIV = ['entwurf', 'mandant', 'eingereicht', 'geprueft'];
function viewListe() {
  const q = S.q.trim().toLowerCase();
  const list = S.recs.filter(r => (S.filter === 'aktiv' ? AKTIV.includes(r.status) : S.filter === 'alle' ? true : r.status === S.filter))
    .filter(r => !q || (r.title + ' ' + (r.data.email || '') + ' ' + (r.datevNr || '')).toLowerCase().includes(q))
    .sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''));
  const rows = list.map(r => {
    const ev = LG.evaluate(r);
    return `<tr>
      <td><button class="name" data-open-rec="${r.id}">${esc(r.title)}</button><div class="sm muted">${esc(SC.TYPES[r.typ].label)}${r.datevNr ? ' · DATEV ' + esc(r.datevNr) : ''}</div></td>
      <td><span class="badge st-${r.status}">${esc(statusLabel(r.status))}</span></td>
      <td><span class="bar"><span style="width:${ev.pct}%"></span></span><span class="sm">${ev.pct} %</span></td>
      <td class="sm">${ev.openList.length ? `<span class="badge st-mandant">${ev.openList.length} offen</span>` : '<span class="muted">–</span>'}</td>
      <td class="sm">${esc(r.createdBy || '')}<div class="muted">${fmtDT(r.createdAt).slice(0, 10)}</div></td>
      <td class="sm muted">${fmtDT(r.updatedAt)}</td>
      <td>${r.status === 'abgebrochen' ? `<button class="iconbtn rowdel" data-delrec="${r.id}" title="Endgültig löschen" aria-label="${esc(r.title)} endgültig löschen"><svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.7 8.5h5.6l.7-8.5M7 7v4M9 7v4"/></svg></button>` : ''}</td></tr>`;
  }).join('');
  return `<div class="card">
    <div class="card-h"><div><div class="card-t">${esc(navLabel(S.filter))} <span class="muted" style="font-weight:400">(${list.length})</span></div><div class="sm muted">Erfassung im Erstgespräch, Nachforderung beim Mandanten, Prüfung und Übergabe an DATEV</div></div>
      <div class="row"><label class="sr" for="q">Suche</label><input id="q" class="inp search" type="search" placeholder="Name, E-Mail, DATEV-Nr. …" value="${esc(S.q)}">
      <button class="btn primary" data-act="new">${I.plus}Neue Aufnahme</button></div></div>
    ${list.length ? `<div class="tblwrap"><table class="tbl"><thead><tr><th>Mandant</th><th>Status</th><th>Vollständigkeit</th><th>Beim Mandanten</th><th>Erfasst</th><th>Geändert</th><th><span class="sr">Aktionen</span></th></tr></thead><tbody>${rows}</tbody></table></div>`
      : `<div class="empty">${S.recs.length ? 'Keine Aufnahmen in dieser Ansicht.' : 'Noch keine Aufnahmen. Legen Sie die erste über „Neue Aufnahme“ an.'}</div>`}
  </div>`;
}

/* ================= Neue Aufnahme ================= */
function dlgNew() {
  openDlg(`<form method="dialog" id="fnew">
    <div class="dlg-h">Neue Mandantenaufnahme</div>
    <div class="dlg-b">
      <div class="f"><span class="lbl">Mandantentyp</span><div class="typcards">${Object.entries(SC.TYPES).map(([k, t], i) => `<label class="typcard"><input type="radio" name="typ" value="${k}" ${i === 0 ? 'checked' : ''}>${esc(t.label)}</label>`).join('')}</div></div>
      <div class="grid" id="newperson">
        <div class="f"><label for="n-anrede">Anrede</label><select id="n-anrede"><option value="">–</option>${['Herr', 'Frau', 'ohne Anrede'].map(o => `<option>${o}</option>`).join('')}</select></div><div></div>
        <div class="f"><label for="n-vor">Vorname</label><input id="n-vor"></div>
        <div class="f"><label for="n-nach">Nachname<span class="req">*</span></label><input id="n-nach"></div>
      </div>
      <div class="f" id="newfirma" hidden><label for="n-firma">Firma<span class="req">*</span></label><input id="n-firma" placeholder="z. B. Muster GmbH"></div>
      <div class="f"><label for="n-mail">E-Mail</label><input id="n-mail" type="email" placeholder="für Rückfragen und Nachforderungen"></div>
    </div>
    <div class="dlg-f"><button type="button" class="btn" data-close>Abbrechen</button><button class="btn primary" value="ok" id="newok">Anlegen und erfassen</button></div></form>`);
  const sync = () => { const g = document.querySelector('input[name=typ]:checked').value === 'gmbh'; $('#newperson').hidden = g; $('#newfirma').hidden = !g; };
  document.querySelectorAll('input[name=typ]').forEach(x => x.addEventListener('change', sync));
  $('#newok').addEventListener('click', async e => {
    e.preventDefault();
    const typ = document.querySelector('input[name=typ]:checked').value;
    const data = {};
    if (typ === 'gmbh') { data.firma = $('#n-firma').value.trim(); if (!data.firma) return $('#n-firma').focus(); }
    else { data.anrede = $('#n-anrede').value; data.vorname = $('#n-vor').value.trim(); data.nachname = $('#n-nach').value.trim(); if (!data.nachname) return $('#n-nach').focus(); }
    const mail = $('#n-mail').value.trim(); if (mail) data.email = mail;
    closeDlg();
    await createRec(typ, data);
  });
}
async function createRec(typ, data) {
  const at = nowIso();
  const rec = { id: uid(), typ, status: 'entwurf', data, open: {}, docs: {}, history: [{ at, by: S.user.name, t: 'Aufnahme angelegt' }], createdAt: at, createdBy: S.user.name, updatedAt: at, updatedBy: S.user.name };
  rec.title = LG.computeTitle(rec);
  rec.folder = `${at.slice(0, 10)} ${safeName(rec.title)} ${rec.id.slice(-4)}`;
  rec.pct = LG.evaluate(rec).pct;
  try { await S.store.create(rec); S.recs.push(rec); S.sec = null; go('#/a/' + rec.id); toast('Aufnahme angelegt', 'ok'); }
  catch (e) { toast('Anlegen fehlgeschlagen: ' + e.message, 'err'); }
}

/* ================= Detail ================= */
function sectionList(rec) { return LG.sectionsFor(rec.typ); }
function viewDetail() {
  const rec = cur(); if (!rec) return '<div class="empty">Nicht gefunden.</div>';
  const secs = sectionList(rec);
  if (!secs.find(s => s.k === S.sec)) S.sec = secs[0].k;
  const idx = SC.STATUS.findIndex(s => s.k === rec.status);
  return `<div class="card head">
    <div class="head-row">
      <div style="min-width:0">
        <button class="btn link sm" data-act="home">${I.back}Alle Aufnahmen</button>
        <h1 id="rtitle">${esc(rec.title)}</h1>
        <div class="sm muted">Erfasst von ${esc(rec.createdBy || '')} am ${fmtDT(rec.createdAt)}${rec.datevNr ? ` · DATEV-Mandantennummer <b>${esc(rec.datevNr)}</b>` : ''} · <span id="saveinfo" class="saveinfo">${saveText()}</span></div>
      </div>
      <div class="actions">
        <label class="sr" for="typsel">Mandantentyp</label>
        <select id="typsel" class="typsel" data-act-change="typ">${Object.entries(SC.TYPES).map(([k, t]) => `<option value="${k}" ${k === rec.typ ? 'selected' : ''}>${esc(t.label)}</option>`).join('')}</select>
        <button class="btn" data-act="print">${I.print}Stammblatt</button>
        <button class="btn primary" data-act="mail">${I.mail}E-Mail an Mandanten</button>
      </div>
    </div>
    ${S.conflict ? `<div class="banner err">Diese Aufnahme wurde zwischenzeitlich von jemand anderem geändert. Ihre letzten Änderungen sind noch nicht gespeichert.
      <button class="btn sm" data-act="conflict-reload">Neu laden (meine Änderungen verwerfen)</button><button class="btn sm danger" data-act="conflict-force">Meine Version speichern</button></div>` : ''}
    ${rec.status === 'abgebrochen' ? `<div class="banner err">Aufnahme abgebrochen${rec.abbruchGrund ? ': ' + esc(rec.abbruchGrund) : ''}. <span style="flex:1"></span><button class="btn sm" data-act="reactivate">Wieder aufnehmen</button><button class="btn sm danger" data-delrec="${rec.id}">Endgültig löschen</button></div>` : `
    <ol class="steps" aria-label="Status">${SC.STATUS.map((s, i) => `<li><button data-status="${s.k}" class="${i === idx ? 'cur' : i < idx ? 'done' : ''}" ${i === idx ? 'aria-current="step"' : ''}>${i + 1} ${esc(s.l)}</button></li>`).join('')}</ol>`}
  </div>
  <div class="cols">
    <section class="card formcard" aria-label="Erfassung">
      <nav class="secnav" id="secnav" aria-label="Abschnitte"></nav>
      <div class="secbody" id="secbody"></div>
    </section>
    <aside class="panel" id="side"></aside>
  </div>`;
}
function afterDetail() { renderNav(); renderSection(); renderSide(); }

function renderNav() {
  const rec = cur(), ev = LG.evaluate(rec), el = $('#secnav'); if (!el) return;
  const secs = sectionList(rec), btns = [...el.querySelectorAll('button[data-sec]')];
  if (btns.length === secs.length && btns.every((b, i) => b.dataset.sec === secs[i].k)) {
    // vorhandene Knöpfe aktualisieren statt ersetzen (Klicks bleiben erhalten)
    btns.forEach(b => {
      const st = ev.sections[b.dataset.sec], on = b.dataset.sec === S.sec;
      b.classList.toggle('on', on); if (on) b.setAttribute('aria-current', 'true'); else b.removeAttribute('aria-current');
      b.querySelector('.dot').className = 'dot ' + st.state;
      const c = b.querySelector('.cnt'); if (c) c.textContent = `${st.done}/${st.total}`;
    });
    return;
  }
  el.innerHTML = sectionList(rec).map(s => {
    const st = ev.sections[s.k];
    return `<button data-sec="${s.k}" class="${s.k === S.sec ? 'on' : ''}" ${s.k === S.sec ? 'aria-current="true"' : ''}><span class="dot ${st.state}" aria-hidden="true"></span>${esc(s.l)}${st.total ? `<span class="cnt">${st.done}/${st.total}</span>` : ''}</button>`;
  }).join('');
}

function fieldBy(rec, path) {
  const parts = path.split('.');
  for (const sec of LG.sectionsFor(rec.typ)) {
    for (const f of (sec.fields || [])) {
      if (!LG.appliesTo(f, rec.typ) || f.k !== parts[0]) continue;
      if (parts.length === 1) return f;
      if (f.t === 'group') return f.fields.find(x => x.k === parts[2]);
    }
  }
  return null;
}
function getVal(rec, path) {
  const p = path.split('.'), d = rec.data;
  if (p.length === 1) return d[p[0]];
  return ((d[p[0]] || [])[+p[1]] || {})[p[2]];
}
function setValAt(rec, path, v) {
  const p = path.split('.'), d = rec.data;
  if (p.length === 1) { d[p[0]] = v; return; }
  if (!Array.isArray(d[p[0]])) d[p[0]] = [];
  d[p[0]][+p[1]] = d[p[0]][+p[1]] || {};
  d[p[0]][+p[1]][p[2]] = v;
}
const fid = path => 'f-' + path.replace(/\./g, '-');

function inputHtml(f, val, path) {
  const id = fid(path), ph = f.ph ? ` placeholder="${esc(f.ph)}"` : '';
  const v = val ?? '';
  switch (f.t) {
    case 'select': return `<select id="${id}" data-p="${path}"><option value="">– bitte wählen –</option>${f.o.map(o => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`;
    case 'textarea': return `<textarea id="${id}" data-p="${path}" rows="3"${ph}>${esc(v)}</textarea>`;
    case 'date': return `<input id="${id}" type="date" data-p="${path}" value="${esc(v)}" max="9999-12-31">`;
    case 'email': return `<input id="${id}" type="email" data-p="${path}" value="${esc(v)}"${ph} autocomplete="off">`;
    case 'tel': return `<input id="${id}" type="tel" data-p="${path}" value="${esc(v)}"${ph}>`;
    case 'num': return `<input id="${id}" inputmode="decimal" data-p="${path}" value="${esc(v)}"${ph}>`;
    case 'stid': return `<input id="${id}" inputmode="numeric" data-p="${path}" value="${esc(v)}" placeholder="${esc(f.ph || '11 Ziffern')}" autocomplete="off">`;
    case 'plz': return `<input id="${id}" inputmode="numeric" data-p="${path}" value="${esc(v)}" maxlength="10">`;
    case 'iban': return `<input id="${id}" data-p="${path}" value="${esc(v)}" placeholder="DE00 0000 0000 0000 0000 00" autocomplete="off" spellcheck="false">`;
    default: return `<input id="${id}" data-p="${path}" value="${esc(v)}"${ph} autocomplete="off">`;
  }
}
function fieldHtml(rec, f, path, opts = {}) {
  const val = getVal(rec, path), isOpen = !opts.inGroup && rec.open[path] && LG.isEmpty(val);
  const err = LG.checkValue(f, val, rec.data);
  const req = opts.inGroup ? f.req : LG.isReq(f, rec.typ);
  const tog = (!opts.inGroup && !f.internal && !f.kanzlei) ? `<button type="button" tabindex="-1" class="mtog" data-mopen="${path}" aria-pressed="${rec.open[path] ? 'true' : 'false'}" title="Beim Mandanten anfragen">→ Mandant</button>` : '';
  if (f.t === 'check') {
    return `<div class="f fcheck ${f.w === 'full' ? 'full' : ''}"><div class="lab"><label class="chk"><input type="checkbox" id="${fid(path)}" data-p="${path}" ${val ? 'checked' : ''}>${esc(f.l)}${req ? '<span class="req">*</span>' : ''}</label>${tog}</div></div>`;
  }
  if (f.t === 'multi') {
    const arr = Array.isArray(val) ? val : [];
    return `<div class="f fmulti full ${isOpen ? 'isopen' : ''}" role="group" aria-labelledby="${fid(path)}-l"><div class="lab"><span class="lbl" id="${fid(path)}-l">${esc(f.l)}${req ? '<span class="req">*</span>' : ''}</span>${tog}</div>
      <div class="multi">${f.o.map(o => `<label class="chk"><input type="checkbox" data-p="${path}" data-multi="${esc(o)}" ${arr.includes(o) ? 'checked' : ''}>${esc(o)}</label>`).join('')}</div></div>`;
  }
  return `<div class="f ${f.w === 'full' || f.t === 'textarea' ? 'full' : ''} ${isOpen ? 'isopen' : ''} ${err ? 'bad' : ''}" data-fwrap="${path}">
    <div class="lab"><label for="${fid(path)}">${esc(f.l)}${req ? '<span class="req" aria-label="Pflichtfeld">*</span>' : ''}</label>${tog}</div>
    ${inputHtml(f, val, path)}
    <div class="ferr" id="${fid(path)}-e">${esc(err)}</div>${f.hint ? `<div class="fhint">${esc(f.hint)}</div>` : ''}</div>`;
}
function groupHtml(rec, g) {
  const rows = Array.isArray(rec.data[g.k]) ? rec.data[g.k] : [];
  const req = LG.isReq(g, rec.typ);
  return `<div class="group full" style="grid-column:1/-1">
    <div class="group-h"><span class="gt">${esc(g.l)}${req ? '<span class="req">*</span>' : ''} <span class="sm muted">(${rows.length})</span></span>
      <button type="button" tabindex="-1" class="mtog" data-mopen="${g.k}" aria-pressed="${rec.open[g.k] ? 'true' : 'false'}">→ Mandant</button></div>
    ${rows.map((row, i) => `<div class="grow"><div class="grow-h"><span>${esc(({ kinder: 'Kind', gf: 'Geschäftsführer', gs: 'Gesellschafter', beteiligungen: 'Beteiligung' })[g.k] || g.l)} ${i + 1}</span><button type="button" class="btn sm danger" data-gdel="${g.k}.${i}">Entfernen</button></div>
      <div class="grid">${LG.rowFields(g, row, rec.data).map(f => fieldHtml(rec, f, `${g.k}.${i}.${f.k}`, { inGroup: true })).join('')}</div></div>`).join('')}
    <div><button type="button" class="btn sm" data-gadd="${g.k}">${I.plus}${esc(g.add || 'Hinzufügen')}</button></div></div>`;
}
function docsHtml(rec) {
  const docs = LG.docsFor(rec.typ), max = C.maxUploadMB || 25;
  return `<div class="docs">${docs.map(doc => {
    const st = (rec.docs[doc.k] || {}), files = st.files || [], state = st.state || 'offen', key = 'doc:' + doc.k;
    const isOpen = rec.open[key] && state === 'offen';
    return `<div class="doc ${isOpen ? 'isopen' : ''}" data-drop="${doc.k}" data-drop-label="${esc(doc.l)}">
      <div><div class="dl">${esc(doc.l)}${doc.req ? '<span class="req">*</span>' : ''}</div></div>
      <div class="dctl">
        <button type="button" tabindex="-1" class="mtog" data-mopen="${key}" aria-pressed="${rec.open[key] ? 'true' : 'false'}">→ Mandant</button>
        <label class="sr" for="ds-${doc.k}">Status ${esc(doc.l)}</label>
        <select id="ds-${doc.k}" data-docstate="${doc.k}">${SC.DOC_STATES.map(s => `<option value="${s.k}" ${s.k === state ? 'selected' : ''} ${s.k === 'datei' && !files.length ? 'disabled' : ''}>${esc(s.l)}</option>`).join('')}</select>
        <span class="btn sm up">${I.up}Hochladen<input type="file" multiple data-upload="${doc.k}" accept=".pdf,.jpg,.jpeg,.png,.heic,.tif,.tiff,.docx,.xlsx" aria-label="Datei hochladen: ${esc(doc.l)}"></span>
      </div>
      ${files.length ? `<div class="files">${files.map((f, i) => { const h = S.store.href(f); return `<span class="filechip">${h ? `<a class="file" href="${esc(h)}" target="_blank" rel="noopener" title="Öffnen">${I.file}${esc(f.name)}${f.signed ? '<span class="sgbadge">unterschrieben</span>' : ''}</a>` : `<span class="file" title="In der Demo nach dem Neuladen nicht mehr verfügbar">${I.file}${esc(f.name)}</span>`}${window.SIGN && SIGN.isPdf(f) ? `<button type="button" class="fsign" data-fsign="${doc.k}|${i}" title="Am Gerät unterschreiben" aria-label="${esc(f.name)} unterschreiben"><svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><path d="M10.5 2.5l3 3L6 13H3v-3z"/><path d="M2 15h12"/></svg><span>Unterschreiben</span></button>` : ''}<button type="button" class="fdel" data-fdel="${doc.k}|${i}" title="Datei entfernen" aria-label="${esc(f.name)} entfernen"><svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.7 8.5h5.6l.7-8.5M7 7v4M9 7v4"/></svg></button></span>`; }).join('')}</div>` : ''}
    </div>`;
  }).join('')}</div><div class="fhint"><b>Tipp:</b> Dateien einfach mit der Maus auf die passende Zeile ziehen. · PDF, Bilder, Word, Excel · max. ${max} MB je Datei · Ablage in SharePoint, Bibliothek „${LIB_NAME}“, Ordner „${esc(rec.folder || '')}“</div>`;
}
function renderSection() {
  const rec = cur(), el = $('#secbody'); if (!el) return;
  const secs = sectionList(rec), i = secs.findIndex(s => s.k === S.sec), sec = secs[i];
  let body;
  if (sec.docs) body = docsHtml(rec);
  else {
    const fs = LG.fieldsFor(sec, rec);
    body = `<div class="grid">${fs.map(f => f.t === 'group' ? groupHtml(rec, f) : fieldHtml(rec, f, f.k)).join('')}</div>`;
  }
  const prev = secs[i - 1], next = secs[i + 1];
  const partnerHint = sec.k === 'familie' && !SC.VERH.includes(rec.data.familienstand)
    ? `<div class="banner info">${rec.data.familienstand ? `Familienstand ist „${esc(rec.data.familienstand)}“ – Partnerangaben entfallen.` : 'Die Felder für Ehe- bzw. Lebenspartner erscheinen, sobald unter „Person“ der Familienstand „verheiratet“ oder „eingetragene Lebenspartnerschaft“ gewählt ist.'}
       <button type="button" class="btn sm" data-goto="person|familienstand" style="margin-left:auto">Familienstand ${rec.data.familienstand ? 'ändern' : 'wählen'}</button></div>` : '';
  el.innerHTML = `<div><h2>${esc(sec.l)}</h2>${sec.hint ? `<div class="hint">${esc(sec.hint)}</div>` : ''}
    ${rec.typ === 'gmbh' && sec.k === 'gwg' ? '<div class="hint">Identifiziert wird die für die Gesellschaft auftretende Person (in der Regel der Geschäftsführer).</div>' : ''}</div>
    ${partnerHint}
    ${body}
    <div class="secfoot"><span>${prev ? `<button class="btn" data-sec="${prev.k}">${I.back}${esc(prev.l)}</button>` : ''}</span>
      <span>${next ? `<button class="btn soft" data-sec="${next.k}">Weiter: ${esc(next.l)}</button>` : `<button class="btn soft" data-act="print">${I.print}Stammblatt drucken</button>`}</span></div>`;
}
function renderSide() {
  const rec = cur(), el = $('#side'); if (!el) return;
  const ev = LG.evaluate(rec);
  const ck = (l, t) => `<div class="ck ${l}"><b aria-hidden="true">${{ err: '✕', warn: '!', ok: '✓' }[l]}</b><span>${esc(t)}</span></div>`;
  const miss = ev.missing;
  const canFlag = miss.filter(m => !m.mandant && !m.kanzlei && !m.key.includes('.')).length;
  el.innerHTML = `<section class="card card-b" aria-label="Vollständigkeit">
      <div class="pct"><span class="card-t">Vollständigkeit</span><b>${ev.pct} %</b></div>
      <div class="pbar"><span style="width:${ev.pct}%"></span></div>
      <div class="checks">${ev.errors.map(t => ck('err', t)).join('')}${ev.warns.map(t => ck('warn', t)).join('')}${ev.oks.map(t => ck('ok', t)).join('')}</div>
      ${miss.length ? `<details class="miss"><summary>${miss.length} Pflichtangabe(n) fehlen</summary><ul>${miss.map(m => `<li><button data-goto="${m.sec}|${m.key}"><span class="sec">${esc(m.section)}:</span> ${esc(m.label)}${m.mandant ? ' (angefragt)' : ''}</button></li>`).join('')}</ul></details>` : ''}
    </section>
    <section class="card card-b" aria-label="Offen für den Mandanten" style="display:flex;flex-direction:column;gap:10px">
      <span class="card-t">Beim Mandanten anfragen <span class="muted" style="font-weight:400">(${ev.openList.length})</span></span>
      ${ev.openList.length ? `<ul class="openlist">${ev.openList.map(o => `<li>${esc(o.label)}</li>`).join('')}</ul>` : '<div class="sm muted">Noch nichts markiert. Über „→ Mandant“ an einem Feld oder einer Unterlage festlegen, was der Mandant nachliefern soll.</div>'}
      <div style="display:flex;gap:8px;flex-wrap:wrap">
        ${canFlag ? `<button class="btn sm" data-act="flag-all">Alle fehlenden übernehmen (${canFlag})</button>` : ''}
        <button class="btn sm primary" data-act="portal-send" ${ev.openList.length ? '' : 'disabled'}>Portal-Link senden</button>
        <button class="btn sm" data-act="mail" ${ev.openList.length ? '' : 'disabled'}>${I.mail}Checkliste per E-Mail</button>
      </div>
    </section>
    ${rec.vorschlag ? `<section class="card card-b" style="display:flex;flex-direction:column;gap:10px;border-color:var(--ok)"><span class="card-t">Angaben vom Mandanten</span><div class="sm">${Object.keys(rec.vorschlag.values || {}).length + Object.keys(rec.vorschlag.groups || {}).length} Angabe(n) warten auf Übernahme.</div><button class="btn primary" data-act="portal-review">Prüfen und übernehmen</button></section>` : ''}
    ${window.PORTAL ? PORTAL.cardHtml(rec) : ''}
    <section class="card card-b" aria-label="Verlauf">
      <div class="card-t" style="margin-bottom:8px">Verlauf</div>
      <ul class="hist">${(rec.history || []).slice(-8).reverse().map(h => `<li><time>${fmtDT(h.at)} · ${esc(h.by)}</time>${esc(h.t)}</li>`).join('')}</ul>
      ${rec.status !== 'abgebrochen' && rec.status !== 'angelegt' ? '<div style="margin-top:12px"><button class="btn sm danger" data-act="cancel">Aufnahme abbrechen</button></div>' : ''}
    </section>`;
}
function refreshLive(path) {
  const rec = cur();
  const t = LG.computeTitle(rec); if (t !== rec.title) { rec.title = t; const h = $('#rtitle'); if (h) h.textContent = t; }
  if (path) {
    const f = fieldBy(rec, path), w = document.querySelector(`[data-fwrap="${CSS.escape(path)}"]`);
    if (f && w) {
      const err = LG.checkValue(f, getVal(rec, path), rec.data);
      w.classList.toggle('bad', !!err);
      w.classList.toggle('isopen', !!rec.open[path] && LG.isEmpty(getVal(rec, path)));
      const e = document.getElementById(fid(path) + '-e'); if (e) e.textContent = err;
    }
  }
  renderNav(); renderSide();
}
function rerenderKeepFocus() {
  const a = document.activeElement, id = a && a.id;
  renderNav(); renderSection(); renderSide();
  if (id) { const n = document.getElementById(id); if (n) n.focus(); }
}

/* ================= Speichern ================= */
function saveText() {
  if (S.saveState === 'saving') return 'Speichert …';
  if (S.saveState === 'pending') return 'Änderungen werden gespeichert …';
  if (S.saveState === 'error') return 'Nicht gespeichert!';
  const r = cur(); return r ? 'Gespeichert ' + fmtT(r.updatedAt) : '';
}
function showSave() { const el = $('#saveinfo'); if (el) { el.textContent = saveText(); el.className = 'saveinfo' + (S.saveState === 'error' ? ' err' : ''); } }
function touch(rec, histText) {
  if (rec.kind === 'sign') return touchSign(rec, histText);
  rec.updatedAt = nowIso(); rec.updatedBy = S.user.name; rec.title = LG.computeTitle(rec); rec.pct = LG.evaluate(rec).pct;
  if (histText) { rec.history = rec.history || []; rec.history.push({ at: rec.updatedAt, by: S.user.name, t: histText }); }
  S.saveState = 'pending'; showSave();
  clearTimeout(S.saveTimer); S.saveTimer = setTimeout(() => saveNow(rec), histText ? 50 : 1200);
}
async function saveNow(rec, force) {
  S.saveTimer = null;
  if (S.saving) { S.saveAgain = true; return; }
  S.saving = true; S.saveState = 'saving'; showSave();
  try { await S.store.save(rec, force); S.saveState = ''; S.conflict = false; }
  catch (e) {
    S.saveState = 'error';
    if (e.conflict) { S.conflict = true; if (S.view === 'detail') { render(); } }
    else toast('Speichern fehlgeschlagen: ' + e.message, 'err');
  }
  S.saving = false; showSave();
  if (S.saveAgain && !S.conflict) { S.saveAgain = false; saveNow(rec); }
}

/* ================= Status ================= */
async function setStatus(k) {
  const rec = cur(); if (!rec || rec.status === k) return;
  const ev = LG.evaluate(rec), target = SC.STATUS.findIndex(s => s.k === k);
  if (target >= SC.STATUS.findIndex(s => s.k === 'geprueft')) {
    if (ev.errors.length || ev.pct < 100) { toast(`Noch nicht prüfbar: ${ev.missing.length} Pflichtangabe(n) fehlen, ${ev.errors.length} Fehler.`, 'err'); return; }
  }
  if (k === 'geprueft' || (k === 'angelegt' && !rec.geprueftAm)) {
    rec.geprueftVon = S.user.name; rec.geprueftAm = nowIso();
    if (rec.createdBy === S.user.name) toast('Hinweis: Prüfung durch eine zweite Person (Vier-Augen-Prinzip) ist empfehlenswert.');
  }
  if (k === 'angelegt') {
    const nr = await ask('In DATEV angelegt', `<div class="f"><label for="a-nr">DATEV-Mandantennummer<span class="req">*</span></label><input id="a-nr" inputmode="numeric" value="${esc(rec.datevNr || '')}"></div>
      <div class="hint">Die Nummer erscheint in der Liste und auf dem Stammblatt.</div>`, 'Speichern', () => { const v = $('#a-nr').value.trim(); return /^\d{1,7}$/.test(v) ? v : null; });
    if (!nr) return;
    rec.datevNr = nr;
  }
  if (target < SC.STATUS.findIndex(s => s.k === 'geprueft')) { delete rec.geprueftVon; delete rec.geprueftAm; }
  rec.status = k;
  touch(rec, 'Status: ' + statusLabel(k) + (k === 'angelegt' ? ` (DATEV-Nr. ${rec.datevNr})` : ''));
  render();
  if (k === 'mandant' && ev.openList.length) dlgMail();
}

/* ================= E-Mail an Mandanten ================= */
function dlgMail() {
  const rec = cur(), ev = LG.evaluate(rec), K = C.kanzlei || {};
  const sections = LG.checklist(rec), count = sections.reduce((n, x) => n + x.items.filter(i => i.kind !== 'note').length, 0);
  const m = LG.mailShort(rec, S.user.name, K, C.mailHinweis);
  const pdfOpts = () => ({ rec, sections, kanzlei: K, logo: C.logoDunkel || 'icons/logo-dunkel.png', user: S.user.name });
  openDlg(`<form method="dialog"><div class="dlg-h">E-Mail an den Mandanten</div>
    <div class="dlg-b">
      ${count ? `<div class="banner ok" style="background:var(--ok-bg);color:var(--ok);border-color:var(--ok)">Checkliste mit ${count} Punkt(en) wird als PDF angehängt.
        <button type="button" class="btn sm" id="m-pdf" style="margin-left:auto">Checkliste ansehen</button></div>`
      : '<div class="banner warn">Es ist noch nichts für den Mandanten markiert. Über „→ Mandant“ an Feldern und Unterlagen festlegen, was angefragt werden soll.</div>'}
      <div class="f"><label for="m-to">An</label><input id="m-to" type="email" value="${esc(m.to)}"></div>
      <div class="f"><label for="m-sub">Betreff</label><input id="m-sub" value="${esc(m.subject)}"></div>
      <div class="f"><label for="m-body">Text</label><textarea id="m-body" class="mail" style="min-height:240px">${esc(m.text)}</textarea></div>
      ${rec.status === 'entwurf' ? '<label class="chk"><input type="checkbox" id="m-st" checked>Status auf „Beim Mandanten“ setzen</label>' : ''}
      <div class="hint">Es wird nichts automatisch versendet: In Outlook entsteht ein Entwurf mit der Checkliste im Anhang, den Sie prüfen und selbst senden. Er liegt auch im Ordner „Entwürfe“ Ihres Postfachs.</div>
    </div>
    <div class="dlg-f"><button type="button" class="btn" data-close>Schließen</button>
      <button type="button" class="btn primary" id="m-draft" ${count ? '' : 'disabled'}>${I.mail}Outlook-Entwurf erstellen</button></div></form>`);
  const pdfBtn = $('#m-pdf');
  if (pdfBtn) pdfBtn.addEventListener('click', async () => {
    try { const blob = await CHECKLIST.blob(pdfOpts()); const u = URL.createObjectURL(blob); window.open(u, '_blank'); setTimeout(() => URL.revokeObjectURL(u), 60000); }
    catch (e) { toast('Checkliste konnte nicht erstellt werden: ' + e.message, 'err'); }
  });
  $('#m-draft').addEventListener('click', async e => {
    const btn = e.currentTarget; btn.disabled = true; btn.textContent = 'Erstelle Entwurf …';
    try {
      const token = await S.store.mailToken();
      const opts = pdfOpts(), name = CHECKLIST.fileName(rec);
      const to = $('#m-to').value.trim(), subject = $('#m-sub').value, text = $('#m-body').value;
      let link = null;
      if (C.demo) {
        const blob = await CHECKLIST.blob(opts); const u = URL.createObjectURL(blob);
        const a = document.createElement('a'); a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove();
        toast('Demo: Checkliste heruntergeladen. In der echten App entsteht hier ein Outlook-Entwurf mit Anhang.');
      } else {
        const pdfB64 = await CHECKLIST.base64(opts);
        link = await S.store.createDraft(token, { to, subject, html: m.toHtml(text), fileName: name, pdfB64 });
      }
      const st = $('#m-st');
      const hist = `Outlook-Entwurf mit Checkliste erstellt (${count} Punkte)`;
      if (st && st.checked) rec.status = 'mandant';
      touch(rec, hist);
      closeDlg(); render();
      if (link) { window.open(link, '_blank', 'noopener'); toast('Entwurf in Outlook erstellt – bitte prüfen und senden', 'ok'); }
    } catch (err) {
      console.error(err); toast(err.message, 'err');
      btn.disabled = false; btn.innerHTML = `${I.mail}Outlook-Entwurf erstellen`;
    }
  });
}

/* ================= Stammblatt ================= */
function fmtVal(f, v) {
  if (LG.isEmpty(v)) return '';
  switch (f.t) {
    case 'date': return LG.deDate(v);
    case 'check': return v ? 'ja' : 'nein';
    case 'multi': return v.join(', ');
    case 'iban': return LG.fmtIban(v);
    case 'ustid': return LG.normUst(v);
    default: return String(v);
  }
}
function printStammblatt() {
  const rec = cur(), ev = LG.evaluate(rec), K = C.kanzlei || {};
  const cell = (f, v, key) => { const t = fmtVal(f, v); return t ? esc(t) : (rec.open[key] ? '<span class="pb-open">beim Mandanten angefragt</span>' : '—'); };
  let html = `<div class="pb-head"><div><img src="${esc(C.logoDunkel || 'icons/logo-dunkel.png')}" alt="${esc(K.name || '')}"></div>
    <div class="pb-k">${esc(K.name || '')}<br>${esc(K.adresse || '')}<br>${esc([K.telefon, K.email].filter(Boolean).join(' · '))}</div></div>
    <p class="pb-title">Mandantenstammblatt</p><p class="pb-sub">${esc(rec.title)} · ${esc(SC.TYPES[rec.typ].label)}</p>
    <div class="pb-meta"><div><b>Status</b>${esc(statusLabel(rec.status))}</div><div><b>DATEV-Mandantennr.</b>${esc(rec.datevNr || '—')}</div>
      <div><b>Vollständigkeit</b>${ev.pct} %</div><div><b>Stand</b>${fmtDT(nowIso())}</div></div>`;
  for (const sec of LG.sectionsFor(rec.typ)) {
    if (sec.docs) {
      html += `<h2>${esc(sec.l)}</h2><table><thead><tr><th>Unterlage</th><th>Status</th><th>Dateien</th></tr></thead><tbody>${LG.docsFor(rec.typ).map(doc => {
        const st = rec.docs[doc.k] || {}, s = SC.DOC_STATES.find(x => x.k === (st.state || 'offen'));
        return `<tr><td class="l">${esc(doc.l)}${doc.req ? ' *' : ''}</td><td>${st.state && st.state !== 'offen' ? esc(s.l) : (rec.open['doc:' + doc.k] ? '<span class="pb-open">beim Mandanten angefragt</span>' : 'offen')}</td><td>${esc((st.files || []).map(f => f.name).join(', '))}</td></tr>`;
      }).join('')}</tbody></table>`;
      continue;
    }
    const fs = LG.fieldsFor(sec, rec).filter(f => !f.internal);
    let rows = '', groups = '';
    for (const f of fs) {
      if (f.t === 'group') {
        const list = Array.isArray(rec.data[f.k]) ? rec.data[f.k] : [];
        groups += `<table style="margin-top:6px"><thead><tr><th colspan="${f.fields.length}">${esc(f.l)}${list.length ? '' : (rec.open[f.k] ? ' – <span class="pb-open">beim Mandanten angefragt</span>' : ' – keine')}</th></tr>
          ${list.length ? `<tr>${f.fields.map(x => `<th>${esc(x.l)}</th>`).join('')}</tr>` : ''}</thead>
          <tbody>${list.map(row => `<tr>${f.fields.map(x => `<td>${esc(fmtVal(x, row[x.k])) || '—'}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
      } else rows += `<tr><td class="l">${esc(f.l)}</td><td>${cell(f, rec.data[f.k], f.k)}</td></tr>`;
    }
    html += `<h2>${esc(sec.l)}</h2>${rows ? `<table><tbody>${rows}</tbody></table>` : ''}${groups}`;
  }
  html += `<h2>Prüfvermerk</h2><table><tbody>
    <tr><td class="l">Erfasst von / am</td><td>${esc(rec.createdBy || '')} · ${fmtDT(rec.createdAt)}</td></tr>
    <tr><td class="l">Geprüft von / am</td><td>${rec.geprueftVon ? esc(rec.geprueftVon) + ' · ' + fmtDT(rec.geprueftAm) : '—'}</td></tr>
    ${ev.errors.length || ev.missing.length ? `<tr><td class="l">Offene Punkte</td><td>${ev.missing.length} fehlende Pflichtangabe(n)${ev.errors.length ? ', ' + ev.errors.length + ' Fehler' : ''}</td></tr>` : ''}
  </tbody></table>
  <div class="pb-sign"><div>Ort, Datum, Unterschrift Mandant<br><span style="color:#555">Die Angaben sind vollständig und richtig.</span></div><div>Ort, Datum, Unterschrift ${esc(K.kurz || 'Kanzlei')}</div></div>
  <div class="pb-foot">${esc(VERSION)} · * Pflichtunterlage · Vertraulich – unterliegt der Verschwiegenheitspflicht (§ 57 StBerG)</div>`;
  if (PREVIEW) {
    openDlg(`<form method="dialog"><div class="dlg-h">Stammblatt (Vorschau)</div><div class="dlg-b"><div id="print" class="preview">${html}</div></div>
      <div class="dlg-f"><span class="hint" style="margin-right:auto">In der App öffnet sich hier der Druckdialog (Drucken oder als PDF speichern).</span><button type="button" class="btn" data-close>Schließen</button></div></form>`);
    $('#dlg').classList.add('wide'); $('#dlg').addEventListener('close', () => $('#dlg').classList.remove('wide'), { once: true });
    return;
  }
  $('#print').innerHTML = html;
  const old = document.title; document.title = 'Stammblatt ' + rec.title;
  setTimeout(() => { window.print(); document.title = old; }, 50);
}

/* ================= Dialog-Helfer ================= */
document.addEventListener('click', e => { if (e.target.closest('#dlg [data-close]')) closeDlg(); });
function openDlg(html) { const d = $('#dlg'); d.innerHTML = html; d.showModal(); const first = d.querySelector('input:not([type=radio]):not([hidden]),textarea,select'); if (first) first.focus(); }
function closeDlg() { const d = $('#dlg'); if (d.open) d.close(); }
function confirmDlg(title, text, okLabel = 'OK') {
  return ask(title, `<p style="margin:0">${esc(text)}</p>`, okLabel, () => true);
}
function ask(title, bodyHtml, okLabel, getter) {
  return new Promise(res => {
    openDlg(`<form method="dialog"><div class="dlg-h">${esc(title)}</div><div class="dlg-b">${bodyHtml}</div>
      <div class="dlg-f"><button type="button" class="btn" data-close>Abbrechen</button><button class="btn primary" id="ask-ok">${esc(okLabel)}</button></div></form>`);
    const d = $('#dlg');
    const onClose = () => { d.removeEventListener('close', onClose); res(null); };
    d.addEventListener('close', onClose);
    $('#ask-ok').addEventListener('click', e => {
      e.preventDefault(); const v = getter(); if (v == null || v === '') { const i = d.querySelector('input,textarea'); if (i) i.focus(); return; }
      d.removeEventListener('close', onClose); d.close(); res(v);
    });
  });
}

/* ================= Ereignisse ================= */
function bindEvents() {
  const app = $('#app');
  app.addEventListener('click', async e => {
    const t = e.target.closest('button, a[data-act]'); if (!t) return;
    const ds = t.dataset, rec = cur();
    if (t.tagName === 'A' && ds.act) e.preventDefault();
    if (ds.act && ds.act.startsWith('portal-') && window.PORTAL) return PORTAL.act(ds.act, rec, t);
    if (ds.act) {
      switch (ds.act) {
        case 'home': return go('#/');
        case 'login': return Auth.login();
        case 'logout': return Auth.logout();
        case 'reload': return location.reload();
        case 'refresh': await loadAll(); toast('Daten neu geladen'); return route();
        case 'demo-reset': if (await confirmDlg('Demo zurücksetzen', 'Alle Demo-Daten löschen und neue Testdaten erzeugen?', 'Zurücksetzen')) { Demo.reset(); await Demo.init(); await loadAll(); go('#/'); } return;
        case 'setup': t.disabled = true; t.textContent = 'Lege an …';
          try { await SP.setup(); await loadAll(); toast('Listen angelegt', 'ok'); route(); } catch (err) { toast('Anlegen fehlgeschlagen: ' + err.message, 'err'); t.disabled = false; t.textContent = 'Listen jetzt anlegen'; } return;
        case 'new': return dlgNew();
        case 'signs': return go('#/u');
        case 'mail': return dlgMail();
        case 'print': return printStammblatt();
        case 'flag-all': { const ev = LG.evaluate(rec); ev.missing.filter(m => !m.key.includes('.') && !m.kanzlei).forEach(m => { rec.open[m.key] = true; }); touch(rec); rerenderKeepFocus(); return; }
        case 'cancel': {
          const g = await ask('Aufnahme abbrechen', `<div class="f"><label for="c-g">Grund<span class="req">*</span></label><input id="c-g" placeholder="z. B. Mandant hat sich anders entschieden"></div><div class="hint">Die Aufnahme bleibt mit allen Unterlagen erhalten (Aufbewahrung nach GwG) und kann wieder aufgenommen werden.</div>`, 'Abbrechen bestätigen', () => $('#c-g').value.trim());
          if (!g) return; rec.status = 'abgebrochen'; rec.abbruchGrund = g; touch(rec, 'Abgebrochen: ' + g); return render();
        }
        case 'reactivate': rec.status = 'entwurf'; delete rec.abbruchGrund; touch(rec, 'Wieder aufgenommen'); return render();
        case 'conflict-reload': { const fresh = await S.store.reload(rec); const i = S.recs.findIndex(r => r.id === rec.id); S.recs[i] = fresh; S.conflict = false; S.saveState = ''; return render(); }
        case 'conflict-force': S.conflict = false; await saveNow(rec, true); return render();
      }
    }
    if (ds.sfilter) { S.sfilter = ds.sfilter; return render(); }
    if (ds.sact) return signAction(ds.sact, t);
    if (ds.filter) { S.filter = ds.filter; if (S.view !== 'liste') return go('#/'); return render(); }
    if (ds.openRec) return go('#/a/' + ds.openRec);
    if (ds.status) return setStatus(ds.status);
    if (ds.sec) { S.sec = ds.sec; if (!PREVIEW) history.replaceState(null, '', `#/a/${rec.id}/${ds.sec}`); renderNav(); renderSection(); $('#secbody').scrollIntoView({ block: 'nearest' }); return; }
    if (ds.goto) {
      const [sec, key] = ds.goto.split('|'); S.sec = sec; renderNav(); renderSection();
      const el = document.getElementById(fid(key.replace(/^doc:/, ''))) || document.getElementById('ds-' + key.replace(/^doc:/, ''));
      if (el) { el.scrollIntoView({ block: 'center' }); el.focus(); }
      return;
    }
    if (ds.mopen) { rec.open[ds.mopen] = !rec.open[ds.mopen]; if (!rec.open[ds.mopen]) delete rec.open[ds.mopen]; t.setAttribute('aria-pressed', rec.open[ds.mopen] ? 'true' : 'false'); touch(rec); refreshLive(ds.mopen.startsWith('doc:') ? null : ds.mopen); if (ds.mopen.startsWith('doc:')) renderSection(); return; }
    if (ds.gadd) { if (!Array.isArray(rec.data[ds.gadd])) rec.data[ds.gadd] = []; rec.data[ds.gadd].push({}); touch(rec); rerenderKeepFocus(); return; }
    if (ds.delrec) return deleteRecord(S.recs.find(r => r.id === ds.delrec), t);
    if (ds.fsign) { const [k, i] = ds.fsign.split('|'); return SIGN.open(rec, k, +i); }
    if (ds.fdel) {
      const [k, i] = ds.fdel.split('|'), st = rec.docs[k] || {}, f = (st.files || [])[+i]; if (!f) return;
      if (!await confirmDlg('Datei entfernen', `„${f.name}“ aus der Aufnahme entfernen? Die Datei wird in SharePoint gelöscht und liegt danach noch 93 Tage im Papierkorb.`, 'Entfernen')) return;
      t.disabled = true;
      let how;
      try { how = await S.store.removeFile(f); } catch (e) { t.disabled = false; return toast('Entfernen fehlgeschlagen: ' + e.message, 'err'); }
      st.files.splice(+i, 1);
      if (!st.files.length && st.state === 'datei') st.state = 'offen';
      touch(rec, `Datei entfernt: ${f.name}`);
      toast(how === 'markiert' ? 'Aus der Aufnahme entfernt. In SharePoint als „ENTFERNT_…“ markiert – endgültig löschen kann die Kanzleileitung.' : 'Datei entfernt', 'ok');
      return rerenderKeepFocus();
    }
    if (ds.gdel) { const [g, i] = ds.gdel.split('.'); if (!await confirmDlg('Eintrag entfernen', 'Diesen Eintrag mit allen Angaben entfernen?', 'Entfernen')) return; rec.data[g].splice(+i, 1); touch(rec); rerenderKeepFocus(); return; }
  });

  app.addEventListener('input', e => {
    const el = e.target;
    if (el.id === 'q') { S.q = el.value; const pos = el.selectionStart; render(); const q = $('#q'); q.focus(); q.setSelectionRange(pos, pos); return; }
    if (el.id === 'sq') { S.sq = el.value; const pos = el.selectionStart; render(); const q = $('#sq'); q.focus(); q.setSelectionRange(pos, pos); return; }
    if (!el.dataset.p || el.type === 'checkbox' || el.tagName === 'SELECT') return;
    const rec = cur(); setValAt(rec, el.dataset.p, el.value); touch(rec); refreshLive(el.dataset.p);
  });

  app.addEventListener('change', async e => {
    const el = e.target, rec = cur();
    if (el.dataset.actChange === 'typ') {
      const neu = el.value; el.value = rec.typ;
      if (!await confirmDlg('Mandantentyp ändern', 'Bereits erfasste Angaben bleiben gespeichert, angezeigt werden aber nur die zum Typ passenden Felder.', 'Ändern')) return;
      el.value = neu;
      rec.typ = el.value; touch(rec, 'Mandantentyp: ' + SC.TYPES[rec.typ].label); S.sec = null; return render();
    }
    if (el.dataset.p) {
      const p = el.dataset.p;
      if (el.dataset.multi) { const arr = Array.isArray(getVal(rec, p)) ? [...getVal(rec, p)] : []; const o = el.dataset.multi; const i = arr.indexOf(o); if (el.checked && i < 0) arr.push(o); if (!el.checked && i >= 0) arr.splice(i, 1); setValAt(rec, p, arr); }
      else if (el.type === 'checkbox') setValAt(rec, p, el.checked);
      else setValAt(rec, p, el.value);
      const before = visibleSig(rec);
      const filled = autoFill(rec, p, el);
      touch(rec);
      if (filled || visibleSig(rec) !== before) return rerenderKeepFocus();
      // Textfelder wurden schon beim Tippen übernommen – hier nichts neu zeichnen,
      // sonst geht ein Klick, der das Feld verlässt, ins Leere.
      if (el.tagName === 'SELECT' || el.type === 'checkbox') return refreshLive(p);
      return;
    }
    if (el.dataset.docstate) {
      const k = el.dataset.docstate; rec.docs[k] = { ...(rec.docs[k] || {}), state: el.value };
      touch(rec, `Unterlage „${(SC.DOCS.find(d => d.k === k) || {}).l}“: ${SC.DOC_STATES.find(s => s.k === el.value).l}`); return rerenderKeepFocus();
    }
    if (el.dataset.snew !== undefined) { const files = [...el.files]; el.value = ''; return dlgSignNew(files); }
    if (el.dataset.sadd) { const files = [...el.files]; el.value = ''; const r = S.signs.find(x => x.id === el.dataset.sadd); return r && addSignFiles(r, files); }
    if (el.dataset.upload) {
      const files = [...el.files]; el.value = '';
      return uploadFiles(rec, el.dataset.upload, files);
    }
  });

  /* Ziehen & Ablegen: Dateien auf eine Unterlagen-Zeile ziehen */
  const hasFiles = e => [...((e.dataTransfer || {}).types || [])].includes('Files');
  const clearDrop = () => document.querySelectorAll('.dragover').forEach(d => d.classList.remove('dragover'));
  app.addEventListener('dragover', e => {
    if (!hasFiles(e)) return;
    const d = e.target.closest('[data-drop]'); e.preventDefault();
    e.dataTransfer.dropEffect = d ? 'copy' : 'none';
    if (d && !d.classList.contains('dragover')) { clearDrop(); d.classList.add('dragover'); }
    if (!d) clearDrop();
  });
  app.addEventListener('dragleave', e => { const d = e.target.closest('[data-drop]'); if (d && !d.contains(e.relatedTarget)) d.classList.remove('dragover'); });
  app.addEventListener('drop', e => {
    if (!hasFiles(e)) return;
    e.preventDefault(); clearDrop();
    const d = e.target.closest('[data-drop]'), rec = cur();
    if (d && d.dataset.drop === 'sign-new') return dlgSignNew([...e.dataTransfer.files]);
    if (d && d.dataset.drop.startsWith('sign:')) { const r = S.signs.find(x => x.id === d.dataset.drop.slice(5)); return r && addSignFiles(r, [...e.dataTransfer.files]); }
    if (!d || !rec) return toast('Bitte die Datei auf eine Unterlagen-Zeile ziehen.', 'err');
    uploadFiles(rec, d.dataset.drop, [...e.dataTransfer.files]);
  });
  // Datei neben das Ziel fallen lassen: Browser soll sie nicht öffnen
  window.addEventListener('dragover', e => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener('drop', e => { if (hasFiles(e)) { e.preventDefault(); clearDrop(); } });
}
const UPLOAD_EXT = /\.(pdf|jpe?g|png|heic|heif|tiff?|docx?|xlsx?)$/i;
async function uploadFiles(rec, k, files) {
  const max = (C.maxUploadMB || 25) * 1024 * 1024;
  for (const f of files) {
    if (!f.size && !f.type) { toast(`${f.name}: Ordner können nicht hochgeladen werden`, 'err'); continue; }
    if (!UPLOAD_EXT.test(f.name)) { toast(`${f.name}: Dateityp nicht erlaubt (PDF, Bilder, Word, Excel)`, 'err'); continue; }
    if (f.size > max) { toast(`${f.name}: zu groß (max. ${C.maxUploadMB || 25} MB)`, 'err'); continue; }
    toast(`Lade „${f.name}“ hoch …`);
    try {
      const meta = await S.store.upload(rec, k, f);
      const st = rec.docs[k] = { ...(rec.docs[k] || {}), files: [...((rec.docs[k] || {}).files || []), { ...meta, at: nowIso(), by: S.user.name }] };
      st.state = 'datei';
      touch(rec, `Datei hochgeladen: ${meta.name}`); toast('Hochgeladen', 'ok');
    } catch (err) { toast(`Upload fehlgeschlagen (${f.name}): ${err.message}`, 'err'); }
  }
  if (S.view === 'detail' && cur() === rec) rerenderKeepFocus();
}
/* Abgebrochene Aufnahme endgültig löschen */
async function deleteRecord(rec, btn) {
  if (!rec || rec.status !== 'abgebrochen') return;
  const d = rec.data || {}, files = Object.values(rec.docs || {}).reduce((n, x) => n + ((x.files || []).length), 0);
  const gwg = d.identAm || d.identArt || ((rec.docs || {}).ausweis || {}).state && rec.docs.ausweis.state !== 'offen';
  const v = await ask('Aufnahme endgültig löschen', `
    <p style="margin:0">„<b>${esc(rec.title)}</b>“ wird mit allen Angaben${files ? ` und <b>${files} Datei(en)</b>` : ''} gelöscht. In SharePoint liegt alles danach noch 93 Tage im Papierkorb.</p>
    ${gwg ? '<div class="banner warn">Bei dieser Aufnahme wurde bereits eine Identifizierung bzw. ein Ausweis erfasst. Prüfen Sie, ob nach GwG eine Aufbewahrungspflicht besteht, bevor Sie löschen.</div>' : ''}
    <div class="f"><label for="del-ok">Zur Bestätigung LÖSCHEN eingeben</label><input id="del-ok" autocomplete="off"></div>`, 'Endgültig löschen',
    () => ($('#del-ok').value.trim().toUpperCase() === 'LÖSCHEN' ? true : null));
  if (!v) return;
  if (btn) btn.disabled = true;
  try {
    if (rec.portal && rec.portal.status === 'offen' && window.PORTAL) { try { await PORTAL.act('portal-silent-revoke', rec); } catch (e) { } }
    await S.store.deleteRec(rec);
    S.recs = S.recs.filter(r => r.id !== rec.id);
    toast('Aufnahme gelöscht', 'ok');
    if (S.view === 'detail') go('#/'); else render();
  } catch (e) { toast(e.message, 'err'); if (btn) btn.disabled = false; }
}
function visibleSig(rec) {
  return LG.sectionsFor(rec.typ).map(sec => LG.fieldsFor(sec, rec).map(f => f.t === 'group'
    ? f.k + '[' + (rec.data[f.k] || []).map(r => LG.rowFields(f, r, rec.data).map(x => x.k).join(',')).join('|') + ']' : f.k).join(';')).join('/');
}
/** ergänzt abhängige Werte; true = andere Felder geändert (neu zeichnen) */
function autoFill(rec, p, el) {
  const d = rec.data; let changed = false;
  if (p === 'identArt' && d.identArt) {
    changed = !d.identVon || !d.identAm || !d.identPerson;
    if (!d.identVon) d.identVon = S.user.name;
    if (!d.identAm) d.identAm = LG.todayIso();
    if (!d.identPerson) {
      if (rec.typ === 'gmbh' && Array.isArray(d.gf) && d.gf[0]) d.identPerson = [d.gf[0].vorname, d.gf[0].nachname].filter(Boolean).join(' ');
      else if (rec.typ !== 'gmbh') d.identPerson = [d.titel, d.vorname, d.nachname].filter(Boolean).join(' ');
    }
  }
  if (p === 'iban' && d.iban && LG.validIban(d.iban)) { d.iban = LG.fmtIban(d.iban); if (el) el.value = d.iban; }
  if (p === 'sepa' && d.sepa === 'erteilt' && !d.kontoinhaber) { d.kontoinhaber = rec.typ === 'gmbh' ? (d.firma || '') : [d.vorname, d.nachname].filter(Boolean).join(' '); changed = true; }
  return changed;
}

/* ================= Unterschriften (Dokumente aus dem DATEV DMS) =================
 * Vorgang = ein Mandant mit einem oder mehreren PDFs. Ablage in SharePoint:
 * Liste MA_Aufnahmen (kind: 'sign'), Dateien in MA_Unterlagen/_Unterschriften/<Ordner>.
 * Ablauf: PDF hineinziehen → am iPad unterschreiben → herunterladen → ins DMS → „Ins DMS übernommen“.
 * Erledigte Vorgänge werden nach C.unterschriftLoeschenTage (Standard 14) Tagen gelöscht. */
const SIGN_KEY = 'dok';
const SFILTER = [['offen', 'Zu unterschreiben'], ['unterschrieben', 'Unterschrieben'], ['erledigt', 'Erledigt']];
const signFiles = r => ((r.docs || {})[SIGN_KEY] || {}).files || [];
const signStatus = r => r.erledigtAm ? 'erledigt' : (signFiles(r).length && signFiles(r).every(f => f.signed) ? 'unterschrieben' : 'offen');
const signDays = () => Number(C.unterschriftLoeschenTage) || 14;
const dlName = f => String(f.name || 'dokument.pdf').replace(new RegExp('^' + SIGN_KEY + '_'), '');
const saveChain = new WeakMap(), removedIds = new Set();

function touchSign(rec, histText) {
  rec.updatedAt = nowIso(); rec.updatedBy = S.user.name; rec.status = signStatus(rec);
  if (histText) { rec.history = rec.history || []; rec.history.push({ at: rec.updatedAt, by: S.user.name, t: histText }); }
  const p = (saveChain.get(rec) || Promise.resolve()).then(async () => {
    try { await S.store.save(rec); }
    catch (e) {
      if (!e.conflict) return toast('Speichern fehlgeschlagen: ' + e.message, 'err');
      // Jemand anderes hat den Vorgang geändert: Dateiliste zusammenführen, dann erneut speichern
      const fresh = await S.store.reload(rec);
      const ids = new Set(signFiles(rec).map(f => f.id));
      const add = signFiles(fresh).filter(f => !ids.has(f.id) && !removedIds.has(f.id));
      rec.docs[SIGN_KEY].files = [...signFiles(rec), ...add]; rec.rev = fresh.rev; rec.status = signStatus(rec);
      await S.store.save(rec);
    }
  });
  saveChain.set(rec, p.catch(() => { }));
  return p;
}

function viewSigns() {
  const q = S.sq.trim().toLowerCase();
  const cnt = k => S.signs.filter(r => r.status === k).length;
  const list = S.signs.filter(r => r.status === S.sfilter)
    .filter(r => !q || (r.title + ' ' + (r.datevNr || '') + ' ' + signFiles(r).map(f => f.name).join(' ')).toLowerCase().includes(q))
    .sort((a, b) => (b.updatedAt || '').localeCompare(a.updatedAt || ''));
  const trash = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.7 8.5h5.6l.7-8.5M7 7v4M9 7v4"/></svg>';
  const pen = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><path d="M10.5 2.5l3 3L6 13H3v-3z"/><path d="M2 15h12"/></svg>';
  const down = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true"><path d="M8 2.5v8M5 7.5l3 3 3-3M3 12.5v1h10v-1"/></svg>';
  const items = list.map(r => {
    const fs = signFiles(r), d = r.data || {}, last = (r.history || [])[r.history.length - 1] || {};
    const files = fs.map((f, i) => `<span class="filechip">
        <span class="file">${I.file}${esc(dlName(f))}${f.signed ? '<span class="sgbadge">unterschrieben</span>' : ''}</span>
        ${!f.signed && r.status !== 'erledigt' ? `<button type="button" class="fsign" data-sact="sign|${r.id}|${i}" aria-label="${esc(dlName(f))} unterschreiben">${pen}<span>Unterschreiben</span></button>` : ''}
        <button type="button" class="fsign" data-sact="dl|${r.id}|${i}" title="Herunterladen" aria-label="${esc(dlName(f))} herunterladen">${down}<span>Herunterladen</span></button>
        ${r.status !== 'erledigt' ? `<button type="button" class="fdel" data-sact="rmfile|${r.id}|${i}" title="Datei entfernen" aria-label="${esc(dlName(f))} entfernen">${trash}</button>` : ''}
      </span>`).join('');
    const ago = r.erledigtAm ? Math.max(0, signDays() - Math.floor((Date.now() - new Date(r.erledigtAm)) / 864e5)) : 0;
    return `<div class="sitem" ${r.status !== 'erledigt' ? `data-drop="sign:${r.id}" data-drop-label="${esc(r.title)}"` : ''}>
      <div class="sitem-h"><div style="min-width:0"><div class="sitem-t">${esc(r.title)}${r.datevNr ? ` <span class="sm muted">· DATEV ${esc(r.datevNr)}</span>` : ''}</div>
        <div class="sm muted">Unterschrift: ${esc([d.signer, d.signer2].filter(Boolean).join(', ') || '–')}${d.notiz ? ' · ' + esc(d.notiz) : ''}</div></div>
        <span class="badge ${({ offen: 'st-mandant', unterschrieben: 'st-geprueft', erledigt: 'st-entwurf' })[r.status]}">${esc(({ offen: 'Zu unterschreiben', unterschrieben: 'Unterschrieben', erledigt: 'Im DMS' })[r.status])}</span></div>
      <div class="files">${files || '<span class="sm muted">Noch kein Dokument.</span>'}</div>
      <div class="sitem-f"><span class="sm muted">${esc(last.t || '')} · ${esc(last.by || '')} · ${fmtDT(last.at)}${r.status === 'erledigt' ? ` · wird in ${ago} Tag(en) aus SharePoint gelöscht` : ''}</span>
        <span class="row">
          ${r.status !== 'erledigt' ? `<span class="btn sm up">${I.up}Weiteres PDF<input type="file" accept=".pdf,application/pdf" multiple data-sadd="${r.id}" aria-label="Weiteres PDF für ${esc(r.title)}"></span>` : ''}
          ${r.status === 'unterschrieben' ? `<button class="btn sm" data-sact="dlall|${r.id}">${down}Alle herunterladen</button><button class="btn sm primary" data-sact="done|${r.id}">Ins DMS übernommen</button>` : ''}
          ${r.status === 'erledigt' ? `<button class="btn sm" data-sact="reopen|${r.id}">Wieder öffnen</button>` : ''}
          <button class="iconbtn rowdel" data-sact="del|${r.id}" title="Vorgang löschen" aria-label="Vorgang ${esc(r.title)} löschen">${trash}</button>
        </span></div>
    </div>`;
  }).join('');
  return `<div class="card">
    <div class="card-h"><div><div class="card-t">Unterschriften</div><div class="sm muted">PDF aus dem DATEV DMS hierher ziehen, am iPad unterschreiben lassen, die unterschriebene Fassung zurück ins DMS legen</div></div>
      <div class="row"><label class="sr" for="sq">Suche</label><input id="sq" class="inp search" type="search" placeholder="Mandant, DATEV-Nr., Datei …" value="${esc(S.sq)}">
      <span class="btn primary up">${I.plus}PDF hinzufügen<input type="file" accept=".pdf,application/pdf" multiple data-snew aria-label="PDF zum Unterschreiben hinzufügen"></span></div></div>
    <div class="card-b" style="display:flex;flex-direction:column;gap:14px">
      <div class="szone" data-drop="sign-new" data-drop-label="Neuer Vorgang">${I.up}<div><b>PDF aus dem DMS hierher ziehen</b><div class="sm muted">oder über „PDF hinzufügen“ auswählen · danach den Mandanten zuordnen</div></div></div>
      <div class="stabs" role="tablist">${SFILTER.map(([k, l]) => `<button role="tab" aria-selected="${S.sfilter === k}" class="${S.sfilter === k ? 'on' : ''}" data-sfilter="${k}">${l}<span class="cnt">${cnt(k)}</span></button>`).join('')}</div>
      ${items ? `<div class="slist">${items}</div>` : `<div class="empty">${({ offen: 'Nichts zu unterschreiben.', unterschrieben: 'Keine unterschriebenen Dokumente, die noch ins DMS müssen.', erledigt: 'Keine erledigten Vorgänge.' })[S.sfilter]}</div>`}
      <div class="fhint"><b>So geht’s:</b> 1. PDF im DATEV DMS exportieren und hier ablegen · 2. Am iPad „Unterschreiben“ · 3. Im Reiter „Unterschrieben“ auf „Herunterladen“ und die Datei ins DMS ziehen · 4. „Ins DMS übernommen“. Ablage in SharePoint, Bibliothek „${LIB_NAME}“, Ordner „_Unterschriften“. Erledigte Vorgänge werden nach ${signDays()} Tagen gelöscht.</div>
    </div></div>`;
}

const pdfOnly = files => files.filter(f => {
  if (!/\.pdf$/i.test(f.name)) { toast(`${f.name}: Zum Unterschreiben bitte ein PDF verwenden (im DMS „Als PDF speichern“).`, 'err'); return false; }
  if (f.size > (C.maxUploadMB || 25) * 1048576) { toast(`${f.name}: zu groß (max. ${C.maxUploadMB || 25} MB)`, 'err'); return false; }
  return true;
});

function dlgSignNew(files) {
  files = pdfOnly(files || []);
  if (!files.length) return;
  const opts = S.recs.map(r => `<option value="${esc(r.title)}">${r.datevNr ? 'DATEV ' + esc(r.datevNr) : esc(SC.TYPES[r.typ] ? SC.TYPES[r.typ].label : '')}</option>`).join('');
  openDlg(`<form method="dialog"><div class="dlg-h">Dokument zum Unterschreiben</div>
    <div class="dlg-b">
      <div class="sm">${files.map(f => `<div>${I.file} ${esc(f.name)}</div>`).join('')}</div>
      <div class="f"><label for="s-m">Mandant<span class="req">*</span></label><input id="s-m" list="s-ml" autocomplete="off" placeholder="Name oder Firma"><datalist id="s-ml">${opts}</datalist></div>
      <div class="f"><label for="s-nr">DATEV-Mandantennummer</label><input id="s-nr" inputmode="numeric" autocomplete="off"></div>
      <div class="grid">
        <div class="f"><label for="s-p1">Unterschreibende Person<span class="req">*</span></label><input id="s-p1" autocomplete="off"></div>
        <div class="f"><label for="s-p2">Zweite Person (optional)</label><input id="s-p2" autocomplete="off" placeholder="z. B. Ehegatte"></div>
      </div>
      <div class="f"><label for="s-n">Notiz</label><input id="s-n" autocomplete="off" placeholder="z. B. Vollmacht und SEPA-Mandat"></div>
    </div>
    <div class="dlg-f"><button type="button" class="btn" data-close>Abbrechen</button><button class="btn primary" id="s-ok">Anlegen</button></div></form>`);
  const m = $('#s-m'), p1 = $('#s-p1'), nr = $('#s-nr'); let auto = true;
  p1.addEventListener('input', () => { auto = !p1.value; });
  m.addEventListener('input', () => {
    const r = S.recs.find(x => x.title === m.value.trim());
    if (r) {
      const d = r.data || {};
      if (r.datevNr && !nr.value) nr.value = r.datevNr;
      if (!$('#s-p2').value && d.p_nachname) $('#s-p2').value = [d.p_vorname, d.p_nachname].filter(Boolean).join(' ');
      if (auto) p1.value = r.typ === 'gmbh' ? (Array.isArray(d.gf) && d.gf[0] ? [d.gf[0].vorname, d.gf[0].nachname].filter(Boolean).join(' ') : '') : [d.titel, d.vorname, d.nachname].filter(Boolean).join(' ');
    } else if (auto) p1.value = /\b(gmbh|ug|ag|kg|ohg|gbr|e\.k\.)\b/i.test(m.value) ? '' : m.value;
  });
  $('#s-ok').addEventListener('click', async e => {
    e.preventDefault();
    const info = { mandant: m.value.trim(), datevNr: nr.value.trim(), signer: p1.value.trim(), signer2: $('#s-p2').value.trim(), notiz: $('#s-n').value.trim() };
    if (!info.mandant) return m.focus();
    if (!info.signer) return p1.focus();
    if (info.datevNr && !/^\d{1,7}$/.test(info.datevNr)) { toast('DATEV-Mandantennummer: nur Ziffern (max. 7)', 'err'); return nr.focus(); }
    closeDlg();
    await createSign(info, files);
  });
}

async function createSign(info, files) {
  const at = nowIso();
  const rec = { kind: 'sign', id: uid(), typ: 'unterschrift', status: 'offen', title: info.mandant, datevNr: info.datevNr, pct: 0,
    data: { signer: info.signer, signer2: info.signer2, notiz: info.notiz }, open: {}, docs: { [SIGN_KEY]: { files: [] } },
    history: [{ at, by: S.user.name, t: 'Vorgang angelegt' }], createdAt: at, createdBy: S.user.name, updatedAt: at, updatedBy: S.user.name };
  rec.folder = `_Unterschriften/${at.slice(0, 10)} ${safeName(rec.title)} ${rec.id.slice(-4)}`;
  try { await S.store.create(rec); } catch (e) { return toast('Anlegen fehlgeschlagen: ' + e.message, 'err'); }
  S.signs.push(rec); S.sfilter = 'offen';
  if (S.view !== 'signs') go('#/u'); else render();
  await addSignFiles(rec, files);
  const fs = signFiles(rec);
  if (fs.length === 1 && window.SIGN) SIGN.open(rec, SIGN_KEY, 0);
}

async function addSignFiles(rec, files) {
  files = pdfOnly(files || []);
  const added = [];
  for (const f of files) {
    toast(`Lade „${f.name}“ hoch …`);
    try {
      const meta = await S.store.upload(rec, SIGN_KEY, f);
      const ds = rec.docs[SIGN_KEY] = rec.docs[SIGN_KEY] || { files: [] };
      ds.files = [...(ds.files || []), { ...meta, at: nowIso(), by: S.user.name }];
      added.push(f.name);
    } catch (e) { toast(`Upload fehlgeschlagen (${f.name}): ${e.message}`, 'err'); }
  }
  if (added.length) { delete rec.erledigtAm; touchSign(rec, 'Dokument hinzugefügt: ' + added.join(', ')); S.sfilter = rec.status; toast('Hochgeladen', 'ok'); }
  if (S.view === 'signs') render();
}

async function signDownload(rec, f) {
  const buf = await S.store.download(f);
  const u = URL.createObjectURL(new Blob([buf], { type: 'application/pdf' }));
  const a = document.createElement('a'); a.href = u; a.download = dlName(f); document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 60000);
}

async function signAction(spec, btn) {
  const [act, id, i] = spec.split('|'), rec = S.signs.find(r => r.id === id); if (!rec) return;
  const f = signFiles(rec)[+i];
  switch (act) {
    case 'sign': return f && SIGN.open(rec, SIGN_KEY, +i);
    case 'dl':
      try { btn.disabled = true; await signDownload(rec, f); touchSign(rec, 'Heruntergeladen: ' + dlName(f)); }
      catch (e) { toast('Herunterladen fehlgeschlagen: ' + e.message, 'err'); }
      btn.disabled = false; return;
    case 'dlall':
      btn.disabled = true;
      try { for (const x of signFiles(rec)) { await signDownload(rec, x); await new Promise(r => setTimeout(r, 400)); } touchSign(rec, 'Alle Dokumente heruntergeladen'); }
      catch (e) { toast('Herunterladen fehlgeschlagen: ' + e.message, 'err'); }
      btn.disabled = false; return;
    case 'rmfile': {
      if (!f || !await confirmDlg('Datei entfernen', `„${dlName(f)}“ entfernen? Die Datei wird in SharePoint gelöscht.`, 'Entfernen')) return;
      let how; try { how = await S.store.removeFile(f); } catch (e) { return toast('Entfernen fehlgeschlagen: ' + e.message, 'err'); }
      if (f.id) removedIds.add(f.id);
      rec.docs[SIGN_KEY].files = signFiles(rec).filter(x => x !== f);
      touchSign(rec, 'Datei entfernt: ' + dlName(f));
      toast(how === 'markiert' ? 'Entfernt. In SharePoint als „ENTFERNT_…“ markiert.' : 'Datei entfernt', 'ok');
      return render();
    }
    case 'done':
      if (!await confirmDlg('Ins DMS übernommen', `Liegen alle unterschriebenen Dokumente von „${rec.title}“ im DATEV DMS? Der Vorgang wird als erledigt markiert und nach ${signDays()} Tagen aus SharePoint gelöscht.`, 'Ja, erledigt')) return;
      rec.erledigtAm = nowIso(); touchSign(rec, 'Ins DATEV DMS übernommen'); toast('Erledigt', 'ok'); return render();
    case 'reopen':
      delete rec.erledigtAm; touchSign(rec, 'Wieder geöffnet'); S.sfilter = rec.status; return render();
    case 'del': {
      const unsigned = rec.status !== 'erledigt';
      if (!await confirmDlg('Vorgang löschen', `„${rec.title}“ mit ${signFiles(rec).length} Datei(en) aus SharePoint löschen?${unsigned ? ' Der Vorgang ist noch nicht als „Ins DMS übernommen“ markiert.' : ''}`, 'Löschen')) return;
      btn.disabled = true;
      try { await S.store.deleteRec(rec); S.signs = S.signs.filter(r => r !== rec); toast('Vorgang gelöscht', 'ok'); render(); }
      catch (e) { btn.disabled = false; toast(e.status === 403 ? 'Löschen dürfen nur Besitzer der Website (Kanzleileitung). Erledigte Vorgänge werden automatisch gelöscht, sobald die Kanzleileitung die App öffnet.' : e.message, 'err'); }
      return;
    }
  }
}

/* Erledigte Vorgänge nach Frist löschen (klappt nur mit Löschrecht; sonst beim nächsten Start der Kanzleileitung) */
let cleaning = false;
async function cleanupSigns() {
  if (cleaning) return; cleaning = true;
  const limit = Date.now() - signDays() * 864e5;
  for (const r of S.signs.filter(x => x.erledigtAm && new Date(x.erledigtAm).getTime() < limit)) {
    try { await S.store.deleteRec(r); S.signs = S.signs.filter(x => x !== r); }
    catch (e) { if (e.status === 403) break; console.warn('Aufräumen', e); }
  }
  cleaning = false;
}

/* ================= Demo-Daten ================= */
function demoSeed() {
  const d = n => { const x = new Date(); x.setDate(x.getDate() - n); return x.toISOString(); };
  const day = n => d(n).slice(0, 10);
  const base = (id, typ, status, data, extra = {}) => {
    const rec = { id, typ, status, data, open: {}, docs: {}, history: [{ at: d(extra.age || 1), by: 'Xenia Peter', t: 'Aufnahme angelegt' }], createdAt: d(extra.age || 1), createdBy: 'Xenia Peter', updatedAt: d(extra.upd || 0), updatedBy: 'Xenia Peter', rev: 1, ...extra };
    delete rec.age; delete rec.upd;
    rec.title = LG.computeTitle(rec); rec.folder = `${rec.createdAt.slice(0, 10)} ${safeName(rec.title)} ${id.slice(-4)}`; rec.pct = LG.evaluate(rec).pct; return rec;
  };
  const a = base('demo1hofm', 'gmbh', 'entwurf', {
    firma: 'Hofmann Haustechnik GmbH', rechtsform: 'GmbH', strasse: 'Industriestraße 12', plz: '94315', ort: 'Straubing', registergericht: 'Amtsgericht Straubing',
    wj: 'Kalenderjahr', email: 't.hofmann@beispiel.de', branche: 'Sanitär, Heizung, Klima',
    gf: [{ anrede: 'Herr', vorname: 'Thomas', nachname: 'Hofmann', wohnort: 'Straubing', staatsang: 'deutsch', email: 't.hofmann@beispiel.de' }],
    gs: [{ name: 'Thomas Hofmann', anteil: '60', wb: 'ja', wohnort: 'Straubing', staatsang: 'deutsch' }, { name: 'Maria Hofmann', anteil: '40', wb: 'ja' }],
    finanzamt: 'Straubing', leistungen: ['Finanzbuchhaltung', 'Lohnabrechnung', 'Jahresabschluss', 'Betriebliche Steuererklärungen'], verguetung: 'Pauschalvereinbarung'
  }, { age: 0, upd: 0 });
  a.open = { hrnr: true, gruendung: true, 'doc:hr': true, 'doc:gv': true, 'doc:gsl': true, 'doc:ausweis': true };
  const b = base('demo2bran', 'freiberufler', 'mandant', {
    anrede: 'Frau', vorname: 'Laura', nachname: 'Brandl', geburtsdatum: '1991-04-17', geburtsort: 'Regensburg', staatsang: 'deutsch', beruf: 'Grafikdesignerin',
    strasse: 'Am Stadtpark 4', plz: '94315', ort: 'Straubing', email: 'laura.brandl@beispiel.de', telefon: '0171 0000000', familienstand: 'ledig', konfession: 'keine',
    taetigkeit: 'Grafikdesign und Illustration', art: 'freiberuflich (§ 18 EStG)', beginn: day(-30), umsatzLfd: '8.000', umsatzFolge: '42.000', kleinunternehmer: 'nein', versteuerung: 'Ist-Versteuerung',
    gewinnermittlung: 'Einnahmen-Überschuss-Rechnung', fragebogen: 'übernimmt ProTax', finanzamt: 'Straubing', einkuenfte: ['Selbständige Arbeit'],
    leistungen: ['Finanzbuchhaltung', 'Einkommensteuererklärung', 'Existenzgründungsberatung'], mandatAb: day(-30), verguetung: 'nach StBVV', auftrag: 'verschickt', vollmacht: 'offen'
  }, { age: 6, upd: 3 });
  b.open = { stid: true, iban: true, kontoinhaber: true, sepa: true, 'doc:ausweis': true, 'doc:nachweis': true, 'doc:bescheid': true };
  b.history.push({ at: d(3), by: 'Xenia Peter', t: 'E-Mail an Mandanten erstellt (7 offene Punkte)' }, { at: d(3), by: 'Xenia Peter', t: 'Status: Beim Mandanten' });
  const c = base('demo3wagn', 'privat', 'eingereicht', {
    anrede: 'Herr', titel: 'Dr.', vorname: 'Thomas', nachname: 'Wagner', geburtsdatum: '1968-09-02', geburtsort: 'München', staatsang: 'deutsch', beruf: 'Zahnarzt',
    strasse: 'Lindenweg 9', plz: '94377', ort: 'Steinach', email: 'dr.wagner@beispiel.de', familienstand: 'verheiratet', familienstandSeit: '1996-06-15', konfession: 'römisch-katholisch',
    p_vorname: 'Sabine', p_nachname: 'Wagner', p_geburtsdatum: '1970-03-11', p_konfession: 'römisch-katholisch', veranlagung: 'Zusammenveranlagung',
    kinder: [{ vorname: 'Lena', geburtsdatum: '2008-05-20', kindergeld: 'ja' }],
    stid: '86095742719', stnr: '162/123/45678', finanzamt: 'Straubing', einkuenfte: ['Nichtselbständige Arbeit', 'Kapitalvermögen', 'Vermietung und Verpachtung'],
    identPerson: 'Dr. Thomas Wagner', identArt: 'persönlich mit Originaldokument', ausweisArt: 'Personalausweis', ausweisNr: 'L01X00T47', behoerde: 'Stadt München', ausweisGueltig: '2031-03-14', pep: 'nein', risiko: 'normal', identAm: day(10), identVon: 'Xenia Peter',
    iban: 'DE89 3704 0044 0532 0130 00', kontoinhaber: 'Dr. Thomas Wagner', sepa: 'erteilt', sepaDatum: day(9),
    leistungen: ['Einkommensteuererklärung', 'Laufende Steuerberatung'], mandatAb: day(10), verguetung: 'nach StBVV', auftrag: 'unterschrieben', vollmacht: 'beantragt', datenschutz: true
  }, { age: 10, upd: 1 });
  c.docs = { ausweis: { state: 'papier' }, bescheid: { state: 'papier' }, auftragDoc: { state: 'papier' }, sepaDoc: { state: 'papier' } };
  c.history.push({ at: d(1), by: 'Xenia Peter', t: 'Status: Eingereicht' });
  [a, b, c].forEach(r => { r.pct = LG.evaluate(r).pct; });
  return [a, b, c];
}
