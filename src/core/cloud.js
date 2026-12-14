// Google Drive / Google Sheets and Microsoft OneDrive: sign in (OAuth 2 + PKCE, no server needed),
// list spreadsheets, open them in the Excel editor and write every save back to the cloud file.
import { Capacitor, CapacitorHttp } from '@capacitor/core';
import { App } from '@capacitor/app';
import { CLOUD_IDS, GOOGLE } from '../cloud-config.js';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const GSHEET = 'application/vnd.google-apps.spreadsheet';
const GOOGLE_NATIVE = { excel: GSHEET, word: 'application/vnd.google-apps.document', ppt: 'application/vnd.google-apps.presentation' };
const MIME = { xlsx: XLSX_MIME, docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', pdf: 'application/pdf', csv: 'text/csv' };

export const PROVIDERS = {
  google: {
    name: 'Google Sheets', short: 'Google',
    auth: 'https://accounts.google.com/o/oauth2/v2/auth', token: 'https://oauth2.googleapis.com/token',
    redirect: 'com.officemate.app:/oauth2redirect',
    scope: 'openid email https://www.googleapis.com/auth/drive' + (GOOGLE.scope === 'full' ? '' : '.file'),
    extra: { access_type: 'offline', prompt: 'consent' },
  },
  microsoft: {
    name: 'Microsoft OneDrive', short: 'OneDrive',
    auth: 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize', token: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
    redirect: 'com.officemate.app://auth',
    scope: 'offline_access User.Read Files.ReadWrite',
    extra: { prompt: 'select_account' },
  },
};

/* ---------- client IDs: built in (cloud-config.js) or entered in Settings ---------- */
export function clientId(p) {
  try { const o = JSON.parse(localStorage.getItem('om.cloud.ids') || '{}'); if (o[p]) return o[p]; } catch { /* ignore */ }
  return CLOUD_IDS[p] || '';
}
/** True when the ID ships inside the app (cloud-config.js): users then just tap Sign in. */
export const builtIn = (p) => !!CLOUD_IDS[p];
export const pickerBuiltIn = () => !!(GOOGLE.apiKey && GOOGLE.projectNumber);
export function setClientId(p, id) {
  const o = JSON.parse(localStorage.getItem('om.cloud.ids') || '{}'); o[p] = (id || '').trim(); localStorage.setItem('om.cloud.ids', JSON.stringify(o));
}

/* ---------- accounts ---------- */
const AKEY = (p) => 'om.cloud.acct.' + p;
export function account(p) { try { return JSON.parse(localStorage.getItem(AKEY(p)) || 'null'); } catch { return null; } }
const saveAccount = (p, a) => localStorage.setItem(AKEY(p), JSON.stringify(a));
export function signOut(p) { localStorage.removeItem(AKEY(p)); }

/** The installed APK must know the com.officemate.app:// return address (APK 1.6.0+). */
export async function canSignIn() {
  if (!Capacitor.isNativePlatform()) return true;
  try { const i = await App.getInfo(); return +i.build >= 6; } catch { return false; }
}

const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const rand = (n = 48) => b64url(crypto.getRandomValues(new Uint8Array(n)));

export async function signIn(p) {
  const P = PROVIDERS[p], id = clientId(p);
  if (!id) throw new Error('NO_CLIENT_ID');
  const verifier = rand(48), state = p + '.' + rand(12);
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  localStorage.setItem('om.cloud.pending', JSON.stringify({ p, verifier, state, t: Date.now() }));
  const q = new URLSearchParams({ client_id: id, redirect_uri: P.redirect, response_type: 'code', scope: P.scope, state, code_challenge: challenge, code_challenge_method: 'S256', ...P.extra });
  // Leaving the app's own origin makes Capacitor open the system browser; the sign-in page sends the
  // user back with com.officemate.app://… which arrives as an appUrlOpen event (handleRedirect).
  window.location.href = P.auth + '?' + q;
}

/** Native HTTP for the token endpoints (they do not allow browser cross-origin calls). */
async function postForm(url, data) {
  if (Capacitor.isNativePlatform()) {
    const r = await CapacitorHttp.request({ url, method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, data });
    const body = typeof r.data === 'string' ? JSON.parse(r.data || '{}') : r.data;
    if (r.status >= 400) throw new Error(body.error_description || body.error || 'HTTP ' + r.status);
    return body;
  }
  const r = await fetch(url, { method: 'POST', body: new URLSearchParams(data) });
  const body = await r.json(); if (!r.ok) throw new Error(body.error_description || body.error || 'HTTP ' + r.status);
  return body;
}

export const isRedirect = (url) => /^com\.officemate\.app:\/\/?(oauth2redirect|auth)/.test(url || '');

/** Finish signing in. Returns the provider id. */
export async function handleRedirect(url) {
  const u = new URL(url.replace(/^com\.officemate\.app:\/*/, 'https://x/'));
  const pend = JSON.parse(localStorage.getItem('om.cloud.pending') || 'null');
  localStorage.removeItem('om.cloud.pending');
  const err = u.searchParams.get('error'); if (err) throw new Error(u.searchParams.get('error_description') || err);
  if (!pend || pend.state !== u.searchParams.get('state')) throw new Error('Sign-in expired, please try again');
  const P = PROVIDERS[pend.p];
  const tok = await postForm(P.token, { client_id: clientId(pend.p), grant_type: 'authorization_code', code: u.searchParams.get('code'), redirect_uri: P.redirect, code_verifier: pend.verifier, ...(pend.p === 'microsoft' ? { scope: P.scope } : {}) });
  const acct = { access: tok.access_token, refresh: tok.refresh_token, exp: Date.now() + (tok.expires_in - 60) * 1000 };
  saveAccount(pend.p, acct);
  try {
    if (pend.p === 'google') { const me = await api('google', 'https://www.googleapis.com/drive/v3/about?fields=user'); acct.email = me.user?.emailAddress; acct.user = me.user?.displayName; }
    else { const me = await api('microsoft', 'https://graph.microsoft.com/v1.0/me'); acct.email = me.userPrincipalName || me.mail; acct.user = me.displayName; }
    saveAccount(pend.p, { ...account(pend.p), email: acct.email, user: acct.user });
  } catch { /* the name is only cosmetic */ }
  return pend.p;
}

async function accessToken(p) {
  const a = account(p); if (!a) throw new Error('NOT_SIGNED_IN');
  if (Date.now() < a.exp) return a.access;
  if (!a.refresh) { signOut(p); throw new Error('NOT_SIGNED_IN'); }
  try {
    const t = await postForm(PROVIDERS[p].token, { client_id: clientId(p), grant_type: 'refresh_token', refresh_token: a.refresh, ...(p === 'microsoft' ? { scope: PROVIDERS[p].scope } : {}) });
    const n = { ...a, access: t.access_token, refresh: t.refresh_token || a.refresh, exp: Date.now() + (t.expires_in - 60) * 1000 };
    saveAccount(p, n); return n.access;
  } catch (e) { signOut(p); throw new Error('NOT_SIGNED_IN'); }
}

/** Authorised fetch; returns JSON (or the Response when raw). */
async function api(p, url, opts = {}, raw = false) {
  const tok = await accessToken(p);
  const r = await fetch(url, { ...opts, headers: { ...(opts.headers || {}), Authorization: 'Bearer ' + tok } });
  if (r.status === 401) { const a = account(p); if (a) saveAccount(p, { ...a, exp: 0 }); }
  if (!r.ok) { let m = 'HTTP ' + r.status; try { const j = await r.json(); m = j.error?.message || m; } catch { /* ignore */ } throw new Error(m); }
  return raw ? r : r.status === 204 ? {} : r.json();
}

/* ---------- files ---------- */
const extOf = (n) => (/\.([a-z0-9]+)$/i.exec(n || '') || [])[1]?.toLowerCase() || '';

/** Spreadsheets in the account, newest first: [{ id, name, mtime, size, mime }] */
export async function listSheets(p) {
  if (p === 'google') {
    const q = encodeURIComponent(`(mimeType='${GSHEET}' or mimeType='${XLSX_MIME}' or mimeType='text/csv') and trashed=false`);
    const out = []; let page = '';
    for (let i = 0; i < 5; i++) {
      const j = await api('google', `https://www.googleapis.com/drive/v3/files?q=${q}&orderBy=modifiedTime desc&pageSize=200&fields=nextPageToken,files(id,name,mimeType,modifiedTime,size)${page ? '&pageToken=' + page : ''}`);
      out.push(...j.files.map(f => ({ id: f.id, name: f.name, mime: f.mimeType, mtime: Date.parse(f.modifiedTime), size: +f.size || 0, native: f.mimeType === GSHEET })));
      if (!j.nextPageToken) break; page = j.nextPageToken;
    }
    return out;
  }
  const out = new Map();
  for (const q of ['.xlsx', '.xls', '.csv']) {
    const j = await api('microsoft', `https://graph.microsoft.com/v1.0/me/drive/root/search(q='${encodeURIComponent(q)}')?$top=200&$select=id,name,size,lastModifiedDateTime,file,parentReference`);
    for (const f of j.value || []) if (f.file && ['xlsx', 'xls', 'xlsm', 'csv'].includes(extOf(f.name))) out.set(f.id, { id: f.id, name: f.name, mime: f.file.mimeType, mtime: Date.parse(f.lastModifiedDateTime), size: f.size || 0, folder: (f.parentReference?.path || '').replace(/^\/drive\/root:?/, '') || '/' });
  }
  return [...out.values()].sort((a, b) => b.mtime - a.mtime);
}

/** Download a cloud file as a File tagged with .cloud (so saves go back to it). */
export async function download(p, f) {
  let blob, name = f.name;
  if (p === 'google') {
    if (f.native) { blob = await (await api('google', `https://www.googleapis.com/drive/v3/files/${f.id}/export?mimeType=${encodeURIComponent(XLSX_MIME)}`, {}, true)).blob(); name = f.name.replace(/\.xlsx$/i, '') + '.xlsx'; }
    else blob = await (await api('google', `https://www.googleapis.com/drive/v3/files/${f.id}?alt=media`, {}, true)).blob();
  } else {
    const j = await api('microsoft', `https://graph.microsoft.com/v1.0/me/drive/items/${f.id}?$select=id,name,@microsoft.graph.downloadUrl`);
    const r = await fetch(j['@microsoft.graph.downloadUrl']); if (!r.ok) throw new Error('HTTP ' + r.status); blob = await r.blob();
  }
  const file = new File([blob], name, { type: XLSX_MIME });
  file.cloud = { p, id: f.id, native: !!f.native, name: f.name };
  return file;
}

/** Write a saved file back to its cloud copy. Returns the (possibly new) cloud ref. */
export async function upload(cloud, blob, ext) {
  const mime = MIME[ext] || 'application/octet-stream';
  if (cloud.p === 'google') {
    // A Google Sheet is converted from the uploaded .xlsx (its content is replaced); an .xlsx in Drive stays .xlsx.
    await api('google', `https://www.googleapis.com/upload/drive/v3/files/${cloud.id}?uploadType=media`, { method: 'PATCH', headers: { 'Content-Type': mime }, body: blob });
    return cloud;
  }
  const j = await api('microsoft', `https://graph.microsoft.com/v1.0/me/drive/items/${cloud.id}/content`, { method: 'PUT', headers: { 'Content-Type': mime }, body: blob });
  return { ...cloud, id: j.id || cloud.id };
}

/** Create a new cloud file from a local one (Google: converted to a Google Sheet/Doc/Slides). */
export async function createIn(p, blob, filename, kind) {
  const ext = extOf(filename), mime = MIME[ext] || 'application/octet-stream';
  if (p === 'google') {
    const target = GOOGLE_NATIVE[kind];
    const meta = { name: target ? filename.replace(/\.[^.]+$/, '') : filename, ...(target ? { mimeType: target } : {}) };
    const fd = new FormData();
    fd.append('metadata', new Blob([JSON.stringify(meta)], { type: 'application/json' }));
    fd.append('file', new Blob([blob], { type: mime }));
    const j = await api('google', 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,mimeType', { method: 'POST', body: fd });
    return { p, id: j.id, native: j.mimeType === GSHEET || !!target, name: j.name };
  }
  const j = await api('microsoft', `https://graph.microsoft.com/v1.0/me/drive/root:/OfficeMate/${encodeURIComponent(filename)}:/content?@microsoft.graph.conflictBehavior=rename`, { method: 'PUT', headers: { 'Content-Type': mime }, body: blob });
  return { p, id: j.id, native: false, name: j.name };
}

/* ---------- Google Picker (drive.file: the user chooses which sheets OfficeMate may use) ---------- */
export const googleNeedsPicker = () => GOOGLE.scope !== 'full';
function gSetting(k) { try { const o = JSON.parse(localStorage.getItem('om.cloud.ids') || '{}'); if (o['g_' + k]) return o['g_' + k]; } catch { /* ignore */ } return GOOGLE[k] || ''; }
export const googlePickerKeys = () => ({ apiKey: gSetting('apiKey'), projectNumber: gSetting('projectNumber') });
export function setGooglePickerKeys(apiKey, projectNumber) { const o = JSON.parse(localStorage.getItem('om.cloud.ids') || '{}'); o.g_apiKey = (apiKey || '').trim(); o.g_projectNumber = (projectNumber || '').trim(); localStorage.setItem('om.cloud.ids', JSON.stringify(o)); }
let pickerLoaded = null;
const loadPicker = () => pickerLoaded || (pickerLoaded = new Promise((res, rej) => {
  const sc = document.createElement('script'); sc.src = 'https://apis.google.com/js/api.js';
  sc.onload = () => window.gapi.load('picker', { callback: res, onerror: rej }); sc.onerror = () => { pickerLoaded = null; rej(new Error('Could not load Google Picker (offline?)')); };
  document.head.appendChild(sc);
}));
/** Shows Google's file chooser; resolves with a sheet { id, name, mime, native } or null. */
export async function pickGoogleSheet() {
  const { apiKey, projectNumber } = googlePickerKeys();
  if (!apiKey || !projectNumber) throw new Error('NO_PICKER_KEYS');
  const token = await accessToken('google'); await loadPicker();
  const G = window.google.picker;
  return new Promise((resolve) => {
    const view = new G.DocsView(G.ViewId.SPREADSHEETS).setMode(G.DocsViewMode.LIST);
    const picker = new G.PickerBuilder().addView(view).setOAuthToken(token).setDeveloperKey(apiKey).setAppId(projectNumber)
      .setSize(window.innerWidth, window.innerHeight).hideTitleBar()
      .setCallback((d) => {
        if (d.action === G.Action.PICKED) { const f = d.docs[0]; resolve({ id: f.id, name: f.name, mime: f.mimeType, native: f.mimeType === GSHEET, mtime: f.lastEditedUtc || Date.now(), size: f.sizeBytes || 0 }); }
        else if (d.action === G.Action.CANCEL) resolve(null);
      }).build();
    picker.setVisible(true);
  });
}

/** Link to the file in the provider's own app / website. */
export const webLink = (c) => c.p === 'google' ? (c.native ? `https://docs.google.com/spreadsheets/d/${c.id}/edit` : `https://drive.google.com/file/d/${c.id}/view`) : null;
