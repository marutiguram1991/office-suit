import '@fontsource-variable/inter';
import './styles.css';
import './themes.css';
import './polish.css';
import { Capacitor } from '@capacitor/core';
import { App } from '@capacitor/app';
import { StatusBar, Style } from '@capacitor/status-bar';
import { icon, h, esc, toast, sheet, confirm, prompt, closeTopOverlay, overlayStack, dialog, withLoading, form, haptic } from './core/ui.js';
import { SchemeTonalSpot, Hct, argbFromHex, hexFromArgb, MaterialDynamicColors as MDC } from '@material/material-color-utilities';
import { morphOpen, morphClose, rowOut, flash, countUp, themeReveal, stretchOverscroll, scrollReveal, watchOverlays, karaoke, starPop } from './core/motion.js';
import { fileIcon, installSprite, scene, fan } from './core/art.js';
import { leave } from './core/leave.js';
import { setLanguage } from './core/i18n.js';
import { snapshot, snapshotSoon, pictureOf, pictureNow } from './core/preview.js';
import { listRecent, getMeta, removeRecent, patchRecent, getBlob, getSettings, setSetting, clearRecent, newId, upsertRecent, putBlob, trashRecent, restoreTrash, purgeTrash, emptyTrash, autoPurgeTrash, listTrash, trashDaysLeft, listVersions, getVersion, deleteVersion, keepVersion, versionsUsage, dropAllVersions } from './core/store.js';
import { pickFiles, ACCEPT, kindOf, fmtDate, fmtSize, saveToDevice, shareFile, readUri, extOf, baseName, isNative, FileInfo } from './core/io.js';
import { TEMPLATES } from './templates.js';
import * as Lock from './core/lock.js';
import { initUpdater, checkForUpdate, APP_VERSION, isPlayBuild, offerReadyUpdate } from './core/updater.js';
let PLAY = false; isPlayBuild().then(v => { PLAY = v; });

/* ---------------- Lightweight UI Language (EN / MR / HI) ---------------- */
const I18N = {
  en: { home: 'Home', files: 'Files', apps: 'Apps', me: 'Me', recent: 'Recent', starred: 'Starred', phone: 'On phone', search: 'Search documents', select: 'Select', appearance: 'Appearance', language: 'Language', backup: 'Backup & Restore', exportZip: 'Export backup (.zip)', importZip: 'Restore backup (.zip)', editing: 'Editing', storage: 'Storage', about: 'About', clearRecent: 'Clear recent files', newBtn: 'New', offline: 'Offline office · no account needed' },
  mr: { home: 'होम', files: 'फाईल्स', apps: 'ॲप्स', me: 'मी', recent: 'अलीकडील', starred: 'स्टार', phone: 'फोनवर', search: 'दस्तऐवज शोधा', select: 'निवडा', appearance: 'दिसणे', language: 'भाषा', backup: 'बॅकअप आणि रिस्टोअर', exportZip: 'बॅकअप घ्या (.zip)', importZip: 'बॅकअप रिस्टोअर (.zip)', editing: 'संपादन', storage: 'स्टोरेज', about: 'ॲपबद्दल', clearRecent: 'अलीकडील फाईल्स साफ करा', newBtn: 'नवीन', offline: 'ऑफलाइन ऑफिस · अकाउंटची गरज नाही' },
  hi: { home: 'होम', files: 'फ़ाइलें', apps: 'ऐप्स', me: 'मैं', recent: 'हाल की', starred: 'स्टार', phone: 'फ़ोन पर', search: 'दस्तावेज़ खोजें', select: 'चुनें', appearance: 'दिखावट', language: 'भाषा', backup: 'बैकअप और रीस्टोर', exportZip: 'बैकअप लें (.zip)', importZip: 'बैकअप रीस्टोर (.zip)', editing: 'संपादन', storage: 'स्टोरेज', about: 'ऐप के बारे में', clearRecent: 'हाल की फ़ाइलें हटाएं', newBtn: 'नया', offline: 'ऑफलाइन ऑफिस · अकाउंट की जरूरत नहीं' },
};
const tr = (k) => (I18N[getSettings().lang || 'en']?.[k] ?? I18N.en[k] ?? k);

const PRIVACY_URL = 'https://marutiguram1991.github.io/office-suit/privacy-policy.html';
import * as Phone from './core/devicefiles.js';
import * as Cloud from './core/cloud.js';
import { UPDATE_BASE } from './update-config.js';
import JSZip from 'jszip';
import { originalGuard } from './core/original.js';

const app = document.getElementById('app');
const state = { tab: 'home', homeTab: 'recent', filter: 'all', sort: 'recent', query: '', editor: null, selectMode: false, selected: new Set() };

/* ---------------- Theme ---------------- */
// Android 16 (Material 3 Expressive) colours, made from one seed colour exactly like Android's dynamic colour
export const SEEDS = [['#3B5BDB', 'Blue'], ['#00897B', 'Teal'], ['#2E7D32', 'Green'], ['#E8710A', 'Orange'], ['#C2185B', 'Pink'], ['#7B4BC9', 'Purple'], ['#8D6E63', 'Brown'], ['#546E7A', 'Slate']];
const XVARS = ['--md-primary', '--md-on-primary', '--md-pc', '--md-on-pc', '--md-sc', '--md-on-sc', '--md-tc', '--md-on-tc', '--md-secondary', '--md-tertiary', '--bg', '--surface', '--surface-2', '--surface-3', '--text', '--muted', '--border', '--x-scl', '--x-inv', '--x-on-inv', '--x-inv-primary'];
export function schemeColors(seed, dark) {
  const sc = new SchemeTonalSpot(Hct.fromInt(argbFromHex(seed)), dark, 0.0), c = (k) => hexFromArgb(MDC[k].getArgb(sc));
  return [c('primary'), c('onPrimary'), c('primaryContainer'), c('onPrimaryContainer'), c('secondaryContainer'), c('onSecondaryContainer'), c('tertiaryContainer'), c('onTertiaryContainer'), c('secondary'), c('tertiary'),
    c('surface'), dark ? c('surfaceContainer') : c('surfaceContainerLowest'), c('surfaceContainerHigh'), c('surfaceContainerHighest'), c('onSurface'), c('onSurfaceVariant'), c('outlineVariant'), c('surfaceContainerLow'), c('inverseSurface'), c('inverseOnSurface'), c('inversePrimary')];
}
export function applyTheme() {
  if (!localStorage.getItem('om_ui16')) { localStorage.setItem('om_ui16', '1'); setSetting('uiStyle', 'x'); } // v2.13: everyone gets the new Android 16 look once
  if (!localStorage.getItem('om_clay')) { localStorage.setItem('om_clay', '1'); setSetting('uiStyle', 'clay'); } // v2.15: new Clay look once
  const t = getSettings().theme;
  const dark = t === 'dark' || (t === 'system' && matchMedia('(prefers-color-scheme: dark)').matches);
  const us = getSettings().uiStyle, clay = us === 'clay', ui = us === 'glass' || us === 'material' || us === 'modern' ? us : 'x';
  const root = document.documentElement;
  root.classList.toggle('dark', dark);
  root.classList.toggle('ui-glass', ui === 'glass'); root.classList.toggle('ui-material', ui === 'material' || ui === 'x'); root.classList.toggle('ui-modern', ui === 'modern'); root.classList.toggle('ui-x', ui === 'x'); root.classList.toggle('ui-clay', clay);
  let bar = ui === 'glass' ? (dark ? '#10121E' : '#E3E8FB') : ui === 'modern' ? (dark ? '#0B0C11' : '#F4F5F9') : (dark ? '#111318' : '#F7F6FD');
  if (ui === 'x' || ui === 'material') { const v = schemeColors(clay ? '#5B3FE0' : (getSettings().seed || SEEDS[0][0]), dark); XVARS.forEach((k, i) => root.style.setProperty(k, v[i])); bar = v[10];
    if (clay) { const C = dark ? ['#1B201C', '#262C27', '#2C332D', '#343C35', '#EEF1EA', '#A3AA9F', 'rgba(255,255,255,.07)'] : ['#E6EDE0', '#F4F6F0', '#EDF1E8', '#E3E9DD', '#15161A', '#6B7068', 'rgba(60,80,55,.10)'];
      ['--bg', '--surface', '--surface-2', '--surface-3', '--text', '--muted', '--border'].forEach((k, i) => root.style.setProperty(k, C[i])); bar = C[0]; } }
  else XVARS.forEach(k => root.style.removeProperty(k));
  document.querySelector('meta[name=theme-color]')?.setAttribute('content', bar);
  if (isNative()) {
    StatusBar.setStyle({ style: dark ? Style.Dark : Style.Light }).catch(() => {});
    StatusBar.setBackgroundColor({ color: bar }).catch(() => {});
  }
}
matchMedia('(prefers-color-scheme: dark)').addEventListener?.('change', applyTheme);

/* ---------------- Touch feedback: Material ripple / glass glow ---------------- */
const RIPPLE_SEL = '.btn, .cont-card, .q-item, .cat, .tool, .list-item, .file-row, .sheet-item, .bottom-nav button, .np-grid button, .np-actions button, .home-tabs button, .filter-btn, .style-pick button, .icon-btn';
document.addEventListener('pointerdown', (e) => {
  const host = e.target.closest?.(RIPPLE_SEL); if (!host || host.closest('.editor .grid-wrap')) return;
  const glass = document.documentElement.classList.contains('ui-glass');
  const r = host.getBoundingClientRect(), x = e.clientX - r.left, y = e.clientY - r.top;
  const d = 2 * Math.hypot(Math.max(x, r.width - x), Math.max(y, r.height - y));
  if (getComputedStyle(host).position === 'static') host.style.position = 'relative';
  host.classList.add('rpl');
  const sp = document.createElement('span'); sp.className = glass ? 'glow' : 'ripple';
  const size = glass ? Math.max(r.width, r.height) * 1.1 : d;
  sp.style.cssText = `width:${size}px;height:${size}px;left:${x - size / 2}px;top:${y - size / 2}px`;
  host.appendChild(sp); setTimeout(() => sp.remove(), 650);
}, { passive: true, capture: true });

/* ---------------- Helpers ---------------- */
const KIND_NAME = { word: 'Document', excel: 'Spreadsheet', ppt: 'Presentation', pdf: 'PDF', image: 'Photo' };
const ficon = (kind, sm = true) => fileIcon(kind, sm ? 'sm' : '');

/* ---------------- Editors ---------------- */
async function loadEditor(kind) {
  if (kind === 'word') return import('./editors/word.js');
  if (kind === 'excel') return import('./editors/excel.js');
  if (kind === 'ppt') return import('./editors/ppt.js');
  if (kind === 'pdf') return import('./editors/pdf.js');
  if (kind === 'image') return import('./editors/image.js');
  throw new Error('Unsupported file type');
}

/** Open an editor. opts: { file: File, id, name, template } */
export async function openEditor(kind, opts = {}) {
  if (kind === 'unknown') { toast('This file type is not supported'); return; }
  const morphDone = morphOpen(kind);
  let mod; try { mod = await withLoading('Opening…', () => loadEditor(kind)); } catch (e) { morphDone(); throw e; }
  const id = opts.id || newId();
  Lock.setPrivateEditing(!!opts.private);
  const name = opts.name || (opts.file ? opts.file.name : `${KIND_NAME[kind]} ${new Date().toLocaleDateString([], { day: 'numeric', month: 'short' })}`);
  const under = document.querySelector('#app > .screen:not(.screen-ghost)');
  if (under) state.back = { view: state.tab + '|' + (state.cloud || ''), top: under.scrollTop, rows: +under.querySelector('#files')?.dataset.rows || 0 };
  app.innerHTML = '';
  const container = h('<div class="editor enter"></div>');
  app.appendChild(container); setTimeout(() => container.classList.remove('enter'), 600);
  lastView = '';
  const ctx = {
    id, name, kind,
    devicePath: opts.devicePath || opts.file?.devicePath || null, // the original file on the phone, kept in sync
    cloud: opts.cloud || opts.file?.cloud || null, // Google Drive / OneDrive file, kept in sync
    private: !!opts.private, // file lives in the encrypted Private folder
    setName(n) { ctx.name = n; },
    ...originalGuard(() => ctx, opts),
    async saveToCloud(blob, ext) {
      const ps = Object.keys(Cloud.PROVIDERS).filter(p => Cloud.account(p));
      if (!ps.length) { toast('Connect Google or OneDrive first: Files tab → Google Sheets / OneDrive'); return; }
      const p = ps.length === 1 ? ps[0] : await sheet('Save to', ps.map(x => ({ icon: 'cloud-upload', label: Cloud.PROVIDERS[x].name + (Cloud.account(x).email ? ' · ' + Cloud.account(x).email : ''), value: x })));
      if (!p) return;
      const nm = baseName(ctx.name) + '.' + ext;
      ctx.cloud = await withLoading('Uploading…', () => Cloud.createIn(p, blob, nm, kind)); ctx.ownCloud = true;
      await ctx.persist(blob, ext);
      toast(`Saved to ${Cloud.PROVIDERS[p].short} — changes now sync automatically`);
    },
    close: () => closeEditor(),
    discard: () => { state.editor?.destroy?.(); state.editor = null; },
    openEditor,
    versions: () => (ctx.private ? [] : listVersions(ctx.id)),
    showVersions: () => versionHistory(getMeta(ctx.id) || { id, name: ctx.name, kind }, ctx),
  };
  state.edInfo = { kind, ctx };
  const persist = ctx.persist; // every save also renews the picture on Home
  ctx.persist = async (...a) => { const r = await persist(...a); snapshotSoon(kind, container, ctx, 600); return r; };
  try {
    state.editor = await mod.mount(container, ctx, opts);
    morphDone(); snapshotSoon(kind, container, ctx, 1500);
  } catch (e) {
    morphDone();
    console.error(e);
    toast('Could not open file: ' + (e.message || e));
    renderShell();
  }
}

async function closeEditor() {
  const ed = state.editor;
  const ctx = state.edInfo?.ctx;
  if (ed?.isDirty?.() && getSettings().autosave) {
    try { await withLoading('Saving…', () => ed.save(true, 'leaving')); } catch (e) { toast('Save failed: ' + e.message); return false; }
  } else if (ed?.isDirty?.()) {
    const r = await dialog({ title: 'Save changes?', body: '<p>Your changes haven\'t been saved yet.</p>', buttons: [{ label: 'Discard', value: 'discard' }, { label: 'Cancel', value: null }, { label: 'Save', value: 'save', kind: 'primary' }] });
    if (!r) return false;
    if (r === 'save') { try { await ed.save(); } catch (e) { toast('Save failed: ' + e.message); return false; } }
  } else if (ctx?.unsent && await ctx.askTarget(true)) { // auto-saved inside the app only: write it where the user chose
    try { await withLoading('Saving…', () => ed.save(true)); } catch (e) { toast('Save failed: ' + e.message); return false; }
  }
  if (ctx?.pictureDue) snapshot(state.edInfo.kind, document.querySelector('#app > .editor'), ctx);
  ed?.destroy?.();
  state.editor = null;
  // The card shrinks onto the list as it was left: same scroll position, nothing else flying in.
  const back = state.back; state.back = null;
  if (back?.view === state.tab + '|' + (state.cloud || '')) { lastView = back.view; lastHomeTab = state.homeTab; wantRows = back.rows; }
  renderShell(); wantRows = 0;
  if (back && lastView === back.view) document.querySelector('#app > .screen:not(.screen-ghost)')?.scrollTo({ top: back.top, behavior: 'instant' });
  if (state.edInfo) { morphClose(state.edInfo.kind, state.edInfo.ctx.id); state.edInfo = null; }
  setTimeout(() => offerReadyUpdate().catch(() => {}), 900);
  return true;
}

export async function openFile(file) {
  let kind = kindOf(file.name);
  if (kind === 'unknown' && file.type?.startsWith('image/')) kind = 'image';
  if (kind === 'unknown') { toast('Unsupported file: ' + file.name); return; }
  const same = (file.devicePath && listRecent().find(r => r.devicePath === file.devicePath)) || (file.cloud && listRecent().find(r => r.cloud?.id === file.cloud.id));
  return openEditor(kind, { file, name: file.name, id: same && !same.pending ? same.id : undefined, devicePath: file.devicePath, cloud: file.cloud });
}

async function openRecent(meta) {
  const blob = await getBlob(meta.id);
  if (!blob) { toast('File is no longer available'); removeRecent(meta.id); renderShell(); return; }
  const file = new File([blob], meta.name, { type: blob.type });
  return openEditor(meta.kind, { file, id: meta.id, name: meta.name, devicePath: meta.devicePath, cloud: meta.cloud, meta });
}

/* ---------------- Shell (tabs) ---------------- */
const NAV = [['home', 'house', 'Home'], ['files', 'folder', 'Files'], ['apps', 'layout-grid', 'Apps'], ['me', 'circle-user-round', 'Me']];
let lastView = '', lastHomeTab = '', navIdx = -1, navFromPx = null, segFrom = null;
function renderShell() {
  if (state.tab === 'tools') state.tab = 'apps';
  if (state.tab === 'settings') state.tab = 'me';
  [...app.children].forEach(c => { if (!c.classList.contains('screen-ghost')) c.remove(); });
  Lock.setPrivateEditing(false);
  const screen = h('<div class="screen"></div>');
  app.appendChild(screen);
  const view = state.tab + '|' + (state.cloud || ''), tabChanged = view.split('|')[0] !== lastView.split('|')[0];
  const anim = view !== lastView ? 'enter' : (state.tab === 'home' && state.homeTab !== lastHomeTab ? 'list' : '');
  const TAB_ORDER = ['home', 'files', 'apps', 'me'], fromI = TAB_ORDER.indexOf(lastView.split('|')[0]), toI = TAB_ORDER.indexOf(state.tab);
  if (tabChanged && fromI >= 0 && toI >= 0 && fromI !== toI) screen.style.setProperty('--tab-dir', toI > fromI ? '1' : '-1');
  const wasSub = lastView.split('|')[1];
  if (!tabChanged && lastView && !!wasSub !== !!state.cloud) { screen.classList.add('push'); screen.style.setProperty('--tab-dir', state.cloud ? '1' : '-1'); } // sub page: in from the right, back from the left
  lastView = view; lastHomeTab = state.homeTab;
  if (anim === 'enter') { screen.classList.add('enter'); setTimeout(() => screen.classList.remove('enter'), 900); }
  document.body.classList.remove('scrolled', 'nav-min');
  let lastTop = 0, lastScr = '', topbar = null;
  screen.addEventListener('scroll', () => {
    const t = screen.scrollTop, bc = document.body.classList;
    bc.toggle('scrolled', t > 8);
    const scr = Math.min(1, Math.max(0, t) / 90).toFixed(3); // set on the top bar alone: on the screen it restyled every row on every frame
    if (scr !== lastScr) { lastScr = scr; topbar?.style.setProperty('--scr', scr); }
    if (t < 60 || t - lastTop < -8) bc.remove('nav-min'); else if (t - lastTop > 8) bc.add('nav-min');
    if (Math.abs(t - lastTop) > 8) lastTop = t;
  }, { passive: true });
  if (state.tab === 'home') renderHome(screen);
  else if (state.tab === 'files' && state.cloud === 'trash') renderTrash(screen);
  else if (state.tab === 'files' && state.cloud === 'private') { if (Lock.isUnlocked()) renderPrivate(screen); else { state.cloud = null; renderFiles(screen); } }
  else if (state.tab === 'files' && state.cloud) renderCloud(screen, state.cloud);
  else if (state.tab === 'files') renderFiles(screen);
  else if (state.tab === 'apps') renderTools(screen);
  else if (state.tab === 'me') renderSettings(screen);
  topbar = screen.querySelector('.topbar');
  stretchOverscroll(screen);
  bindSwipe(screen);
  if (document.documentElement.classList.contains('ui-clay') && anim === 'enter') screen.querySelectorAll('.tb-greet, .apps-banner p, .empty p, .hint').forEach((e) => karaoke(e));
  requestAnimationFrame(() => scrollReveal(screen, '.tool, .cat, .list-group, .list-item, .file-row, .group-h, .style-pick > *, .color-pick, .me-stats'));
  screen.querySelectorAll('.me-stats b').forEach((b) => { const n = +b.textContent; if (n > 0 && anim === 'enter') { b.textContent = '0'; countUp(b, n, (v) => Math.round(v), 650); } });
  const nav = h(`<nav class="bottom-nav"><span class="nav-ind"></span>${NAV.map(([t, ic, l]) => `<button data-t="${t}">${icon(ic)}<span>${tr(t) || l}</span></button>`).join('')}</nav>`);
  nav.querySelectorAll('button').forEach(b => {
    b.classList.toggle('on', b.dataset.t === state.tab);
    if (tabChanged && b.dataset.t === state.tab) b.classList.add('pop');
  });
  app.appendChild(nav);
  bindNav(nav);
  const ht = screen.querySelector('.home-tabs'), on = ht?.querySelector('[data-ht].on');
  if (on) {
    const lens = document.createElement('span'); lens.className = 'seg-lens'; ht.prepend(lens);
    const to = { l: on.offsetLeft, w: on.offsetWidth };
    lens.style.left = to.l + 'px'; lens.style.width = to.w + 'px';
    if (segFrom && (segFrom.l !== to.l) && lens.animate) lens.animate([{ left: segFrom.l + 'px', width: segFrom.w + 'px' }, { left: Math.min(segFrom.l, to.l) + 'px', width: (Math.abs(to.l - segFrom.l) + Math.max(to.w, segFrom.w) * .8) + 'px', offset: .45 }, { left: to.l + 'px', width: to.w + 'px' }], { duration: 480, easing: 'cubic-bezier(.3,1.3,.4,1)' });
    segFrom = to;
  }
  if (anim === 'list') { const fl = screen.querySelector('#files'); if (fl) { fl.classList.add('enter-list'); setTimeout(() => fl.classList.remove('enter-list'), 900); } }
  if (state.tab === 'home' || (state.tab === 'files' && state.cloud !== 'private')) {
    const fab = h(`<button class="fab" aria-label="Create">${icon('plus')}<span class="fab-l">New</span></button>`);
    fab.onclick = () => (document.documentElement.classList.contains('ui-x') ? fabMenu(fab) : createMenu()); if (anim !== 'enter') fab.style.animation = 'none'; app.appendChild(fab);
  }
}

/* ---------- Fluid navigation indicator ----------
   The pill's two edges are separate springs: the leading edge is stiff and the trailing edge
   soft, so the pill stretches like a drop of liquid while it travels and settles with a
   little bounce. It starts moving on touch-down, follows the finger when dragged, flings
   to the nearest tab, and keeps its motion across screen re-renders. */
const NI = { L: null, R: null, vL: 0, vR: 0, tL: 0, tR: 0, raf: 0, last: 0, drag: false, press: 0, pressT: 0, el: null };
const niCenter = (i) => (i + 0.5) / NAV.length;
function niPaint() {
  const el = NI.el; if (!el || !el.isConnected) return;
  const T = '(100% - 2 * var(--ni-pad, 0px))';
  el.style.transform = 'none';
  el.style.left = `calc(var(--ni-pad, 0px) + (${NI.L.toFixed(5)} - var(--ni-hf, 0)) * ${T} - var(--ni-hw, 0px))`;
  el.style.width = `calc((${(NI.R - NI.L).toFixed(5)} + 2 * var(--ni-hf, 0)) * ${T} + 2 * var(--ni-hw, 0px))`;
  el.style.setProperty('--st', Math.min(1, (NI.R - NI.L) * NAV.length * 0.9).toFixed(3));
  el.style.setProperty('--pr', NI.press.toFixed(3));
}
function niStep(now) {
  const dt = Math.min(0.032, (now - (NI.last || now)) / 1000) || 0.016; NI.last = now;
  const right = (NI.tL + NI.tR) / 2 > (NI.L + NI.R) / 2;
  const stiff = NI.drag ? 900 : 560, soft = NI.drag ? 700 : 230;
  const edge = (x, v, t, k, z) => { const c = 2 * Math.sqrt(k) * z; const acc = k * (t - x) - c * v; v += acc * dt; return [x + v * dt, v]; };
  [NI.L, NI.vL] = edge(NI.L, NI.vL, NI.tL, right ? soft : stiff, right ? 0.86 : 0.62);
  [NI.R, NI.vR] = edge(NI.R, NI.vR, NI.tR, right ? stiff : soft, right ? 0.62 : 0.86);
  if (NI.R < NI.L) { const m = (NI.L + NI.R) / 2; NI.L = NI.R = m; }
  NI.press += ((NI.pressT) - NI.press) * Math.min(1, dt * 18);
  niPaint();
  const busy = Math.abs(NI.tL - NI.L) > 1e-4 || Math.abs(NI.tR - NI.R) > 1e-4 || Math.abs(NI.vL) > 1e-3 || Math.abs(NI.vR) > 1e-3 || Math.abs(NI.pressT - NI.press) > 1e-3;
  if (busy) NI.raf = requestAnimationFrame(niStep); else { NI.raf = 0; NI.last = 0; NI.L = NI.tL; NI.R = NI.tR; niPaint(); }
}
function niKick() { if (!NI.raf) { NI.last = 0; NI.raf = requestAnimationFrame(niStep); } }
function niTo(c) { NI.tL = NI.tR = c; niKick(); }
/** A long list on its way out keeps only the rows that can be seen: the rest would slow the change down. */
function lighten(sc) {
  const el = sc.querySelector('#files'); if (!el || el.children.length < 40) return;
  const box = sc.getBoundingClientRect(), kids = [...el.children], at = kids.map(k => k.getBoundingClientRect().top), pad = parseFloat(getComputedStyle(el).paddingTop) || 0;
  const a = Math.max(0, at.findIndex(y => y > box.top - 160)), b = at.findIndex(y => y > box.bottom + 160);
  el._grow?.disconnect(); const gone = at[a] - at[0], height = el.offsetHeight;
  kids.forEach((k, i) => { if (i < a || (b > 0 && i > b)) k.remove(); });
  el.style.boxSizing = 'border-box'; el.style.height = height + 'px'; el.style.paddingTop = pad + gone + 'px';
}
function goTab(t) {
  if (state.tab === t && !state.cloud) return;
  state.tab = t; state.cloud = null; haptic(6);
  const clay = document.documentElement.classList.contains('ui-clay');
  if (clay && !matchMedia('(prefers-reduced-motion: reduce)').matches) { // cards melt into soft blobs, then the new screen firms up
    // the old screen stays as a ghost that squishes away while the new one jellies in: no blank gap
    document.querySelectorAll('.screen-ghost').forEach(g => g.remove());
    const sc = document.querySelector('#app > .screen');
    if (sc) {
      const T = NAV.map(x => x[0]), dir = Math.sign(T.indexOf(t) - T.indexOf(lastView.split('|')[0])) || 1;
      const top = sc.scrollTop; lighten(sc); sc.classList.remove('enter', 'swiping', 'swipe-back'); sc.classList.add('screen-ghost'); sc.style.setProperty('--gd', dir); sc.scrollTop = top;
      setTimeout(() => sc.remove(), 340);
    }
    requestAnimationFrame(renderShell); return;
  }
  requestAnimationFrame(() => requestAnimationFrame(renderShell)); // let the pill start moving first
}
function bindNav(nav) {
  const n = NAV.length, idx = Math.max(0, NAV.findIndex(x => x[0] === state.tab));
  NI.el = nav.querySelector('.nav-ind');
  if (NI.L == null || reducedMotion()) { NI.L = NI.R = NI.tL = NI.tR = niCenter(idx); NI.vL = NI.vR = 0; }
  else if (!NI.drag) { NI.tL = NI.tR = niCenter(idx); }
  niPaint(); niKick();
  const btns = [...nav.querySelectorAll('button')];
  let d = null;
  const frac = (x) => { const r = nav.getBoundingClientRect(), pad = parseFloat(getComputedStyle(nav).getPropertyValue('--ni-pad')) || 0; return (x - r.left - pad) / (r.width - 2 * pad); };
  nav.addEventListener('pointerdown', (e) => {
    const b = e.target.closest('button'); if (!b) return;
    d = { x0: e.clientX, t0: performance.now(), moved: false, i: btns.indexOf(b), hist: [[performance.now(), frac(e.clientX)]] };
    NI.pressT = 1; nav.classList.add('pressing');
    if (d.i !== idx) niTo(niCenter(d.i)); else niKick(); // move on touch-down: feels instant
  });
  nav.addEventListener('pointermove', (e) => {
    if (!d) return;
    if (!d.moved && Math.abs(e.clientX - d.x0) < 8) return;
    if (!d.moved) { d.moved = true; NI.drag = true; nav.classList.add('dragging'); try { nav.setPointerCapture(e.pointerId); } catch { /* ok */ } }
    const f = Math.min(Math.max(frac(e.clientX), 0.5 / n), 1 - 0.5 / n);
    d.hist.push([performance.now(), f]); if (d.hist.length > 6) d.hist.shift();
    niTo(f);
  });
  const end = (e) => {
    if (!d) return; const g = d; d = null;
    NI.pressT = 0; NI.drag = false; nav.classList.remove('pressing', 'dragging'); niKick();
    if (e.type !== 'pointerup') { niTo(niCenter(idx)); return; }
    let i = g.i;
    if (g.moved) {
      const [t1, f1] = g.hist[g.hist.length - 1], [t0, f0] = g.hist[0];
      const v = (t1 - t0) > 0 ? (f1 - f0) / ((t1 - t0) / 1000) : 0; // track widths per second
      i = Math.round((f1 + v * 0.07) * n - 0.5); i = Math.max(0, Math.min(n - 1, i));
    }
    niTo(niCenter(i));
    if (i !== idx) goTab(btns[i].dataset.t);
  };
  nav.addEventListener('pointerup', end); nav.addEventListener('pointercancel', end);
  btns.forEach((b, i) => b.addEventListener('click', (e) => { if (e.detail === 0) { niTo(niCenter(i)); goTab(b.dataset.t); } })); // keyboard / accessibility
}
const reducedMotion = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
/* ---------- Swipe between tabs ----------
   A sideways swipe on a tab's screen drags the screen a little and the nav pill with it,
   then either flips to the next tab (far enough or flicked) or springs back. */
function bindSwipe(screen) {
  if (state.cloud || state.selectMode) return;
  const T = NAV.map(x => x[0]), idx = T.indexOf(state.tab); if (idx < 0) return;
  let g = null;
  screen.style.touchAction = 'pan-y'; // sideways pans come to us, vertical scrolling stays native
  const skip = (el) => el.closest('input, textarea, select, .tpl-row, .home-tabs, .seg, .u-cats, .bulk-bar, .color-pick, .style-pick, [data-noswipe]');
  screen.addEventListener('touchstart', (e) => {
    if (e.touches.length !== 1 || skip(e.target)) { g = null; return; }
    const t = e.touches[0], w = innerWidth; if (t.clientX < 18 || t.clientX > w - 18) { g = null; return; } // leave Android's back-gesture edges alone
    g = { x0: t.clientX, y0: t.clientY, t0: performance.now(), lock: 0, dx: 0, w, hist: [] };
  }, { passive: true });
  screen.addEventListener('touchmove', (e) => {
    if (!g) return; const t = e.touches[0], dx = t.clientX - g.x0, dy = t.clientY - g.y0;
    if (!g.lock) { if (Math.hypot(dx, dy) < 10) return; g.lock = Math.abs(dx) > Math.abs(dy) * 1.4 ? 1 : -1; if (g.lock === 1) { screen.classList.add('swiping'); NI.drag = true; } }
    if (g.lock !== 1) return;
    e.preventDefault();
    const edge = (dx > 0 && idx === 0) || (dx < 0 && idx === T.length - 1);
    g.dx = edge ? dx * 0.18 : dx; g.hist.push([performance.now(), dx]); if (g.hist.length > 5) g.hist.shift();
    const k = g.dx / g.w;
    screen.style.transform = `translate3d(${(g.dx * 0.32).toFixed(1)}px,0,0)`; screen.style.opacity = (1 - Math.min(0.35, Math.abs(k) * 0.5)).toFixed(3);
    niTo(niCenter(idx) - Math.max(-1, Math.min(1, k)) / T.length);
  }, { passive: false });
  const end = () => {
    if (!g || g.lock !== 1) { g = null; return; } const s0 = g; g = null; NI.drag = false;
    const h0 = s0.hist[0] || [s0.t0, 0], h1 = s0.hist[s0.hist.length - 1] || h0, v = (h1[1] - h0[1]) / Math.max(1, h1[0] - h0[0]); // px per ms
    const dir = s0.dx < 0 ? 1 : -1, to = idx + dir, go = to >= 0 && to < T.length && (Math.abs(s0.dx) > s0.w * 0.22 || (Math.abs(v) > 0.45 && Math.sign(v) === -dir));
    screen.classList.remove('swiping'); screen.classList.add('swipe-back');
    if (go) { niTo(niCenter(to)); screen.style.transform = `translate3d(${-dir * 40}px,0,0)`; screen.style.opacity = '0.5'; goTab(T[to]); return; }
    screen.style.transform = ''; screen.style.opacity = ''; niTo(niCenter(idx)); setTimeout(() => screen.classList.remove('swipe-back'), 450);
  };
  screen.addEventListener('touchend', end); screen.addEventListener('touchcancel', end);
}

/** Android 16 FAB menu: the + turns into ×, and pill-shaped actions spring up above it. */
function fabMenu(fab) {
  if (fab._close) return fab._close();
  const items = [['word', 'file-text', 'Document', '--word'], ['excel', 'sheet', 'Spreadsheet', '--excel'], ['ppt', 'presentation', 'Presentation', '--ppt'], ['scan', 'scan-line', 'Scan to PDF', ''], ['open', 'folder-open', 'Open a file', ''], ['more', 'layout-template', 'Templates & more', '']];
  const scrim = h('<div class="fab-scrim"></div>');
  const menu = h(`<div class="fab-menu">${items.map(([k, ic, l], i) => `<button data-k="${k}" style="--i:${items.length - 1 - i}">${icon(ic)}<span>${l}</span></button>`).join('')}</div>`);
  app.append(scrim, menu); fab.classList.add('open'); fab.setAttribute('aria-expanded', 'true');
  const entry = { el: menu, close: () => close() }; overlayStack.push(entry);
  const close = async (k) => {
    const i = overlayStack.indexOf(entry); if (i >= 0) overlayStack.splice(i, 1);
    fab._close = null; fab.classList.remove('open'); fab.removeAttribute('aria-expanded');
    menu.classList.add('out'); scrim.classList.add('out'); setTimeout(() => { menu.remove(); scrim.remove(); }, 260);
    if (!k) return;
    if (k === 'more') return createMenu();
    if (k === 'open') { const [f] = await pickFiles(ACCEPT.any); if (f) openFile(f); return; }
    if (k === 'scan') return (await import('./tools/pdftools.js')).runTool('img2pdf', { camera: true });
    pickTemplate(k);
  };
  fab._close = () => close();
  scrim.onclick = () => close();
  menu.querySelectorAll('button').forEach(b => b.onclick = () => close(b.dataset.k));
}

/** WPS-style "New" panel: big coloured circles, then quick PDF actions and templates. */
function createMenu() {
  return new Promise((resolve) => {
    const el = h(`<div class="scrim"><div class="sheet new-panel"><div class="grab"></div>
      <div class="np-title">New</div>
      <div class="np-grid">
        <button data-k="word">${ficon('word', false)}<span>Document</span></button>
        <button data-k="excel">${ficon('excel', false)}<span>Spreadsheet</span></button>
        <button data-k="ppt">${ficon('ppt', false)}<span>Presentation</span></button>
        <button data-k="pdf">${ficon('pdf', false)}<span>PDF</span></button>
      </div>
      <div class="np-sub">Quick actions</div>
      <div class="np-actions">
        <button data-k="scan"><i style="background:#0FA968">${icon('scan-line')}</i>Scan to PDF</button>
        <button data-k="imgedit"><i style="background:#8B5CF6">${icon('image')}</i>Edit photo</button>
        <button data-k="img2pdf"><i style="background:#D946EF">${icon('images')}</i>Images to PDF</button>
        <button data-k="open"><i style="background:#F5A524">${icon('folder-open')}</i>Open file</button>
      </div>
      <div class="np-sub">Templates</div>
      <div class="tpl-row">${['word', 'excel', 'ppt'].flatMap(k => TEMPLATES[k].filter(t => t.id !== 'blank').slice(0, 3).map(t => tplThumb(k, t))).join('')}</div>
    </div></div>`);
    let remove;
    const finish = async (k, b) => {
      remove(); resolve(k);
      if (!k) return;
      if (k === 'tpl') { const t = TEMPLATES[b.dataset.k].find(x => x.id === b.dataset.t); return openEditor(b.dataset.k, { template: t, name: t.name }); }
      if (k === 'open') { const [f] = await pickFiles(ACCEPT.any); if (f) openFile(f); return; }
      if (k === 'imgedit') return editPhoto();
      if (k === 'img2pdf' || k === 'scan') return (await import('./tools/pdftools.js')).runTool('img2pdf', { camera: k === 'scan' });
      if (k === 'pdf') return pdfMenu();
      pickTemplate(k);
    };
    el.querySelectorAll('.np-grid button, .np-actions button').forEach(b => b.onclick = () => finish(b.dataset.k, b));
    el.querySelectorAll('.tpl').forEach(b => b.onclick = () => finish('tpl', b));
    el.onclick = (e) => { if (e.target === el) finish(null); };
    document.getElementById('overlay-root').appendChild(el);
    remove = (() => { const entry = { el, close: () => finish(null) }; overlayStack.push(entry); return () => { const i = overlayStack.indexOf(entry); if (i >= 0) overlayStack.splice(i, 1); leave(el); }; })();
  });
}

async function pdfMenu() {
  const r = await sheet('PDF', [{ icon: 'folder-open', label: 'Open a PDF', value: 'open' }, { icon: 'images', label: 'Create PDF from images', value: 'img2pdf' }, { icon: 'scan-line', label: 'Scan with camera', value: 'scan' }, { icon: 'layout-grid', label: 'All PDF tools', value: 'tools' }]);
  if (r === 'open') { const [f] = await pickFiles(ACCEPT.pdf); if (f) openFile(f); }
  else if (r === 'img2pdf' || r === 'scan') (await import('./tools/pdftools.js')).runTool('img2pdf', { camera: r === 'scan' });
  else if (r === 'tools') { state.tab = 'apps'; renderShell(); }
}

async function pickTemplate(kind) {
  const list = TEMPLATES[kind];
  const r = await sheet(`New ${KIND_NAME[kind].toLowerCase()}`, list.map(t => ({ icon: t.icon || 'file', label: t.name, value: t.id })));
  if (!r) return;
  const t = list.find(x => x.id === r);
  openEditor(kind, { template: t, name: t.id === 'blank' ? undefined : t.name });
}

function tplThumb(kind, t) {
  const wide = kind === 'ppt';
  const bars = wide ? '<i class="h" style="margin:auto 0 4px"></i><i style="width:70%"></i>' : '<i class="h"></i><i></i><i></i><i style="width:80%"></i><i></i><i style="width:60%"></i>';
  return `<button class="tpl" data-k="${kind}" data-t="${t.id}"><div class="thumb ${wide ? 'wide' : ''}" style="--accent:${t.color || 'var(--' + kind + ')'};${t.bg ? 'background:' + t.bg : ''}">${t.id === 'blank' ? `<div style="margin:auto;color:var(--muted)">${icon('plus')}</div>` : bars}</div><span>${esc(t.name)}</span></button>`;
}

const QUICK = [
  ['pdftools', 'PDF Tools', 'file-text', '#E5383B'],
  ['imgedit', 'Edit Photo', 'image', '#8B5CF6'],
  ['scan', 'Scan', 'scan-line', '#0FA968'],
  ['pdf2word', 'PDF to Word', 'file-type', '#2F6BFF'],
  ['merge', 'Merge PDF', 'combine', '#F2662B'],
  ['img2pdf', 'Image to PDF', 'images', '#D946EF'],
  ['sign', 'Sign', 'signature', '#0EA5B7'],
  ['all', 'All apps', 'layout-grid', '#5B6475'],
];

async function editPhoto() {
  const src = await sheet('Edit photo', [{ icon: 'images', label: 'Choose from gallery', value: 'gallery' }, { icon: 'camera', label: 'Take a photo', value: 'camera' }]);
  if (!src) return;
  let f;
  if (src === 'camera') f = await new Promise(res => { const i = document.createElement('input'); i.type = 'file'; i.accept = 'image/*'; i.capture = 'environment'; i.onchange = () => res(i.files[0]); i.click(); });
  else [f] = await pickFiles(ACCEPT.image);
  if (f) openEditor('image', { file: f, name: f.name && !/^image\.(jpe?g|png)$/i.test(f.name) ? f.name : `Photo ${new Date().toLocaleDateString([], { day: 'numeric', month: 'short' })}.jpg` });
}

const recentTools = () => { try { return JSON.parse(localStorage.getItem('om_recent_tools') || '[]'); } catch { return []; } };
async function runToolById(id) {
  localStorage.setItem('om_recent_tools', JSON.stringify([id, ...recentTools().filter(x => x !== id)].slice(0, 8)));
  if (['invoice', 'invest', 'text'].includes(id)) return (await import('./tools/biz.js')).runBiz(id);
  if (id === 'imgedit') return editPhoto();
  if (id === 'private') return openPrivateFolder();
  if (['qr', 'qrscan', 'passport', 'collage', 'gst', 'emi', 'imgsize', 'unit', 'age', 'pct', 'signmk'].includes(id)) return (await import('./tools/utils.js')).runUtil(id);
  const mod = await import('./tools/pdftools.js');
  if (id === 'scan') return mod.runTool('img2pdf', { camera: true });
  if (id === 'sign') { const [f] = await pickFiles(ACCEPT.pdf); if (f) openEditor('pdf', { file: f, name: f.name, mode: 'sign' }); return; }
  mod.runTool(id, {});
}

function greeting() { const hr = new Date().getHours(); return hr < 5 ? 'Good night' : hr < 12 ? 'Good morning' : hr < 17 ? 'Good afternoon' : 'Good evening'; }
function topBar(title, extra = '') {
  const author = getSettings().author;
  const initial = (author || 'O').trim()[0].toUpperCase();
  return `<div class="topbar" style="padding-top:calc(var(--safe-top) + 10px)">
    <div class="tb-row"><button class="avatar" id="avatarBtn">${esc(initial)}</button><div class="tb-title"><small class="tb-greet">${greeting()}</small>${esc(title)}</div>${extra}
    <button class="icon-btn" id="themeBtn">${icon(document.documentElement.classList.contains('dark') ? 'sun' : 'moon')}</button></div>
    <div class="searchbar">${icon('search', 'sm')}<input id="q" placeholder="${tr('search')}" value="${esc(state.query)}"><button class="clr-q" id="clrQ" aria-label="Clear search" style="${state.query ? '' : 'display:none'}">${icon('x', 'sm')}</button></div></div>`;
}
function bindTopBar(screen, onSearch) {
  screen.querySelector('#themeBtn').onclick = () => {
    const dark = document.documentElement.classList.contains('dark');
    themeReveal(screen.querySelector('#themeBtn'), () => { setSetting('theme', dark ? 'light' : 'dark'); applyTheme(); renderShell(); }, !dark);
  };
  screen.querySelector('#avatarBtn').onclick = () => { state.tab = 'me'; renderShell(); };
  const q = screen.querySelector('#q'), clr = screen.querySelector('#clrQ');
  q.oninput = () => { state.query = q.value; if (clr) clr.style.display = q.value ? '' : 'none'; screen.querySelector('.cont')?.toggleAttribute('hidden', !!q.value); onSearch(); };
  if (clr) clr.onclick = () => { state.query = ''; q.value = ''; clr.style.display = 'none'; screen.querySelector('.cont')?.removeAttribute('hidden'); q.focus(); onSearch(); };
}

/** The files opened last, as pictures of their first page. */
const contFiles = () => (state.selectMode || state.query ? [] : listRecent().filter(f => f.th).sort((a, b) => b.opened - a.opened).slice(0, 8));
function continueStrip() {
  const list = contFiles(); if (!list.length) return '';
  return `<div class="cont" data-noswipe><div class="cont-h">Recently opened</div><div class="cont-row">${list.map(f => {
    const u = pictureNow(f);
    return `<button class="cont-card" data-cid="${esc(f.id)}"><span class="cont-pic ${u ? 'in' : ''}">${u ? `<img src="${u}" alt="" decoding="async">` : ''}</span><span class="cont-n">${ficon(f.kind)}<span class="cont-t">${esc(baseName(f.name))}</span></span></button>`;
  }).join('')}</div></div>`;
}
function bindContinue(screen) {
  screen.querySelectorAll('.cont-card').forEach(b => {
    const f = getMeta(b.dataset.cid), pic = b.querySelector('.cont-pic');
    b.onclick = () => { const now = getMeta(f.id); if (now) openRecent(now); };
    if (!pic.firstChild) pictureOf(f).then(u => {
      if (!u) return b.remove();
      const i = new Image(); i.alt = ''; i.src = u; i.decode().catch(() => {}).then(() => { pic.append(i); requestAnimationFrame(() => pic.classList.add('in')); });
    });
  });
}

function renderHome(screen) {
  if (!['recent', 'star', 'phone'].includes(state.homeTab)) state.homeTab = 'recent';
  screen.innerHTML = `${topBar('OfficeMate')}
    <div class="quick">${QUICK.map(([id, l, ic, c]) => `<button class="q-item" data-id="${id}" style="--c:${c}"><i style="background-color:${c}">${icon(ic)}</i><span>${l}</span></button>`).join('')}</div>
    ${continueStrip()}
    <div class="home-tabs">
      <button data-ht="recent" class="${state.homeTab === 'recent' ? 'on' : ''}">${tr('recent')}</button>
      <button data-ht="star" class="${state.homeTab === 'star' ? 'on' : ''}">${tr('starred')}</button>
      <button data-ht="phone" class="${state.homeTab === 'phone' ? 'on' : ''}">${tr('phone')}</button>
      <span style="flex:1"></span>
      <div class="sort-row">${state.homeTab !== 'phone' ? `<button class="filter-btn ${state.selectMode ? 'on' : ''}" id="selBtn">${icon('check-square', 'sm')}<span>${tr('select')}</span></button>` : ''}<button class="filter-btn" id="sortBtn">${icon('arrow-up-down', 'sm')}<span>${{ recent: 'Recent', name: 'Name', size: 'Size' }[state.sort] || 'Recent'}</span></button><button class="filter-btn" id="filterBtn">${icon('list-filter', 'sm')}<span>${{ all: 'All', word: 'Docs', excel: 'Sheets', ppt: 'Slides', pdf: 'PDFs', image: 'Photos' }[state.filter] || 'All'}</span></button></div>
    </div>
    ${state.selectMode && state.homeTab !== 'phone' ? `<div class="bulk-bar"><b style="font-size:13px">${state.selected.size} selected</b><span style="flex:1"></span><button class="btn tonal" id="bulkStar" style="padding:6px 10px;font-size:12px">${icon('star', 'sm')} Star</button><button class="btn tonal" id="bulkPriv" style="padding:6px 10px;font-size:12px">${icon('folder-lock', 'sm')} Private</button><button class="btn" id="bulkDel" style="padding:6px 10px;font-size:12px;background:#FEE2E2;color:#B91C1C">${icon('trash-2', 'sm')} Delete</button><button class="icon-btn" id="bulkCancel">${icon('x', 'sm')}</button></div>` : ''}
    <div class="file-list" id="files"></div>`;
  bindTopBar(screen, () => state.homeTab === 'phone' ? renderPhoneList(screen.querySelector('#files')) : renderFileList(screen.querySelector('#files')));
  bindContinue(screen);
  screen.querySelectorAll('.q-item').forEach(b => b.onclick = () => {
    const id = b.dataset.id;
    if (id === 'all' || id === 'pdftools') { state.tab = 'apps'; renderShell(); return; }
    runToolById(id);
  });
  screen.querySelectorAll('[data-ht]').forEach(b => b.onclick = () => { state.homeTab = b.dataset.ht; state.selectMode = false; state.selected.clear(); renderShell(); });
  screen.querySelector('#selBtn')?.addEventListener('click', () => { state.selectMode = !state.selectMode; state.selected.clear(); renderShell(); });
  screen.querySelector('#bulkCancel')?.addEventListener('click', () => { state.selectMode = false; state.selected.clear(); renderShell(); });
  screen.querySelector('#bulkPriv')?.addEventListener('click', () => { const fs = listRecent().filter(f => state.selected.has(f.id)); if (fs.length) moveToPrivate(fs); });
  screen.querySelector('#bulkStar')?.addEventListener('click', () => {
    if (!state.selected.size) return toast('Select files first');
    state.selected.forEach(id => patchRecent(id, { starred: true }));
    toast(`Starred ${state.selected.size} file(s)`); state.selectMode = false; state.selected.clear(); renderShell();
  });
  screen.querySelector('#bulkDel')?.addEventListener('click', async () => {
    if (!state.selected.size) return toast('Select files first');
    const ids = [...state.selected];
    await Promise.all(ids.map(id => rowOut(document.querySelector(`.file-row[data-id="${CSS.escape(id)}"]`))));
    ids.forEach(id => trashRecent(id));
    state.selectMode = false; state.selected.clear(); renderShell();
    toast(`${nFiles(ids.length)} moved to Recycle bin`, 5000, { label: 'Undo', run: () => { ids.forEach(id => restoreTrash(id)); renderShell(); flash(ids); } });
  });
  screen.querySelector('#sortBtn').onclick = async () => {
    const r = await sheet('Sort by', [['recent', 'Newest first', 'clock'], ['name', 'Name (A–Z)', 'arrow-down-a-z'], ['size', 'Largest first', 'hard-drive']].map(([v, l, ic]) => ({ value: v, label: l + (state.sort === v ? '  ✓' : ''), icon: ic })));
    if (r) { state.sort = r; renderShell(); }
  };
  screen.querySelector('#filterBtn').onclick = async () => {
    const r = await sheet('Show', [['all', 'All files', 'files'], ['word', 'Documents', 'file-text'], ['excel', 'Spreadsheets', 'sheet'], ['ppt', 'Presentations', 'presentation'], ['pdf', 'PDFs', 'file'], ['image', 'Photos', 'image']].map(([v, l, ic]) => ({ value: v, label: l + (state.filter === v ? '  ✓' : ''), icon: ic })));
    if (r) { state.filter = r; renderShell(); }
  };
  if (state.homeTab === 'phone') { renderPhoneList(screen.querySelector('#files')); Phone.refresh(false); }
  else renderFileList(screen.querySelector('#files'), state.homeTab === 'star');
}

function renderFiles(screen) {
  const all = listRecent();
  const count = (k) => all.filter(f => f.kind === k).length;
  const cats = [['word', 'Documents', 'file-text'], ['excel', 'Spreadsheets', 'sheet'], ['ppt', 'Presentations', 'presentation'], ['pdf', 'PDF', 'file'], ['image', 'Photos', 'image']];
  screen.innerHTML = `${topBar('Files')}
    <div class="cat-grid">${cats.map(([k, l]) => `<button class="cat" data-k="${k}">${ficon(k, false)}<div><b>${l}</b><span>${nFiles(count(k) + phoneCount(k))}</span></div></button>`).join('')}</div>
    <div class="section-title">Locations</div>
    <div class="list-group">
      <button class="list-item" id="phoneDocs">${icon('smartphone')}<div class="grow">On this phone<div class="sub">${phoneSub()}</div></div>${icon('chevron-right', 'sm')}</button>
      ${Object.entries(Cloud.PROVIDERS).map(([p, P]) => `<button class="list-item" data-cloud="${p}">${icon(p === 'google' ? 'sheet' : 'cloud')}<div class="grow">${P.name}<div class="sub">${Cloud.account(p) ? 'Connected' + (Cloud.account(p).email ? ' · ' + esc(Cloud.account(p).email) : '') + ' · syncs automatically' : 'Tap to connect and sync your sheets'}</div></div>${icon('chevron-right', 'sm')}</button>`).join('')}
      <button class="list-item" id="openPhone">${icon('folder-open')}<div class="grow">Pick a file…<div class="sub">Open a file with the Android file picker</div></div>${icon('chevron-right', 'sm')}</button>
      <button class="list-item" id="privBtn">${icon('folder-lock')}<div class="grow">Private folder<div class="sub">${Lock.hasPin() ? (Lock.isUnlocked() ? `${nFiles(Lock.listPrivate().length)} · encrypted` : 'Locked · encrypted with your PIN') : 'Hide files behind a PIN'}</div></div>${icon(Lock.isUnlocked() ? 'lock-open' : 'lock', 'sm')}</button>
      <button class="list-item" id="trashBtn">${icon('trash-2')}<div class="grow">Recycle bin<div class="sub">${listTrash().length ? listTrash().length + ' file(s) · kept 30 days' : 'Empty'}</div></div>${icon('chevron-right', 'sm')}</button>
      <button class="list-item" id="starred">${icon('star')}<div class="grow">Starred<div class="sub">${nFiles(all.filter(f => f.starred).length)}</div></div>${icon('chevron-right', 'sm')}</button>
      <div class="list-item">${icon('folder')}<div class="grow">Saved files<div class="sub">${isNative() ? 'Documents/OfficeMate' : 'Browser downloads'}</div></div></div>
    </div>
    <div class="section-title" id="filesSec">${state.filter === 'all' ? 'All files' : { word: 'Documents', excel: 'Spreadsheets', ppt: 'Presentations', pdf: 'PDF', image: 'Photos' }[state.filter]}${state.filter !== 'all' ? '<button id="clrF">Show all</button>' : ''}</div>
    <div class="file-list" id="files"></div>`;
  const drawFiles = () => {
    const el = screen.querySelector('#files');
    if (state.filter !== 'all' && Phone.cached().granted && phoneCount(state.filter) > 0) {
      renderPhoneList(el);
    } else {
      renderFileList(el);
    }
  };
  bindTopBar(screen, drawFiles);
  screen.querySelectorAll('.cat').forEach(b => b.onclick = () => {
    const k = b.dataset.k;
    state.filter = state.filter === k ? 'all' : k;
    state.tab = 'home';
    state.homeTab = (state.filter !== 'all' && Phone.cached().granted && phoneCount(state.filter) > 0) ? 'phone' : 'recent';
    renderShell();
  });
  screen.querySelectorAll('.cat').forEach(b => b.classList.toggle('on', b.dataset.k === state.filter));
  screen.querySelector('#clrF')?.addEventListener('click', () => { state.filter = 'all'; renderShell(); });
  screen.querySelector('#openPhone').onclick = async () => { const [f] = await pickFiles(ACCEPT.any); if (f) openFile(f); };
  screen.querySelector('#trashBtn').onclick = () => { state.cloud = 'trash'; renderShell(); };
  screen.querySelector('#privBtn').onclick = openPrivateFolder;
  screen.querySelector('#starred').onclick = () => { state.tab = 'home'; state.homeTab = 'star'; renderShell(); };
  screen.querySelectorAll('[data-cloud]').forEach(b => b.onclick = () => { state.cloud = b.dataset.cloud; renderShell(); });
  screen.querySelector('#phoneDocs').onclick = () => { state.tab = 'home'; state.homeTab = 'phone'; renderShell(); };
  drawFiles();
}

const nFiles = (n) => `${n} file${n === 1 ? '' : 's'}`;
function dayGroup(t) {
  const d = new Date(t), now = new Date();
  const days = Math.floor((new Date(now.toDateString()) - new Date(d.toDateString())) / 864e5);
  return days <= 0 ? 'Today' : days === 1 ? 'Yesterday' : days < 7 ? 'This week' : days < 31 ? 'This month' : 'Earlier';
}

/** Fills a list a screenful at a time: a phone with 1,000 documents opens as fast as one with ten. */
let wantRows = 0; // rows to draw at once after coming back from a file, so the list can return to its place
function growList(el, items, make) {
  const FIRST = 14, STEP = 30, more = document.createElement('div'); more.className = 'list-more';
  let n = 0;
  const add = (count) => {
    const f = document.createDocumentFragment();
    for (const end = Math.min(items.length, n + count); n < end; n++) f.append(...make(items[n]));
    more.remove(); el.append(f); el.dataset.rows = n; if (n < items.length) el.append(more);
  };
  el._grow?.disconnect(); add(Math.max(FIRST, wantRows)); wantRows = 0;
  if (n >= items.length) return;
  const io = el._grow = new IntersectionObserver((es) => {
    if (!es.some(e => e.isIntersecting)) return;
    if (!el.isConnected) return io.disconnect();
    add(STEP); io.unobserve(more); if (n < items.length) io.observe(more); // looks again: the new rows may still end near the screen
  }, { root: el.closest('.screen'), rootMargin: '1400px 0px' });
  setTimeout(() => el._grow === io && io.observe(more), 420); // not while the screen is still moving in
}

function renderFileList(el, starredOnly = false) {
  if (!el) return;
  let list = listRecent();
  if (starredOnly || state.filter === 'star') list = list.filter(f => f.starred);
  if (state.filter !== 'all' && state.filter !== 'star') list = list.filter(f => f.kind === state.filter);
  if (state.query) list = list.filter(f => f.name.toLowerCase().includes(state.query.toLowerCase()));
  if (state.sort === 'name') list = [...list].sort((a, b) => a.name.localeCompare(b.name));
  else if (state.sort === 'size') list = [...list].sort((a, b) => (b.size || 0) - (a.size || 0));
  if (!list.length) {
    el.innerHTML = `<div class="empty"><div class="empty-art">${scene(state.query ? 'search' : starredOnly ? 'star' : 'files')}</div>
      <b>${state.query ? 'No matching files' : starredOnly ? 'No starred files' : 'No recent files'}</b>
      <div>${state.query ? 'Try another name.' : 'Tap + to create a document, or open one from your phone.'}</div>
      ${state.query ? '' : '<button class="btn primary" id="emptyOpen" style="margin-top:14px">Open a file</button>'}</div>`;
    el.querySelector('#emptyOpen')?.addEventListener('click', async () => { const [f] = await pickFiles(ACCEPT.any); if (f) openFile(f); });
    return;
  }
  el.innerHTML = '';
  let lastGroup = null;
  growList(el, list, f => {
    const out = [];
    if (state.sort === 'recent') { const g = dayGroup(f.updated || f.opened); if (g !== lastGroup) { out.push(h(`<div class="group-h">${g}</div>`)); lastGroup = g; } }
    const chk = state.selectMode && state.selected.has(f.id);
    const row = h(`<div class="file-row ${chk ? 'bulk-row-on' : ''}" data-id="${esc(f.id)}">${state.selectMode ? `<span class="bulk-chk ${chk ? 'on' : ''}">${chk ? icon('check', 'sm') : ''}</span>` : ''}${ficon(f.kind)}<div class="meta"><div class="name">${esc(f.name)}</div>
      <div class="sub">${fmtDate(f.updated || f.opened)} · ${fmtSize(f.size)}</div></div>
      ${state.selectMode ? '' : `<button class="icon-btn starb ${f.starred ? 'starred' : ''}">${icon('star', 'sm')}</button><button class="icon-btn more">${icon('ellipsis-vertical', 'sm')}</button>`}</div>`);
    row.onclick = (e) => {
      if (state.selectMode) { // tick in place: no screen rebuild for every tap
        const on = !state.selected.has(f.id); state.selected[on ? 'add' : 'delete'](f.id); haptic(6);
        const box = row.querySelector('.bulk-chk'); row.classList.toggle('bulk-row-on', on); box.classList.toggle('on', on); box.innerHTML = on ? icon('check', 'sm') : '';
        const n = document.querySelector('#app > .screen:not(.screen-ghost) .bulk-bar b'); if (n) n.textContent = `${state.selected.size} selected`;
        return;
      }
      if (!e.target.closest('.icon-btn')) openRecent(f);
    };
    row.querySelector('.more')?.addEventListener('click', () => fileMenu(f));
    row.querySelector('.starb')?.addEventListener('click', async (e) => {
      const b = e.currentTarget; f.starred = !f.starred; patchRecent(f.id, { starred: f.starred }); haptic(6);
      b.classList.toggle('starred', f.starred); starPop(b, f.starred);
      if (!f.starred && (starredOnly || state.filter === 'star')) { await rowOut(row); if (row.isConnected) renderFileList(el, starredOnly); }
    });
    out.push(row); return out;
  });
}

/* ---------------- Phone files (auto-synced) ---------------- */
const phoneCount = (k) => { const c = Phone.cached(); return c.granted ? c.files.filter(f => f.kind === k).length : 0; };
function phoneSub() {
  const sup = Phone.support(), c = Phone.cached();
  if (sup === 'web') return 'Available in the Android app';
  if (sup === 'old-apk') return 'Needs the new app version';
  return c.granted ? `${c.files.length} documents · updates automatically` : 'Tap to show all documents on your phone';
}
function renderPhoneList(el) {
  if (!el) return;
  const sup = Phone.support(), c = Phone.cached();
  const card = (title, text, btn, id) => `<div class="empty"><div class="empty-art">${scene('phone')}</div><b>${title}</b><div>${text}</div>${btn ? `<button class="btn primary" id="${id}" style="margin-top:14px">${btn}</button>` : ''}</div>`;
  if (sup === 'web') { el.innerHTML = card('Phone files', 'In the Android app, every document on your phone shows up here automatically.', 'Open a file', 'pOpen'); el.querySelector('#pOpen').onclick = async () => { const [f] = await pickFiles(ACCEPT.any); if (f) openFile(f); }; return; }
  if (sup === 'old-apk') {
    el.innerHTML = card('Install the new app version', 'To show all documents on your phone automatically, OfficeMate needs a one-time app update (APK). Your files and settings are kept.', 'Download new version', 'pApk');
    el.querySelector('#pApk').onclick = async () => {
      try { const j = await (await fetch(UPDATE_BASE + 'latest.json?t=' + Date.now(), { cache: 'no-store' })).json(); if (j.apk?.url) window.open(j.apk.url, '_system'); else toast('Not available yet'); } catch { toast('No internet connection'); }
    };
    return;
  }
  if (!c.granted) {
    el.innerHTML = card('See all documents on this phone', 'Allow OfficeMate to read your files. Word, Excel, PowerPoint and PDF files from Downloads, WhatsApp and other folders will then appear here and stay up to date by themselves.<br><br><small>On the next screen, turn on <b>Allow access to manage all files</b>, then come back.</small>', 'Allow access', 'pAllow');
    el.querySelector('#pAllow').onclick = async () => {
      const ok = await dialog({ title: 'Allow access to your files', body: '<p>OfficeMate needs <b>All files access</b> to find your Word, Excel, PowerPoint and PDF documents in every folder (Downloads, WhatsApp, Documents…) and to save your edits back to the same file.</p><p>Your files stay on this phone. OfficeMate does not upload or share them unless you choose to.</p>', buttons: [{ label: 'Not now', value: null }, { label: 'Continue', value: true, kind: 'primary' }] });
      if (ok) await Phone.requestAccess();
    };
    return;
  }
  let list = c.files;
  if (state.filter !== 'all' && state.filter !== 'star') list = list.filter(f => f.kind === state.filter);
  if (state.query) { const q = state.query.toLowerCase(); list = list.filter(f => f.name.toLowerCase().includes(q)); }
  if (state.sort === 'name') list = [...list].sort((a, b) => a.name.localeCompare(b.name));
  else if (state.sort === 'size') list = [...list].sort((a, b) => (b.size || 0) - (a.size || 0));
  el.innerHTML = '';
  const head = h(`<div class="group-h" style="display:flex;align-items:center;gap:8px"><span style="flex:1">${list.length} documents on this phone</span><button class="icon-btn" id="pRescan" title="Refresh">${icon('refresh-cw', 'sm')}</button></div>`);
  head.querySelector('#pRescan').onclick = async (e) => { const b = e.currentTarget; b.classList.add('spin'); await Phone.refresh(true); b.classList.remove('spin'); toast('Phone files updated'); };
  el.appendChild(head);
  if (!list.length) { el.appendChild(h(`<div class="empty"><div class="empty-art">${scene(state.query ? 'search' : 'files')}</div><b>${state.query ? 'No matching files' : 'No documents found'}</b></div>`)); return; }
  let lastGroup = null;
  growList(el, list, f => {
    const out = [];
    if (state.sort === 'recent') { const g = dayGroup(f.mtime); if (g !== lastGroup) { out.push(h(`<div class="group-h">${g}</div>`)); lastGroup = g; } }
    const row = h(`<div class="file-row" data-id="${esc(f.id)}">${ficon(f.kind)}<div class="meta"><div class="name">${esc(f.name)}</div>
      <div class="sub">${esc(Phone.folderLabel(f.folder))} · ${fmtDate(f.mtime)} · ${fmtSize(f.size)}</div></div>
      <button class="icon-btn more">${icon('ellipsis-vertical', 'sm')}</button></div>`);
    row.onclick = (e) => { if (!e.target.closest('.icon-btn')) openPhoneFile(f); };
    row.querySelector('.more').onclick = async () => {
      const r = await sheet(f.name, [{ icon: 'folder-open', label: 'Open', value: 'open' }, { icon: 'share-2', label: 'Share', value: 'share' }, { icon: 'info', label: `${Phone.folderLabel(f.folder)} · ${fmtSize(f.size)}`, value: 'info' }]);
      if (r === 'open') openPhoneFile(f);
      else if (r === 'share') { try { const file = await Phone.readDeviceFile(f); await shareFile(file, f.name); } catch (e) { toast('Failed: ' + e.message); } }
      else if (r === 'info') toast(f.path);
    };
    out.push(row); return out;
  });
}
async function openPhoneFile(f) {
  try { const file = await withLoading('Opening…', () => Phone.readDeviceFile(f)); openFile(file); }
  catch (e) { toast('Could not open: ' + e.message); Phone.refresh(true); }
}
Phone.onChange(() => {
  if (state.editor) return;
  const el = document.querySelector('#files');
  if (state.tab === 'home' && state.homeTab === 'phone' && el) { wantRows = +el.dataset.rows || 0; renderPhoneList(el); wantRows = 0; }
  else if (state.tab === 'files') { const sub = document.querySelector('#phoneDocs .sub'); if (sub) sub.innerHTML = phoneSub(); }
});

/* ---------------- Cloud (Google Sheets / OneDrive) ---------------- */
const cloudCache = {};
function renderCloud(screen, p) {
  const P = Cloud.PROVIDERS[p], acct = Cloud.account(p);
  screen.innerHTML = `<div class="appbar" style="padding-top:calc(var(--safe-top) + 8px)"><button class="icon-btn" id="cBack">${icon('chevron-left')}</button><div class="title" style="flex:1"><b>${P.name}</b>${acct ? `<small style="display:block;opacity:.65;font-weight:500">${esc(acct.email || 'Connected')}</small>` : ''}</div>
    ${acct ? `<button class="icon-btn" id="cRefresh" title="Refresh">${icon('refresh-cw')}</button><button class="icon-btn" id="cMore">${icon('ellipsis-vertical')}</button>` : ''}</div>
    ${acct ? `<div class="search" style="margin:4px 16px 8px"><input id="cq" placeholder="Search sheets" value="${esc(state.cq || '')}"></div>` : ''}
    <div class="file-list" id="cList"></div><div style="height:90px"></div>`;
  screen.querySelector('#cBack').onclick = () => { state.cloud = null; renderShell(); };
  const el = screen.querySelector('#cList');
  const card = (title, text, btns) => { el.innerHTML = `<div class="empty"><div class="empty-art">${scene('cloud')}</div><b>${title}</b><div>${text}</div><div style="display:flex;gap:10px;justify-content:center;flex-wrap:wrap;margin-top:14px">${btns.map(([id, l, k]) => `<button class="btn ${k || ''}" id="${id}">${l}</button>`).join('')}</div></div>`; };
  if (!acct) {
    const id = Cloud.clientId(p), dev = !Cloud.builtIn(p) && !PLAY;
    const what = p === 'google' ? 'Google Sheets and Excel files in Google Drive' : 'Excel files in OneDrive';
    if (!id) {
      if (!dev) { card(`${P.name}`, `${P.name} sync is coming soon in an update.`, []); return; }
      card(`Connect ${P.name}`, `Sign in once. Your ${what} then show here.<br><br><small>Setup needed first: an app ID from ${p === 'google' ? 'Google Cloud Console' : 'Microsoft Azure'}.</small>`, [['cConnect', 'Sign in', 'primary'], ['cSetup', 'Enter app ID']]);
    } else card(`Connect ${P.name}`, `Sign in once. Your ${what} then show here; open one, edit it, and every save goes back to ${P.short} automatically.<br><br><small>OfficeMate only opens the files you choose. Your sign-in stays on this phone. <a href="#" id="cPriv">Privacy policy</a></small>`,
      dev ? [['cConnect', 'Sign in', 'primary'], ['cSetup', 'App ID…']] : [['cConnect', `Sign in with ${p === 'google' ? 'Google' : 'Microsoft'}`, 'primary']]);
    el.querySelector('#cPriv')?.addEventListener('click', (e) => { e.preventDefault(); window.open(PRIVACY_URL, '_system'); });
    const setup = el.querySelector('#cSetup');
    if (setup) setup.onclick = async () => { const v = await prompt(`${P.name} app (client) ID`, Cloud.clientId(p), { placeholder: p === 'google' ? '1234…apps.googleusercontent.com' : '00000000-0000-0000-0000-000000000000' }); if (v != null) { Cloud.setClientId(p, v); renderShell(); } };
    el.querySelector('#cConnect').onclick = async () => {
      if (!Cloud.clientId(p)) return toast('Enter the app ID first');
      if (!(await Cloud.canSignIn())) return dialog({ title: 'New app version needed', body: '<p>Signing in needs OfficeMate 1.6 (APK). Install it from the download link, then try again.</p>', buttons: [{ label: 'Later', value: null }, { label: 'Download', value: true, kind: 'primary' }] }).then(async r => { if (r) { try { const j = await (await fetch(UPDATE_BASE + 'latest.json?t=' + Date.now())).json(); window.open(j.apk.url, '_system'); } catch { toast('No internet connection'); } } });
      try { await Cloud.signIn(p); } catch (e) { toast('Could not start sign-in: ' + e.message); }
    };
    return;
  }
  const draw = () => {
    const c = cloudCache[p]; if (!c) return;
    let list = c.files; const q = (state.cq || '').toLowerCase(); if (q) list = list.filter(f => f.name.toLowerCase().includes(q));
    el.innerHTML = '';
    if (p === 'google' && Cloud.googleNeedsPicker()) {
      const pick = h(`<button class="btn primary" style="margin:6px 16px 4px;width:calc(100% - 32px)">${icon('folder-open', 'sm')} Choose a sheet from Google Drive</button>`);
      pick.onclick = async () => {
        try {
          const f = await Cloud.pickGoogleSheet(); if (!f) return;
          const file = await withLoading('Opening from Google…', () => Cloud.download('google', f)); delete cloudCache.google; openFile(file);
        } catch (e) {
          if (e.message === 'NO_PICKER_KEYS' && (PLAY || Cloud.pickerBuiltIn())) toast('Choosing from Google Drive is coming soon');
          else if (e.message === 'NO_PICKER_KEYS') { const k = Cloud.googlePickerKeys(); const o = await form('Google Picker setup', [{ key: 'apiKey', label: 'API key', value: k.apiKey }, { key: 'projectNumber', label: 'Project number', value: k.projectNumber }], 'Save'); if (o) Cloud.setGooglePickerKeys(o.apiKey, o.projectNumber); }
          else toast('Could not open Google Drive: ' + e.message);
        }
      };
      el.appendChild(pick);
    }
    el.appendChild(h(`<div class="group-h">${list.length} ${p === 'google' && Cloud.googleNeedsPicker() ? 'sheets used with OfficeMate' : 'spreadsheets'} · changes sync back automatically</div>`));
    if (!list.length) { el.appendChild(h(`<div class="empty"><b>${q ? 'No matching sheets' : 'No spreadsheets yet'}</b><div>${p === 'google' && Cloud.googleNeedsPicker() ? 'Tap “Choose a sheet from Google Drive” above, or' : 'Open any sheet in OfficeMate and'} use ⋮ → Save to ${P.short}.</div></div>`)); return; }
    let lastGroup = null;
    list.slice(0, 400).forEach(f => {
      const g = dayGroup(f.mtime); if (g !== lastGroup) { el.appendChild(h(`<div class="group-h">${g}</div>`)); lastGroup = g; }
      const row = h(`<div class="file-row">${ficon('excel')}<div class="meta"><div class="name">${esc(f.name)}</div><div class="sub">${f.native ? 'Google Sheet' : esc(f.folder || P.short)} · ${fmtDate(f.mtime)}${f.size ? ' · ' + fmtSize(f.size) : ''}</div></div>${icon('cloud', 'sm')}</div>`);
      row.onclick = async () => {
        try { const file = await withLoading('Opening from ' + P.short + '…', () => Cloud.download(p, f)); openFile(file); }
        catch (e) { toast(e.message === 'NOT_SIGNED_IN' ? 'Please sign in again' : 'Could not open: ' + e.message); if (e.message === 'NOT_SIGNED_IN') renderShell(); }
      };
      el.appendChild(row);
    });
  };
  const load = async (force) => {
    if (cloudCache[p] && !force) { draw(); return; }
    if (!cloudCache[p]) el.innerHTML = `<div class="empty"><b>Loading your sheets…</b></div>`;
    try { cloudCache[p] = { files: await Cloud.listSheets(p), t: Date.now() }; if (state.cloud === p && document.body.contains(el)) draw(); }
    catch (e) { if (e.message === 'NOT_SIGNED_IN') { renderShell(); return; } el.innerHTML = `<div class="empty"><b>Could not load</b><div>${esc(navigator.onLine ? e.message : 'You are offline')}</div><button class="btn primary" id="cRetry" style="margin-top:12px">Try again</button></div>`; el.querySelector('#cRetry').onclick = () => load(true); }
  };
  screen.querySelector('#cq').oninput = (e) => { state.cq = e.target.value; draw(); };
  screen.querySelector('#cRefresh').onclick = () => load(true);
  screen.querySelector('#cMore').onclick = async () => {
    const r = await sheet(acct.email || P.name, [{ icon: 'refresh-cw', label: 'Refresh', value: 'r' }, ...(!Cloud.builtIn(p) && !PLAY ? [{ icon: 'key-round', label: 'App ID…', value: 'id' }] : []), '-', { icon: 'log-out', label: 'Sign out', value: 'out', danger: true }]);
    if (r === 'r') load(true);
    else if (r === 'id') { const v = await prompt(`${P.name} app (client) ID`, Cloud.clientId(p)); if (v != null) Cloud.setClientId(p, v); }
    else if (r === 'out' && await confirm('Sign out?', `${P.name} files you opened stay in OfficeMate, but stop syncing.`, 'Sign out', true)) { Cloud.signOut(p); delete cloudCache[p]; renderShell(); }
  };
  load(Date.now() - (cloudCache[p]?.t || 0) > 60000);
}

function fileInfo(f) {
  const typeName = { word: 'Word document', excel: 'Excel spreadsheet', ppt: 'PowerPoint presentation', pdf: 'PDF document', image: 'Photo' }[f.kind] || 'File';
  const when = (t) => t ? new Date(t).toLocaleString([], { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '—';
  const rows = [['Name', f.name], ['Type', `${typeName} (.${extOf(f.name)})`], ['Size', fmtSize(f.size || 0)], ['Modified', when(f.updated)], ['Last opened', when(f.opened)], ['Stored in', f.cloud ? 'Cloud + OfficeMate' : 'OfficeMate (on this phone)'], ['Starred', f.starred ? 'Yes' : 'No']];
  dialog({ title: 'File info', body: `<div class="info-grid">${rows.map(([k, v]) => `<span>${k}</span><b>${esc(String(v))}</b>`).join('')}</div>`, buttons: [{ label: 'Close', value: null, kind: 'primary' }] });
}

/* ---------------- Storage manager ---------------- */
async function storageManager() {
  const all = listRecent(), bin = listTrash(), sum = (l) => l.reduce((a, f) => a + (f.size || 0), 0);
  const total = sum(all) + sum(bin) + versionsUsage().size;
  const kinds = [['word', 'Documents', '#2B579A'], ['excel', 'Spreadsheets', '#107C41'], ['ppt', 'Presentations', '#C43E1C'], ['pdf', 'PDFs', '#D93025'], ['image', 'Photos', '#8B5CF6']];
  const rows = kinds.map(([k, l, c]) => { const fl = all.filter(f => f.kind === k); return { k, l, c, n: fl.length, s: sum(fl) }; });
  rows.push({ k: 'bin', l: 'Recycle bin', c: '#64748B', n: bin.length, s: sum(bin) });
  const vu = versionsUsage(); if (vu.n) rows.push({ k: 'ver', l: 'Earlier versions', c: '#0EA5E9', n: vu.n, s: vu.size, unit: 'version' });
  let quota = '';
  try { const e = await navigator.storage?.estimate?.(); if (e?.quota) quota = `${fmtSize(e.usage || 0)} of ${fmtSize(e.quota)} available to the app`; } catch {}
  const big = [...all].sort((a, b) => (b.size || 0) - (a.size || 0)).slice(0, 5);
  const bar = rows.filter(r => r.s).map(r => `<i style="flex:${r.s};background:${r.c}"></i>`).join('') || '<i style="flex:1;background:var(--border)"></i>';
  const body = h(`<div class="stor">
    <div class="stor-total"><b>${fmtSize(total)}</b><span>${quota || 'used by OfficeMate on this phone'}</span></div>
    <div class="stor-bar">${bar}</div>
    <div class="stor-rows">${rows.map(r => `<div><i style="background:${r.c}"></i><span>${r.l}<small>${r.n} ${r.unit || 'file'}${r.n === 1 ? '' : 's'}</small></span><b>${fmtSize(r.s)}</b></div>`).join('')}</div>
    ${big.length ? `<div class="stor-h">Largest files</div><div class="stor-big">${big.map(f => `<button data-id="${f.id}">${ficon(f.kind)}<span>${esc(f.name)}</span><b>${fmtSize(f.size || 0)}</b></button>`).join('')}</div>` : ''}
  </div>`);
  const r = await dialog({ title: 'Storage manager', body, buttons: [all.length || bin.length || vu.n ? { label: 'Clean up…', value: 'clean' } : null, { label: 'Close', value: null, kind: 'primary' }].filter(Boolean),
    onOpen: (el, fin) => {
      el.querySelectorAll('.stor-big [data-id]').forEach(b => b.onclick = () => fin('f:' + b.dataset.id));
      countUp(el.querySelector('.stor-total b'), total, (v) => fmtSize(v));
      el.querySelectorAll('.stor-bar i').forEach((seg, k) => seg.animate?.([{ transform: 'scaleX(0)', opacity: 0 }, { transform: 'none', opacity: 1 }], { duration: 650, delay: 120 + k * 70, easing: 'cubic-bezier(.2,0,0,1)', fill: 'backwards' }));
      el.querySelectorAll('.stor-rows > div, .stor-big button').forEach((r, k) => r.animate?.([{ transform: 'translateY(8px)', opacity: 0 }, { transform: 'none', opacity: 1 }], { duration: 380, delay: 160 + k * 40, easing: 'cubic-bezier(.2,0,0,1)', fill: 'backwards' }));
    } });
  if (r === 'clean') {
    const c = await sheet('Clean up', [
      all.length > 1 && { icon: 'copy', label: 'Find duplicate files', value: 'dupes' },
      vu.n && { icon: 'history', label: `Delete earlier versions (${fmtSize(vu.size)})`, value: 'vers' },
      bin.length && { icon: 'trash-2', label: `Empty Recycle bin (${fmtSize(sum(bin))})`, value: 'empty', danger: true },
    ]);
    if (c === 'dupes') return findDuplicates();
    if (c === 'vers') { if (await confirm('Delete earlier versions?', `${vu.n} earlier version(s) of your files will be deleted. The files themselves stay as they are.`, 'Delete', true)) { await dropAllVersions(); toast('Earlier versions deleted'); } return; }
    if (c === 'empty') { if (await confirm('Empty Recycle bin?', `${bin.length} file(s) will be permanently deleted. This cannot be undone.`, 'Empty', true)) { await emptyTrash(); toast('Recycle bin emptied'); renderShell(); } }
    return;
  }
  if (r === 'empty') { if (await confirm('Empty Recycle bin?', `${bin.length} file(s) will be permanently deleted. This cannot be undone.`, 'Empty', true)) { await emptyTrash(); toast('Recycle bin emptied'); renderShell(); } }
  else if (r && r.startsWith('f:')) { const f = all.find(x => x.id === r.slice(2)); if (f) fileMenu(f); }
}

/* Duplicate files: the same bytes kept more than once. The copy opened last is kept. */
async function findDuplicates() {
  const all = listRecent();
  const groups = await withLoading('Looking for duplicates…', async () => {
    const by = new Map(), bySize = new Map();
    for (const f of all) { const k = f.size || 0; if (!bySize.has(k)) bySize.set(k, []); bySize.get(k).push(f); } // only files of equal size can be equal
    for (const list of bySize.values()) {
      if (list.length < 2) continue;
      for (const f of list) {
        const b = await getBlob(f.id); if (!b) continue;
        const hx = [...new Uint8Array(await crypto.subtle.digest('SHA-256', await b.arrayBuffer()))].map(x => x.toString(16).padStart(2, '0')).join('');
        if (!by.has(hx)) by.set(hx, []); by.get(hx).push(f);
      }
    }
    return [...by.values()].filter(g => g.length > 1).map(g => g.sort((a, b) => (b.opened || b.updated || 0) - (a.opened || a.updated || 0)));
  });
  if (!groups.length) { toast('No duplicate files found'); return; }
  const extra = groups.flatMap(g => g.slice(1)), size = extra.reduce((a, f) => a + (f.size || 0), 0);
  const body = h(`<div class="dupes"><p>${extra.length} extra cop${extra.length === 1 ? 'y' : 'ies'} of ${groups.length} file(s), ${fmtSize(size)}. The copy you opened last is kept; the others go to the Recycle bin (30 days to restore).</p>
    ${groups.slice(0, 12).map(g => `<div class="dup-g"><b class="no-tr">${esc(g[0].name)}</b>${g.slice(1).map(f => `<small class="no-tr">${icon('copy', 'sm')} ${esc(f.name)} · ${fmtDate(f.updated || f.opened)}</small>`).join('')}</div>`).join('')}</div>`);
  const r = await dialog({ title: 'Duplicate files', body, buttons: [{ label: 'Cancel', value: null }, { label: `Move ${extra.length} to Recycle bin`, value: 'go', kind: 'primary' }] });
  if (r !== 'go') return;
  const ids = extra.map(f => f.id); ids.forEach(id => trashRecent(id)); renderShell();
  toast(`${extra.length} duplicate(s) moved to Recycle bin`, 5000, { label: 'Undo', run: () => { ids.forEach(id => restoreTrash(id)); renderShell(); } });
}

/* ---------------- Private folder (encrypted with the PIN) ---------------- */
async function openPrivateFolder() {
  if (!(await Lock.ensureUnlocked('Private folder'))) return;
  state.tab = 'files'; state.cloud = 'private'; renderShell();
}
async function moveToPrivate(files) {
  if (!(await Lock.ensureUnlocked('Move to Private folder'))) return;
  const phone = files.filter(f => f.devicePath), cloud = files.filter(f => f.cloud);
  const o = await form('Move to Private folder', [
    ...(phone.length && isNative() ? [{ key: 'delPhone', label: 'Also delete the original from phone storage', type: 'checkbox', value: true }] : []),
  ], 'Move', `${files.length === 1 ? `“${files[0].name}”` : files.length + ' files'} will be encrypted with your PIN and hidden from Home, Files and search.${cloud.length ? ' The copy in Google Drive / OneDrive is not changed.' : ''}`);
  if (!o) return;
  let kept = 0;
  const ids = await withLoading('Encrypting…', async () => {
    const done = [];
    for (const f of files) {
      const blob = await getBlob(f.id); if (!blob) continue;
      await Lock.addPrivate(f.name, f.kind, blob);
      let safe = true; // edits not written back: the phone still has the only complete file, so take that along before deleting it
      if (o.delPhone && f.devicePath && f.pending) {
        try { await Lock.addPrivate(`${baseName(f.name)} (original).${extOf(f.devicePath)}`, f.kind, await Phone.readDeviceFile({ path: f.devicePath, name: f.name })); }
        catch (e) { safe = false; kept++; console.warn('keep original', e); }
      }
      if (o.delPhone && f.devicePath && safe) { try { const { Filesystem } = await import('@capacitor/filesystem'); await Filesystem.deleteFile({ path: 'file://' + f.devicePath }); } catch (e) { console.warn('delete original', e); } }
      await removeRecent(f.id); done.push(f.id);
    }
    return done;
  });
  if (o.delPhone) Phone.refresh(true);
  if (kept) toast('Moved. The original is still on your phone because it could not be read.', 6000);
  else toast(`${nFiles(ids.length)} moved to Private folder`, 4000, { label: 'Open', run: openPrivateFolder });
  state.selectMode = false; state.selected?.clear?.(); renderShell();
}
async function moveOutOfPrivate(m) {
  const blob = await Lock.readPrivate(m.id); if (!blob) return toast('File is no longer available');
  const id = newId(); await putBlob(id, blob);
  upsertRecent({ id, name: m.name, kind: m.kind, size: blob.size, updated: Date.now() });
  await Lock.deletePrivate(m.id); toast(`“${m.name}” moved back to Files`); renderShell();
}
function renderPrivate(screen) {
  const list = Lock.listPrivate();
  screen.innerHTML = `<div class="appbar" style="padding-top:calc(var(--safe-top) + 8px)"><button class="icon-btn" id="pBack">${icon('chevron-left')}</button><div class="title" style="flex:1"><b>Private folder</b><small style="display:block;opacity:.65;font-weight:500">${nFiles(list.length)} · encrypted</small></div>
      <button class="icon-btn" id="pAdd" title="Add files">${icon('plus')}</button><button class="icon-btn" id="pLock" title="Lock now">${icon('lock')}</button></div>
    <div class="priv-note">${icon('shield-check', 'sm')}<span>Files here are encrypted with your PIN (AES-256) and never shown in Home, Files or search. Long-press or ⋮ on a file in Files → <b>Move to Private folder</b>.</span></div>
    <div class="file-list" id="pList"></div><div style="height:90px"></div>`;
  screen.querySelector('#pBack').onclick = () => { state.cloud = null; renderShell(); };
  screen.querySelector('#pLock').onclick = () => { Lock.lockNow(); state.cloud = null; renderShell(); toast('Private folder locked'); };
  screen.querySelector('#pAdd').onclick = async () => {
    const picked = await pickFiles(ACCEPT.any, true); if (!picked.length) return;
    await withLoading('Encrypting…', async () => { for (const f of picked) await Lock.addPrivate(f.name, kindOf(f.name), f); });
    toast(`${picked.length} file(s) added · the original on your phone is not changed`); renderShell();
  };
  const el = screen.querySelector('#pList');
  if (!list.length) { el.innerHTML = `<div class="empty"><div class="empty-art">${scene('lock')}</div><b>Nothing here yet</b><div>Tap + to add files, or use ⋮ → Move to Private folder on any file.</div></div>`; return; }
  list.forEach(m => {
    const row = h(`<div class="file-row" data-id="${esc(m.id)}">${ficon(m.kind)}<div class="meta"><div class="name">${esc(m.name)}</div><div class="sub">${fmtSize(m.size || 0)} · ${fmtDate(m.updated)}</div></div><button class="icon-btn" data-a="more">${icon('ellipsis-vertical', 'sm')}</button></div>`);
    const open = async () => {
      const blob = await withLoading('Decrypting…', () => Lock.readPrivate(m.id)); if (!blob) return toast('File is no longer available');
      if (m.kind === 'unknown') return shareFile(blob, m.name);
      openEditor(m.kind, { file: new File([blob], m.name, { type: blob.type }), id: m.id, name: m.name, private: true });
    };
    row.onclick = (e) => { if (!e.target.closest('.icon-btn')) open(); };
    row.querySelector('[data-a=more]').onclick = async () => {
      const r = await sheet(m.name, [
        { icon: 'folder-open', label: 'Open', value: 'open' },
        { icon: 'folder-output', label: 'Move out of Private folder', value: 'out' },
        { icon: 'pencil', label: 'Rename', value: 'rename' },
        { icon: 'download', label: 'Save a copy to device', value: 'save' },
        { icon: 'share-2', label: 'Share', value: 'share' },
        '-',
        { icon: 'trash-2', label: 'Delete forever', value: 'del', danger: true },
      ]);
      try {
        if (r === 'open') open();
        else if (r === 'out') moveOutOfPrivate(m);
        else if (r === 'rename') { const n = await prompt('Rename', baseName(m.name)); if (n) { await Lock.renamePrivate(m.id, n.trim() + '.' + extOf(m.name)); renderShell(); } }
        else if (r === 'save') { const s = await saveToDevice(await Lock.readPrivate(m.id), m.name); toast(`Saved to ${s.where}/${s.name} (not encrypted)`); }
        else if (r === 'share') await shareFile(await Lock.readPrivate(m.id), m.name);
        else if (r === 'del') { if (await confirm('Delete forever?', `"${m.name}" will be permanently deleted. This cannot be undone.`, 'Delete', true)) { await rowOut(row); await Lock.deletePrivate(m.id); renderShell(); } }
      } catch (e) { toast('Failed: ' + e.message); }
    };
    el.appendChild(row);
  });
}
window.addEventListener('om-locked', () => { if (state.cloud === 'private') { state.cloud = null; renderShell(); } });

/* ---------------- Recycle bin ---------------- */
function renderTrash(screen) {
  const list = listTrash();
  screen.innerHTML = `<div class="appbar" style="padding-top:calc(var(--safe-top) + 8px)"><button class="icon-btn" id="tBack">${icon('chevron-left')}</button><div class="title" style="flex:1"><b>Recycle bin</b><small style="display:block;opacity:.65;font-weight:500">Files are deleted forever after 30 days</small></div>${list.length ? `<button class="icon-btn" id="tEmpty" title="Empty Recycle bin">${icon('trash-2')}</button>` : ''}</div>
    <div class="file-list" id="tList"></div><div style="height:90px"></div>`;
  screen.querySelector('#tBack').onclick = () => { state.cloud = null; renderShell(); };
  const el = screen.querySelector('#tList');
  if (!list.length) { el.innerHTML = `<div class="empty"><div class="empty-art">${scene('trash')}</div><b>Recycle bin is empty</b><div>Files you delete stay here for 30 days, so you can restore them.</div></div>`; return; }
  list.forEach(f => {
    const left = trashDaysLeft(f);
    const row = h(`<div class="file-row trash-row">${ficon(f.kind)}<div class="meta"><div class="name">${esc(f.name)}</div><div class="sub">${fmtSize(f.size || 0)} · <b>${left ? `${left} day${left > 1 ? 's' : ''} left` : 'Deleting soon'}</b></div></div>
      <button class="icon-btn" data-a="restore" title="Restore">${icon('rotate-ccw', 'sm')}</button><button class="icon-btn" data-a="purge" title="Delete forever">${icon('x', 'sm')}</button></div>`);
    row.querySelector('[data-a=restore]').onclick = async () => { await rowOut(row); restoreTrash(f.id); toast(`Restored “${f.name}”`); renderShell(); };
    row.querySelector('[data-a=purge]').onclick = async () => { if (await confirm('Delete forever?', `"${f.name}" will be permanently deleted. This cannot be undone.`, 'Delete', true)) { await rowOut(row); await purgeTrash(f.id); renderShell(); } };
    el.appendChild(row);
  });
  screen.querySelector('#tEmpty').onclick = async () => { if (await confirm('Empty Recycle bin?', `${list.length} file(s) will be permanently deleted. This cannot be undone.`, 'Empty', true)) { await emptyTrash(); toast('Recycle bin emptied'); renderShell(); } };
}

/* ---------------- Version history: earlier saves of a file ---------------- */
function whenText(t) {
  const d = new Date(t), now = new Date(), day = 86400e3;
  const time = d.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
  const d0 = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  if (t >= d0) return 'Today ' + time;
  if (t >= d0 - day) return 'Yesterday ' + time;
  return d.toLocaleDateString([], { day: 'numeric', month: 'short', year: d.getFullYear() === now.getFullYear() ? undefined : 'numeric' }) + ' ' + time;
}
async function versionHistory(f, ed = null) {
  for (;;) {
    const list = listVersions(f.id);
    if (!list.length) { toast('No earlier versions yet. They are kept each time you save.'); return; }
    const k = await sheet(`Version history · ${baseName(f.name)}`, [
      ...list.map((v, i) => ({ icon: i ? 'history' : 'clock', label: `${whenText(v.t)} · ${fmtSize(v.size)}`, value: String(v.k) })),
      '-', { icon: 'info', label: 'The last 10 saves are kept on this phone. Private files keep none.', value: '' },
    ]);
    if (!k) return;
    const v = list.find(x => String(x.k) === k); if (!v) return;
    const a = await sheet(whenText(v.t), [
      { icon: 'eye', label: 'Open as a copy', value: 'copy' },
      { icon: 'rotate-ccw', label: 'Restore this version', value: 'restore' },
      { icon: 'share-2', label: 'Share this version', value: 'share' },
      '-', { icon: 'trash-2', label: 'Delete this version', value: 'del', danger: true },
    ]);
    if (!a) continue;
    const blob = await getVersion(f.id, v.k);
    if (!blob) { toast('This version is no longer available'); await deleteVersion(f.id, v.k); continue; }
    const vname = `${baseName(f.name)} (${whenText(v.t).replace(/[/:]/g, '.')}).${extOf(f.name)}`;
    if (a === 'del') { if (await confirm('Delete this version?', whenText(v.t), 'Delete', true)) { await deleteVersion(f.id, v.k); toast('Version deleted'); } continue; }
    if (a === 'share') { await shareFile(blob, vname); return; }
    if (a === 'copy') {
      const id = newId(); await putBlob(id, blob);
      upsertRecent({ id, name: vname, kind: f.kind, size: blob.size, updated: Date.now() });
      if (ed) await ed.close?.();
      const m = getMeta(id); if (m) openRecent(m); else renderShell();
      return;
    }
    if (a === 'restore') {
      if (!(await confirm('Restore this version?', `The file will go back to how it was on ${whenText(v.t)}. What it has now is kept in Version history.`, 'Restore'))) continue;
      if (ed) { // inside the editor: save through it so the phone or cloud copy follows, then reopen
        await withLoading('Restoring…', async () => { await keepVersion(f.id, true); await ed.persist(blob, extOf(f.name)); });
        ed.discard();
        const m = getMeta(f.id) || f;
        await openEditor(f.kind, { file: new File([blob], m.name, { type: blob.type }), id: f.id, name: m.name, devicePath: m.devicePath, cloud: m.cloud });
      } else {
        await keepVersion(f.id, true); await putBlob(f.id, blob);
        patchRecent(f.id, { size: blob.size, updated: Date.now() }); renderShell();
        if (f.devicePath || f.cloud) toast('Restored in OfficeMate. Open and save it to update the copy on your phone or cloud too.', 5000);
      }
      toast('Version restored');
      return;
    }
  }
}

async function fileMenu(f) {
  const r = await sheet(f.name, [
    { icon: 'folder-open', label: 'Open', value: 'open' },
    { icon: 'download', label: 'Save to device', value: 'save' },
    { icon: 'share-2', label: 'Share', value: 'share' },
    { icon: 'pencil', label: 'Rename', value: 'rename' },
    { icon: 'copy', label: 'Make a copy', value: 'copy' },
    { icon: 'star', label: f.starred ? 'Remove star' : 'Star', value: 'star' },
    { icon: 'info', label: 'File info', value: 'info' },
    listVersions(f.id).length && { icon: 'history', label: `Version history (${listVersions(f.id).length})`, value: 'versions' },
    { icon: 'folder-lock', label: 'Move to Private folder', value: 'private' },
    '-',
    { icon: 'trash-2', label: 'Move to Recycle bin', value: 'del', danger: true },
  ]);
  if (!r) return;
  const blob = ['save', 'share', 'copy'].includes(r) ? await getBlob(f.id) : null;
  try {
    if (r === 'open') openRecent(f);
    else if (r === 'versions') await versionHistory(f);
    else if (r === 'save') { const s = await saveToDevice(blob, f.name); toast(`Saved to ${s.where}/${s.name}`); }
    else if (r === 'share') await shareFile(blob, f.name);
    else if (r === 'rename') {
      const n = await prompt('Rename', baseName(f.name));
      if (n) { patchRecent(f.id, { name: n.trim() + '.' + extOf(f.name) }); renderShell(); }
    } else if (r === 'copy') {
      const id = newId(); await putBlob(id, blob);
      upsertRecent({ ...f, id, name: baseName(f.name) + ' (copy).' + extOf(f.name), updated: Date.now(), starred: false, devicePath: undefined, cloud: undefined, backup: undefined, pending: undefined });
      renderShell();
    } else if (r === 'star') { patchRecent(f.id, { starred: !f.starred }); renderShell(); }
    else if (r === 'del') {
      await rowOut(document.querySelector(`.file-row[data-id="${CSS.escape(f.id)}"]`));
      trashRecent(f.id); renderShell();
      toast('Moved to Recycle bin', 5000, { label: 'Undo', run: () => { restoreTrash(f.id); renderShell(); flash([f.id]); } });
    } else if (r === 'info') fileInfo(f);
    else if (r === 'private') await moveToPrivate([f]);
  } catch (e) { toast('Failed: ' + e.message); }
}

/* ---------------- Tools tab ---------------- */
export const TOOL_LIST = [
  ['imgedit', 'Edit photo', 'image', '#8B5CF6'],
  ['merge', 'Merge PDF', 'combine', '#D93025'],
  ['split', 'Split PDF', 'scissors', '#E8710A'],
  ['img2pdf', 'Images to PDF', 'images', '#8E44AD'],
  ['scan', 'Scan to PDF', 'scan-line', '#0B8043'],
  ['rotate', 'Rotate pages', 'rotate-cw', '#1A73E8'],
  ['delete', 'Delete pages', 'file-minus', '#C5221F'],
  ['reorder', 'Reorder pages', 'arrow-down-up', '#12807C'],
  ['extract', 'Extract pages', 'file-output', '#B06000'],
  ['watermark', 'Watermark', 'stamp', '#5E35B1'],
  ['pagenum', 'Page numbers', 'list-ordered', '#3949AB'],
  ['compress', 'Compress PDF', 'minimize-2', '#00897B'],
  ['grayscale', 'Grayscale PDF', 'contrast', '#475569'],
  ['pdf2img', 'PDF to images', 'image', '#AD1457'],
  ['pdf2word', 'PDF to Word', 'file-text', '#2B579A'],
  ['ocr', 'Photo to text', 'scan-text', '#C2410C'],
  ['office2pdf', 'Office to PDF', 'file-type', '#C43E1C'],
  ['sign', 'Sign PDF', 'signature', '#37474F'],
  ['meta', 'Edit info', 'info', '#546E7A'],
  ['crop', 'Crop pages', 'crop', '#0E7490'],
  ['nup', 'Pages per sheet', 'layout-grid', '#7C3AED'],
  ['pdf2txt', 'PDF to Text', 'file-code', '#475569'],
  ['comparepdf', 'Compare PDF', 'git-compare-arrows', '#0369A1'],
  ['pdf2csv', 'PDF to CSV', 'table-2', '#107C41'],
  ['flatten', 'Flatten PDF', 'layers', '#6366F1'],
  ['splitn', 'Split by N pages', 'scissors', '#EA580C'],
  ['unlock', 'Unlock PDF', 'lock-open', '#059669'],
  ['protect', 'Protect PDF', 'file-lock', '#B91C1C'],
  ['private', 'Private folder', 'folder-lock', '#4338CA'],
  ['qr', 'QR code maker', 'qr-code', '#0F766E'],
  ['qrscan', 'Scan QR / Barcode', 'scan-qr-code', '#1D4ED8'],
  ['passport', 'Passport photo', 'contact', '#BE185D'],
  ['collage', 'Photo collage', 'layout-dashboard', '#7C3AED'],
  ['gst', 'GST calculator', 'percent', '#B45309'],
  ['emi', 'EMI calculator', 'landmark', '#047857'],
  ['imgsize', 'Resize photo (KB)', 'minimize-2', '#0E7490'],
  ['unit', 'Unit converter', 'ruler', '#9333EA'],
  ['age', 'Age calculator', 'cake', '#DB2777'],
  ['pct', 'Percentage', 'percent-circle', '#2563EB'],
  ['signmk', 'Signature maker', 'signature', '#334155'],
  ['invoice', 'Invoice / Bill', 'receipt-indian-rupee', '#0F766E'],
  ['invest', 'SIP / FD / RD', 'trending-up', '#15803D'],
  ['text', 'Text tools', 'whole-word', '#7C3AED'],
];
const TOOL_GROUPS = [
  ['Everyday tools', ['invoice', 'qr', 'qrscan', 'passport', 'imgsize', 'signmk', 'collage', 'text']],
  ['Calculators', ['gst', 'emi', 'invest', 'pct', 'age', 'unit']],
  ['Photos', ['imgedit', 'img2pdf', 'scan', 'pdf2img']],
  ['PDF editing', ['merge', 'split', 'splitn', 'rotate', 'delete', 'reorder', 'extract', 'comparepdf', 'sign', 'watermark', 'pagenum', 'crop', 'nup', 'flatten', 'meta']],
  ['Security', ['protect', 'unlock', 'private']],
  ['Convert', ['ocr', 'pdf2word', 'pdf2txt', 'pdf2csv', 'office2pdf', 'compress', 'grayscale']],
];
function renderTools(screen) {
  const byId = Object.fromEntries(TOOL_LIST.map(t => [t[0], t]));
  screen.innerHTML = `<div class="topbar" style="padding-top:calc(var(--safe-top) + 10px)"><div class="tb-row"><div class="tb-title" style="font-size:22px">Apps</div></div>
    <div class="hint" style="margin:2px 0 4px">Everything runs on your phone. Files never leave your device.</div>
    <label class="searchbar apps-search">${icon('search')}<input type="search" placeholder="Search ${TOOL_LIST.length} tools" enterkeyhint="search"></label></div>
    <div class="apps-banner">${fan()}<div><b>Create</b><span>New document, sheet or slides</span></div><button class="btn" id="newBtn">${icon('plus', 'sm')} New</button></div>
    ${[...(recentTools().filter(id => byId[id]).length ? [['Recently used', recentTools().filter(id => byId[id]).slice(0, 4)]] : []), ...TOOL_GROUPS].map(([g, ids]) => `<div class="section-title">${g}</div><div class="tools-grid">${ids.map(id => { const [, l, ic, c] = byId[id]; return `<button class="tool" data-id="${id}" data-en="${esc(l.toLowerCase())}"><div class="ti" style="background-color:${c};--c:${c}">${icon(ic)}</div><span>${l}</span></button>`; }).join('')}</div>`).join('')}
    <div class="empty apps-none" hidden><div class="empty-art">${scene('search')}</div><p>No tool matches that search.</p></div><div style="height:90px"></div>`;
  screen.querySelector('#newBtn').onclick = createMenu;
  const q = screen.querySelector('.apps-search input');
  q.oninput = () => {
    const v = q.value.trim().toLowerCase(); let any = false;
    screen.querySelectorAll('.tools-grid').forEach(g => {
      let n = 0; g.querySelectorAll('.tool').forEach(t => { const shown = `${t.dataset.en} ${t.textContent.toLowerCase()}`, words = shown.split(/[^\p{L}\p{M}\p{N}]+/u), hit = !v || (v.includes(' ') ? shown.includes(v) : words.some(w => w.startsWith(v)) || t.dataset.id.startsWith(v)); t.hidden = !hit; if (hit) n++; });
      g.hidden = !n; g.previousElementSibling.hidden = !n; if (n) any = true;
    });
    screen.querySelector('.apps-banner').hidden = !!v; screen.querySelector('.apps-none').hidden = any;
  };
  screen.querySelectorAll('.tool').forEach(b => b.onclick = () => runToolById(b.dataset.id));
}

/* ---------------- Settings ---------------- */
function renderSettings(screen) {
  const s = getSettings();
  const all = listRecent();
  screen.innerHTML = `<div class="me-card" style="padding-top:calc(var(--safe-top) + 22px)">
      <button class="avatar big" id="meAvatar">${esc((s.author || 'O').trim()[0].toUpperCase())}</button>
      <div style="flex:1;min-width:0"><div class="me-name">${esc(s.author || 'Set your name')}</div><div class="me-sub">Offline office · no account needed</div></div>
    </div>
    <div class="me-stats">${[['word', 'Docs'], ['excel', 'Sheets'], ['ppt', 'Slides'], ['pdf', 'PDFs'], ['image', 'Photos']].map(([k, l]) => `<div><b>${all.filter(f => f.kind === k).length}</b><span>${l}</span></div>`).join('')}</div>
    <div class="section-title">${tr('appearance')}</div>
    <div class="list-group">
      <div class="list-item">${icon('palette')}<div class="grow">Theme</div>
        <div class="seg">${[['light', 'Light'], ['dark', 'Dark'], ['system', 'Auto']].map(([v, l]) => `<button data-th="${v}" class="${s.theme === v ? 'on' : ''}">${l}</button>`).join('')}</div></div>
      <div class="list-item">${icon('languages')}<div class="grow">${tr('language')}</div>
        <div class="seg">${[['en', 'EN'], ['mr', 'मराठी'], ['hi', 'हिंदी']].map(([v, l]) => `<button data-lang="${v}" class="${(s.lang || 'en') === v ? 'on' : ''}">${l}</button>`).join('')}</div></div>
    </div>
    <div class="section-title">App style</div>
    <div class="style-pick">
      <button data-ui="clay" class="${s.uiStyle === 'clay' ? 'on' : ''}"><div class="pv cly"><i></i><i></i><i></i><b></b></div>Clay<small>Soft 3D &amp; melt motion</small></button>
      <button data-ui="x" class="${!['glass', 'material', 'modern', 'clay'].includes(s.uiStyle) ? 'on' : ''}"><div class="pv x16"><i></i><i></i><i></i><b></b><em></em></div>Android 16<small>Material Expressive</small></button>
      <button data-ui="modern" class="${s.uiStyle === 'modern' ? 'on' : ''}"><div class="pv mdn"><i></i><i></i><i></i><b></b></div>Modern<small>Clean &amp; minimal</small></button>
      <button data-ui="material" class="${s.uiStyle === 'material' ? 'on' : ''}"><div class="pv mat"><i></i><i></i><i></i><b></b></div>Material You<small>Android style</small></button>
      <button data-ui="glass" class="${s.uiStyle === 'glass' ? 'on' : ''}"><div class="pv gls"><i></i><i></i><b></b></div>Liquid Glass<small>iOS glass</small></button>
    </div>
    ${!['glass', 'modern', 'clay'].includes(s.uiStyle) ? `<div class="section-title">Colours</div><div class="color-pick">${SEEDS.map(([c, l]) => { const v = schemeColors(c, document.documentElement.classList.contains('dark')); return `<button data-seed="${c}" aria-label="${l}" class="${(s.seed || SEEDS[0][0]) === c ? 'on' : ''}"><span style="--a:${v[0]};--b:${v[4]};--c:${v[6]}"></span></button>`; }).join('')}</div>` : ''}
    <div class="section-title">Editing</div>
    <div class="list-group">
      <button class="list-item" id="author">${icon('user')}<div class="grow">Author name<div class="sub">${esc(s.author || 'Not set')}</div></div></button>
      <div class="list-item">${icon('save')}<div class="grow">Auto-save<div class="sub">Save changes automatically a few seconds after you edit</div></div><button class="switch ${s.autosave ? 'on' : ''}" data-sw="autosave"></button></div>
      <div class="list-item">${icon('smartphone')}<div class="grow">Save to the original file<div class="sub">Files opened from your phone are updated in place as you edit</div></div><button class="switch ${s.saveOriginal !== false ? 'on' : ''}" data-sw="saveOriginal"></button></div>
      <div class="list-item">${icon('file')}<div class="grow">Page view for documents<div class="sub">On tablets. Phones always open in reflow view; switch under Layout</div></div><button class="switch ${s.pageView ? 'on' : ''}" data-sw="pageView"></button></div>
      <div class="list-item">${icon('spell-check')}<div class="grow">Spell check</div><button class="switch ${s.spell ? 'on' : ''}" data-sw="spell"></button></div>
      <div class="list-item">${icon('vibrate')}<div class="grow">Haptic feedback<div class="sub">A light tick when you switch tabs, toggle or finish a task</div></div><button class="switch ${s.haptics !== false ? 'on' : ''}" data-sw="haptics"></button></div>
    </div>
    <div class="section-title">Security</div>
    <div class="list-group">
      ${Lock.hasPin() ? `
      <div class="list-item">${icon('lock-keyhole')}<div class="grow">App lock<div class="sub">Ask for your PIN when OfficeMate opens</div></div><button class="switch ${Lock.appLockOn() ? 'on' : ''}" data-lk="app"></button></div>
      <button class="list-item" id="lkTime">${icon('timer')}<div class="grow">Lock again after<div class="sub">${({ 0: 'Immediately', 30: '30 seconds', 60: '1 minute', 300: '5 minutes', 900: '15 minutes' })[Lock.lockTimeout()] || Lock.lockTimeout() + ' s'} in the background</div></div>${icon('chevron-right', 'sm')}</button>
      <button class="list-item" id="lkChange">${icon('key-round')}<div class="grow">Change PIN</div>${icon('chevron-right', 'sm')}</button>
      <button class="list-item" id="lkOff">${icon('shield-off')}<div class="grow">Turn off PIN<div class="sub">Only when the Private folder is empty</div></div>${icon('chevron-right', 'sm')}</button>`
      : `<button class="list-item" id="lkSet">${icon('lock-keyhole')}<div class="grow">Set up App lock<div class="sub">Protect OfficeMate and the Private folder with a PIN</div></div>${icon('chevron-right', 'sm')}</button>`}
      <button class="list-item" id="lkPriv">${icon('folder-lock')}<div class="grow">Private folder<div class="sub">Encrypted files hidden behind your PIN</div></div>${icon('chevron-right', 'sm')}</button>
    </div>
    <div class="section-title">${tr('backup')} ${getSettings().lang === 'mr' ? 'आणि' : '&amp;'} ${tr('storage')}</div>
    <div class="list-group">
      <button class="list-item" id="bkExport">${icon('archive')}<div class="grow">${tr('exportZip')}<div class="sub">Save all documents &amp; settings into one ZIP file</div></div>${icon('chevron-right', 'sm')}</button>
      <button class="list-item" id="bkImport">${icon('upload')}<div class="grow">${tr('importZip')}<div class="sub">Restore files from a previous OfficeMate backup ZIP</div></div>${icon('chevron-right', 'sm')}</button>
      <button class="list-item" id="storageBtn">${icon('hard-drive')}<div class="grow">Storage manager<div class="sub">${fmtSize(all.reduce((a, f) => a + (f.size || 0), 0) + listTrash().reduce((a, f) => a + (f.size || 0), 0))} used by OfficeMate</div></div>${icon('chevron-right', 'sm')}</button>
      <div class="list-item">${icon('folder')}<div class="grow">Saved files location<div class="sub">${isNative() ? 'Documents/OfficeMate' : 'Browser downloads'} · ${fmtSize(all.reduce((a, f) => a + (f.size || 0), 0))} cached</div></div></div>
      <button class="list-item" id="clear" style="color:#D93025">${icon('trash-2')}<div class="grow">${tr('clearRecent')}</div></button>
    </div>
    <div class="section-title">About</div>
    <div class="list-group">
      <div class="list-item">${icon('info')}<div class="grow">OfficeMate<div class="sub">Version ${APP_VERSION} · Word, Excel, PowerPoint & PDF</div></div></div>
      <button class="list-item" id="updBtn">${icon('refresh-cw')}<div class="grow">Check for updates<div class="sub">Updates download automatically when you're online</div></div>${icon('chevron-right', 'sm')}</button>
      <button class="list-item" id="privBtn">${icon('shield-check')}<div class="grow">Privacy policy<div class="sub">Works offline. No ads, no tracking. Files go to Google/OneDrive only when you connect them.</div></div>${icon('chevron-right', 'sm')}</button>
    </div><div style="height:90px"></div>`;
  screen.querySelectorAll('[data-ui]').forEach(b => b.onclick = () => {
    if (getSettings().uiStyle === b.dataset.ui || (!getSettings().uiStyle && b.dataset.ui === 'x')) return;
    const go = () => { setSetting('uiStyle', b.dataset.ui); applyTheme(); const st = screen.scrollTop; renderShell(); document.querySelector('#app > .screen:not(.screen-ghost)').scrollTop = st; };
    if (document.startViewTransition) document.startViewTransition(go); else go();
  });
  screen.querySelectorAll('[data-th]').forEach(b => b.onclick = () => {
    if (getSettings().theme === b.dataset.th) return;
    themeReveal(b, () => { setSetting('theme', b.dataset.th); applyTheme(); const st = screen.scrollTop; renderShell(); document.querySelector('#app > .screen:not(.screen-ghost)').scrollTo({ top: st, behavior: 'instant' }); });
  });
  screen.querySelectorAll('[data-seed]').forEach(b => b.onclick = () => {
    const go = () => { setSetting('seed', b.dataset.seed); applyTheme(); const st = screen.scrollTop; renderShell(); document.querySelector('#app > .screen:not(.screen-ghost)').scrollTop = st; };
    if (document.startViewTransition) document.startViewTransition(go); else go();
  });
  screen.querySelectorAll('[data-lang]').forEach(b => b.onclick = () => { setSetting('lang', b.dataset.lang); setLanguage(b.dataset.lang).catch(() => toast('Could not load this language')).then(() => renderShell()); });
  screen.querySelector('#bkExport').onclick = async () => {
    try {
      const zip = await withLoading('Creating backup…', async () => {
        const z = new JSZip();
        const items = listRecent();
        z.file('manifest.json', JSON.stringify({ version: APP_VERSION, date: new Date().toISOString(), settings: getSettings(), recents: items }, null, 2));
        for (const m of items) {
          const b = await getBlob(m.id);
          if (b) z.file(`files/${m.id}`, b);
        }
        return z.generateAsync({ type: 'blob' });
      });
      const fname = `OfficeMate-backup-${new Date().toISOString().slice(0, 10)}.zip`;
      const saved = await saveToDevice(zip, fname);
      toast(`Backup saved: ${saved.name}`);
    } catch (e) { toast('Backup failed: ' + e.message); }
  };
  screen.querySelector('#bkImport').onclick = async () => {
    try {
      const [zf] = await pickFiles('.zip');
      if (!zf) return;
      const count = await withLoading('Restoring backup…', async () => {
        const z = await JSZip.loadAsync(await zf.arrayBuffer());
        const mf = z.file('manifest.json');
        if (!mf) throw new Error('Invalid OfficeMate backup ZIP');
        const data = JSON.parse(await mf.async('string'));
        let n = 0;
        for (const m of (data.recents || [])) {
          const f = z.file(`files/${m.id}`);
          if (!f) continue;
          const ab = await f.async('arraybuffer');
          const blob = new Blob([ab]);
          await putBlob(m.id, blob);
          upsertRecent({ ...m, size: blob.size });
          n++;
        }
        return n;
      });
      toast(`Restored ${count} file(s)`); renderShell();
    } catch (e) { toast('Restore failed: ' + e.message); }
  };
  screen.querySelector('#lkSet')?.addEventListener('click', async () => { if (await Lock.setupPin()) { Lock.setAppLock(true); toast('App lock is on'); renderShell(); } });
  screen.querySelector('#lkChange')?.addEventListener('click', async () => { await Lock.changePin(); });
  screen.querySelector('#lkOff')?.addEventListener('click', async () => { if (await Lock.removePin()) renderShell(); });
  screen.querySelector('#lkPriv')?.addEventListener('click', openPrivateFolder);
  screen.querySelector('#lkTime')?.addEventListener('click', async () => {
    const v = await sheet('Lock again after', [[0, 'Immediately'], [30, '30 seconds'], [60, '1 minute'], [300, '5 minutes'], [900, '15 minutes']].map(([v, l]) => ({ icon: Lock.lockTimeout() === v ? 'check' : 'timer', label: l, value: String(v) })));
    if (v != null) { Lock.setLockTimeout(+v); renderShell(); }
  });
  screen.querySelectorAll('[data-lk]').forEach(b => b.onclick = async () => {
    const on = !b.classList.contains('on');
    if (!on && !(await Lock.pinPad({ mode: 'unlock', title: 'Enter PIN to turn off App lock' }))) return;
    Lock.setAppLock(on); b.classList.toggle('on', on); haptic(on ? 10 : 6); toast(on ? 'App lock is on' : 'App lock is off');
  });
  screen.querySelectorAll('[data-sw]').forEach(b => b.onclick = () => { const on = !b.classList.contains('on'); b.classList.toggle('on', on); setSetting(b.dataset.sw, on); haptic(on ? 10 : 6); });
  screen.querySelector('#updBtn').onclick = () => checkForUpdate(true);
  screen.querySelector('#privBtn').onclick = () => window.open(PRIVACY_URL, '_system');
  screen.querySelector('#meAvatar').onclick = () => screen.querySelector('#author').click();
  screen.querySelector('#author').onclick = async () => { const n = await prompt('Author name', s.author, { placeholder: 'Your name' }); if (n != null) { setSetting('author', n.trim()); renderShell(); } };
  screen.querySelector('#storageBtn').onclick = () => storageManager();
  screen.querySelector('#clear').onclick = async () => { if (await confirm('Clear recent files?', 'All files stored inside OfficeMate will be removed. Files saved to your phone are kept.', 'Clear', true)) { await clearRecent(); toast('Cleared'); } };
}

/* ---------------- Android integration ---------------- */
async function handleIncoming(url) {
  if (Cloud.isRedirect(url)) {
    try { const p = await withLoading('Signing in…', () => Cloud.handleRedirect(url)); toast(`Connected to ${Cloud.PROVIDERS[p].name}`); if (!state.editor) { state.tab = 'files'; state.cloud = p; renderShell(); } }
    catch (e) { toast('Sign-in failed: ' + e.message); }
    return;
  }
  if (!url || !/^(content|file):/.test(url)) return;
  try {
    const f = await withLoading('Opening…', () => readUri(url));
    if (state.editor && !(await closeEditor())) return; // save the open document first
    openFile(f);
  } catch (e) { toast('Could not open file: ' + e.message); }
}

if (Capacitor.isNativePlatform()) {
  App.addListener('backButton', async () => {
    if (closeTopOverlay()) return;
    if (state.editor) { if (state.editor.onBack?.()) return; closeEditor(); return; }
    if (state.cloud) { state.cloud = null; renderShell(); return; }
    if (state.tab !== 'home') { state.tab = 'home'; renderShell(); return; }
    App.exitApp();
  });
  App.addListener('appUrlOpen', (e) => handleIncoming(e.url));
  App.addListener('pause', () => { const ed = state.editor; if (ed?.isDirty?.() && getSettings().autosave) ed.save(true).catch(() => {}); });
  App.getLaunchUrl().then(r => r?.url && handleIncoming(r.url)).catch(() => {});
  FileInfo.addListener('shared', (e) => handleIncoming(e.uri)).catch?.(() => {});
  FileInfo.takeShared().then(r => r?.uri && handleIncoming(r.uri)).catch(() => {});
}
window.addEventListener('keydown', (e) => { if (e.key === 'Escape' && overlayStack.length) closeTopOverlay(); });

// Expose for tools module
window.__om = { openEditor, openFile, renderShell, handleIncoming };
Lock.initAppLock();

// AI was removed: wipe any API key and chat history left on the device.
try { const st = JSON.parse(localStorage.getItem('om_settings_v1') || '{}'); if ('aiKey' in st || 'aiProvider' in st || 'aiModel' in st || 'aiBaseUrl' in st) { delete st.aiKey; delete st.aiProvider; delete st.aiModel; delete st.aiBaseUrl; localStorage.setItem('om_settings_v1', JSON.stringify(st)); } localStorage.removeItem('om_ai_chat_v1'); } catch {}
installSprite();
applyTheme();
// The dictionary first, so that no English flashes by (the start-up logo is still showing).
setLanguage(getSettings().lang).catch(e => console.warn('language', e)).then(() => renderShell());
{ // hide the start-up logo once the app is ready (shown at least ~1.1 s)
  const sp = document.getElementById('splash');
  if (sp) setTimeout(() => { sp.style.opacity = '0'; sp.style.transform = 'scale(1.06)'; sp.style.pointerEvents = 'none'; setTimeout(() => sp.remove(), 400); }, Math.max(0, 1500 - performance.now()));
}
watchOverlays(document.getElementById('overlay-root'), () => closeTopOverlay());
initUpdater({ canRestart: () => !state.editor }).catch(e => console.warn('updater', e));
autoPurgeTrash().catch(() => {});

/* ---------------- What's new (shown once after an update) ---------------- */
const WHATS_NEW = {
  version: '2.25.0',
  items: [
    ['images', 'Photo album in PowerPoint', 'Insert → Photo album: pick many photos at once and get one slide for each, or two or four per slide, with a title slide.'],
    ['git-compare-arrows', 'Compare PDF', 'Apps → Compare PDF: choose the older and the newer PDF, and see every changed word marked in colour.'],
    ['indian-rupee', 'Amount in words in Excel', 'Type =INWORDS(A1) and 120500 becomes "Rupees One Lakh Twenty Thousand Five Hundred Only" — ready for bills and cheques.'],
  ],
};
(function whatsNew() {
  const seen = localStorage.getItem('om_seen_ver');
  localStorage.setItem('om_seen_ver', APP_VERSION);
  if (!seen || seen === APP_VERSION || APP_VERSION !== WHATS_NEW.version) return;
  setTimeout(() => {
    if (state.editor || document.querySelector('.scrim')) return;
    dialog({ title: "What's new", body: `<div class="whatsnew"><span class="wn-badge">Version ${esc(APP_VERSION)}</span>${WHATS_NEW.items.map(([ic, t, d]) => `<div class="wn-item"><i>${icon(ic)}</i><div><b>${esc(t)}</b><span>${esc(d)}</span></div></div>`).join('')}</div>`, buttons: [{ label: 'Got it', value: true, kind: 'primary' }] });
  }, 900);
})();
Phone.startAutoSync();
