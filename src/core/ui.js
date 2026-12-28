// Small UI kit: icons, toasts, dialogs, action sheets, loading, color picker.
import { createElement, icons } from 'lucide';
import { leave } from './leave.js';

const toPascal = (s) => s.replace(/(^|-)([a-z0-9])/g, (_, __, c) => c.toUpperCase());
const iconCache = new Map(); // screens are rebuilt often: draw each icon once
export function icon(name, cls = '') {
  const key = name + '|' + cls, hit = iconCache.get(key); if (hit != null) return hit;
  const node = icons[toPascal(name)];
  if (!node) return '';
  const el = createElement(node);
  if (cls) el.classList.add(...cls.split(' '));
  const out = el.outerHTML; iconCache.set(key, out);
  return out;
}

export function h(html) {
  const t = document.createElement('template'); t.innerHTML = html.trim();
  return t.content.firstElementChild;
}
export const esc = (s) => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

const root = () => document.getElementById('overlay-root');

let toastTimer;
export function toast(msg, ms = 2600, action = null) {
  document.querySelectorAll('.toast').forEach(t => t.remove());
  const t = h(`<div class="toast ${action ? 'has-act' : ''}"><span>${esc(msg)}</span>${action ? `<button class="toast-act">${esc(action.label)}</button>` : ''}</div>`);
  if (action) { ms = Math.max(ms, 5000); t.querySelector('.toast-act').onclick = () => { leave(t); clearTimeout(toastTimer); action.run(); }; }
  root().appendChild(t);
  clearTimeout(toastTimer); toastTimer = setTimeout(() => leave(t), ms);
}

let loadingEl = null;
export function loading(msg) {
  if (msg === false) { if (loadingEl) leave(loadingEl); loadingEl = null; return; }
  loadingEl?.remove();
  loadingEl = h(`<div class="loading"><div class="box"><div class="spinner"></div><span>${esc(msg || 'Working…')}</span></div></div>`);
  root().appendChild(loadingEl);
}
export function loadingText(msg) { const s = loadingEl?.querySelector('span'); if (s) s.textContent = msg; }
export async function withLoading(msg, fn) {
  loading(msg);
  await new Promise(r => setTimeout(r, 30));
  try { return await fn(); } finally { loading(false); }
}

// Stack of open overlays so the Android back button can close the top one.
export const overlayStack = [];
function pushOverlay(el, close) {
  const entry = { el, close }; overlayStack.push(entry);
  return () => { const i = overlayStack.indexOf(entry); if (i >= 0) overlayStack.splice(i, 1); leave(el); };
}
export function closeTopOverlay() {
  const top = overlayStack[overlayStack.length - 1];
  if (top) { top.close(); return true; }
  return false;
}

/** Action sheet. items: [{icon, label, value, danger}] or '-' separators. Resolves value or null. */
/** `own` marks a title or an item that is the person's own text, which must not be translated. */
export function sheet(title, items, { own } = {}) {
  return new Promise((resolve) => {
    const t0 = Date.now();
    const el = h(`<div class="scrim"><div class="sheet"><div class="grab"></div>${title ? `<h3${own ? ' class="no-tr"' : ''}>${esc(title)}</h3>` : ''}</div></div>`);
    const sh = el.querySelector('.sheet');
    let remove;
    const finish = (v) => { remove(); resolve(v); };
    items.filter(Boolean).forEach((it) => {
      if (it === '-') { sh.appendChild(h('<div style="height:1px;background:var(--border);margin:6px 0"></div>')); return; }
      const b = h(`<button class="sheet-item ${it.danger ? 'danger' : ''}">${it.icon ? icon(it.icon) : ''}<span${it.own ? ' class="no-tr"' : ''}>${esc(it.label)}</span></button>`);
      if (it.html) b.querySelector('span').innerHTML = it.html;
      b.onclick = () => finish(it.value ?? it.label);
      sh.appendChild(b);
    });
    el.onclick = (e) => { if (e.target === el && Date.now() - t0 > 350) finish(null); };
    root().appendChild(el);
    remove = pushOverlay(el, () => finish(null));
  });
}

/** Generic dialog with custom body; buttons [{label, value, kind}] */
export function dialog({ title, body = '', buttons = [{ label: 'OK', value: true, kind: 'primary' }], onOpen, collect }) {
  return new Promise((resolve) => {
    const t0 = Date.now();
    const el = h(`<div class="scrim center"><div class="dialog">${title ? `<h3>${esc(title)}</h3>` : ''}<div class="dbody"></div><div class="dialog-actions"></div></div></div>`);
    const bodyEl = el.querySelector('.dbody');
    if (typeof body === 'string') bodyEl.innerHTML = body; else bodyEl.appendChild(body);
    if (bodyEl.querySelector('input:not([type=checkbox]):not([type=radio]):not([type=color]):not([type=range]), textarea')) el.classList.add('typing-sheet');
    let remove;
    const finish = (v) => { remove(); resolve(v); };
    const acts = el.querySelector('.dialog-actions');
    buttons.forEach((b) => {
      const btn = h(`<button class="btn ${b.kind || 'tonal'}">${esc(b.label)}</button>`);
      btn.onclick = () => finish(b.value && collect ? collect(el, b.value) : b.value);
      acts.appendChild(btn);
    });
    el.onclick = (e) => { if (e.target === el && Date.now() - t0 > 350) finish(null); };
    root().appendChild(el);
    remove = pushOverlay(el, () => finish(null));
    onOpen?.(el, finish);
  });
}

export async function prompt(title, value = '', { placeholder = '', label = '', type = 'text', okLabel = 'OK' } = {}) {
  const r = await dialog({
    title,
    body: `<label class="field">${label ? `<span>${esc(label)}</span>` : ''}<input type="${type}" value="${esc(value)}" placeholder="${esc(placeholder)}"></label>`,
    buttons: [{ label: 'Cancel', value: null }, { label: okLabel, value: 'ok', kind: 'primary' }],
    collect: (el) => el.querySelector('input').value,
    onOpen: (el, finish) => {
      const i = el.querySelector('input'); setTimeout(() => { i.focus(); i.select(); }, 60);
      i.onkeydown = (e) => { if (e.key === 'Enter' && !isComposing(e)) { e.preventDefault(); finish(i.value); } }; // else the key also lands in the document that gets the focus back
    },
  });
  return r;
}

export function confirm(title, message, okLabel = 'OK', danger = false) {
  return dialog({ title, body: `<p>${esc(message)}</p>`, buttons: [{ label: 'Cancel', value: false }, { label: okLabel, value: true, kind: danger ? 'danger' : 'primary' }] });
}

/** Form dialog. fields: [{key,label,type:'text'|'number'|'select'|'textarea'|'checkbox', value, options:[[v,l]]}] */
export function form(title, fields, okLabel = 'OK', note = '') {
  const body = fields.map(f => {
    if (f.type === 'select') return `<label class="field"><span>${esc(f.label)}</span><select data-k="${f.key}">${f.options.map(([v, l]) => `<option value="${esc(v)}" ${String(v) === String(f.value) ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select></label>`;
    if (f.type === 'textarea') return `<label class="field"><span>${esc(f.label)}</span><textarea rows="4" data-k="${f.key}" placeholder="${esc(f.placeholder || '')}">${esc(f.value ?? '')}</textarea></label>`;
    if (f.type === 'checkbox') return `<label class="field" style="display:flex;gap:10px;align-items:center"><input style="width:auto" type="checkbox" data-k="${f.key}" ${f.value ? 'checked' : ''}><b style="font-weight:550">${esc(f.label)}</b></label>`;
    return `<label class="field"><span>${esc(f.label)}</span><input type="${f.type || 'text'}" data-k="${f.key}" value="${esc(f.value ?? '')}" placeholder="${esc(f.placeholder || '')}" ${f.min != null ? `min="${f.min}"` : ''} ${f.max != null ? `max="${f.max}"` : ''} step="any"></label>`;
  }).join('');
  return dialog({
    title, body: (note ? `<p>${esc(note)}</p>` : '') + body,
    buttons: [{ label: 'Cancel', value: null }, { label: okLabel, value: 'ok', kind: 'primary' }],
    collect: (el) => {
      const o = {};
      el.querySelectorAll('[data-k]').forEach(i => { o[i.dataset.k] = i.type === 'checkbox' ? i.checked : i.value; });
      return o;
    },
  });
}

export const PALETTE = ['#000000', '#434343', '#666666', '#999999', '#CCCCCC', '#EFEFEF', '#FFFFFF', 'none',
  '#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0',
  '#002060', '#7030A0', '#E91E63', '#FF5722', '#795548', '#607D8B', '#1F3864', '#2E75B6',
  '#F4CCCC', '#FCE5CD', '#FFF2CC', '#D9EAD3', '#D0E0E3', '#CFE2F3', '#D9D2E9', '#EAD1DC'];

export function pickColor(title = 'Color', allowNone = true) {
  return new Promise((resolve) => {
    const body = h(`<div><div class="swatches">${PALETTE.filter(c => allowNone || c !== 'none').map(c => `<button class="swatch ${c === 'none' ? 'none' : ''}" data-c="${c}" style="${c !== 'none' ? 'background:' + c : ''}"></button>`).join('')}</div>
      <label class="field" style="margin-top:14px"><span>Custom</span><input type="color" value="#3B4BDB" style="height:44px;padding:4px"></label></div>`);
    dialog({
      title, body, buttons: [{ label: 'Cancel', value: null }, { label: 'Use custom', value: 'custom', kind: 'primary' }],
      collect: (el) => el.querySelector('input[type=color]').value,
      onOpen: (el, finish) => el.querySelectorAll('.swatch').forEach(s => s.onclick = () => finish(s.dataset.c)),
    }).then(resolve);
  });
}

/** True while a soft keyboard (Marathi/Hindi, predictive text, Samsung, SwiftKey…) is still composing a word. */
export const isComposing = (e) => !!(e.isComposing || e.keyCode === 229);
/** True when the key event belongs to a text field the user is typing in. */
export const inTextField = (e) => { const t = e.target; return !!t && (t.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(t.tagName)); };
/** Run fn when the user presses Enter/Go/Next in an <input>, on every keyboard:
 *  some keyboards send no Enter keydown, so the input is wrapped in a form and "submit" is used too. */
export function onEnter(input, fn) {
  let composing = false, pending = false;
  input.addEventListener('compositionstart', () => { composing = true; });
  input.addEventListener('compositionend', () => { composing = false; if (pending) { pending = false; setTimeout(fn, 0); } });
  let last = 0;
  const fire = () => { const now = Date.now(); if (now - last < 250) return; last = now; if (composing) { pending = true; return; } fn(); };
  input.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.keyCode === 13) { e.preventDefault(); fire(); } });
  const form = document.createElement('form');
  form.setAttribute('action', 'javascript:void 0'); form.style.display = 'contents';
  form.addEventListener('submit', (e) => { e.preventDefault(); fire(); });
  if (input.parentNode) input.parentNode.insertBefore(form, input);
  form.appendChild(input);
  return form;
}

/* Keyboard height (for WebViews that do not resize when the keyboard opens) */
if (typeof window !== 'undefined' && window.visualViewport) {
  const vv = window.visualViewport, root = document.documentElement;
  // Android 15+ draws apps edge-to-edge: the WebView is then not resized and reports no keyboard,
  // so typing boxes at the bottom end up behind it. When a text field is focused on a phone and
  // nothing shrinks, reserve an estimated keyboard height instead. Once a real resize is seen, trust it.
  const coarse = matchMedia('(pointer: coarse)').matches && (!!window.Capacitor?.isNativePlatform?.() || localStorage.getItem('om_kb_test') === '1');
  let baseH = window.innerHeight, baseW = window.innerWidth, real = localStorage.getItem('om_kb_real') === '1', guess = 0, guessT = 0;
  const isField = (el) => !!el && el.getAttribute?.('inputmode') !== 'none' && !el.readOnly && !el.disabled &&
    (el.isContentEditable || el.tagName === 'TEXTAREA' || (el.tagName === 'INPUT' && !/^(checkbox|radio|range|color|file|button|submit|reset|image|hidden)$/i.test(el.type)));
  const set = (kb, guessed) => {
    root.style.setProperty('--kb', kb + 'px'); root.classList.toggle('kb-guess', !!guessed && kb > 0); root.classList.toggle('kb-up', kb > 0);
    window.dispatchEvent(new CustomEvent('om-kb', { detail: { kb, guessed: !!guessed } }));
  };
  const estimate = () => { const h = window.innerHeight, land = window.innerWidth > h; return Math.round(Math.min(land ? h * 0.62 : 380, Math.max(land ? 160 : 260, h * (land ? 0.6 : 0.43)))); };
  const upd = () => {
    if (window.innerWidth !== baseW) { baseW = window.innerWidth; baseH = window.innerHeight; }
    if (window.innerHeight > baseH) baseH = window.innerHeight;
    const kb = Math.max(0, Math.round(window.innerHeight - vv.height - vv.offsetTop)), shrink = baseH - window.innerHeight;
    if (kb > 60 || shrink > 150) { if (!real) { real = true; try { localStorage.setItem('om_kb_real', '1'); } catch {} } guess = 0; set(kb > 60 ? kb : 0); return; }
    if (!guess) set(0);
  };
  vv.addEventListener('resize', upd); vv.addEventListener('scroll', upd);
  if (coarse) {
    document.addEventListener('focusin', (e) => {
      clearTimeout(guessT); if (real || !isField(e.target)) { if (guess && !isField(e.target)) { guess = 0; set(0); } return; }
      guessT = setTimeout(() => { if (real || !isField(document.activeElement)) return; if (baseH - window.innerHeight < 150 && window.innerHeight - vv.height < 60) { guess = estimate(); set(guess, true); keepCaretVisible(); } }, guess ? 0 : 280);
    });
    document.addEventListener('focusout', () => { clearTimeout(guessT); setTimeout(() => { if (guess && !isField(document.activeElement)) { guess = 0; set(0); } }, 150); });
    // the 123 pad switches inputmode to "none" (no keyboard) without leaving the field
    new MutationObserver(() => { const a = document.activeElement; if (guess && a && a.getAttribute('inputmode') === 'none') { guess = 0; set(0); } })
      .observe(document.body || root, { subtree: true, attributes: true, attributeFilter: ['inputmode'] });
    // keep the caret above the keyboard while typing (WebView does not know the keyboard is there)
    const keepCaretVisible = () => {
      if (!guess) return; const a = document.activeElement; if (!a) return;
      let r; const s = getSelection();
      if (a.isContentEditable && s.rangeCount) { r = s.getRangeAt(0).getBoundingClientRect(); if (!r.height) { const n = s.anchorNode?.nodeType === 1 ? s.anchorNode : s.anchorNode?.parentElement; r = n?.getBoundingClientRect(); } }
      else { setTimeout(() => { if (guess && document.activeElement === a) a.scrollIntoView({ block: 'nearest', inline: 'nearest' }); }, 220); r = a.getBoundingClientRect(); }
      if (!r) return; const limit = window.innerHeight - guess - 12;
      if (r.bottom > limit) { let sc = a.parentElement; while (sc && !(sc.scrollHeight > sc.clientHeight + 4 && /(auto|scroll)/.test(getComputedStyle(sc).overflowY))) sc = sc.parentElement; if (sc) sc.scrollTop += r.bottom - limit + 24; }
    };
    // Back closes the keyboard without leaving the field: a tap where the keyboard was gives the space back
    document.addEventListener('pointerdown', (e) => { if (guess && e.clientY > window.innerHeight - guess) { guess = 0; set(0); document.activeElement?.blur?.(); } }, true);
    let caretT = 0; document.addEventListener('selectionchange', () => { if (guess) { clearTimeout(caretT); caretT = setTimeout(keepCaretVisible, 60); } });
    window.addEventListener('om-kb', () => setTimeout(keepCaretVisible, 80));
  }
}

/** Light haptic tick (Android WebView supports navigator.vibrate). Off when the user turns it off in Me. */
export function haptic(ms = 8) {
  try { const s = JSON.parse(localStorage.getItem('om_settings_v1') || '{}'); if (s.haptics === false) return; navigator.vibrate?.(ms); } catch {}
}
