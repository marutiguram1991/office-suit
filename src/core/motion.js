// Motion helpers: container-transform open/close, row exit, flash, count-up.
// Everything is skipped when the phone asks for reduced motion.
import { t } from './i18n.js';
import { fileIcon } from './art.js';
export const reduced = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
const EASE = 'cubic-bezier(.2,0,0,1)'; // Material "emphasized"
const KIND_COLOR = { word: '#2B579A', excel: '#107C41', ppt: '#C43E1C', pdf: '#D93025', image: '#8B5CF6' };
const SRC_SEL = '.file-row, .cont-card, .q-item, .np-grid button, .np-actions button, .tool, .stor-big button, .cat, .sheet-item';

let lastSrc = null;
document.addEventListener('pointerdown', (e) => {
  const el = e.target.closest?.(SRC_SEL); if (!el || el.closest('.editor')) return;
  const ic = el.querySelector('.fticon, .ti, i');
  lastSrc = { rect: el.getBoundingClientRect(), ic: ic?.getBoundingClientRect(), t: Date.now() };
}, { capture: true, passive: true });

// The card is always full-screen and only its transform changes, so it stays smooth
// even while the file is being read on the main thread.
const shrink = (r) => `translate(${r.left}px, ${r.top}px) scale(${r.width / innerWidth}, ${r.height / innerHeight})`;
const FULL = 'translate(0px, 0px) scale(1, 1)';
const IC = 84; // size of the file icon in the middle of the card
const icAt = (r) => `translate(${r.left + r.width / 2 - IC / 2}px, ${r.top + r.height / 2 - IC / 2}px) scale(${Math.min(1, r.width / IC)})`;
const icMid = () => `translate(${innerWidth / 2 - IC / 2}px, ${innerHeight * 0.44 - IC / 2}px) scale(1)`;
function card(kind) {
  const c = document.createElement('div'); c.className = 'om-morph';
  c.style.setProperty('--k', KIND_COLOR[kind] || 'var(--brand)');
  c.innerHTML = `<div class="om-morph-bg"><div class="om-morph-bar"></div></div><div class="om-morph-ic">${fileIcon(kind)}</div>`;
  document.body.appendChild(c); return { c, bg: c.firstChild, ic: c.lastChild };
}

/** Grow a card from the tapped element to full screen. Returns done() to fade it out once the editor is ready. */
export function morphOpen(kind) {
  const from = lastSrc && Date.now() - lastSrc.t < 4000 ? lastSrc : null, src = from?.rect; lastSrc = null;
  if (reduced() || !src || !document.body.animate) return () => {};
  const { c, bg, ic } = card(kind), o = { duration: 400, easing: EASE, fill: 'both' };
  const a = bg.animate([{ transform: shrink(src), opacity: 0, borderRadius: '28px' }, { opacity: 1, offset: 0.25 }, { transform: FULL, opacity: 1, borderRadius: '0px' }], o);
  ic.animate([{ transform: icAt(from.ic || src) }, { transform: icMid() }], o);
  let finished = false;
  return () => {
    if (finished) return; finished = true;
    a.finished.catch(() => {}).then(() => c.animate([{ opacity: 1 }, { opacity: 0 }], { duration: 240, easing: 'ease-out', fill: 'forwards' }).finished.then(() => c.remove(), () => c.remove()));
  };
}

/** Shrink a full-screen card back into the row of the file that was open. */
export function morphClose(kind, id) {
  if (reduced() || !document.body.animate) return;
  const row = id && document.querySelector(`.file-row[data-id="${CSS.escape(id)}"]`);
  const { c, bg, ic } = card(kind), W = innerWidth, H = innerHeight, o = { duration: 360, easing: EASE, fill: 'both' };
  const r = row?.getBoundingClientRect(), seen = r && r.bottom > 0 && r.top < H;
  const to = seen ? r : { left: W * 0.08, top: H * 0.08, width: W * 0.84, height: H * 0.84 };
  bg.animate([{ transform: FULL, opacity: 1, borderRadius: '0px' }, { opacity: 0.9, offset: 0.5 }, { transform: shrink(to), opacity: 0, borderRadius: '28px' }], o).finished.then(() => c.remove(), () => c.remove());
  const icTo = seen && row.querySelector('.fticon')?.getBoundingClientRect();
  ic.animate(icTo ? [{ transform: icMid() }, { transform: icAt(icTo) }] : [{ transform: icMid(), opacity: 1 }, { transform: icMid(), opacity: 0 }], o);
  if (row) row.animate([{ background: 'color-mix(in srgb, var(--brand) 14%, var(--surface))' }, { background: 'var(--surface)' }], { duration: 900, delay: 250, easing: 'ease-out' });
}

/** Slide a row away and collapse its height; resolves when done. */
export function rowOut(el) {
  if (!el || reduced() || !el.animate) return Promise.resolve();
  const h = el.offsetHeight, cs = getComputedStyle(el);
  el.style.overflow = 'hidden'; el.style.pointerEvents = 'none';
  return el.animate([
    { transform: 'translateX(0)', opacity: 1, height: h + 'px', marginBottom: cs.marginBottom },
    { transform: 'translateX(-35%)', opacity: 0, height: h + 'px', marginBottom: cs.marginBottom, offset: 0.55 },
    { transform: 'translateX(-35%)', opacity: 0, height: '0px', marginBottom: '0px', paddingTop: '0px', paddingBottom: '0px' },
  ], { duration: 380, easing: EASE, fill: 'forwards' }).finished.catch(() => {});
}

/** Briefly highlight rows (e.g. after Undo / restore). */
export function flash(ids) {
  if (reduced()) return;
  requestAnimationFrame(() => ids.forEach((id) => {
    const el = document.querySelector(`.file-row[data-id="${CSS.escape(id)}"]`); if (!el?.animate) return;
    el.animate([{ transform: 'scale(.96)', opacity: 0, background: 'color-mix(in srgb, var(--brand) 18%, var(--surface))' }, { transform: 'scale(1.01)', opacity: 1, offset: 0.5 }, { transform: 'none', background: 'var(--surface)' }], { duration: 700, easing: EASE });
  }));
}

/** Count a number up inside an element, formatting each frame with fmt. */
export function countUp(el, to, fmt = (v) => Math.round(v), ms = 700) {
  if (!el) return; if (reduced()) { el.textContent = fmt(to); return; }
  const t0 = performance.now();
  const step = (t) => { const k = Math.min(1, (t - t0) / ms), e = 1 - Math.pow(1 - k, 3); el.textContent = fmt(to * e); if (k < 1) requestAnimationFrame(step); };
  requestAnimationFrame(step);
}

/** Animated check mark (SVG stroke draw). */
export const checkSvg = (size = 56) => `<svg class="om-check" width="${size}" height="${size}" viewBox="0 0 52 52"><circle cx="26" cy="26" r="23" fill="none"/><path fill="none" d="M15 27l7 7 15-16"/></svg>`;

/* ===================== v2.14 motion pack ===================== */

/** Theme switch as a circle that grows out of the tapped button (View Transitions). */
export function themeReveal(btn, apply, toDark) {
  if (!document.startViewTransition || reduced()) { apply(); return; }
  const r = btn.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + r.height / 2;
  const R = Math.hypot(Math.max(x, innerWidth - x), Math.max(y, innerHeight - y));
  document.documentElement.classList.add('vt-theme');
  const vt = document.startViewTransition(apply);
  vt.ready.then(() => {
    document.documentElement.animate({ clipPath: [`circle(0px at ${x}px ${y}px)`, `circle(${R}px at ${x}px ${y}px)`] },
      { duration: 620, easing: 'cubic-bezier(.2,0,0,1)', pseudoElement: '::view-transition-new(root)' });
  }).catch(() => {});
  vt.finished.finally(() => document.documentElement.classList.remove('vt-theme'));
  return toDark;
}

/** Android 12+ style stretch overscroll on a scroller. */
export function stretchOverscroll(sc, target = sc.firstElementChild ? sc : sc) {
  if (reduced()) return;
  let y0 = null, edge = 0, amt = 0, raf = 0;
  const paint = () => {
    sc.style.setProperty('--os', amt.toFixed(4));
    sc.classList.toggle('os-on', amt > 0.0005);
    sc.style.transformOrigin = edge > 0 ? 'top' : 'bottom';
  };
  const release = () => {
    cancelAnimationFrame(raf);
    const step = () => { amt *= 0.78; if (amt < 0.0005) amt = 0; paint(); if (amt) raf = requestAnimationFrame(step); };
    raf = requestAnimationFrame(step);
  };
  sc.addEventListener('touchstart', (e) => { if (e.touches.length !== 1) return; y0 = e.touches[0].clientY; edge = 0; cancelAnimationFrame(raf); }, { passive: true });
  sc.addEventListener('touchmove', (e) => {
    if (y0 == null) return;
    const y = e.touches[0].clientY, dy = y - y0;
    const atTop = sc.scrollTop <= 0, atBot = sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 1;
    if (!edge) { if (atTop && dy > 0) edge = 1; else if (atBot && dy < 0) edge = -1; else { y0 = y; return; } }
    const pull = edge > 0 ? Math.max(0, dy) : Math.max(0, -dy);
    amt = Math.min(0.09, (pull / sc.clientHeight) * 0.35 * (1 - pull / (sc.clientHeight * 2.2)));
    paint();
  }, { passive: true });
  const end = () => { if (y0 == null) return; y0 = null; edge = edge || 1; release(); };
  sc.addEventListener('touchend', end, { passive: true }); sc.addEventListener('touchcancel', end, { passive: true });
}

/** Items below the fold rise in as they scroll into view. */
export function scrollReveal(sc, sel) {
  if (reduced() || !('IntersectionObserver' in window)) return;
  const io = new IntersectionObserver((ents) => ents.forEach((en) => {
    if (en.isIntersecting) { en.target.classList.add('rv-in'); io.unobserve(en.target); }
  }), { root: sc, rootMargin: '0px 0px -24px 0px', threshold: 0.01 });
  const vh = sc.clientHeight || innerHeight;
  // measure everything first, then change classes: mixing the two made the browser lay the page out again for every item
  [...sc.querySelectorAll(sel)].filter((el) => el.getBoundingClientRect().top > vh + 10).forEach((el) => { el.classList.add('rv'); io.observe(el); });
}

/** Drag a bottom sheet down to dismiss it; it follows the finger and springs back if not far enough. */
export function sheetDrag(scrim, close) {
  const sh = scrim.querySelector('.sheet'); if (!sh || sh.dataset.drag) return; sh.dataset.drag = '1';
  let y0 = null, dy = 0, t0 = 0, active = false;
  sh.addEventListener('touchstart', (e) => {
    if (e.touches.length !== 1) return;
    const onGrab = e.target.closest('.grab, h3'); if (!onGrab && sh.scrollTop > 0) return;
    y0 = e.touches[0].clientY; t0 = performance.now(); dy = 0; active = !!onGrab;
  }, { passive: true });
  sh.addEventListener('touchmove', (e) => {
    if (y0 == null) return;
    const d = e.touches[0].clientY - y0;
    if (!active) { if (d > 10 && sh.scrollTop <= 0) { active = true; y0 = e.touches[0].clientY; } else { if (d < -4) y0 = null; return; } }
    dy = Math.max(0, e.touches[0].clientY - y0);
    const up = Math.min(0, e.touches[0].clientY - y0);
    sh.style.transition = 'none'; sh.style.animation = 'none';
    sh.style.transform = dy ? `translateY(${dy}px)` : `translateY(${up / 6}px)`;
    scrim.style.setProperty('--sd', Math.min(1, dy / (sh.offsetHeight || 400)).toFixed(3));
    scrim.classList.add('sheet-dragging');
  }, { passive: true });
  const end = () => {
    if (y0 == null) return; y0 = null; if (!active) return; active = false;
    const v = dy / Math.max(1, performance.now() - t0);
    scrim.classList.remove('sheet-dragging');
    if (dy > (sh.offsetHeight || 400) * 0.3 || (v > 0.6 && dy > 40)) {
      sh.style.transition = 'transform .26s cubic-bezier(.3,0,.8,.15)'; sh.style.transform = 'translateY(105%)';
      scrim.style.transition = 'background-color .26s'; scrim.style.backgroundColor = 'transparent';
      setTimeout(close, 230);
    } else {
      sh.style.transition = 'transform .5s cubic-bezier(.34,1.5,.5,1)'; sh.style.transform = '';
      scrim.style.removeProperty('--sd');
    }
  };
  sh.addEventListener('touchend', end, { passive: true }); sh.addEventListener('touchcancel', end, { passive: true });
}

/** Swipe a snackbar sideways to dismiss it. */
export function toastSwipe(t) {
  let x0 = null, dx = 0;
  t.addEventListener('touchstart', (e) => { x0 = e.touches[0].clientX; dx = 0; t.style.transition = 'none'; t.style.animation = 'none'; }, { passive: true });
  t.addEventListener('touchmove', (e) => { if (x0 == null) return; dx = e.touches[0].clientX - x0; t.style.translate = `${dx}px 0`; t.style.opacity = String(1 - Math.min(1, Math.abs(dx) / 220)); }, { passive: true });
  t.addEventListener('touchend', () => {
    if (x0 == null) return; x0 = null;
    if (Math.abs(dx) > 80) { t.style.transition = 'translate .2s ease-in, opacity .2s'; t.style.translate = `${Math.sign(dx) * innerWidth}px 0`; t.style.opacity = '0'; setTimeout(() => t.remove(), 200); }
    else { t.style.transition = 'translate .45s cubic-bezier(.34,1.5,.5,1), opacity .3s'; t.style.translate = '0 0'; t.style.opacity = ''; }
  }, { passive: true });
}

/** Watch the overlay root once: new sheets get drag-to-dismiss, new snackbars get swipe. */
export function watchOverlays(rootEl, closeTop) {
  new MutationObserver((muts) => muts.forEach((m) => m.addedNodes.forEach((n) => {
    if (n.nodeType !== 1) return;
    if (n.classList.contains('scrim') && n.querySelector(':scope > .sheet')) sheetDrag(n, closeTop);
    if (n.classList.contains('toast')) toastSwipe(n);
  }))).observe(rootEl, { childList: true });
}

/* ===================== v2.15 Clay: melt transition + karaoke words ===================== */
let meltSvg = null;
function ensureMelt() {
  if (meltSvg) return;
  meltSvg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  meltSvg.setAttribute('width', '0'); meltSvg.setAttribute('height', '0'); meltSvg.style.position = 'absolute';
  meltSvg.innerHTML = ['a', 'b'].map((k, i) => `<filter id="om-melt-${k}" x="-15%" y="-15%" width="130%" height="130%" color-interpolation-filters="sRGB">
    <feTurbulence type="fractalNoise" baseFrequency="0.011 0.016" numOctaves="2" seed="${7 + i * 5}" result="n"/>
    <feDisplacementMap in="SourceGraphic" in2="n" scale="0" xChannelSelector="R" yChannelSelector="G"/></filter>`).join('');
  document.body.appendChild(meltSvg);
}
const ease = (t) => 1 - Math.pow(1 - t, 3);
/** The old screen melts into liquid blobs and blurs away; the new one firms up out of the blur. */
export function meltTransition(update) {
  if (!document.startViewTransition || reduced()) { update(); return; }
  ensureMelt();
  const da = meltSvg.querySelector('#om-melt-a feDisplacementMap'), db = meltSvg.querySelector('#om-melt-b feDisplacementMap');
  const html = document.documentElement; html.classList.add('vt-melt');
  const vt = document.startViewTransition(update);
  vt.ready.then(() => {
    const t0 = performance.now(), OUT = 300, IN = 520, GAP = 140;
    const tick = (now) => {
      const t = now - t0;
      da.setAttribute('scale', (90 * ease(Math.min(1, t / OUT))).toFixed(1));
      const u = Math.min(1, Math.max(0, (t - GAP) / IN)); db.setAttribute('scale', (80 * (1 - ease(u))).toFixed(1));
      if (t < GAP + IN) requestAnimationFrame(tick);
    };
    requestAnimationFrame(tick);
    html.animate({ opacity: [1, 0], filter: ['url(#om-melt-a) blur(0px)', 'url(#om-melt-a) blur(9px)'] }, { duration: OUT, easing: 'cubic-bezier(.4,0,1,1)', fill: 'both', pseudoElement: '::view-transition-old(root)' });
    html.animate({ opacity: [0, 1], transform: ['scale(.965)', 'scale(1)'], filter: ['url(#om-melt-b) blur(12px)', 'url(#om-melt-b) blur(0px)'] }, { duration: IN, delay: GAP, easing: 'cubic-bezier(.2,.9,.3,1)', fill: 'both', pseudoElement: '::view-transition-new(root)' });
  }).catch(() => {});
  vt.finished.finally(() => html.classList.remove('vt-melt'));
}

/** Karaoke caption: words light up one by one with a yellow marker, like a reel subtitle. */
export function karaoke(el, step = 260) {
  if (!el || el.dataset.kara || reduced()) return; el.dataset.kara = '1';
  const words = t(el.textContent).trim().split(/\s+/); if (!words.length) return;
  el.innerHTML = words.map((w, i) => `<span class="kw${i === words.length - 1 ? ' last' : ''}" style="animation-delay:${180 + i * step}ms">${w.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]))}</span>`).join(' ');
}

/** A tool row slides in from the side of the tab that was tapped (dir 1 = from the right, -1 = left, 0 = from below). */
export function slideIn(el, dir) {
  if (!el?.animate || reduced()) return;
  el.animate([{ opacity: 0, transform: dir ? `translateX(${dir * 28}px)` : 'translateY(60%)' }, { opacity: 1, transform: 'none' }], { duration: dir ? 240 : 280, easing: EASE });
}

/** Star pressed: the star jumps and a ring of sparks flies out. */
export function starPop(btn, on) {
  if (!btn?.animate || reduced()) return;
  btn.querySelector('svg')?.animate(on ? [{ transform: 'scale(.4) rotate(-40deg)' }, { transform: 'scale(1.35) rotate(8deg)', offset: 0.55 }, { transform: 'none' }] : [{ transform: 'scale(.7)' }, { transform: 'none' }], { duration: on ? 420 : 220, easing: 'cubic-bezier(.2,.8,.3,1)' });
  if (!on) return;
  const b = document.createElement('span'); b.className = 'star-burst'; b.innerHTML = '<i></i>'.repeat(6); btn.appendChild(b);
  setTimeout(() => b.remove(), 520);
}
