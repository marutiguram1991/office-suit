// Motion helpers: container-transform open/close, row exit, flash, count-up.
// Everything is skipped when the phone asks for reduced motion.
export const reduced = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
const EASE = 'cubic-bezier(.2,0,0,1)'; // Material "emphasized"
const KIND_COLOR = { word: '#2B579A', excel: '#107C41', ppt: '#C43E1C', pdf: '#D93025', image: '#8B5CF6' };
const SRC_SEL = '.file-row, .q-item, .np-grid button, .np-actions button, .tool, .stor-big button, .cat, .sheet-item';

let lastSrc = null;
document.addEventListener('pointerdown', (e) => {
  const el = e.target.closest?.(SRC_SEL); if (!el || el.closest('.editor')) return;
  lastSrc = { rect: el.getBoundingClientRect(), t: Date.now() };
}, { capture: true, passive: true });

const rectCss = (r) => ({ left: r.left + 'px', top: r.top + 'px', width: r.width + 'px', height: r.height + 'px' });
function card(kind) {
  const c = document.createElement('div'); c.className = 'om-morph';
  c.style.setProperty('--k', KIND_COLOR[kind] || 'var(--brand)');
  c.innerHTML = '<div class="om-morph-bar"></div><div class="om-morph-ic"></div>';
  document.body.appendChild(c); return c;
}

/** Grow a card from the tapped element to full screen. Returns done() to fade it out once the editor is ready. */
export function morphOpen(kind) {
  const src = lastSrc && Date.now() - lastSrc.t < 4000 ? lastSrc.rect : null; lastSrc = null;
  if (reduced() || !src || !document.body.animate) return () => {};
  const c = card(kind), W = innerWidth, H = innerHeight;
  const a = c.animate([{ ...rectCss(src), borderRadius: '16px', opacity: 0.6 }, { left: '0px', top: '0px', width: W + 'px', height: H + 'px', borderRadius: '0px', opacity: 1 }], { duration: 380, easing: EASE, fill: 'forwards' });
  let finished = false;
  return () => {
    if (finished) return; finished = true;
    a.finished.catch(() => {}).then(() => c.animate([{ opacity: 1 }, { opacity: 0 }], { duration: 220, easing: 'ease-out', fill: 'forwards' }).finished.then(() => c.remove(), () => c.remove()));
  };
}

/** Shrink a full-screen card back into the row of the file that was open. */
export function morphClose(kind, id) {
  if (reduced() || !document.body.animate) return;
  const row = id && document.querySelector(`.file-row[data-id="${CSS.escape(id)}"]`);
  const c = card(kind), W = innerWidth, H = innerHeight;
  const from = { left: '0px', top: '0px', width: W + 'px', height: H + 'px', borderRadius: '0px', opacity: 1 };
  let to;
  if (row) { const r = row.getBoundingClientRect(); if (r.bottom > 0 && r.top < H) to = { ...rectCss(r), borderRadius: '16px', opacity: 0 }; }
  if (!to) to = { left: W * 0.08 + 'px', top: H * 0.08 + 'px', width: W * 0.84 + 'px', height: H * 0.84 + 'px', borderRadius: '24px', opacity: 0 };
  c.animate([from, to], { duration: 360, easing: EASE, fill: 'forwards' }).finished.then(() => c.remove(), () => c.remove());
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
