// Small pictures of the first page, for the "Continue" cards on Home.
// They are painted from what the editor already shows, so nothing is opened a second time. Never made for
// files in the Private folder or for PDFs that need a password: a picture would give away what is inside.
import { putBlob, getBlob, getMeta, patchRecent, thumbId, dropThumb } from './store.js';

const W = 280, H = 210, MAX_WORDS = 700, MAX_NODES = 2500;
const urls = new Map(); // id|version -> object URL
const idle = (fn, ms) => setTimeout(() => (window.requestIdleCallback ? requestIdleCallback(fn, { timeout: 1500 }) : fn()), ms);
const clear = (c) => !c || c === 'transparent' || /,\s*0\)$/.test(c);

function blank(color = '#fff') {
  const c = document.createElement('canvas'); c.width = W; c.height = H;
  const g = c.getContext('2d', { alpha: false }); g.fillStyle = color; g.fillRect(0, 0, W, H); g.imageSmoothingQuality = 'high'; return [c, g];
}
/** A picture into the card: `cover` fills it from the top, otherwise all of it shows. */
function fromPicture(src, cover) {
  const w = src.naturalWidth || src.width, hgt = src.naturalHeight || src.height; if (!w || !hgt) return null;
  const [c, g] = blank(), k = cover ? Math.max(W / w, H / hgt) : W / w;
  g.drawImage(src, (W - w * k) / 2, cover === 'middle' ? (H - hgt * k) / 2 : 0, w * k, hgt * k); return c;
}
/** Paint an element of the page: backgrounds, cell lines, pictures and words. */
function fromElement(root, at) {
  const box = root.getBoundingClientRect(), left = at?.left ?? box.left, top = at?.top ?? box.top, wide = at?.width || box.width; if (!wide) return null;
  const k = W / wide, right = left + wide, bottom = top + H / k, [c, g] = blank(at?.back);
  let words = 0, nodes = 0;
  const range = document.createRange();
  const walk = (el, scale) => {
    if (++nodes > MAX_NODES || words > MAX_WORDS) return;
    const r = el.getBoundingClientRect(), cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden' || +cs.opacity === 0) return;
    if (cs.display !== 'contents' && r.height && (r.top > bottom || r.bottom < top || r.left > right || r.right < left)) return;
    if (el.offsetWidth) scale = r.width / el.offsetWidth;
    const x = (r.left - left) * k, y = (r.top - top) * k, w = r.width * k, hgt = r.height * k;
    const paint = !clear(cs.backgroundColor) ? cs.backgroundColor : /gradient/.test(cs.backgroundImage) ? /(rgba?\([^)]*\)|#[\da-f]{3,8})/i.exec(cs.backgroundImage)?.[0] : '';
    if (paint) { g.fillStyle = paint; g.beginPath(); if (g.roundRect) g.roundRect(x, y, w, hgt, parseFloat(cs.borderTopLeftRadius) * scale * k || 0); else g.rect(x, y, w, hgt); g.fill(); }
    if (el.tagName === 'TD' || el.tagName === 'TH') for (const [side, a] of [['Right', [x + w - .5, y, .7, hgt]], ['Bottom', [x, y + hgt - .5, w, .7]]]) if (parseFloat(cs[`border${side}Width`]) && !clear(cs[`border${side}Color`])) { g.fillStyle = cs[`border${side}Color`]; g.fillRect(...a); }
    if (el.tagName === 'IMG' || el.tagName === 'CANVAS') { try { g.drawImage(el, x, y, w, hgt); } catch { /* not loaded */ } return; }
    if (el.tagName === 'svg') { const f = [...el.querySelectorAll('*')].map(e => getComputedStyle(e).fill).find(v => v && v !== 'none' && !/url/.test(v) && !clear(v)); if (f) { g.fillStyle = f; g.fillRect(x, y, w, hgt); } return; }
    for (const n of el.childNodes) {
      if (n.nodeType === 1) { walk(n, scale); continue; }
      if (n.nodeType !== 3 || !n.data.trim()) continue;
      g.fillStyle = cs.color; g.font = `${cs.fontStyle} ${cs.fontWeight} ${parseFloat(cs.fontSize) * scale * k}px ${cs.fontFamily}`; g.textBaseline = 'middle';
      for (const m of n.data.matchAll(/\S+/g)) {
        if (++words > MAX_WORDS) return;
        range.setStart(n, m.index); range.setEnd(n, m.index + m[0].length);
        const q = range.getClientRects()[0]; if (!q || q.top > bottom) break;
        g.fillText(m[0], (q.left - left) * k, (q.top + q.height / 2 - top) * k);
      }
    }
  };
  walk(root, 1); return c;
}

function take(kind, host, ctx) {
  const $ = (s) => host.querySelector(s);
  if (kind === 'pdf') return ctx.firstPage || null;
  if (kind === 'image') { const c = $('canvas.img-view'); return c && fromPicture(c, 'middle'); }
  if (kind === 'ppt') { const s = $('.thumb-slide .stage') || $('.stage'); if (!s) return null;
    const r = s.getBoundingClientRect(), bg = getComputedStyle(s).backgroundColor; return fromElement(s, { left: r.left, width: r.width, top: r.top - (r.width * H / W - r.height) / 2, back: clear(bg) ? '#fff' : bg }); }
  if (kind === 'word') { const p = $('.doc-page'); return p && fromElement(p); }
  if (kind === 'excel') {
    const a = $('td[data-r="0"][data-c="0"]'), g = $('.grid-wrap'); if (!a || !g || g.scrollTop > 4 || g.scrollLeft > 4 || $('.cell-input')) return null;
    const r = a.getBoundingClientRect(); return fromElement($('table.grid'), { left: r.left - 14, top: r.top - 12, width: Math.min(330, g.clientWidth - 46) });
  }
  return null;
}
/** The first page of a PDF, while it is being shown anyway. */
export const pagePicture = (canvas) => fromPicture(canvas, 'top');

const allowed = (ctx) => !ctx.private && !ctx.locked;
export function snapshot(kind, host, ctx) {
  if (!allowed(ctx) || !host.isConnected) return;
  try {
    const c = take(kind, host, ctx); if (!c) return;
    ctx.pictureDue = false;
    c.toBlob(async (b) => {
      if (!b || !allowed(ctx) || !getMeta(ctx.id)) return; // not in Recents (any more): nothing is kept
      await putBlob(thumbId(ctx.id), b);
      if (getMeta(ctx.id) && allowed(ctx)) patchRecent(ctx.id, { th: Date.now() }); else await dropThumb(ctx.id); // moved to Private meanwhile
    }, 'image/jpeg', 0.82);
  } catch (e) { console.warn('preview', e); }
}
export const snapshotSoon = (kind, host, ctx, ms = 1200) => { ctx.pictureDue = true; idle(() => { if (ctx.pictureDue) snapshot(kind, host, ctx); }, ms); };

/** The picture of a file as a URL, or null. */
export async function pictureOf(f) {
  const key = f.id + '|' + f.th; if (urls.has(key)) return urls.get(key);
  const b = await getBlob(thumbId(f.id)).catch(() => null); if (!b) return null;
  for (const k of [...urls.keys()]) if (k.startsWith(f.id + '|')) { URL.revokeObjectURL(urls.get(k)); urls.delete(k); }
  const u = URL.createObjectURL(b); urls.set(key, u); return u;
}
export const pictureNow = (f) => urls.get(f.id + '|' + f.th) || '';
