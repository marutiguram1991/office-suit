// Presentation editor: slides with text boxes, shapes, images; themes, layouts, present mode; open/save .pptx, export PDF.
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';
import { createShell, tb, sep, sel } from './shell.js';
import { icon, h, esc, toast, pickColor, prompt, sheet, dialog, confirm, withLoading, form, isComposing, inTextField } from '../core/ui.js';
import { pickFiles, ACCEPT, extOf, baseName } from '../core/io.js';
import { downscale } from './word.js';
import { canvasesToPdf, html2canvas } from './pdf-export.js';

const W = 960, H = 540;
const uid = () => Math.random().toString(36).slice(2, 9);

export const THEMES = {
  office: { name: 'Office', bg: '#FFFFFF', title: '#1F2937', text: '#374151', accent: '#C43E1C', font: 'Calibri' },
  midnight: { name: 'Midnight', bg: '#1E2A4A', title: '#FFFFFF', text: '#D6DCF0', accent: '#F5B841', font: 'Calibri' },
  fresh: { name: 'Fresh', bg: '#F1F8F4', title: '#14532D', text: '#1F3A2B', accent: '#22A06B', font: 'Calibri' },
  violet: { name: 'Violet', bg: '#2E1A47', title: '#FFFFFF', text: '#E5DDF3', accent: '#C084FC', font: 'Georgia' },
  ocean: { name: 'Ocean', bg: '#0B4F6C', title: '#FFFFFF', text: '#D8F1FA', accent: '#20BFD8', font: 'Arial' },
  sunset: { name: 'Sunset', bg: '#FFF4E8', title: '#7C2D12', text: '#4A2511', accent: '#F97316', font: 'Trebuchet MS' },
  slate: { name: 'Slate', bg: '#F3F4F6', title: '#111827', text: '#374151', accent: '#2563EB', font: 'Arial' },
  charcoal: { name: 'Charcoal', bg: '#18181B', title: '#FAFAFA', text: '#D4D4D8', accent: '#22D3EE', font: 'Verdana' },
  rose: { name: 'Rose', bg: '#FFF1F2', title: '#881337', text: '#4C0519', accent: '#E11D48', font: 'Georgia' },
};
const SHAPES = [['rect', 'Rectangle', 'square'], ['roundRect', 'Rounded', 'square'], ['ellipse', 'Oval', 'circle'], ['triangle', 'Triangle', 'triangle'], ['rightArrow', 'Arrow right', 'arrow-right'], ['leftArrow', 'Arrow left', 'arrow-left'], ['upArrow', 'Arrow up', 'arrow-up'], ['downArrow', 'Arrow down', 'arrow-down'], ['line', 'Line', 'minus'], ['star5', 'Star', 'star'], ['diamond', 'Diamond', 'diamond'],
  ['heart', 'Heart', 'heart'], ['hexagon', 'Hexagon', 'hexagon'], ['pentagon', 'Pentagon', 'pentagon'], ['chevron', 'Chevron', 'chevron-right'], ['wedgeRoundRectCallout', 'Speech bubble', 'message-square'], ['mathPlus', 'Plus', 'plus'], ['cloud', 'Cloud', 'cloud'], ['lightningBolt', 'Lightning', 'zap']];
const SHAPE_IDS = new Set(SHAPES.map(x => x[0]));
export const TRANSITIONS = [['none', 'None', 'circle-off'], ['fade', 'Fade', 'blend'], ['push', 'Push', 'arrow-left-to-line'], ['cover', 'Cover', 'panel-left-close'], ['wipe', 'Wipe', 'move-right'], ['split', 'Split', 'columns-2'], ['zoom', 'Zoom', 'zoom-in']];
export const ANIMS = [['none', 'None', 'circle-off'], ['fade', 'Fade in', 'blend'], ['fly', 'Fly in', 'arrow-up-from-line'], ['zoom', 'Zoom', 'zoom-in'], ['wipe', 'Wipe', 'move-right'], ['bounce', 'Bounce', 'arrow-down-to-dot'], ['spin', 'Spin', 'rotate-cw']];
const PALETTE = ['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#14B8A6', '#EC4899', '#64748B'];
const chartColors = (th) => [th.accent, ...PALETTE.filter(c => c.toLowerCase() !== String(th.accent).toLowerCase())];

/** A chart drawn as SVG at the element's own size (column, bar, line, pie, doughnut). */
function chartSvg(el, th) {
  const C = el.chart || {}; const w = Math.max(40, el.w), hh = Math.max(40, el.h);
  const labels = C.labels || [], series = (C.series || []).filter(s => s && s.values);
  const cols = chartColors(th), tc = el.color || th.text, fs = Math.max(11, Math.min(18, hh / 22));
  const t = (x, y, str, o = '') => `<text x="${x}" y="${y}" fill="${tc}" font-size="${fs}" ${o}>${esc(String(str))}</text>`;
  let out = '', top = 8, bottom = hh - 6;
  if (C.title) { out += t(w / 2, fs * 1.6, C.title, `text-anchor="middle" font-weight="700" font-size="${fs * 1.25}"`); top = fs * 2.4; }
  const pie = C.kind === 'pie' || C.kind === 'doughnut';
  const legendItems = pie ? labels : series.map(s => s.name);
  if (legendItems.length > 1 || pie) {
    let x = 0; const items = legendItems.map((n, k) => { const iw = fs * 1.4 + String(n).length * fs * 0.58 + 14; const it = { n, k, x }; x += iw; return it; });
    const off = Math.max(0, (w - x) / 2);
    out += items.map(it => `<rect x="${off + it.x}" y="${bottom - fs}" width="${fs * .9}" height="${fs * .9}" rx="2" fill="${cols[it.k % cols.length]}"/>` + t(off + it.x + fs * 1.3, bottom - fs * 0.15, it.n)).join('');
    bottom -= fs * 1.9;
  }
  if (pie) {
    const vals = (series[0]?.values || []).map(v => Math.max(0, +v || 0)); const sum = vals.reduce((a, b) => a + b, 0) || 1;
    const r = Math.max(10, Math.min(w, bottom - top) / 2 - 4), cx = w / 2, cy = top + (bottom - top) / 2; let a = -Math.PI / 2;
    vals.forEach((v, k) => {
      const da = v / sum * Math.PI * 2; if (!da) return; const a2 = a + da, big = da > Math.PI ? 1 : 0;
      const p1 = [cx + r * Math.cos(a), cy + r * Math.sin(a)], p2 = [cx + r * Math.cos(a2), cy + r * Math.sin(a2)];
      out += da >= Math.PI * 2 - 1e-6 ? `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${cols[k % cols.length]}"/>` : `<path d="M${cx},${cy} L${p1} A${r},${r} 0 ${big} 1 ${p2} Z" fill="${cols[k % cols.length]}" stroke="#fff" stroke-width="1.5"/>`;
      const m = a + da / 2, lr = C.kind === 'doughnut' ? r * 0.78 : r * 0.62; if (v / sum > 0.05) out += `<text x="${cx + lr * Math.cos(m)}" y="${cy + lr * Math.sin(m) + fs * .35}" fill="#fff" font-size="${fs}" font-weight="700" text-anchor="middle">${Math.round(v / sum * 100)}%</text>`;
      a = a2;
    });
    if (C.kind === 'doughnut') out += `<circle cx="${cx}" cy="${cy}" r="${r * 0.55}" fill="${el.bgFill || 'var(--slide-bg, #fff)'}"/>`;
  } else {
    const all = series.flatMap(s => s.values.map(v => +v || 0)); let max = Math.max(0, ...all), min = Math.min(0, ...all);
    const nice = (v) => { if (v <= 0) return 0; const e = Math.pow(10, Math.floor(Math.log10(v))); const f = v / e; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * e; };
    max = nice(max) || 1; min = min < 0 ? -nice(-min) : 0;
    const horiz = C.kind === 'bar';
    const fmtN = (v) => Math.abs(v) >= 1e6 ? (v / 1e6) + 'M' : Math.abs(v) >= 1e3 ? (v / 1e3) + 'k' : String(Math.round(v * 100) / 100);
    const axW = horiz ? Math.min(w * 0.3, Math.max(...labels.map(l => String(l).length), 2) * fs * 0.6 + 8) : String(fmtN(max)).length * fs * 0.62 + 10;
    const x0 = axW, x1 = w - 8, y0 = top + 4, y1 = bottom - fs * 1.6;
    const grid = 4;
    for (let g = 0; g <= grid; g++) {
      const v = min + (max - min) * g / grid;
      if (horiz) { const x = x0 + (x1 - x0) * g / grid; out += `<line x1="${x}" y1="${y0}" x2="${x}" y2="${y1}" stroke="${tc}" stroke-opacity=".15"/>` + t(x, y1 + fs * 1.2, fmtN(v), 'text-anchor="middle" fill-opacity=".75"'); }
      else { const y = y1 - (y1 - y0) * g / grid; out += `<line x1="${x0}" y1="${y}" x2="${x1}" y2="${y}" stroke="${tc}" stroke-opacity=".15"/>` + t(x0 - 6, y + fs * .35, fmtN(v), 'text-anchor="end" fill-opacity=".75"'); }
    }
    const n = Math.max(1, labels.length), band = (horiz ? (y1 - y0) : (x1 - x0)) / n;
    const pos = (v) => horiz ? x0 + (x1 - x0) * (v - min) / (max - min) : y1 - (y1 - y0) * (v - min) / (max - min);
    labels.forEach((l, k) => { if (horiz) out += t(x0 - 6, y0 + band * (k + .5) + fs * .35, l, 'text-anchor="end"'); else out += t(x0 + band * (k + .5), y1 + fs * 1.2, l, 'text-anchor="middle"'); });
    if (C.kind === 'line') {
      series.forEach((s2, si) => { const pts = s2.values.map((v, k) => [x0 + band * (k + .5), pos(+v || 0)]); const col = cols[si % cols.length];
        out += `<polyline points="${pts.map(p => p.join(',')).join(' ')}" fill="none" stroke="${col}" stroke-width="3" stroke-linejoin="round"/>` + pts.map(p => `<circle cx="${p[0]}" cy="${p[1]}" r="4" fill="${col}"/>`).join(''); });
    } else {
      const gap = band * 0.2, bw = (band - gap * 2) / Math.max(1, series.length);
      series.forEach((s2, si) => s2.values.forEach((v, k) => { v = +v || 0; const a = pos(Math.max(0, min)), b = pos(v); const col = cols[si % cols.length];
        if (horiz) out += `<rect x="${Math.min(a, b)}" y="${y0 + band * k + gap + bw * si}" width="${Math.abs(b - a)}" height="${bw}" rx="2" fill="${col}"/>`;
        else out += `<rect x="${x0 + band * k + gap + bw * si}" y="${Math.min(a, b)}" width="${bw}" height="${Math.abs(b - a)}" rx="2" fill="${col}"/>`; }));
    }
    out += horiz ? `<line x1="${pos(0)}" y1="${y0}" x2="${pos(0)}" y2="${y1}" stroke="${tc}" stroke-opacity=".5"/>` : `<line x1="${x0}" y1="${pos(0)}" x2="${x1}" y2="${pos(0)}" stroke="${tc}" stroke-opacity=".5"/>`;
  }
  return `<svg class="chart" viewBox="0 0 ${w} ${hh}" preserveAspectRatio="xMidYMid meet" style="width:100%;height:100%;display:block;overflow:visible">${out}</svg>`;
}
const TEXT_FX = { shadow: () => 'text-shadow:2px 3px 6px rgba(0,0,0,.45);', glow: (c) => `text-shadow:0 0 10px ${c},0 0 22px ${c};`, outline: (c) => `-webkit-text-stroke:1.5px ${c};paint-order:stroke fill;`, lift: () => 'text-shadow:0 1px 0 rgba(255,255,255,.4),0 6px 14px rgba(0,0,0,.35);' };

function shapeSvg(el) {
  const f = el.fill || 'none', s = el.stroke || 'none', sw = el.strokeW ?? (el.shape === 'line' ? 4 : 0);
  const a = `fill="${f}" stroke="${s}" stroke-width="${sw}" vector-effect="non-scaling-stroke"`;
  let inner = '';
  switch (el.shape) {
    case 'ellipse': inner = `<ellipse cx="50" cy="50" rx="50" ry="50" ${a}/>`; break;
    case 'roundRect': inner = `<rect x="0" y="0" width="100" height="100" rx="12" ry="12" ${a}/>`; break;
    case 'triangle': inner = `<polygon points="50,0 100,100 0,100" ${a}/>`; break;
    case 'rightArrow': inner = `<polygon points="0,30 65,30 65,0 100,50 65,100 65,70 0,70" ${a}/>`; break;
    case 'diamond': inner = `<polygon points="50,0 100,50 50,100 0,50" ${a}/>`; break;
    case 'star5': inner = `<polygon points="50,0 61,35 98,35 68,57 79,91 50,70 21,91 32,57 2,35 39,35" ${a}/>`; break;
    case 'leftArrow': inner = `<polygon points="100,30 35,30 35,0 0,50 35,100 35,70 100,70" ${a}/>`; break;
    case 'upArrow': inner = `<polygon points="30,100 30,35 0,35 50,0 100,35 70,35 70,100" ${a}/>`; break;
    case 'downArrow': inner = `<polygon points="30,0 70,0 70,65 100,65 50,100 0,65 30,65" ${a}/>`; break;
    case 'heart': inner = `<path d="M50,95 C22,74 0,56 0,32 C0,14 13,3 28,3 C39,3 46,10 50,18 C54,10 61,3 72,3 C87,3 100,14 100,32 C100,56 78,74 50,95 Z" ${a}/>`; break;
    case 'hexagon': inner = `<polygon points="25,0 75,0 100,50 75,100 25,100 0,50" ${a}/>`; break;
    case 'pentagon': inner = `<polygon points="50,0 100,38 81,100 19,100 0,38" ${a}/>`; break;
    case 'chevron': inner = `<polygon points="0,0 70,0 100,50 70,100 0,100 30,50" ${a}/>`; break;
    case 'wedgeRoundRectCallout': inner = `<path d="M8,0 H92 Q100,0 100,8 V62 Q100,70 92,70 H42 L22,98 L28,70 H8 Q0,70 0,62 V8 Q0,0 8,0 Z" ${a}/>`; break;
    case 'mathPlus': inner = `<polygon points="35,0 65,0 65,35 100,35 100,65 65,65 65,100 35,100 35,65 0,65 0,35 35,35" ${a}/>`; break;
    case 'cloud': inner = `<path d="M25,88 C10,88 0,77 0,64 C0,51 9,42 21,41 C21,24 34,12 49,12 C61,12 71,19 75,30 C89,30 100,43 100,58 C100,74 88,88 73,88 Z" ${a}/>`; break;
    case 'lightningBolt': inner = `<polygon points="58,0 14,56 44,56 32,100 86,38 56,38 72,0" ${a}/>`; break;
    case 'line': inner = `<line x1="0" y1="50" x2="100" y2="50" stroke="${el.stroke || el.fill || '#333'}" stroke-width="${sw || 4}" vector-effect="non-scaling-stroke"/>`; break;
    default: inner = `<rect x="0" y="0" width="100" height="100" ${a}/>`;
  }
  return `<svg class="shape" viewBox="0 0 100 100" preserveAspectRatio="none">${inner}</svg>`;
}

/* ---------- layouts ---------- */
function textEl(o) { return { id: uid(), type: 'text', x: 60, y: 60, w: 840, h: 80, html: '', fontSize: 28, color: null, bold: false, italic: false, align: 'left', valign: 'top', ...o }; }
function bullets(text) { const l = String(text || '').split('\n').filter(Boolean); return l.length ? `<ul>${l.map(x => `<li>${esc(x)}</li>`).join('')}</ul>` : ''; }
export function layoutSlide(kind, th, d = {}) {
  const T = (o) => textEl({ role: 'title', color: th.title, bold: true, ...o });
  const B = (o) => textEl({ role: 'body', color: th.text, ...o });
  const accentBar = { id: uid(), type: 'shape', shape: 'rect', x: 60, y: 0, w: 120, h: 8, fill: th.accent, role: 'deco' };
  const els = [];
  switch (kind) {
    case 'title':
      els.push({ ...accentBar, x: 380, y: 318, w: 200, h: 6 });
      els.push(T({ x: 80, y: 170, w: 800, h: 130, fontSize: 54, align: 'center', valign: 'bottom', html: esc(d.title || ''), ph: 'Click to add title' }));
      els.push(B({ x: 120, y: 340, w: 720, h: 70, fontSize: 24, align: 'center', html: esc(d.body || ''), ph: 'Add subtitle' }));
      break;
    case 'content':
      els.push({ ...accentBar, y: 118 });
      els.push(T({ x: 50, y: 34, w: 860, h: 80, fontSize: 40, valign: 'bottom', html: esc(d.title || ''), ph: 'Click to add title' }));
      els.push(B({ x: 60, y: 146, w: 840, h: 350, fontSize: 26, html: bullets(d.body), ph: 'Add text' }));
      break;
    case 'two':
      els.push({ ...accentBar, y: 118 });
      els.push(T({ x: 50, y: 34, w: 860, h: 80, fontSize: 40, valign: 'bottom', html: esc(d.title || ''), ph: 'Click to add title' }));
      els.push(B({ x: 60, y: 146, w: 410, h: 350, fontSize: 24, html: bullets(d.body), ph: 'Add text' }));
      els.push(B({ x: 490, y: 146, w: 410, h: 350, fontSize: 24, html: bullets(d.body2), ph: 'Add text' }));
      break;
    case 'section':
      els.push({ id: uid(), type: 'shape', shape: 'rect', x: 0, y: 0, w: 22, h: 540, fill: th.accent, role: 'deco' });
      els.push(T({ x: 90, y: 180, w: 780, h: 110, fontSize: 56, valign: 'bottom', html: esc(d.title || ''), ph: 'Section title' }));
      els.push(B({ x: 92, y: 300, w: 780, h: 60, fontSize: 24, html: esc(d.body || ''), ph: 'Add text' }));
      break;
    case 'image':
      els.push(T({ x: 50, y: 30, w: 860, h: 70, fontSize: 36, html: esc(d.title || ''), ph: 'Title' }));
      els.push({ id: uid(), type: 'shape', shape: 'rect', x: 60, y: 115, w: 520, h: 380, fill: th.accent + '22', stroke: th.accent, strokeW: 2, role: 'imgph' });
      els.push(B({ x: 610, y: 115, w: 300, h: 380, fontSize: 22, html: esc(d.body || ''), ph: 'Caption' }));
      break;
    case 'blank': default: break;
  }
  return { id: uid(), bg: null, elements: els, notes: '' };
}

/* ---------- PPTX import ---------- */
const EMU = 914400 / 96; // EMU per px
async function importPptx(file) {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const xml = async (p) => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('text'), 'application/xml') : null; };
  const pres = await xml('ppt/presentation.xml');
  const sz = pres.getElementsByTagName('p:sldSz')[0];
  const sw = +sz?.getAttribute('cx') || 12192000, shh = +sz?.getAttribute('cy') || 6858000;
  const sx = W / sw, sy = H / shh;
  const relsDoc = await xml('ppt/_rels/presentation.xml.rels');
  const rels = {}; [...relsDoc.getElementsByTagName('Relationship')].forEach(r => { rels[r.getAttribute('Id')] = r.getAttribute('Target'); });
  const ids = [...pres.getElementsByTagName('p:sldId')].map(n => n.getAttribute('r:id'));
  const themeDoc = await xml('ppt/theme/theme1.xml');
  const schemeColor = (name) => {
    const map = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }; const n = map[name] || name;
    const el = themeDoc?.getElementsByTagName('a:' + n)[0]; if (!el) return null;
    const c = el.getElementsByTagName('a:srgbClr')[0]?.getAttribute('val') || el.getElementsByTagName('a:sysClr')[0]?.getAttribute('lastClr');
    return c ? '#' + c : null;
  };
  const colorOf = (node) => {
    if (!node) return null;
    const s = node.getElementsByTagName('a:srgbClr')[0]; if (s) return '#' + s.getAttribute('val');
    const sc = node.getElementsByTagName('a:schemeClr')[0]; if (sc) return schemeColor(sc.getAttribute('val'));
    return null;
  };
  const direct = (el, tag) => [...el.children].find(c => c.tagName === tag);
  const master = await xml('ppt/slideMasters/slideMaster1.xml');
  const masterStyle = (kind) => { // kind: titleStyle | bodyStyle
    const st = master?.getElementsByTagName('p:' + kind)[0]; const l1 = st?.getElementsByTagName('a:lvl1pPr')[0];
    const sz = l1?.getElementsByTagName('a:defRPr')[0]?.getAttribute('sz');
    return { sz: sz ? +sz / 100 / 0.75 : null, algn: l1?.getAttribute('algn') || null };
  };
  const MS = { title: masterStyle('titleStyle'), body: masterStyle('bodyStyle') };
  const slides = [];
  for (const rid of ids) {
    const path = 'ppt/' + rels[rid].replace(/^\.?\//, '').replace(/^\/ppt\//, '');
    const doc = await xml(path); if (!doc) continue;
    const srels = {}; const rp = path.replace(/slides\/(slide\d+\.xml)$/, 'slides/_rels/$1.rels');
    const rd = await xml(rp); rd && [...rd.getElementsByTagName('Relationship')].forEach(r => { srels[r.getAttribute('Id')] = r.getAttribute('Target'); });
    // layout placeholders for inherited positions
    const layoutTarget = Object.values(srels).find(t => /slideLayout/.test(t));
    const layoutDoc = layoutTarget ? await xml('ppt/slideLayouts/' + layoutTarget.split('/').pop()) : null;
    const layoutPh = {};
    layoutDoc && [...layoutDoc.getElementsByTagName('p:sp')].forEach(sp => {
      const ph = sp.getElementsByTagName('p:ph')[0]; if (!ph) return;
      const off = sp.getElementsByTagName('a:off')[0], ext = sp.getElementsByTagName('a:ext')[0];
      const l1 = sp.getElementsByTagName('a:lvl1pPr')[0]; const sz = l1?.getElementsByTagName('a:defRPr')[0]?.getAttribute('sz');
      const anchor = sp.getElementsByTagName('a:bodyPr')[0]?.getAttribute('anchor');
      const info = { off, ext, sz: sz ? +sz / 100 / 0.75 : null, algn: l1?.getAttribute('algn') || null, anchor, buNone: !!l1?.getElementsByTagName('a:buNone')[0] };
      if (ph.getAttribute('idx')) layoutPh[ph.getAttribute('idx')] = info;
      layoutPh['t:' + (ph.getAttribute('type') || 'body')] = info;
    });
    const slide = { id: uid(), bg: null, elements: [], notes: '' };
    const bg = doc.getElementsByTagName('p:bg')[0]; if (bg) slide.bg = colorOf(bg);
    const bgBlip = bg?.getElementsByTagName('a:blip')[0]; const bgT = bgBlip && srels[bgBlip.getAttribute('r:embed')];
    if (bgT) { const mp = 'ppt/' + bgT.replace(/^\.\.\//, ''); const f = zip.file(mp); if (f) { const e2 = extOf(mp); slide.bgImg = `data:${e2 === 'png' ? 'image/png' : 'image/jpeg'};base64,${await f.async('base64')}`; } }
    const trn = doc.getElementsByTagName('p:transition')[0];
    if (trn) {
      const kind = [...trn.children].map(c => c.localName).find(n => n !== 'extLst' && n !== 'sndAc');
      const type = { fade: 'fade', push: 'push', cover: 'cover', pull: 'cover', wipe: 'wipe', split: 'split', zoom: 'zoom', dissolve: 'fade', cut: 'none' }[kind] || (kind ? 'fade' : 'none');
      const spd = trn.getAttribute('spd'), adv = +trn.getAttribute('advTm') || 0;
      slide.tr = { type, dur: spd === 'fast' ? 0.4 : spd === 'slow' ? 1.2 : 0.7, ...(adv ? { adv: adv / 1000 } : {}) };
    }
    const tree = doc.getElementsByTagName('p:spTree')[0];
    const walk = async (parent) => {
      for (const node of parent.children) {
        const tag = node.tagName;
        if (tag === 'p:grpSp') { await walk(node); continue; }
        if (tag !== 'p:sp' && tag !== 'p:pic' && tag !== 'p:cxnSp') continue;
        const nm = node.getElementsByTagName('p:cNvPr')[0]?.getAttribute('name') || '';
        if (nm === 'om:foot') continue; // slide number / footer: drawn from the deck settings
        const oid = nm.startsWith('om:') ? nm.slice(3) : uid();
        let off = node.getElementsByTagName('a:off')[0], ext = node.getElementsByTagName('a:ext')[0];
        const ph = node.getElementsByTagName('p:ph')[0];
        const L = ph ? (layoutPh[ph.getAttribute('idx')] || layoutPh['t:' + (ph.getAttribute('type') || 'body')] || {}) : {};
        if ((!off || !ext) && L.off && L.ext) { off = L.off; ext = L.ext; }
        const phType0 = ph?.getAttribute('type') || '';
        const isTitleType = /title/i.test(phType0) && !/subTitle/i.test(phType0);
        const inherit = { sz: L.sz || (ph ? (isTitleType ? MS.title.sz : MS.body.sz) : null), algn: L.algn || (ph ? (isTitleType ? MS.title.algn : MS.body.algn) : null) || (/ctrTitle|subTitle/.test(phType0) ? 'ctr' : null), anchor: L.anchor };
        let box = off && ext ? { x: +off.getAttribute('x') * sx, y: +off.getAttribute('y') * sy, w: +ext.getAttribute('cx') * sx, h: +ext.getAttribute('cy') * sy } : null;
        const phType = ph?.getAttribute('type') || '';
        if (!box) box = /title/i.test(phType) ? { x: 60, y: 30, w: 840, h: 100 } : { x: 60, y: 150, w: 840, h: 340 };
        const xfrm = node.getElementsByTagName('a:xfrm')[0]; const rot = xfrm ? (+xfrm.getAttribute('rot') || 0) / 60000 : 0;
        if (tag === 'p:pic') {
          const blip = node.getElementsByTagName('a:blip')[0]; const t = blip && srels[blip.getAttribute('r:embed')];
          if (t) { const mp = 'ppt/' + t.replace(/^\.\.\//, ''); const f = zip.file(mp); if (f) { const ext2 = extOf(mp); const mime = ext2 === 'png' ? 'image/png' : ext2 === 'gif' ? 'image/gif' : ext2 === 'svg' ? 'image/svg+xml' : 'image/jpeg'; if (!/emf|wmf|tif/.test(ext2)) slide.elements.push({ id: oid, type: 'image', ...box, rot, src: `data:${mime};base64,${await f.async('base64')}` }); } }
          continue;
        }
        const spPr = node.getElementsByTagName('p:spPr')[0];
        const geom = spPr?.getElementsByTagName('a:prstGeom')[0]?.getAttribute('prst') || 'rect';
        const solid = spPr && direct(spPr, 'a:solidFill'); const fill = solid ? colorOf(solid) : null;
        const ln = spPr?.getElementsByTagName('a:ln')[0]; const stroke = ln && !ln.getElementsByTagName('a:noFill')[0] ? colorOf(ln) : null;
        const txBody = node.getElementsByTagName('p:txBody')[0];
        const paras = txBody ? [...txBody.getElementsByTagName('a:p')] : [];
        const hasText = paras.some(p => p.textContent.trim());
        let shapeEl = null;
        if (fill || stroke || tag === 'p:cxnSp') {
          const shape = SHAPE_IDS.has(geom) ? geom : { straightConnector1: 'line', homePlate: 'chevron', wedgeRectCallout: 'wedgeRoundRectCallout', wedgeEllipseCallout: 'wedgeRoundRectCallout' }[geom] || 'rect';
          shapeEl = { id: oid, type: 'shape', shape, ...box, rot, fill, stroke, strokeW: stroke ? 2 : 0 };
          slide.elements.push(shapeEl);
        }
        if (hasText) {
          let fs = null, color = null, bold = false, align = inherit.algn === 'ctr' ? 'center' : inherit.algn === 'r' ? 'right' : 'left'; let html = ''; let inList = false;
          const isBody = ph && !/title/i.test(phType) && !L.buNone;
          for (const p of paras) {
            const pPr = p.getElementsByTagName('a:pPr')[0];
            const algn = pPr?.getAttribute('algn'); if (algn === 'ctr') align = 'center'; else if (algn === 'r') align = 'right';
            const bullet = (isBody && !pPr?.getElementsByTagName('a:buNone')[0]) || pPr?.getElementsByTagName('a:buChar')[0] || pPr?.getElementsByTagName('a:buAutoNum')[0];
            let line = '';
            for (const r of p.children) {
              if (r.tagName === 'a:br') { line += '<br>'; continue; }
              if (r.tagName !== 'a:r' && r.tagName !== 'a:fld') continue;
              const rPr = r.getElementsByTagName('a:rPr')[0]; const t = r.getElementsByTagName('a:t')[0]?.textContent || '';
              const s = rPr?.getAttribute('sz'); if (s && !fs) fs = +s / 100 / 0.75;
              const c = rPr ? colorOf(direct(rPr, 'a:solidFill') || null) : null; if (c && !color) color = c;
              let seg = esc(t);
              if (rPr?.getAttribute('b') === '1') { seg = `<b>${seg}</b>`; if (!line) bold = bold || false; }
              if (rPr?.getAttribute('i') === '1') seg = `<i>${seg}</i>`;
              if (rPr?.getAttribute('u') && rPr.getAttribute('u') !== 'none') seg = `<u>${seg}</u>`;
              if (c && c !== color) seg = `<span style="color:${c}">${seg}</span>`;
              line += seg;
            }
            if (bullet && line) { if (!inList) { html += '<ul>'; inList = true; } html += `<li>${line}</li>`; }
            else { if (inList) { html += '</ul>'; inList = false; } html += `<div>${line || '<br>'}</div>`; }
          }
          if (inList) html += '</ul>';
          const bodyPr = txBody.getElementsByTagName('a:bodyPr')[0]; const anchor = bodyPr?.getAttribute('anchor') || inherit.anchor;
          if (!fs && inherit.sz) fs = inherit.sz;
          const tprops = { html, fontSize: fs || (isTitleType ? 58 : /subTitle/.test(phType) ? 32 : 24), color: color || (isTitleType ? '#111111' : '#333333'), align, valign: anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top' };
          if (shapeEl && shapeEl.shape !== 'line') { Object.assign(shapeEl, tprops); continue; } // text inside a shape stays one item
          slide.elements.push(textEl({ id: shapeEl ? uid() : oid, ...box, rot, html, fontSize: fs || (isTitleType ? 58 : /subTitle/.test(phType) ? 32 : 24), color: color || (isTitleType ? '#111111' : '#333333'), bold: false, align, valign: anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top', role: /title/i.test(phType) ? 'title' : 'body' }));
        }
      }
    };
    if (tree) await walk(tree);
    const notesT = Object.values(srels).find(t => /notesSlide/.test(t));
    if (notesT) { const nd = await xml('ppt/notesSlides/' + notesT.split('/').pop()); if (nd) { const sps = [...nd.getElementsByTagName('p:sp')].filter(sp => sp.getElementsByTagName('p:ph')[0]?.getAttribute('type') === 'body'); slide.notes = sps.map(sp => [...sp.getElementsByTagName('a:p')].map(p => p.textContent).join('\n')).join('\n').trim(); } }
    slides.push(slide);
  }
  const deck = { theme: 'office', bg: '#FFFFFF', slides: slides.length ? slides : [layoutSlide('title', THEMES.office)] };
  // OfficeMate's own extras (animations, charts, footer, effects) travel in the file's keywords.
  try {
    const core = await zip.file('docProps/core.xml')?.async('text');
    const kw = core && /<cp:keywords>([\s\S]*?)<\/cp:keywords>/.exec(core)?.[1];
    const raw = kw && new DOMParser().parseFromString(`<x>${kw}</x>`, 'application/xml').documentElement.textContent;
    if (raw && raw.startsWith('om-deck:')) {
      const m = JSON.parse(raw.slice(8));
      if (m.theme && THEMES[m.theme]) { deck.theme = m.theme; deck.bg = null; }
      if (m.footer) deck.footer = m.footer;
      (m.slides || []).forEach((ms, k) => {
        const sl = deck.slides[k]; if (!sl || !ms) return;
        if (ms.tr) sl.tr = ms.tr;
        sl.elements.forEach(e => { if (ms.anim?.[e.id]) e.anim = ms.anim[e.id]; if (ms.x?.[e.id]) Object.assign(e, ms.x[e.id]); });
        (ms.charts || []).forEach(c => { const at = Math.min(c.z ?? sl.elements.length, sl.elements.length); const el = { ...c }; delete el.z; sl.elements.splice(at, 0, el); });
      });
    }
  } catch (e) { console.warn('deck meta', e); }
  return deck;
}

/* ---------- Render ---------- */
function renderStage(stage, slide, deck, { editable = false, selected = null } = {}) {
  const th = THEMES[deck.theme] || THEMES.office;
  const bgc = slide.bg || deck.bg || th.bg;
  stage.style.background = slide.bgImg ? `url("${slide.bgImg}") center/cover no-repeat, ${bgc}` : bgc;
  stage.style.setProperty('--slide-bg', bgc);
  stage.style.fontFamily = `${th.font}, Carlito, Arial, "Noto Sans Devanagari", sans-serif`;
  stage.innerHTML = '';
  const animOrder = slide.elements.filter(e => e.anim && e.anim.type !== 'none').sort((a, b) => (a.anim.n || 0) - (b.anim.n || 0)).map(e => e.id);
  for (const el of slide.elements) {
    const d = document.createElement('div');
    d.className = 'el' + (selected === el.id ? ' selected' : '');
    d.dataset.id = el.id;
    d.style.cssText = `left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;${el.rot ? `transform:rotate(${el.rot}deg);` : ''}${el.opacity != null ? `opacity:${el.opacity};` : ''}${el.shadow ? 'filter:drop-shadow(4px 6px 8px rgba(0,0,0,.35));' : ''}`;
    if (el.type === 'shape') d.innerHTML = shapeSvg(el);
    else if (el.type === 'image') d.innerHTML = `<img src="${el.src}" draggable="false" style="object-fit:${el.fit || 'contain'};${el.radius ? `border-radius:${el.radius}%;object-fit:cover;` : ''}${el.border ? `border:${el.border}px solid ${el.borderColor || th.accent};box-sizing:border-box;` : ''}">`;
    else if (el.type === 'chart') d.innerHTML = chartSvg(el, th);
    if (el.type === 'text' || (el.type === 'shape' && typeof el.html === 'string')) {
      const t = document.createElement('div'); t.className = 'txt';
      t.style.cssText = `font-size:${el.fontSize}px;color:${el.color || th.text};text-align:${el.align || 'left'};${el.bold ? 'font-weight:700;' : ''}${el.italic ? 'font-style:italic;' : ''}${el.underline ? 'text-decoration:underline;' : ''}display:flex;flex-direction:column;justify-content:${{ top: 'flex-start', middle: 'center', bottom: 'flex-end' }[el.valign || 'top']};${el.type === 'shape' ? 'position:absolute;inset:0;' : ''}${el.font ? `font-family:${el.font};` : ''}${el.lh ? `line-height:${el.lh};` : ''}${el.fx && TEXT_FX[el.fx] ? TEXT_FX[el.fx](el.fxColor || th.accent) : ''}`;
      t.innerHTML = `<div class="in">${el.html || ''}</div>`;
      if (editable && !el.html && el.ph) { d.classList.add('placeholder-empty'); t.querySelector('.in').dataset.ph = el.ph; t.querySelector('.in').innerHTML = `<span style="color:#9aa0aa">${esc(el.ph)}</span>`; }
      d.appendChild(t);
    }
    if (editable && el.anim && el.anim.type !== 'none') d.insertAdjacentHTML('beforeend', `<span class="anim-badge">${animOrder.indexOf(el.id) + 1}</span>`);
    if (editable && el.locked) d.insertAdjacentHTML('beforeend', `<span class="lock-badge">${icon('lock')}</span>`);
    if (editable && selected === el.id && !el.locked) { d.insertAdjacentHTML('beforeend', '<div class="handle"></div><div class="rot"></div>'); }
    stage.appendChild(d);
  }
  const F = deck.footer, num = deck.slides.indexOf(slide) + 1;
  if (F && (F.num || F.text || F.date) && !(F.skipFirst && num === 1)) {
    const date = F.date ? new Date().toLocaleDateString() : '';
    stage.insertAdjacentHTML('beforeend', `<div class="slide-ft" style="color:${th.text}"><span>${esc(date)}</span><span>${esc(F.text || '')}</span><span>${F.num ? num : ''}</span></div>`);
  }
}

/* ---------- transitions & animations (shared by the slideshow and previews) ---------- */
function trFrames(type, wpx, hpx, sc, dir = 1) {
  const base = `scale(${sc})`, X = (f) => `translateX(${f * wpx * dir}px) ${base}`;
  switch (type) {
    case 'fade': return { inK: [{ opacity: 0 }, { opacity: 1 }] };
    case 'push': return { inK: [{ transform: X(1) }, { transform: X(0) }], outK: [{ transform: X(0) }, { transform: X(-1) }] };
    case 'cover': return { inK: [{ transform: X(1) }, { transform: X(0) }] };
    case 'wipe': return { inK: [{ clipPath: dir > 0 ? 'inset(0 100% 0 0)' : 'inset(0 0 0 100%)' }, { clipPath: 'inset(0 0 0 0)' }] };
    case 'split': return { inK: [{ clipPath: 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0% 0 0%)' }] };
    case 'zoom': return { inK: [{ opacity: 0, transform: `translate(${wpx * .2}px,${hpx * .2}px) scale(${sc * .6})` }, { opacity: 1, transform: base }] };
    default: return null;
  }
}
function animFrames(type, rot) {
  const r = rot ? `rotate(${rot}deg)` : '';
  switch (type) {
    case 'fade': return [[{ opacity: 0 }, { opacity: 1 }], { duration: 550, easing: 'ease-out' }];
    case 'fly': return [[{ opacity: 0, transform: `translateY(90px) ${r}` }, { opacity: 1, transform: `translateY(0) ${r}` }], { duration: 600, easing: 'cubic-bezier(.2,.8,.2,1)' }];
    case 'zoom': return [[{ opacity: 0, transform: `scale(.3) ${r}` }, { opacity: 1, transform: `scale(1) ${r}` }], { duration: 500, easing: 'cubic-bezier(.3,1.3,.5,1)' }];
    case 'wipe': return [[{ clipPath: 'inset(0 100% 0 0)' }, { clipPath: 'inset(0 0 0 0)' }], { duration: 600, easing: 'ease-in-out' }];
    case 'bounce': return [[{ opacity: 0, transform: `translateY(-120px) ${r}` }, { opacity: 1, transform: `translateY(14px) ${r}`, offset: .6 }, { transform: `translateY(-6px) ${r}`, offset: .8 }, { transform: `translateY(0) ${r}` }], { duration: 800, easing: 'ease-out' }];
    case 'spin': return [[{ opacity: 0, transform: `rotate(${(rot || 0) - 200}deg) scale(.4)` }, { opacity: 1, transform: `rotate(${rot || 0}deg) scale(1)` }], { duration: 700, easing: 'cubic-bezier(.2,.8,.2,1)' }];
    default: return null;
  }
}

export async function mount(container, ctx, opts) {
  let deck;
  if (opts.file) deck = await withLoading('Reading presentation…', () => importPptx(opts.file));
  else {
    const t = opts.template || { theme: 'office', slides: [{ layout: 'title' }] };
    const th = THEMES[t.theme] || THEMES.office;
    deck = { theme: t.theme || 'office', bg: null, slides: t.slides.map(s => layoutSlide(s.layout, th, s)) };
  }
  let idx = 0, selId = null, editingId = null;
  const undoStack = [], redoStack = [];
  const snap = () => { undoStack.push(JSON.stringify(deck)); if (undoStack.length > 50) undoStack.shift(); redoStack.length = 0; };
  const undo = () => { commitText(); if (!undoStack.length) return; redoStack.push(JSON.stringify(deck)); deck = JSON.parse(undoStack.pop()); idx = Math.min(idx, deck.slides.length - 1); selId = null; renderAll(); shell.markDirty(); };
  const redo = () => { if (!redoStack.length) return; undoStack.push(JSON.stringify(deck)); deck = JSON.parse(redoStack.pop()); idx = Math.min(idx, deck.slides.length - 1); renderAll(); shell.markDirty(); };
  const cur = () => deck.slides[idx];
  const selEl = () => cur().elements.find(e => e.id === selId);
  const th = () => THEMES[deck.theme] || THEMES.office;

  const shell = createShell(container, {
    kind: 'ppt', ctx, undo, redo,
    actions: [`<button class="icon-btn" data-a="play">${icon('play')}</button>`],
    build: async () => ({ blob: await buildPptx(), ext: 'pptx' }),
    exports: [{ label: 'Export as PDF', icon: 'file-type', run: exportPdf }, { label: 'Export slide as image', icon: 'image', run: exportImage }, { label: 'Export all slides as images', icon: 'images', run: exportAllImages }, { label: 'Export speaker notes (.txt)', icon: 'notebook-text', run: exportNotes }],
    extraMenu: [{ label: 'Present from start', icon: 'play', run: () => present(0) }, { label: 'Slide sorter', icon: 'layout-grid', run: () => slideSorter() }, { label: 'AI Notes & Outline', icon: 'sparkles', run: () => aiPpt() }, { label: 'Speaker notes', icon: 'notebook-pen', run: () => toggleNotes() }, { label: 'Find & replace', icon: 'replace', run: () => findReplace() }],
    tabs: {
      Home(r) {
        tb(r, { icon: 'plus', label: 'New slide', onClick: newSlide });
        tb(r, { icon: 'type', label: 'Text', onClick: addText });
        tb(r, { icon: 'image', label: 'Picture', onClick: addImage });
        tb(r, { icon: 'shapes', label: 'Shape', onClick: addShape });
        sep(r);
        tb(r, { icon: 'case-sensitive', label: 'Font', onClick: pickFont });
        tb(r, { icon: 'bold', onClick: () => fmt('bold') });
        tb(r, { icon: 'italic', onClick: () => fmt('italic') });
        tb(r, { icon: 'underline', onClick: () => fmt('underline') });
        tb(r, { icon: 'a-arrow-up', onClick: () => sizeStep(1) });
        tb(r, { icon: 'a-arrow-down', onClick: () => sizeStep(-1) });
        tb(r, { icon: 'baseline', onClick: textColor });
        tb(r, { icon: 'highlighter', title: 'Highlight', onClick: highlight });
        tb(r, { icon: 'align-left', onClick: () => setProp({ align: 'left' }) });
        tb(r, { icon: 'align-center', onClick: () => setProp({ align: 'center' }) });
        tb(r, { icon: 'align-right', onClick: () => setProp({ align: 'right' }) });
        tb(r, { icon: 'align-justify', onClick: () => setProp({ align: 'justify' }) });
        tb(r, { icon: 'list', onClick: () => listCmd('insertUnorderedList') });
        tb(r, { icon: 'list-ordered', onClick: () => listCmd('insertOrderedList') });
        tb(r, { icon: 'between-horizontal-start', label: 'Spacing', onClick: lineSpacing });
        tb(r, { icon: 'align-vertical-justify-center', label: 'V-align', onClick: vAlign });
        tb(r, { icon: 'sparkles', label: 'Text effect', onClick: textEffect });
        sep(r);
        tb(r, { icon: 'replace', label: 'Replace', onClick: findReplace });
      },
      Insert(r) {
        tb(r, { icon: 'plus', label: 'New slide', onClick: newSlide });
        tb(r, { icon: 'type', label: 'Text box', onClick: addText });
        tb(r, { icon: 'image', label: 'Picture', onClick: addImage });
        tb(r, { icon: 'shapes', label: 'Shapes', onClick: () => addShape() });
        tb(r, { icon: 'smile-plus', label: 'Icons', onClick: addIcon });
        tb(r, { icon: 'chart-column', label: 'Chart', onClick: () => editChart() });
        tb(r, { icon: 'table', label: 'Table', onClick: addTable });
        tb(r, { icon: 'hash', label: 'Slide no. & footer', onClick: footerDialog });
        tb(r, { icon: 'calendar', label: 'Date', onClick: () => { const el = addEl(textEl({ x: 330, y: 240, w: 300, h: 50, fontSize: 22, align: 'center', color: th().text, html: esc(new Date().toLocaleDateString([], { day: 'numeric', month: 'long', year: 'numeric' })) })); selId = el.id; } });
      },
      Design(r) {
        tb(r, { icon: 'palette', label: 'Theme', onClick: pickTheme });
        tb(r, { icon: 'paint-bucket', label: 'Background', onClick: async () => { const c = await pickColor('Slide background'); if (!c) return; snap(); const apply = await sheet('Apply to', [{ label: 'This slide', value: 'one' }, { label: 'All slides', value: 'all' }]); if (apply === 'all') deck.slides.forEach(s => s.bg = c === 'none' ? null : c); else cur().bg = c === 'none' ? null : c; renderAll(); shell.markDirty(); } });
        tb(r, { icon: 'image', label: 'Picture background', onClick: bgPicture });
        tb(r, { icon: 'layout-template', label: 'Layout', onClick: changeLayout });
      },
      Transitions(r) {
        TRANSITIONS.forEach(([k, l, ic]) => tb(r, { icon: ic, label: l, onClick: () => setTransition(k) }));
        sep(r);
        tb(r, { icon: 'gauge', label: 'Speed', onClick: trSpeed });
        tb(r, { icon: 'timer', label: 'Auto advance', onClick: trAdvance });
        tb(r, { icon: 'copy-check', label: 'Apply to all', onClick: () => { const t2 = cur().tr; if (!t2) return toast('Pick a transition first'); snap(); deck.slides.forEach(sl => sl.tr = { ...t2 }); renderThumbs(); shell.markDirty(); toast('Transition applied to all slides'); } });
      },
      Animations(r) {
        ANIMS.forEach(([k, l, ic]) => tb(r, { icon: ic, label: l, onClick: () => setAnim(k) }));
        sep(r);
        tb(r, { icon: 'list-ordered', label: 'Order', onClick: animOrderMenu });
        tb(r, { icon: 'play', label: 'Preview', onClick: () => present(idx) });
      },
      Arrange(r) {
        tb(r, { icon: 'paint-bucket', label: 'Fill', onClick: async () => { const c = await pickColor('Fill'); if (c) setProp({ fill: c === 'none' ? null : c }); } });
        tb(r, { icon: 'square-dashed', label: 'Outline', onClick: async () => { const c = await pickColor('Outline'); if (c) setProp({ stroke: c === 'none' ? null : c, strokeW: c === 'none' ? 0 : (selEl()?.strokeW || 3) }); } });
        tb(r, { icon: 'copy-plus', label: 'Shadow', onClick: () => { const e = selEl(); if (!e) return toast('Select an item first'); setProp({ shadow: !e.shadow }); } });
        tb(r, { icon: 'image', label: 'Picture style', onClick: pictureStyle });
        tb(r, { icon: 'align-horizontal-distribute-center', label: 'Align', onClick: alignMenu });
        tb(r, { icon: 'bring-to-front', label: 'Front', onClick: () => order(1) });
        tb(r, { icon: 'send-to-back', label: 'Back', onClick: () => order(-1) });
        tb(r, { icon: 'copy', label: 'Duplicate', onClick: dupEl });
        tb(r, { icon: 'rotate-cw', label: 'Rotate', onClick: () => { const e = selEl(); if (e) setProp({ rot: ((e.rot || 0) + 15) % 360 }); } });
        tb(r, { icon: 'flip-horizontal-2', label: 'Size', onClick: sizeDialog });
        tb(r, { icon: 'blend', label: 'Opacity', onClick: async () => { const e = selEl(); if (!e) return; const v = await sheet('Opacity', [100, 80, 60, 40, 20].map(n => ({ label: n + '%', value: String(n) }))); if (v) setProp({ opacity: +v / 100 }); } });
        tb(r, { icon: 'lock', label: 'Lock', onClick: () => { const e = selEl(); if (!e) return toast('Select an item first'); setProp({ locked: !e.locked }); toast(e.locked ? 'Locked: it will not move by accident' : 'Unlocked'); } });
        tb(r, { icon: 'trash-2', label: 'Delete', onClick: delEl });
      },
      View(r) {
        tb(r, { icon: 'play', label: 'From start', onClick: () => present(0) });
        tb(r, { icon: 'monitor-play', label: 'From here', onClick: () => present(idx) });
        tb(r, { icon: 'layout-grid', label: 'Slide sorter', onClick: slideSorter });
        tb(r, { icon: 'notebook-pen', label: 'Notes', onClick: () => toggleNotes() });
        tb(r, { icon: 'grid-3x3', label: 'Gridlines', onClick: () => { stage.classList.toggle('show-grid'); } });
      },
    },
  });
  shell.bar.querySelector('[data-a=play]').onclick = () => present(idx);

  const main = h('<div class="ppt-main"></div>');
  const stageWrap = h('<div class="stage-wrap"></div>');
  const holder = h('<div class="stage-holder"></div>');
  const stage = h('<div class="stage"></div>');
  holder.appendChild(stage); stageWrap.appendChild(holder); main.appendChild(stageWrap);
  const notesBox = h('<div class="notes-box" style="display:none"><textarea placeholder="Speaker notes…"></textarea></div>');
  const thumbs = h('<div class="thumbs"></div>');
  main.append(notesBox, thumbs);
  container.appendChild(main);
  const notesTa = notesBox.querySelector('textarea');
  notesTa.oninput = () => { cur().notes = notesTa.value; shell.markDirty(); };
  const toggleNotes = (show) => { notesBox.style.display = (show === true || notesBox.style.display === 'none') ? '' : 'none'; fit(); };

  let scale = 1;
  function fit() {
    const r = stageWrap.getBoundingClientRect();
    scale = Math.min((r.width - 20) / W, (r.height - 20) / H);
    holder.style.width = W * scale + 'px'; holder.style.height = H * scale + 'px';
    stage.style.transform = `scale(${scale})`;
  }
  const ro = new ResizeObserver(fit); ro.observe(stageWrap);

  function renderMain() { renderStage(stage, cur(), deck, { editable: true, selected: selId }); notesTa.value = cur().notes || ''; }
  function renderThumbs() {
    thumbs.innerHTML = '';
    deck.slides.forEach((s, i) => {
      const t = h(`<div class="thumb-slide ${i === idx ? 'on' : ''}"><span class="n">${i + 1}</span>${s.tr && s.tr.type !== 'none' ? `<span class="tr-badge">${icon('sparkles')}</span>` : ''}<div class="stage" style="transform:scale(${128 / W})"></div></div>`);
      renderStage(t.querySelector('.stage'), s, deck);
      t.onclick = () => { if (i === idx) slideMenu(i); else { commitText(); idx = i; selId = null; renderAll(); } };
      t.oncontextmenu = (e) => { e.preventDefault(); slideMenu(i); };
      thumbs.appendChild(t);
    });
    const add = h(`<button class="add-slide">${icon('plus')}</button>`); add.onclick = newSlide; thumbs.appendChild(add);
    thumbs.children[idx]?.scrollIntoView({ inline: 'nearest', block: 'nearest' });
  }
  function renderAll() { renderMain(); renderThumbs(); }
  let thumbT; const refreshThumb = () => { clearTimeout(thumbT); thumbT = setTimeout(() => { const t = thumbs.children[idx]?.querySelector('.stage'); if (t) renderStage(t, cur(), deck); }, 300); };

  /* ---------- interaction: select / move / resize / rotate / edit ---------- */
  let drag = null, lastTap = { id: null, t: 0 };
  const toStage = (e) => { const r = stage.getBoundingClientRect(); return { x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale }; };
  stage.addEventListener('pointerdown', (e) => {
    const elNode = e.target.closest('.el');
    if (editingId && elNode?.dataset.id === editingId) return; // typing inside
    commitText();
    if (!elNode) { if (selId) { selId = null; renderMain(); } return; }
    const id = elNode.dataset.id; const el = cur().elements.find(x => x.id === id);
    const now = Date.now();
    if (lastTap.id === id && now - lastTap.t < 380 && (el.type === 'text' || (el.type === 'shape' && el.shape !== 'line'))) { startText(id); lastTap = { id: null, t: 0 }; return; }
    if (el.type === 'chart' && (selId === id || (lastTap.id === id && now - lastTap.t < 380))) { lastTap = { id: null, t: 0 }; selId = id; renderMain(); editChart(el); return; }
    lastTap = { id, t: now };
    if (el.locked) { if (selId !== id) { selId = id; renderMain(); } return; }
    if (el.role === 'imgph') { selId = id; renderMain(); addImage(el); return; }
    const p = toStage(e);
    const mode = e.target.classList.contains('handle') ? 'resize' : e.target.classList.contains('rot') ? 'rotate' : 'move';
    drag = { id, mode, sx: p.x, sy: p.y, o: { ...el }, moved: false, pid: e.pointerId, wasSel: selId === id, canText: el.type === 'text' || (el.type === 'shape' && el.shape !== 'line') };
    if (selId !== id) { selId = id; renderMain(); }
    stage.setPointerCapture(e.pointerId);
    e.preventDefault();
  });
  stage.addEventListener('pointermove', (e) => {
    if (!drag || e.pointerId !== drag.pid) return;
    const p = toStage(e); const el = cur().elements.find(x => x.id === drag.id); if (!el) return;
    const dx = p.x - drag.sx, dy = p.y - drag.sy;
    if (!drag.moved && Math.hypot(dx, dy) < 4) return;
    if (!drag.moved) { snap(); drag.moved = true; }
    if (drag.mode === 'move') {
      let nx = drag.o.x + dx, ny = drag.o.y + dy;
      // snap to center / edges
      const cx = nx + el.w / 2, cy = ny + el.h / 2;
      if (Math.abs(cx - W / 2) < 8) nx = W / 2 - el.w / 2; if (Math.abs(cy - H / 2) < 8) ny = H / 2 - el.h / 2;
      if (Math.abs(nx) < 8) nx = 0; if (Math.abs(ny) < 8) ny = 0;
      el.x = nx; el.y = ny;
    } else if (drag.mode === 'resize') {
      el.w = Math.max(20, drag.o.w + dx); el.h = Math.max(el.shape === 'line' ? 4 : 20, drag.o.h + dy);
      if (el.type === 'image' && !e.shiftKey) el.h = el.w * (drag.o.h / drag.o.w);
    } else {
      const c = { x: el.x + el.w / 2, y: el.y + el.h / 2 };
      let a = Math.atan2(p.y - c.y, p.x - c.x) * 180 / Math.PI + 90; a = Math.round(a / 5) * 5; if (Math.abs(a % 90) < 6) a = Math.round(a / 90) * 90; el.rot = (a + 360) % 360;
    }
    const node = stage.querySelector(`.el[data-id="${el.id}"]`);
    node.style.left = el.x + 'px'; node.style.top = el.y + 'px'; node.style.width = el.w + 'px'; node.style.height = el.h + 'px'; node.style.transform = el.rot ? `rotate(${el.rot}deg)` : '';
  });
  const endDrag = (e) => {
    const d = drag; drag = null;
    if (d?.moved) { if (d.mode === 'resize' && cur().elements.find(x => x.id === d.id)?.type === 'chart') renderMain(); shell.markDirty(); refreshThumb(); return; }
    // Tap on an already-selected text box / shape = start typing (no fast double-tap needed)
    if (d && e?.type === 'pointerup' && d.wasSel && d.canText && d.mode === 'move') { lastTap = { id: null, t: 0 }; startText(d.id); }
  };
  stage.addEventListener('pointerup', endDrag); stage.addEventListener('pointercancel', endDrag);

  function startText(id) {
    const el = cur().elements.find(x => x.id === id); if (!el) return;
    snap();
    if (el.type === 'shape' && !el.html) { el.html = ''; el.fontSize = el.fontSize || 24; el.align = 'center'; el.valign = 'middle'; el.color = el.color || '#FFFFFF'; }
    editingId = id; selId = id; renderMain();
    const node = stage.querySelector(`.el[data-id="${id}"] .in`);
    node.innerHTML = el.html || '';
    node.contentEditable = 'true'; node.style.outline = 'none'; node.style.minHeight = '1em';
    node.parentNode.parentNode.querySelector('.handle')?.remove(); node.parentNode.parentNode.querySelector('.rot')?.remove();
    node.focus();
    const rg = document.createRange(); rg.selectNodeContents(node); rg.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(rg);
    node.oninput = () => { el.html = node.innerHTML; shell.markDirty(); refreshThumb(); };
  }
  function commitText() {
    if (!editingId) return;
    const el = cur().elements.find(x => x.id === editingId);
    const node = stage.querySelector(`.el[data-id="${editingId}"] .in`);
    if (el && node) { let html = node.innerHTML.trim(); if (html === '<br>' || html === '<div><br></div>') html = ''; el.html = html; }
    editingId = null; renderMain(); refreshThumb();
  }

  /* ---------- commands ---------- */
  function setProp(p) { const e = selEl(); if (!e) return toast('Select an item on the slide first'); if (!editingId) snap(); Object.assign(e, p); if (editingId) { const id = editingId; editingId = null; renderMain(); startText(id); } else renderMain(); refreshThumb(); shell.markDirty(); }
  function fmt(cmd) {
    if (editingId && !getSelection().isCollapsed) { document.execCommand(cmd); const n = stage.querySelector(`.el[data-id="${editingId}"] .in`); selEl().html = n.innerHTML; shell.markDirty(); return; }
    const e = selEl(); if (!e) return toast('Select a text box first');
    const k = { bold: 'bold', italic: 'italic', underline: 'underline' }[cmd]; setProp({ [k]: !e[k] });
  }
  function sizeStep(d) { const e = selEl(); if (!e) return toast('Select a text box first'); const steps = [10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 88, 96]; const f = e.fontSize || 24; let i = steps.findIndex(s => s >= f); if (i < 0) i = steps.length - 1; setProp({ fontSize: steps[Math.max(0, Math.min(steps.length - 1, i + d))] }); }
  async function textColor() { const c = await pickColor('Text color', false); if (!c) return; if (editingId && !getSelection().isCollapsed) { document.execCommand('styleWithCSS', false, true); document.execCommand('foreColor', false, c); selEl().html = stage.querySelector(`.el[data-id="${editingId}"] .in`).innerHTML; shell.markDirty(); } else setProp({ color: c }); }
  function addEl(el) { commitText(); snap(); cur().elements.push(el); selId = el.id; renderMain(); refreshThumb(); shell.markDirty(); return el; }
  function addText() { const el = addEl(textEl({ x: 230, y: 220, w: 500, h: 90, fontSize: 28, color: th().text, html: '' })); startText(el.id); }
  async function addShape(kind) {
    if (typeof kind !== 'string') { const r = await sheet('Shape', SHAPES.map(([s, l, ic]) => ({ icon: ic, label: l, value: s }))); if (!r) return; kind = r; }
    addEl({ id: uid(), type: 'shape', shape: kind, x: 380, y: 170, w: kind === 'line' ? 240 : 200, h: kind === 'line' ? 10 : 200, fill: kind === 'line' ? null : th().accent, stroke: kind === 'line' ? th().accent : null, strokeW: kind === 'line' ? 4 : 0 });
  }
  async function addImage(placeholder) {
    const [f] = await pickFiles(ACCEPT.image); if (!f) return;
    const src = await downscale(f, 1600);
    const img = await new Promise(r => { const i = new Image(); i.onload = () => r(i); i.src = src; });
    let w = Math.min(600, img.width), hh = w * img.height / img.width; if (hh > 420) { hh = 420; w = hh * img.width / img.height; }
    if (placeholder && placeholder.role === 'imgph') {
      snap(); const p = placeholder; const s = Math.min(p.w / img.width, p.h / img.height);
      Object.assign(p, { type: 'image', src, role: null, x: p.x + (p.w - img.width * s) / 2, y: p.y + (p.h - img.height * s) / 2, w: img.width * s, h: img.height * s });
      renderMain(); refreshThumb(); shell.markDirty(); return;
    }
    addEl({ id: uid(), type: 'image', src, x: (W - w) / 2, y: (H - hh) / 2, w, h: hh });
  }
  async function addTable() {
    const r = await form('Insert table', [{ key: 'rows', label: 'Rows', type: 'number', value: 3 }, { key: 'cols', label: 'Columns', type: 'number', value: 3 }], 'Insert');
    if (!r) return;
    const rows = Math.min(12, +r.rows || 3), cols = Math.min(8, +r.cols || 3);
    const cell = 'border:1px solid #999;padding:4px 8px';
    let t = `<table style="border-collapse:collapse;width:100%">`;
    for (let i = 0; i < rows; i++) t += '<tr>' + Array.from({ length: cols }, () => `<td style="${cell}${i === 0 ? `;background:${th().accent};color:#fff;font-weight:700` : ''}">${i === 0 ? 'Header' : '&nbsp;'}</td>`).join('') + '</tr>';
    t += '</table>';
    addEl(textEl({ x: 80, y: 150, w: 800, h: rows * 46, fontSize: 20, color: th().text, html: t }));
  }
  function delEl() { const e = selEl(); if (!e) return toast('Select an item first'); snap(); cur().elements = cur().elements.filter(x => x.id !== selId); selId = null; editingId = null; renderMain(); refreshThumb(); shell.markDirty(); }
  function dupEl() { const e = selEl(); if (!e) return toast('Select an item first'); addEl({ ...JSON.parse(JSON.stringify(e)), id: uid(), x: e.x + 20, y: e.y + 20 }); }
  function order(d) { const e = selEl(); if (!e) return; snap(); const a = cur().elements; a.splice(a.indexOf(e), 1); if (d > 0) a.push(e); else a.unshift(e); renderMain(); refreshThumb(); shell.markDirty(); }

  async function newSlide() {
    const r = await sheet('New slide', [{ icon: 'heading', label: 'Title slide', value: 'title' }, { icon: 'list', label: 'Title and content', value: 'content' }, { icon: 'columns-2', label: 'Two content', value: 'two' }, { icon: 'bookmark', label: 'Section header', value: 'section' }, { icon: 'image', label: 'Picture with caption', value: 'image' }, { icon: 'square', label: 'Blank', value: 'blank' }]);
    if (!r) return; commitText(); snap();
    deck.slides.splice(idx + 1, 0, layoutSlide(r, th())); idx++; selId = null; renderAll(); shell.markDirty();
  }
  async function changeLayout() {
    const r = await sheet('Layout', [{ label: 'Title slide', value: 'title' }, { label: 'Title and content', value: 'content' }, { label: 'Two content', value: 'two' }, { label: 'Section header', value: 'section' }, { label: 'Picture with caption', value: 'image' }, { label: 'Blank', value: 'blank' }]);
    if (!r) return; snap();
    const old = cur(); const title = old.elements.find(e => e.role === 'title')?.html; const bodies = old.elements.filter(e => e.role === 'body').map(e => e.html);
    const n = layoutSlide(r, th()); n.notes = old.notes; n.bg = old.bg;
    n.elements.filter(e => e.role === 'title').forEach(e => { if (title) e.html = title; });
    n.elements.filter(e => e.role === 'body').forEach((e, i) => { if (bodies[i]) e.html = bodies[i]; });
    const others = old.elements.filter(e => !e.role); n.elements.push(...others);
    deck.slides[idx] = n; selId = null; renderAll(); shell.markDirty();
  }
  async function pickTheme() {
    const body = h(`<div class="theme-grid" style="padding:0">${Object.entries(THEMES).map(([k, t]) => `<button class="theme-card" data-k="${k}" style="background:${t.bg};color:${t.title};font-family:${t.font};border-color:${k === deck.theme ? t.accent : 'var(--border)'}"><b style="font-size:14px">Aa</b><span style="width:40%;height:4px;background:${t.accent};border-radius:2px"></span><span>${t.name}</span></button>`).join('')}</div>`);
    const k = await dialog({ title: 'Theme', body, buttons: [{ label: 'Close', value: null }], onOpen: (el, fin) => el.querySelectorAll('[data-k]').forEach(b => b.onclick = () => fin(b.dataset.k)) });
    if (!k) return; snap();
    const old = th(); const nt = THEMES[k]; deck.theme = k; deck.bg = null;
    deck.slides.forEach(s => { s.bg = null; s.elements.forEach(e => {
      if (e.type === 'text') { if (!e.color || e.color === old.title || e.color === old.text) e.color = e.role === 'title' ? nt.title : nt.text; }
      if (e.type === 'shape') { if (e.fill === old.accent) e.fill = nt.accent; if (e.stroke === old.accent) e.stroke = nt.accent; }
    }); });
    renderAll(); shell.markDirty();
  }
  async function slideMenu(i) {
    const r = await sheet(`Slide ${i + 1}`, [{ icon: 'copy', label: 'Duplicate', value: 'dup' }, { icon: 'arrow-left', label: 'Move left', value: 'l' }, { icon: 'arrow-right', label: 'Move right', value: 'r' }, { icon: 'layout-template', label: 'Change layout', value: 'layout' }, { icon: 'eye-off', label: deck.slides[i].hidden ? 'Unhide slide' : 'Hide in slideshow', value: 'hide' }, { icon: 'trash-2', label: 'Delete slide', value: 'del', danger: true }]);
    if (!r) return; snap();
    const s = deck.slides;
    if (r === 'dup') { const c = JSON.parse(JSON.stringify(s[i])); c.id = uid(); c.elements.forEach(e => e.id = uid()); s.splice(i + 1, 0, c); idx = i + 1; }
    else if (r === 'l' && i > 0) { s.splice(i - 1, 0, s.splice(i, 1)[0]); idx = i - 1; }
    else if (r === 'r' && i < s.length - 1) { s.splice(i + 1, 0, s.splice(i, 1)[0]); idx = i + 1; }
    else if (r === 'layout') { idx = i; return changeLayout(); }
    else if (r === 'hide') s[i].hidden = !s[i].hidden;
    else if (r === 'del') { if (s.length === 1) return toast('A presentation needs at least one slide'); s.splice(i, 1); idx = Math.min(i, s.length - 1); }
    selId = null; renderAll(); shell.markDirty();
  }

  /* ---------- pro commands ---------- */
  const edNode = () => editingId && stage.querySelector(`.el[data-id="${editingId}"] .in`);
  const saveEd = () => { const n = edNode(); if (n) { selEl().html = n.innerHTML; shell.markDirty(); refreshThumb(); } };
  function listCmd(cmd) { if (!editingId) { const e = selEl(); if (e && (e.type === 'text' || e.type === 'shape')) { startText(e.id); } else return toast('Select a text box first'); } const n = edNode(); if (n && getSelection().isCollapsed) { const rg = document.createRange(); rg.selectNodeContents(n); const s = getSelection(); s.removeAllRanges(); s.addRange(rg); } document.execCommand(cmd); saveEd(); }
  async function highlight() {
    if (!editingId || getSelection().isCollapsed) return toast('Select some words inside a text box first');
    const rg = getSelection().getRangeAt(0).cloneRange();
    const c = await pickColor('Highlight'); if (!c) return;
    const s = getSelection(); s.removeAllRanges(); s.addRange(rg);
    document.execCommand('styleWithCSS', false, true); document.execCommand('hiliteColor', false, c === 'none' ? 'transparent' : c); saveEd();
  }
  const FONTS = ['Calibri', 'Arial', 'Georgia', 'Verdana', 'Trebuchet MS', 'Times New Roman', 'Courier New', 'Inter Variable', 'Noto Sans Devanagari'];
  async function pickFont() { const e = selEl(); if (!e) return toast('Select a text box first'); const f = await sheet('Font', [{ label: 'Theme font', value: '-' }, ...FONTS.map(f => ({ label: f, value: f }))]); if (!f) return; setProp({ font: f === '-' ? null : f }); }
  async function lineSpacing() { const e = selEl(); if (!e) return toast('Select a text box first'); const v = await sheet('Line spacing', ['1.0', '1.15', '1.5', '2.0', '2.5'].map(x => ({ label: x, value: x }))); if (v) setProp({ lh: +v }); }
  async function vAlign() { const e = selEl(); if (!e) return toast('Select a text box first'); const v = await sheet('Vertical align', [{ icon: 'align-vertical-justify-start', label: 'Top', value: 'top' }, { icon: 'align-vertical-justify-center', label: 'Middle', value: 'middle' }, { icon: 'align-vertical-justify-end', label: 'Bottom', value: 'bottom' }]); if (v) setProp({ valign: v }); }
  async function textEffect() {
    const e = selEl(); if (!e || !(e.type === 'text' || e.type === 'shape')) return toast('Select a text box first');
    const v = await sheet('Text effect', [{ icon: 'circle-off', label: 'None', value: 'none' }, { icon: 'copy', label: 'Shadow', value: 'shadow' }, { icon: 'sun', label: 'Glow', value: 'glow' }, { icon: 'square-dashed', label: 'Outline', value: 'outline' }, { icon: 'layers', label: 'Lift', value: 'lift' }]);
    if (!v) return; if (v === 'none') return setProp({ fx: null });
    let c = e.fxColor; if (v !== 'lift') { c = await pickColor('Effect color', false); if (!c) return; }
    setProp({ fx: v, fxColor: c });
  }
  async function findReplace() {
    commitText();
    const r = await form('Find & replace', [{ key: 'f', label: 'Find', value: '' }, { key: 'r', label: 'Replace with (leave empty to only find)', value: '' }, { key: 'c', label: 'Match case', type: 'checkbox', value: false }], 'Replace all');
    if (!r || !r.f) return;
    const re = new RegExp(r.f.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), r.c ? 'g' : 'gi');
    let n = 0, first = -1;
    const doRep = r.r !== '';
    if (doRep) snap();
    deck.slides.forEach((s, si) => {
      s.elements.forEach(e => {
        if (!e.html) return;
        const box = document.createElement('div'); box.innerHTML = e.html;
        const w = document.createTreeWalker(box, NodeFilter.SHOW_TEXT); let t, hit = false;
        while ((t = w.nextNode())) { const m = t.nodeValue.match(re); if (m) { n += m.length; hit = true; if (doRep) t.nodeValue = t.nodeValue.replace(re, r.r); } }
        if (hit) { if (first < 0) first = si; if (doRep) e.html = box.innerHTML; }
      });
      if (s.notes) { const m = s.notes.match(re); if (m) { n += m.length; if (first < 0) first = si; if (doRep) s.notes = s.notes.replace(re, r.r); } }
    });
    if (!n) return toast(`“${r.f}” not found`);
    if (first >= 0) idx = first; selId = null; renderAll(); if (doRep) shell.markDirty();
    toast(doRep ? `Replaced ${n} match${n > 1 ? 'es' : ''}` : `Found ${n} match${n > 1 ? 'es' : ''}`);
  }

  // Icons: pick a Lucide icon, rasterise it in the accent colour and insert as a picture
  const ICON_SET = ['star', 'heart', 'check', 'circle-check', 'x', 'thumbs-up', 'smile', 'user', 'users', 'house', 'building-2', 'briefcase', 'phone', 'mail', 'map-pin', 'globe', 'calendar', 'clock', 'target', 'trophy', 'award', 'rocket', 'lightbulb', 'zap', 'shield-check', 'lock', 'key', 'settings', 'wrench', 'chart-line', 'chart-pie', 'trending-up', 'trending-down', 'dollar-sign', 'indian-rupee', 'wallet', 'credit-card', 'shopping-cart', 'gift', 'truck', 'package', 'leaf', 'sun', 'cloud', 'droplet', 'flame', 'book-open', 'graduation-cap', 'pencil', 'camera', 'music', 'video', 'wifi', 'smartphone', 'laptop', 'database', 'server', 'cpu', 'flag', 'bell', 'message-circle', 'handshake', 'puzzle', 'arrow-right', 'arrow-up-right', 'circle-plus', 'info', 'circle-alert', 'activity', 'stethoscope', 'car', 'plane', 'coffee', 'utensils'];
  async function addIcon() {
    const body = h(`<div><input class="icon-q" placeholder="Search icons" style="width:100%;margin-bottom:10px"><div class="icon-grid"></div></div>`);
    const grid = body.querySelector('.icon-grid');
    const fill = (q = '') => { grid.innerHTML = ''; ICON_SET.filter(n => n.includes(q.toLowerCase().trim())).forEach(n => { const b = h(`<button class="icon-cell" data-n="${n}" title="${n}">${icon(n)}</button>`); grid.appendChild(b); }); };
    fill();
    const name = await dialog({ title: 'Icons', body, buttons: [{ label: 'Close', value: null }], onOpen: (el, fin) => { el.querySelector('.icon-q').oninput = (e) => fill(e.target.value); grid.onclick = (e) => { const b = e.target.closest('[data-n]'); if (b) fin(b.dataset.n); }; } });
    if (!name) return;
    const svgNode = h(icon(name)); const col = th().accent;
    svgNode.setAttribute('width', 512); svgNode.setAttribute('height', 512); svgNode.setAttribute('stroke', col); svgNode.setAttribute('xmlns', 'http://www.w3.org/2000/svg'); svgNode.removeAttribute('class');
    const url = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgNode.outerHTML);
    const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = url; });
    const cv = document.createElement('canvas'); cv.width = cv.height = 512; cv.getContext('2d').drawImage(img, 0, 0, 512, 512);
    addEl({ id: uid(), type: 'image', src: cv.toDataURL('image/png'), x: 410, y: 200, w: 140, h: 140 });
  }

  // Charts
  const chartCsv = (C) => [['', ...(C.series || []).map(s => s.name)].join(', '), ...(C.labels || []).map((l, i) => [l, ...(C.series || []).map(s => s.values[i] ?? '')].join(', '))].join('\n');
  async function editChart(existing) {
    const C = existing?.chart || { kind: 'column', title: 'Sales', labels: ['Q1', 'Q2', 'Q3', 'Q4'], series: [{ name: '2025', values: [12, 19, 15, 24] }, { name: '2026', values: [16, 22, 20, 30] }] };
    const r = await form(existing ? 'Edit chart' : 'Insert chart', [
      { key: 'kind', label: 'Chart type', type: 'select', value: C.kind, options: [['column', 'Column'], ['bar', 'Bar'], ['line', 'Line'], ['pie', 'Pie'], ['doughnut', 'Doughnut']] },
      { key: 'title', label: 'Title', value: C.title || '' },
      { key: 'data', label: 'Data (first row = series names, first column = labels)', type: 'textarea', value: chartCsv(C) },
    ], existing ? 'Update' : 'Insert');
    if (!r) return;
    const rows = r.data.split('\n').map(l => l.split(/[,\t;]/).map(x => x.trim())).filter(l => l.some(Boolean));
    if (rows.length < 2) return toast('Add at least one row of data');
    const head = rows[0], body = rows.slice(1);
    const nSer = Math.max(1, head.length - 1);
    const series = Array.from({ length: nSer }, (_, j) => ({ name: head[j + 1] || `Series ${j + 1}`, values: body.map(l => parseFloat(String(l[j + 1] || '').replace(/[^\d.-]/g, '')) || 0) }));
    const chart = { kind: r.kind, title: r.title, labels: body.map(l => l[0] || ''), series };
    if (existing) { snap(); existing.chart = chart; renderMain(); refreshThumb(); shell.markDirty(); }
    else addEl({ id: uid(), type: 'chart', x: 160, y: 110, w: 640, h: 380, chart });
  }

  async function footerDialog() {
    const F = deck.footer || {};
    const r = await form('Slide number & footer', [{ key: 'num', label: 'Slide number', type: 'checkbox', value: F.num ?? true }, { key: 'date', label: 'Date', type: 'checkbox', value: !!F.date }, { key: 'text', label: 'Footer text', value: F.text || '' }, { key: 'skipFirst', label: "Don't show on title slide", type: 'checkbox', value: F.skipFirst ?? true }], 'Apply to all');
    if (!r) return; snap(); deck.footer = { num: r.num, date: r.date, text: r.text, skipFirst: r.skipFirst }; renderAll(); shell.markDirty();
  }
  async function bgPicture() {
    const v = await sheet('Picture background', [{ icon: 'image', label: 'This slide', value: 'one' }, { icon: 'images', label: 'All slides', value: 'all' }, { icon: 'trash-2', label: 'Remove picture', value: 'rm', danger: true }]);
    if (!v) return;
    if (v === 'rm') { snap(); cur().bgImg = null; renderAll(); shell.markDirty(); return; }
    const [f] = await pickFiles(ACCEPT.image); if (!f) return;
    const src = await downscale(f, 1920); snap();
    if (v === 'all') deck.slides.forEach(s => s.bgImg = src); else cur().bgImg = src;
    renderAll(); shell.markDirty();
  }

  // Transitions
  function previewTransition(t) {
    const tr = t || cur().tr; if (!tr || tr.type === 'none') return;
    const k = trFrames(tr.type, W * scale, H * scale, scale); if (!k) return;
    stage.animate(k.inK, { duration: (tr.dur || .7) * 1000, easing: 'cubic-bezier(.22,1,.36,1)' });
  }
  function setTransition(type) {
    snap();
    if (type === 'none') delete cur().tr; else cur().tr = { dur: .7, ...cur().tr, type };
    renderThumbs(); shell.markDirty(); previewTransition();
    toast(type === 'none' ? 'Transition removed' : `${TRANSITIONS.find(t => t[0] === type)[1]} transition`);
  }
  async function trSpeed() {
    if (!cur().tr) return toast('Pick a transition first');
    const v = await sheet('Transition speed', [{ label: 'Fast (0.4 s)', value: '0.4' }, { label: 'Medium (0.7 s)', value: '0.7' }, { label: 'Slow (1.2 s)', value: '1.2' }]);
    if (!v) return; snap(); cur().tr.dur = +v; shell.markDirty(); previewTransition();
  }
  async function trAdvance() {
    const v = await sheet('Advance slide', [{ label: 'On tap', value: '0' }, ...[3, 5, 10, 20, 30].map(n => ({ label: `After ${n} seconds`, value: String(n) }))]);
    if (v == null) return; snap(); cur().tr = { type: 'none', dur: .7, ...cur().tr, adv: +v || 0 }; if (!cur().tr.adv) delete cur().tr.adv; renderThumbs(); shell.markDirty();
    toast(+v ? `Advances after ${v} s in slideshow` : 'Advances on tap');
  }

  // Animations
  const animated = () => cur().elements.filter(e => e.anim && e.anim.type !== 'none').sort((a, b) => a.anim.n - b.anim.n);
  function renumber() { animated().forEach((e, i) => e.anim.n = i + 1); }
  function setAnim(type) {
    const e = selEl(); if (!e) return toast('Select an item on the slide first');
    snap();
    if (type === 'none') delete e.anim; else e.anim = { type, n: e.anim?.n || (animated().length + 1) };
    renumber(); renderMain(); shell.markDirty();
    if (type !== 'none') { const node = stage.querySelector(`.el[data-id="${e.id}"]`); const a = animFrames(type, e.rot); if (node && a) node.animate(...a); }
  }
  async function animOrderMenu() {
    const list = animated(); if (!list.length) return toast('No animations on this slide yet');
    const label = (e) => (e.type === 'text' ? (e.html || '').replace(/<[^>]+>/g, ' ').trim().slice(0, 28) || 'Text' : e.type[0].toUpperCase() + e.type.slice(1)) + ` · ${ANIMS.find(a => a[0] === e.anim.type)?.[1] || ''}`;
    const id = await sheet('Animation order', list.map((e, i) => ({ icon: 'hash', label: `${i + 1}. ${label(e)}`, value: e.id }))); if (!id) return;
    const act = await sheet('Move', [{ icon: 'arrow-up', label: 'Earlier', value: 'up' }, { icon: 'arrow-down', label: 'Later', value: 'down' }, { icon: 'trash-2', label: 'Remove animation', value: 'rm', danger: true }]); if (!act) return;
    snap(); const l = animated(); const i = l.findIndex(e => e.id === id);
    if (act === 'rm') delete l[i].anim; else { const j = act === 'up' ? i - 1 : i + 1; if (j >= 0 && j < l.length) [l[i], l[j]] = [l[j], l[i]]; l.forEach((e, k) => e.anim.n = k + 1); }
    renumber(); renderMain(); shell.markDirty();
  }

  // Arrange helpers
  async function alignMenu() {
    const e = selEl(); if (!e) return toast('Select an item first');
    const v = await sheet('Align to slide', [{ icon: 'align-start-vertical', label: 'Left', value: 'l' }, { icon: 'align-center-vertical', label: 'Center', value: 'c' }, { icon: 'align-end-vertical', label: 'Right', value: 'r' }, { icon: 'align-start-horizontal', label: 'Top', value: 't' }, { icon: 'align-center-horizontal', label: 'Middle', value: 'm' }, { icon: 'align-end-horizontal', label: 'Bottom', value: 'b' }, { icon: 'maximize', label: 'Center on slide', value: 'cm' }]);
    if (!v) return; const p = {}; const M = 40;
    if (v === 'l') p.x = M; if (v === 'c' || v === 'cm') p.x = (W - e.w) / 2; if (v === 'r') p.x = W - e.w - M;
    if (v === 't') p.y = M; if (v === 'm' || v === 'cm') p.y = (H - e.h) / 2; if (v === 'b') p.y = H - e.h - M;
    setProp(p);
  }
  async function pictureStyle() {
    const e = selEl(); if (!e || e.type !== 'image') return toast('Select a picture first');
    const v = await sheet('Picture style', [{ icon: 'square', label: 'Square corners', value: 'r0' }, { icon: 'squircle', label: 'Rounded', value: 'r8' }, { icon: 'circle', label: 'Circle', value: 'r50' }, { icon: 'frame', label: 'Border', value: 'b' }, { icon: 'circle-off', label: 'No border', value: 'nb' }, { icon: 'copy', label: e.shadow ? 'Remove shadow' : 'Shadow', value: 'sh' }]);
    if (!v) return;
    if (v === 'r0') setProp({ radius: 0 }); else if (v === 'r8') setProp({ radius: 8 }); else if (v === 'r50') { const s = Math.min(e.w, e.h); setProp({ radius: 50, w: s, h: s }); }
    else if (v === 'b') { const c = await pickColor('Border color', false); if (c) setProp({ border: 6, borderColor: c }); }
    else if (v === 'nb') setProp({ border: 0 }); else if (v === 'sh') setProp({ shadow: !e.shadow });
  }
  async function sizeDialog() {
    const e = selEl(); if (!e) return toast('Select an item first');
    const r = await form('Size & position', [{ key: 'w', label: 'Width', type: 'number', value: Math.round(e.w) }, { key: 'h', label: 'Height', type: 'number', value: Math.round(e.h) }, { key: 'x', label: 'Left', type: 'number', value: Math.round(e.x) }, { key: 'y', label: 'Top', type: 'number', value: Math.round(e.y) }, { key: 'rot', label: 'Rotation (°)', type: 'number', value: e.rot || 0 }], 'Apply');
    if (!r) return; setProp({ w: Math.max(10, +r.w || e.w), h: Math.max(4, +r.h || e.h), x: +r.x || 0, y: +r.y || 0, rot: ((+r.rot || 0) % 360 + 360) % 360 });
  }

  // Slide sorter
  async function slideSorter() {
    commitText();
    const body = h('<div class="sorter-grid"></div>');
    const draw = () => {
      body.innerHTML = '';
      deck.slides.forEach((s, i) => {
        const c = h(`<div class="sorter-cell ${i === idx ? 'on' : ''} ${s.hidden ? 'hid' : ''}" data-i="${i}"><div class="sorter-th"><div class="stage" style="transform:scale(${132 / W})"></div></div><span>${i + 1}${s.tr ? ' ' + icon('sparkles') : ''}</span><div class="sorter-mv"><button data-mv="-1">${icon('chevron-left')}</button><button data-mv="1">${icon('chevron-right')}</button></div></div>`);
        renderStage(c.querySelector('.stage'), s, deck); body.appendChild(c);
      });
    };
    draw();
    const r = await dialog({ title: 'Slide sorter', body, buttons: [{ label: 'Done', value: null }], onOpen: (el, fin) => { body.onclick = (e) => {
      const cell = e.target.closest('[data-i]'); if (!cell) return; const i = +cell.dataset.i; const mv = e.target.closest('[data-mv]');
      if (mv) { const j = i + +mv.dataset.mv; if (j < 0 || j >= deck.slides.length) return; snap(); const s = deck.slides; s.splice(j, 0, s.splice(i, 1)[0]); if (idx === i) idx = j; else if (idx === j) idx = i; shell.markDirty(); draw(); return; }
      fin(i);
    }; } });
    if (r != null) { idx = r; selId = null; }
    renderAll();
  }
  async function aiPpt() {
    const { askAi, showAiResult } = await import('../core/ai.js');
    const mode = await sheet('AI Presentation Assistant', [
      { icon: 'notebook-pen', label: 'Write speaker notes for this slide', value: 'notes' },
      { icon: 'layout-list', label: 'Generate presentation outline…', value: 'outline' },
    ]);
    if (!mode) return;
    try {
      if (mode === 'notes') {
        const sl = cur();
        const slideText = (sl.elements || []).map(e => (e.html || '').replace(/<[^>]+>/g, ' ')).join(' ').replace(/\s+/g, ' ').trim();
        const r = await withLoading('Writing speaker notes…', () => askAi(`Write concise, natural speaker notes (4-6 sentences) for a slide with this content:\n${slideText || '(Title slide)'}`));
        await showAiResult('AI Speaker Notes', r.text, (t) => { snap(); sl.notes = t; shell.markDirty(); toggleNotes(true); toast('Speaker notes added'); });
      } else {
        const topic = await prompt('Presentation topic', '', { placeholder: 'e.g. Monthly ITMS Performance Review' });
        if (!topic || !topic.trim()) return;
        const r = await withLoading('Creating slide outline…', () => askAi(`Create a crisp 6-slide presentation outline (title + 3 bullet points per slide) on: ${topic.trim()}`));
        await showAiResult('AI Slide Outline', r.text);
      }
    } catch (e) { toast('AI PPT error: ' + e.message); }
  }
  async function exportNotes() {
    commitText();
    const out = deck.slides.map((sl, i) => `=== Slide ${i + 1} ===\n${(sl.notes || '').trim() || '(No speaker notes)'}`).join('\n\n');
    await shell.exportFile(new Blob([out], { type: 'text/plain;charset=utf-8' }), `${baseName(ctx.name)} notes.txt`);
  }
  async function exportAllImages() {
    commitText();
    const blob = await withLoading('Rendering slides…', async () => {
      const zip = new JSZip(); let n = 0;
      for (const s of deck.slides) { n++; const c = await renderSlideCanvas(s, 2); zip.file(`Slide ${n}.png`, await new Promise(r => c.toBlob(r, 'image/png'))); }
      return zip.generateAsync({ type: 'blob' });
    });
    await shell.exportFile(blob, `${baseName(ctx.name)} slides.zip`);
  }

  /* ---------- present ---------- */
  function present(start = 0) {
    commitText();
    const shown = deck.slides.filter(s => !s.hidden); if (!shown.length) return;
    let i = Math.max(0, shown.indexOf(deck.slides[start]));
    const ov = h(`<div class="present"><div class="pstage-box"></div><canvas class="pink"></canvas><div class="laser" hidden></div><div class="pblack" hidden></div><div class="pgrid" hidden></div>
      <div class="pbar"><button data-p="prev">${icon('chevron-left')}</button><span class="pcount"></span><button data-p="next">${icon('chevron-right')}</button><i></i>
      <button data-p="pen" title="Pen">${icon('pen-line')}</button><button data-p="laser" title="Laser">${icon('crosshair')}</button><button data-p="grid" title="All slides">${icon('layout-grid')}</button><button data-p="black" title="Black screen">${icon('moon')}</button><span class="ptime">0:00</span><button data-p="close">${icon('x')}</button></div></div>`);
    document.body.appendChild(ov);
    ov.requestFullscreen?.().catch(() => {});
    const box = ov.querySelector('.pstage-box'), pen = ov.querySelector('.pink'), laser = ov.querySelector('.laser'), black = ov.querySelector('.pblack'), grid = ov.querySelector('.pgrid');
    let sc = 1, tool = null, steps = [], stepI = 0, advT = null, cur$ = null, busy = false;
    const mkStage = () => { const hd = h('<div class="stage-holder"><div class="stage"></div></div>'); box.appendChild(hd); return hd; };
    const sizeHd = (hd) => { hd.style.width = W * sc + 'px'; hd.style.height = H * sc + 'px'; hd.firstChild.style.transform = `scale(${sc})`; };
    const fitP = () => { sc = Math.min(innerWidth / W, innerHeight / H); box.querySelectorAll('.stage-holder').forEach(sizeHd); pen.width = innerWidth; pen.height = innerHeight; };
    const updCount = () => { ov.querySelector('.pcount').textContent = `${i + 1} / ${shown.length}`; };
    const prepSteps = (hd, all) => {
      const sl = shown[i];
      steps = sl.elements.filter(e => e.anim && e.anim.type !== 'none').sort((a, b) => a.anim.n - b.anim.n);
      stepI = all ? steps.length : 0;
      if (!all) steps.forEach(e => { const n = hd.querySelector(`.el[data-id="${e.id}"]`); if (n) n.style.visibility = 'hidden'; });
    };
    const schedule = () => { clearTimeout(advT); const a = shown[i].tr?.adv; if (a && stepI >= steps.length) advT = setTimeout(() => go(1), a * 1000); };
    const show = (dir, all = false) => {
      const tr = dir > 0 ? shown[i].tr : (shown[i + 1]?.tr || shown[i].tr);
      const hd = mkStage(); sizeHd(hd); renderStage(hd.firstChild, shown[i], deck); prepSteps(hd, all);
      const old = cur$; cur$ = hd; updCount(); pen.getContext('2d').clearRect(0, 0, pen.width, pen.height);
      const k = old && tr && tr.type !== 'none' ? trFrames(tr.type, W * sc, H * sc, sc, dir) : null;
      if (!k) { old?.remove(); schedule(); return; }
      busy = true; const dur = (tr.dur || .7) * 1000, ease = 'cubic-bezier(.22,1,.36,1)';
      if (k.outK) old.firstChild.animate(k.outK, { duration: dur, easing: ease, fill: 'forwards' });
      const an = hd.firstChild.animate(k.inK, { duration: dur, easing: ease });
      an.onfinish = an.oncancel = () => { old.remove(); busy = false; schedule(); };
    };
    const reveal = () => {
      const e = steps[stepI++]; const n = cur$.querySelector(`.el[data-id="${e.id}"]`);
      if (n) { n.style.visibility = ''; const a = animFrames(e.anim.type, e.rot); if (a) n.animate(...a); }
      schedule();
    };
    const go = (d) => {
      if (busy) return; clearTimeout(advT);
      if (d > 0 && stepI < steps.length) return reveal();
      const n = i + d; if (n < 0) return; if (n >= shown.length) return close();
      i = n; show(d, d < 0);
    };
    const jump = (n) => { clearTimeout(advT); i = n; grid.hidden = true; show(1); };
    const t0 = Date.now(); const tick = setInterval(() => { const s = Math.floor((Date.now() - t0) / 1000); ov.querySelector('.ptime').textContent = `${Math.floor(s / 60)}:${String(s % 60).padStart(2, '0')}`; }, 1000);
    const setTool = (t) => { tool = tool === t ? null : t; ov.querySelectorAll('[data-p=pen],[data-p=laser]').forEach(b => b.classList.toggle('on', b.dataset.p === tool)); pen.style.pointerEvents = tool ? 'auto' : 'none'; laser.hidden = true; ov.classList.toggle('tooling', !!tool); };
    const openGrid = () => {
      grid.innerHTML = ''; shown.forEach((s, k) => { const c = h(`<button class="pg-cell ${k === i ? 'on' : ''}"><div class="stage" style="transform:scale(${150 / W})"></div><span>${k + 1}</span></button>`); renderStage(c.querySelector('.stage'), s, deck); c.onclick = (e) => { e.stopPropagation(); jump(k); }; grid.appendChild(c); });
      grid.hidden = false;
    };
    const close = () => { clearTimeout(advT); clearInterval(tick); document.exitFullscreen?.().catch(() => {}); ov.remove(); removeEventListener('resize', fitP); removeEventListener('keydown', key); overlayEntry && overlayEntry(); };
    const key = (e) => {
      if (inTextField(e) || isComposing(e)) return;
      if (!black.hidden && e.key !== 'Escape') { black.hidden = true; return; }
      if (['ArrowRight', ' ', 'PageDown', 'Enter', 'ArrowDown'].includes(e.key)) go(1);
      else if (['ArrowLeft', 'PageUp', 'Backspace', 'ArrowUp'].includes(e.key)) go(-1);
      else if (e.key === 'b' || e.key === 'B' || e.key === '.') black.hidden = false;
      else if (e.key === 'Home') jump(0); else if (e.key === 'End') jump(shown.length - 1);
      else if (e.key === 'Escape') { if (!grid.hidden) grid.hidden = true; else close(); }
    };
    ov.querySelector('.pbar').onclick = (e) => {
      e.stopPropagation(); const b = e.target.closest('[data-p]'); if (!b) return; const p = b.dataset.p;
      if (p === 'prev') go(-1); else if (p === 'next') go(1); else if (p === 'close') close();
      else if (p === 'pen' || p === 'laser') setTool(p); else if (p === 'black') black.hidden = false; else if (p === 'grid') grid.hidden ? openGrid() : (grid.hidden = true);
    };
    ov.querySelector('.pbar').addEventListener('pointerdown', e => e.stopPropagation());
    ov.querySelector('.pbar').addEventListener('pointerup', e => e.stopPropagation());
    black.addEventListener('pointerup', (e) => { e.stopPropagation(); black.hidden = true; });
    grid.addEventListener('pointerup', (e) => e.stopPropagation());
    // pen & laser
    const ctx2 = pen.getContext('2d'); let drawing = false;
    pen.addEventListener('pointerdown', (e) => { if (tool === 'pen') { drawing = true; ctx2.strokeStyle = '#FF2D55'; ctx2.lineWidth = 4; ctx2.lineCap = ctx2.lineJoin = 'round'; ctx2.beginPath(); ctx2.moveTo(e.clientX, e.clientY); } else if (tool === 'laser') { laser.hidden = false; laser.style.left = e.clientX + 'px'; laser.style.top = e.clientY + 'px'; } e.stopPropagation(); });
    pen.addEventListener('pointermove', (e) => { if (tool === 'pen' && drawing) { ctx2.lineTo(e.clientX, e.clientY); ctx2.stroke(); } else if (tool === 'laser') { laser.hidden = false; laser.style.left = e.clientX + 'px'; laser.style.top = e.clientY + 'px'; } });
    pen.addEventListener('pointerup', (e) => { drawing = false; if (tool === 'laser') laser.hidden = true; e.stopPropagation(); });
    // tap / swipe
    let sx = null;
    ov.addEventListener('pointerdown', e => { sx = e.clientX; });
    ov.addEventListener('pointerup', e => { if (tool || sx == null || !grid.hidden) return; const dx = e.clientX - sx; sx = null; if (Math.abs(dx) > 40) go(dx < 0 ? 1 : -1); else go(e.clientX < innerWidth / 3 ? -1 : 1); });
    addEventListener('resize', fitP); addEventListener('keydown', key);
    let overlayEntry = null;
    import('../core/ui.js').then(m => { const entry = { el: ov, close }; m.overlayStack.push(entry); overlayEntry = () => { const k = m.overlayStack.indexOf(entry); if (k >= 0) m.overlayStack.splice(k, 1); }; });
    fitP(); show(1);
  }

  /* ---------- export ---------- */
  async function renderSlideCanvas(slide, s = 2) {
    const host = h('<div style="position:fixed;left:-20000px;top:0;width:960px;height:540px"><div class="stage" style="transform:none"></div></div>');
    document.body.appendChild(host);
    renderStage(host.firstChild, slide, deck);
    await Promise.all([...host.querySelectorAll('img')].map(i => i.complete ? 0 : new Promise(r => { i.onload = i.onerror = r; })));
    const c = await html2canvas(host.firstChild, { scale: s, width: W, height: H, backgroundColor: null, logging: false });
    host.remove(); return c;
  }
  async function exportPdf() {
    commitText();
    const blob = await withLoading('Creating PDF…', async () => { const cs = []; for (const s of deck.slides) if (!s.hidden) cs.push(await renderSlideCanvas(s)); return canvasesToPdf(cs, W, H); });
    await shell.exportFile(blob, baseName(ctx.name) + '.pdf');
  }
  async function exportImage() {
    commitText();
    const c = await withLoading('Rendering…', () => renderSlideCanvas(cur(), 2));
    const blob = await new Promise(r => c.toBlob(r, 'image/png'));
    await shell.exportFile(blob, `${baseName(ctx.name)} slide ${idx + 1}.png`);
  }
  function htmlToRuns(html, base) {
    const root = document.createElement('div'); root.innerHTML = html; const out = [];
    const walk = (node, st, para) => {
      for (const n of node.childNodes) {
        if (n.nodeType === 3) { if (n.data) out.push({ text: n.data, options: { ...st, ...para } }); continue; }
        if (n.nodeType !== 1) continue;
        const t = n.nodeName; const s2 = { ...st };
        if (t === 'B' || t === 'STRONG') s2.bold = true; if (t === 'I' || t === 'EM') s2.italic = true; if (t === 'U') s2.underline = { style: 'sng' };
        if (n.style?.color) s2.color = rgbHex(n.style.color); if (n.style?.fontWeight === 'bold' || +n.style?.fontWeight >= 600) s2.bold = true;
        if (t === 'BR') { out.push({ text: '', options: { breakLine: true } }); continue; }
        if (t === 'TABLE') { n.querySelectorAll('tr').forEach(tr => { out.push({ text: [...tr.children].map(c => c.textContent.trim()).join('   |   '), options: { ...s2, breakLine: true } }); }); continue; }
        if (t === 'LI') { const startLen = out.length; walk(n, s2, { bullet: true }); if (out.length > startLen) out[out.length - 1].options.breakLine = true; else out.push({ text: '', options: { bullet: true, breakLine: true } }); continue; }
        if (t === 'DIV' || t === 'P') { const startLen = out.length; walk(n, s2, para); if (out.length > startLen) out[out.length - 1].options.breakLine = true; else out.push({ text: '', options: { breakLine: true } }); continue; }
        walk(n, s2, para);
      }
    };
    walk(root, base, {});
    if (out.length && out[out.length - 1].options.breakLine) delete out[out.length - 1].options.breakLine;
    return out.length ? out : [{ text: '', options: base }];
  }
  const rgbHex = (c) => { if (!c) return undefined; if (c[0] === '#') return c.slice(1, 7).toUpperCase(); const m = /(\d+),\s*(\d+),\s*(\d+)/.exec(c); return m ? [m[1], m[2], m[3]].map(v => (+v).toString(16).padStart(2, '0')).join('').toUpperCase() : undefined; };
  async function buildPptx() {
    commitText();
    const p = new PptxGenJS(); p.layout = 'LAYOUT_16x9'; p.title = baseName(ctx.name); p.author = 'OfficeMate';
    const IN = (px) => px / 96; const PT = (px) => Math.round(px * 0.75 * 10) / 10;
    const t = th();
    const SH = (k) => p.ShapeType[k] || p.ShapeType.rect;
    const SHADOW = { type: 'outer', blur: 6, offset: 4, angle: 50, color: '000000', opacity: 0.35 };
    const F = deck.footer;
    deck.slides.forEach((s, si) => {
      const sl = p.addSlide();
      sl.background = s.bgImg ? { data: s.bgImg } : { color: rgbHex(s.bg || deck.bg || t.bg) };
      if (s.hidden) sl.hidden = true;
      for (const e of s.elements) {
        const pos = { x: IN(e.x), y: IN(e.y), w: IN(e.w), h: IN(Math.max(e.h, 1)), rotate: e.rot || 0, objectName: 'om:' + e.id };
        if (e.type === 'image') { sl.addImage({ data: e.src, ...pos, transparency: e.opacity != null ? Math.round((1 - e.opacity) * 100) : undefined, rounding: (e.radius || 0) >= 50 || undefined, shadow: e.shadow ? SHADOW : undefined }); continue; }
        if (e.type === 'chart') {
          const C = e.chart || {}; const pie = C.kind === 'pie' || C.kind === 'doughnut';
          const data = (pie ? (C.series || []).slice(0, 1) : (C.series || [])).map(sr => ({ name: sr.name || 'Series', labels: C.labels || [], values: (sr.values || []).map(v => +v || 0) }));
          const type = { pie: p.ChartType.pie, doughnut: p.ChartType.doughnut, line: p.ChartType.line }[C.kind] || p.ChartType.bar;
          const tc = rgbHex(e.color || t.text);
          if (data.length) sl.addChart(type, data, { x: pos.x, y: pos.y, w: pos.w, h: pos.h, barDir: C.kind === 'bar' ? 'bar' : 'col', chartColors: chartColors(t).map(rgbHex), showLegend: data.length > 1 || pie, legendPos: 'b', legendColor: tc, showTitle: !!C.title, title: C.title || undefined, titleColor: tc, catAxisLabelColor: tc, valAxisLabelColor: tc, showPercent: pie, showValue: false, holeSize: 55, dataLabelColor: 'FFFFFF', lineSize: 3, lineDataSymbolSize: 8 });
          continue;
        }
        if (e.role === 'imgph') continue;
        const tx = { fontFace: e.font || t.font, fontSize: PT(e.fontSize || 24), color: rgbHex(e.color || (e.role === 'title' ? t.title : t.text)), bold: !!e.bold, italic: !!e.italic, underline: e.underline ? { style: 'sng' } : undefined,
          ...(e.fx === 'shadow' || e.fx === 'lift' ? { shadow: SHADOW } : e.fx === 'glow' ? { glow: { size: 8, opacity: 0.6, color: rgbHex(e.fxColor || t.accent) } } : e.fx === 'outline' ? { outline: { size: 1.25, color: rgbHex(e.fxColor || t.accent) } } : {}) };
        const box = { ...pos, align: e.align || 'left', valign: e.valign === 'middle' ? 'middle' : e.valign === 'bottom' ? 'bottom' : 'top', margin: [4, 8, 4, 8], ...(e.lh ? { lineSpacingMultiple: e.lh } : {}) };
        if (e.type === 'shape') {
          const opt = { ...box, fill: e.fill ? { color: rgbHex(e.fill), transparency: e.opacity != null ? Math.round((1 - e.opacity) * 100) : 0 } : { type: 'none' }, line: e.stroke ? { color: rgbHex(e.stroke), width: e.strokeW || 1 } : { type: 'none' }, shadow: e.shadow ? SHADOW : undefined };
          if (e.shape === 'line') { sl.addShape(SH('line'), { x: pos.x, y: pos.y + pos.h / 2, w: pos.w, h: 0, rotate: pos.rotate, objectName: pos.objectName, line: { color: rgbHex(e.stroke || e.fill || '333333'), width: e.strokeW || 3 } }); continue; }
          if (e.html) sl.addText(htmlToRuns(e.html, tx), { ...opt, shape: SH(e.shape) });
          else sl.addShape(SH(e.shape), opt);
          continue;
        }
        if (!e.html) continue;
        sl.addText(htmlToRuns(e.html, tx), { ...box, fit: 'shrink' });
      }
      if (F && (F.num || F.text || F.date) && !(F.skipFirst && si === 0)) {
        const fo = { y: IN(H - 34), h: IN(26), fontSize: 10.5, color: rgbHex(t.text), fontFace: t.font, objectName: 'om:foot' };
        if (F.date) sl.addText(new Date().toLocaleDateString(), { ...fo, x: IN(30), w: IN(220) });
        if (F.text) sl.addText(F.text, { ...fo, x: IN(260), w: IN(440), align: 'center' });
        if (F.num) sl.addText(String(si + 1), { ...fo, x: IN(W - 130), w: IN(100), align: 'right' });
      }
      if (s.notes) sl.addNotes(s.notes);
    });
    const raw = await p.write({ outputType: 'blob' });
    // Transitions (real PowerPoint ones) + OfficeMate extras so the file reopens with animations, charts and effects.
    const zip = await JSZip.loadAsync(raw);
    const TR = { fade: '<p:fade/>', push: '<p:push dir="l"/>', cover: '<p:cover dir="l"/>', wipe: '<p:wipe dir="r"/>', split: '<p:split orient="vert" dir="out"/>', zoom: '<p:zoom/>' };
    for (let k = 0; k < deck.slides.length; k++) {
      const tr = deck.slides[k].tr; if (!tr || (!TR[tr.type] && !tr.adv)) continue;
      const path = `ppt/slides/slide${k + 1}.xml`; const f = zip.file(path); if (!f) continue;
      let x = await f.async('text'); if (x.includes('<p:transition')) continue;
      const spd = (tr.dur || .7) <= .5 ? 'fast' : (tr.dur || .7) >= 1 ? 'slow' : 'med';
      const node = `<p:transition spd="${spd}"${tr.adv ? ` advTm="${Math.round(tr.adv * 1000)}"` : ''}>${TR[tr.type] || ''}</p:transition>`;
      x = x.includes('</p:clrMapOvr>') ? x.replace('</p:clrMapOvr>', '</p:clrMapOvr>' + node) : x.replace('</p:sld>', node + '</p:sld>');
      zip.file(path, x);
    }
    const EXTRA = ['fx', 'fxColor', 'lh', 'radius', 'border', 'borderColor', 'shadow', 'locked', 'font'];
    const meta = { v: 2, theme: deck.theme, footer: F || null, slides: deck.slides.map(s => {
      const o = {}; if (s.tr) o.tr = s.tr;
      const an = s.elements.filter(e => e.anim && e.anim.type !== 'none'); if (an.length) o.anim = Object.fromEntries(an.map(e => [e.id, e.anim]));
      const ch = s.elements.map((e, z) => e.type === 'chart' ? { ...e, z } : null).filter(Boolean); if (ch.length) o.charts = ch;
      const xs = s.elements.filter(e => EXTRA.some(k => e[k] != null && e[k] !== false)); if (xs.length) o.x = Object.fromEntries(xs.map(e => [e.id, Object.fromEntries(EXTRA.filter(k => e[k] != null).map(k => [k, e[k]]))]));
      return o; }) };
    const xmlEsc = (v) => v.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const coreF = zip.file('docProps/core.xml');
    if (coreF) {
      let core = await coreF.async('text'); const kw = `<cp:keywords>${xmlEsc('om-deck:' + JSON.stringify(meta))}</cp:keywords>`;
      core = /<cp:keywords>[\s\S]*?<\/cp:keywords>|<cp:keywords\/>/.test(core) ? core.replace(/<cp:keywords>[\s\S]*?<\/cp:keywords>|<cp:keywords\/>/, kw) : core.replace('</cp:coreProperties>', kw + '</cp:coreProperties>');
      zip.file('docProps/core.xml', core);
    }
    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', compression: 'DEFLATE' });
  }

  // keyboard
  const onKey = (e) => {
    if (!container.isConnected || editingId || document.querySelector('.scrim,.present') || inTextField(e) || isComposing(e)) return;
    if ((e.key === 'Delete' || e.key === 'Backspace') && selId) { e.preventDefault(); delEl(); }
    else if (e.key === 'F5') { e.preventDefault(); present(0); }
    else if ((e.ctrlKey || e.metaKey) && e.key === 'd' && selId) { e.preventDefault(); dupEl(); }
    else if (selId && e.key.startsWith('Arrow')) { e.preventDefault(); const el = selEl(); const d = e.shiftKey ? 10 : 2; if (e.key === 'ArrowLeft') el.x -= d; if (e.key === 'ArrowRight') el.x += d; if (e.key === 'ArrowUp') el.y -= d; if (e.key === 'ArrowDown') el.y += d; renderMain(); shell.markDirty(); }
  };
  document.addEventListener('keydown', onKey);

  renderAll(); requestAnimationFrame(fit);
  if (opts.file && extOf(opts.file.name) === 'pptx') { shell.setDirty(false); if (!opts.id) ctx.persist(opts.file, 'pptx'); } else shell.setDirty(true);
  return {
    save: (silent) => { commitText(); return shell.save(silent); }, isDirty: shell.isDirty,
    onBack: () => { if (editingId) { commitText(); return true; } if (selId) { selId = null; renderMain(); return true; } return false; },
    destroy() { shell.destroy(); ro.disconnect(); document.removeEventListener('keydown', onKey); },
  };
}

/** Headless PPTX → PDF (used by the Office-to-PDF tool). */
export async function pptxToPdf(file) {
  const deck = await importPptx(file);
  const canvases = [];
  for (const s of deck.slides) {
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-20000px;top:0;width:960px;height:540px';
    host.innerHTML = '<div class="stage" style="transform:none"></div>';
    document.body.appendChild(host);
    renderStage(host.firstChild, s, deck);
    await Promise.all([...host.querySelectorAll('img')].map(i => i.complete ? 0 : new Promise(r => { i.onload = i.onerror = r; })));
    canvases.push(await html2canvas(host.firstChild, { scale: 2, width: W, height: H, logging: false }));
    host.remove();
  }
  return canvasesToPdf(canvases, W, H);
}
