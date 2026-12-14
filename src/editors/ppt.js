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
const SHAPES = [['rect', 'Rectangle', 'square'], ['roundRect', 'Rounded', 'square'], ['ellipse', 'Oval', 'circle'], ['triangle', 'Triangle', 'triangle'], ['rightArrow', 'Arrow', 'arrow-right'], ['line', 'Line', 'minus'], ['star5', 'Star', 'star'], ['diamond', 'Diamond', 'diamond']];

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
    const tree = doc.getElementsByTagName('p:spTree')[0];
    const walk = async (parent) => {
      for (const node of parent.children) {
        const tag = node.tagName;
        if (tag === 'p:grpSp') { await walk(node); continue; }
        if (tag !== 'p:sp' && tag !== 'p:pic' && tag !== 'p:cxnSp') continue;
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
          if (t) { const mp = 'ppt/' + t.replace(/^\.\.\//, ''); const f = zip.file(mp); if (f) { const ext2 = extOf(mp); const mime = ext2 === 'png' ? 'image/png' : ext2 === 'gif' ? 'image/gif' : ext2 === 'svg' ? 'image/svg+xml' : 'image/jpeg'; if (!/emf|wmf|tif/.test(ext2)) slide.elements.push({ id: uid(), type: 'image', ...box, rot, src: `data:${mime};base64,${await f.async('base64')}` }); } }
          continue;
        }
        const spPr = node.getElementsByTagName('p:spPr')[0];
        const geom = spPr?.getElementsByTagName('a:prstGeom')[0]?.getAttribute('prst') || 'rect';
        const solid = spPr && direct(spPr, 'a:solidFill'); const fill = solid ? colorOf(solid) : null;
        const ln = spPr?.getElementsByTagName('a:ln')[0]; const stroke = ln && !ln.getElementsByTagName('a:noFill')[0] ? colorOf(ln) : null;
        const txBody = node.getElementsByTagName('p:txBody')[0];
        const paras = txBody ? [...txBody.getElementsByTagName('a:p')] : [];
        const hasText = paras.some(p => p.textContent.trim());
        if (fill || stroke || tag === 'p:cxnSp') {
          const shape = { ellipse: 'ellipse', roundRect: 'roundRect', triangle: 'triangle', rightArrow: 'rightArrow', diamond: 'diamond', star5: 'star5', line: 'line', straightConnector1: 'line' }[geom] || 'rect';
          slide.elements.push({ id: uid(), type: 'shape', shape, ...box, rot, fill, stroke, strokeW: stroke ? 2 : 0 });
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
          slide.elements.push(textEl({ ...box, rot, html, fontSize: fs || (isTitleType ? 58 : /subTitle/.test(phType) ? 32 : 24), color: color || (isTitleType ? '#111111' : '#333333'), bold: false, align, valign: anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top', role: /title/i.test(phType) ? 'title' : 'body' }));
        }
      }
    };
    if (tree) await walk(tree);
    const notesT = Object.values(srels).find(t => /notesSlide/.test(t));
    if (notesT) { const nd = await xml('ppt/notesSlides/' + notesT.split('/').pop()); if (nd) { const sps = [...nd.getElementsByTagName('p:sp')].filter(sp => sp.getElementsByTagName('p:ph')[0]?.getAttribute('type') === 'body'); slide.notes = sps.map(sp => [...sp.getElementsByTagName('a:p')].map(p => p.textContent).join('\n')).join('\n').trim(); } }
    slides.push(slide);
  }
  return { theme: 'office', bg: '#FFFFFF', slides: slides.length ? slides : [layoutSlide('title', THEMES.office)] };
}

/* ---------- Render ---------- */
function renderStage(stage, slide, deck, { editable = false, selected = null } = {}) {
  const th = THEMES[deck.theme] || THEMES.office;
  stage.style.background = slide.bg || deck.bg || th.bg;
  stage.style.fontFamily = `${th.font}, Carlito, Arial, sans-serif`;
  stage.innerHTML = '';
  for (const el of slide.elements) {
    const d = document.createElement('div');
    d.className = 'el' + (selected === el.id ? ' selected' : '');
    d.dataset.id = el.id;
    d.style.cssText = `left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;${el.rot ? `transform:rotate(${el.rot}deg);` : ''}${el.opacity != null ? `opacity:${el.opacity};` : ''}`;
    if (el.type === 'shape') d.innerHTML = shapeSvg(el);
    else if (el.type === 'image') d.innerHTML = `<img src="${el.src}" draggable="false" style="object-fit:${el.fit || 'contain'}">`;
    if (el.type === 'text' || (el.type === 'shape' && typeof el.html === 'string')) {
      const t = document.createElement('div'); t.className = 'txt';
      t.style.cssText = `font-size:${el.fontSize}px;color:${el.color || th.text};text-align:${el.align || 'left'};${el.bold ? 'font-weight:700;' : ''}${el.italic ? 'font-style:italic;' : ''}${el.underline ? 'text-decoration:underline;' : ''}display:flex;flex-direction:column;justify-content:${{ top: 'flex-start', middle: 'center', bottom: 'flex-end' }[el.valign || 'top']};${el.type === 'shape' ? 'position:absolute;inset:0;' : ''}${el.font ? `font-family:${el.font};` : ''}`;
      t.innerHTML = `<div class="in">${el.html || ''}</div>`;
      if (editable && !el.html && el.ph) { d.classList.add('placeholder-empty'); t.querySelector('.in').dataset.ph = el.ph; t.querySelector('.in').innerHTML = `<span style="color:#9aa0aa">${esc(el.ph)}</span>`; }
      d.appendChild(t);
    }
    if (editable && selected === el.id) { d.insertAdjacentHTML('beforeend', '<div class="handle"></div><div class="rot"></div>'); }
    stage.appendChild(d);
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
    exports: [{ label: 'Export as PDF', icon: 'file-type', run: exportPdf }, { label: 'Export slide as image', icon: 'image', run: exportImage }],
    extraMenu: [{ label: 'Present', icon: 'play', run: () => present(0) }, { label: 'Speaker notes', icon: 'notebook-pen', run: () => toggleNotes() }],
    tabs: {
      Home(r) {
        tb(r, { icon: 'plus', label: 'New slide', onClick: newSlide });
        tb(r, { icon: 'type', label: 'Text', onClick: addText });
        tb(r, { icon: 'image', label: 'Picture', onClick: addImage });
        tb(r, { icon: 'shapes', label: 'Shape', onClick: addShape });
        sep(r);
        tb(r, { icon: 'bold', onClick: () => fmt('bold') });
        tb(r, { icon: 'italic', onClick: () => fmt('italic') });
        tb(r, { icon: 'underline', onClick: () => fmt('underline') });
        tb(r, { icon: 'a-arrow-up', onClick: () => sizeStep(1) });
        tb(r, { icon: 'a-arrow-down', onClick: () => sizeStep(-1) });
        tb(r, { icon: 'baseline', onClick: textColor });
        tb(r, { icon: 'align-left', onClick: () => setProp({ align: 'left' }) });
        tb(r, { icon: 'align-center', onClick: () => setProp({ align: 'center' }) });
        tb(r, { icon: 'align-right', onClick: () => setProp({ align: 'right' }) });
        tb(r, { icon: 'list', onClick: () => { if (editingId) document.execCommand('insertUnorderedList'); else toast('Double-tap a text box to edit text'); } });
      },
      Insert(r) {
        tb(r, { icon: 'plus', label: 'New slide', onClick: newSlide });
        tb(r, { icon: 'type', label: 'Text box', onClick: addText });
        tb(r, { icon: 'image', label: 'Picture', onClick: addImage });
        SHAPES.forEach(([s, l, ic]) => tb(r, { icon: ic, title: l, onClick: () => addShape(s) }));
        tb(r, { icon: 'table', label: 'Table', onClick: addTable });
      },
      Design(r) {
        tb(r, { icon: 'palette', label: 'Theme', onClick: pickTheme });
        tb(r, { icon: 'paint-bucket', label: 'Background', onClick: async () => { const c = await pickColor('Slide background'); if (!c) return; snap(); const apply = await sheet('Apply to', [{ label: 'This slide', value: 'one' }, { label: 'All slides', value: 'all' }]); if (apply === 'all') deck.slides.forEach(s => s.bg = c === 'none' ? null : c); else cur().bg = c === 'none' ? null : c; renderAll(); shell.markDirty(); } });
        tb(r, { icon: 'layout-template', label: 'Layout', onClick: changeLayout });
      },
      Arrange(r) {
        tb(r, { icon: 'paint-bucket', label: 'Fill', onClick: async () => { const c = await pickColor('Fill'); if (c) setProp({ fill: c === 'none' ? null : c }); } });
        tb(r, { icon: 'square-dashed', label: 'Outline', onClick: async () => { const c = await pickColor('Outline'); if (c) setProp({ stroke: c === 'none' ? null : c, strokeW: c === 'none' ? 0 : (selEl()?.strokeW || 3) }); } });
        tb(r, { icon: 'bring-to-front', label: 'Front', onClick: () => order(1) });
        tb(r, { icon: 'send-to-back', label: 'Back', onClick: () => order(-1) });
        tb(r, { icon: 'copy', label: 'Duplicate', onClick: dupEl });
        tb(r, { icon: 'rotate-cw', label: 'Rotate', onClick: () => { const e = selEl(); if (e) setProp({ rot: ((e.rot || 0) + 15) % 360 }); } });
        tb(r, { icon: 'align-center-horizontal', label: 'Center', onClick: () => { const e = selEl(); if (e) setProp({ x: (W - e.w) / 2 }); } });
        tb(r, { icon: 'blend', label: 'Opacity', onClick: async () => { const e = selEl(); if (!e) return; const v = await sheet('Opacity', [100, 80, 60, 40, 20].map(n => ({ label: n + '%', value: String(n) }))); if (v) setProp({ opacity: +v / 100 }); } });
        tb(r, { icon: 'trash-2', label: 'Delete', onClick: delEl });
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
  const toggleNotes = () => { notesBox.style.display = notesBox.style.display === 'none' ? '' : 'none'; fit(); };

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
      const t = h(`<div class="thumb-slide ${i === idx ? 'on' : ''}"><span class="n">${i + 1}</span><div class="stage" style="transform:scale(${128 / W})"></div></div>`);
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
    lastTap = { id, t: now };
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
    if (d?.moved) { shell.markDirty(); refreshThumb(); return; }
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

  /* ---------- present ---------- */
  function present(start = 0) {
    commitText();
    const shown = deck.slides.filter(s => !s.hidden); if (!shown.length) return;
    let i = Math.max(0, shown.indexOf(deck.slides[start])); if (i < 0) i = 0;
    const ov = h(`<div class="present"><button class="icon-btn pclose">${icon('x')}</button><div class="stage-holder"><div class="stage"></div></div><div class="pcount"></div></div>`);
    document.body.appendChild(ov);
    ov.requestFullscreen?.().catch(() => {});
    const st = ov.querySelector('.stage'), hd = ov.querySelector('.stage-holder');
    const fitP = () => { const s = Math.min(innerWidth / W, innerHeight / H); hd.style.width = W * s + 'px'; hd.style.height = H * s + 'px'; st.style.transform = `scale(${s})`; };
    const show = () => { st.style.opacity = 0; setTimeout(() => { renderStage(st, shown[i], deck); st.style.opacity = 1; }, 120); ov.querySelector('.pcount').textContent = `${i + 1} / ${shown.length}`; };
    const go = (d) => { const n = i + d; if (n < 0) return; if (n >= shown.length) return close(); i = n; show(); };
    const close = () => { document.exitFullscreen?.().catch(() => {}); ov.remove(); removeEventListener('resize', fitP); removeEventListener('keydown', key); overlayEntry && overlayEntry(); };
    const key = (e) => { if (inTextField(e) || isComposing(e)) return; if (['ArrowRight', ' ', 'PageDown', 'Enter'].includes(e.key)) go(1); else if (['ArrowLeft', 'PageUp', 'Backspace'].includes(e.key)) go(-1); else if (e.key === 'Escape') close(); };
    let sx = null;
    ov.addEventListener('pointerdown', e => { sx = e.clientX; });
    ov.addEventListener('pointerup', e => { if (e.target.closest('.pclose')) return; if (sx == null) return; const dx = e.clientX - sx; sx = null; if (Math.abs(dx) > 40) go(dx < 0 ? 1 : -1); else go(e.clientX < innerWidth / 3 ? -1 : 1); });
    ov.querySelector('.pclose').onclick = close;
    addEventListener('resize', fitP); addEventListener('keydown', key);
    let overlayEntry = null;
    import('../core/ui.js').then(m => { const entry = { el: ov, close }; m.overlayStack.push(entry); overlayEntry = () => { const k = m.overlayStack.indexOf(entry); if (k >= 0) m.overlayStack.splice(k, 1); }; });
    fitP(); renderStage(st, shown[i], deck); ov.querySelector('.pcount').textContent = `${i + 1} / ${shown.length}`;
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
    const SH = { rect: p.ShapeType.rect, roundRect: p.ShapeType.roundRect, ellipse: p.ShapeType.ellipse, triangle: p.ShapeType.triangle, rightArrow: p.ShapeType.rightArrow, line: p.ShapeType.line, star5: p.ShapeType.star5, diamond: p.ShapeType.diamond };
    for (const s of deck.slides) {
      const sl = p.addSlide();
      sl.background = { color: rgbHex(s.bg || deck.bg || t.bg) };
      if (s.hidden) sl.hidden = true;
      for (const e of s.elements) {
        const pos = { x: IN(e.x), y: IN(e.y), w: IN(e.w), h: IN(Math.max(e.h, 1)), rotate: e.rot || 0 };
        if (e.type === 'image') { sl.addImage({ data: e.src, ...pos, transparency: e.opacity != null ? Math.round((1 - e.opacity) * 100) : undefined }); continue; }
        if (e.role === 'imgph') continue;
        const tx = { fontFace: e.font || t.font, fontSize: PT(e.fontSize || 24), color: rgbHex(e.color || (e.role === 'title' ? t.title : t.text)), bold: !!e.bold, italic: !!e.italic, underline: e.underline ? { style: 'sng' } : undefined };
        const box = { ...pos, align: e.align || 'left', valign: e.valign === 'middle' ? 'middle' : e.valign === 'bottom' ? 'bottom' : 'top', margin: [4, 8, 4, 8] };
        if (e.type === 'shape') {
          const opt = { ...box, fill: e.fill ? { color: rgbHex(e.fill), transparency: e.opacity != null ? Math.round((1 - e.opacity) * 100) : 0 } : { type: 'none' }, line: e.stroke ? { color: rgbHex(e.stroke), width: e.strokeW || 1 } : { type: 'none' } };
          if (e.shape === 'line') { sl.addShape(SH.line, { x: pos.x, y: pos.y + pos.h / 2, w: pos.w, h: 0, rotate: pos.rotate, line: { color: rgbHex(e.stroke || e.fill || '333333'), width: e.strokeW || 3 } }); continue; }
          if (e.html) sl.addText(htmlToRuns(e.html, tx), { ...opt, shape: SH[e.shape] || SH.rect });
          else sl.addShape(SH[e.shape] || SH.rect, opt);
          continue;
        }
        if (!e.html) continue;
        sl.addText(htmlToRuns(e.html, tx), { ...box, fit: 'shrink' });
      }
      if (s.notes) sl.addNotes(s.notes);
    }
    return p.write({ outputType: 'blob' });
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
