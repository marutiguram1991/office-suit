// Opens a .pptx for editing. Every element, paragraph and run remembers which XML node it came from (its number in
// the slide's XML), so pptx-patch.js can save edits into the same file. What the app cannot edit is still shown.
import { esc } from '../core/ui.js';
import { cssVal } from '../core/safe.js';
import { REL, kids, kid, deep, isOn, openPackage } from '../core/package.js';

const uid = () => Math.random().toString(36).slice(2, 9);
const SHAPE_ALIAS = { straightConnector1: 'line', homePlate: 'chevron', wedgeRectCallout: 'wedgeRoundRectCallout', wedgeEllipseCallout: 'wedgeRoundRectCallout', flowChartConnector: 'ellipse', flowChartAlternateProcess: 'roundRect', flowChartDecision: 'diamond', round2SameRect: 'roundRect', rtTriangle: 'triangle', regularPentagon: 'pentagon', bentConnector3: 'line', curvedConnector3: 'line' };
const PRST = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', orange: 'FFA500' };
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };
const TRANSITION = { fade: 'fade', push: 'push', cover: 'cover', pull: 'cover', wipe: 'wipe', split: 'split', zoom: 'zoom', dissolve: 'fade', cut: 'none' };
const num = (el, k) => { const v = el?.getAttribute(k); return v == null || v === '' ? undefined : +v; };
const text = (p) => deep(p, 't').map(t => t.textContent).join('');

/* ---------- colours ---------- */
function shift(hex, mods) {
  let [r, g, b] = [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16) / 255);
  for (const m of mods) {
    const v = (num(m, 'val') || 0) / 100000;
    if (m.localName === 'tint') [r, g, b] = [r, g, b].map(c => 1 - (1 - c) * v); else if (m.localName === 'shade') [r, g, b] = [r, g, b].map(c => c * v);
    else if (/^(lum|sat)(Mod|Off)$/.test(m.localName)) {
      const max = Math.max(r, g, b), min = Math.min(r, g, b), d = max - min; let l = (max + min) / 2, s = d ? d / (1 - Math.abs(2 * l - 1)) : 0, h = d ? (max === r ? ((g - b) / d) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4) : 0;
      if (m.localName === 'lumMod') l *= v; else if (m.localName === 'lumOff') l += v; else if (m.localName === 'satMod') s *= v; else s += v;
      l = Math.min(1, Math.max(0, l)); s = Math.min(1, Math.max(0, s)); h = (h + 6) % 6; const c = (1 - Math.abs(2 * l - 1)) * s, x = c * (1 - Math.abs(h % 2 - 1)), o = l - c / 2;
      [r, g, b] = [[c, x, 0], [x, c, 0], [0, c, x], [0, x, c], [x, 0, c], [c, 0, x]][Math.floor(h)].map(q => q + o);
    }
  }
  return [r, g, b].map(c => Math.round(Math.min(1, Math.max(0, c)) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}
/** `scheme`: name → hex. `ph`: the colour a style passes in. → '#RRGGBB' (or '#RRGGBBAA' with alpha) */
function colour(holder, scheme, ph, alpha = true) {
  const c = holder && Array.from(holder.children).find(e => /Clr$/.test(e.localName)); if (!c) return null;
  const v = c.getAttribute('val') || ''; let x = { srgbClr: v, sysClr: c.getAttribute('lastClr'), prstClr: PRST[v], schemeClr: v === 'phClr' ? ph?.slice(1, 7) : scheme(v) }[c.localName];
  if (!/^[0-9a-f]{6}$/i.test(x || '')) return null;
  x = '#' + shift(x, Array.from(c.children)); const a = kid(c, 'alpha');
  return alpha && a && num(a, 'val') < 100000 ? x + Math.round(num(a, 'val') / 100000 * 255).toString(16).padStart(2, '0') : x;
}
/** A fill → colour, null for none, undefined when it is inherited. Gradients and patterns show their first colour. */
function fillOf(pr, scheme, ph) {
  for (const f of Array.from(pr?.children || [])) switch (f.localName) {
    case 'noFill': case 'blipFill': return null;
    case 'solidFill': return colour(f, scheme, ph);
    case 'gradFill': { const g = kids(kid(f, 'gsLst'), 'gs').sort((a, b) => num(a, 'pos') - num(b, 'pos')); return colour(g[Math.floor((g.length - 1) / 2)], scheme, ph); }
    case 'pattFill': return colour(kid(f, 'fgClr'), scheme, ph);
  }
  return undefined;
}

export async function readPptx(buf, { width: W, height: H, shapes }) {
  const pkg = await openPackage(buf), main = (await pkg.rels('')).find(r => r.type === 'officeDocument')?.path, pres = main && await pkg.doc(main);
  if (!pres) throw new Error('This is not a presentation');
  const sz = kid(pres.documentElement, 'sldSz'), sw = num(sz, 'cx') || 12192000, sh = num(sz, 'cy') || 6858000, sx = W / sw, sy = H / sh;
  const PT = 12700 * sx; // one point in stage pixels
  const src = { buf, main, sw, sh, sx, sy, PT, slides: [], under: {} }, relMap = async (p) => new Map((await pkg.rels(p)).map(r => [r.id, r]));
  const presRels = await relMap(main), first = (m, type) => [...m.values()].find(r => r.type === type)?.path, memo = {};
  const media = {}, picture = async (r) => {
    if (!r || r.ext) return null; const mime = MIME[r.path.split('.').pop().toLowerCase()], f = mime && pkg.zip.file(r.path);
    return f ? (media[r.path] ||= `data:${mime};base64,${await f.async('base64')}`) : null;
  };
  const tableStyles = first(presRels, 'tableStyles') ? await pkg.doc(first(presRels, 'tableStyles')) : null;

  /** Layout, master and theme behind a slide. */
  async function design(layoutPath) {
    if (memo[layoutPath]) return memo[layoutPath];
    const layout = await pkg.doc(layoutPath), lr = await relMap(layoutPath), mp = first(lr, 'slideMaster'), master = mp && await pkg.doc(mp), mr = mp ? await relMap(mp) : new Map(), theme = await pkg.doc(first(mr, 'theme') || first(presRels, 'theme') || 'ppt/theme/theme1.xml');
    const map = master && kid(master.documentElement, 'clrMap'), over = deep(layout, 'overrideClrMapping')[0], clr = theme && deep(theme, 'clrScheme')[0];
    const scheme = (n) => { const e = kid(clr, over?.getAttribute(n) || map?.getAttribute(n) || { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }[n] || n), c = e?.firstElementChild; return c && (c.getAttribute('lastClr') || c.getAttribute('val')); };
    const font = (f) => (/^\+m[jn]-/.test(f || '') ? kid(theme && deep(theme, f[2] === 'j' ? 'majorFont' : 'minorFont')[0], 'latin')?.getAttribute('typeface') : f) || undefined;
    const phs = (d) => (d ? deep(d, 'ph').map(ph => ({ type: ph.getAttribute('type') || 'body', idx: ph.getAttribute('idx'), sp: ph.closest('*').parentNode.parentNode.parentNode })) : []);
    const d = memo[layoutPath] = { layout, master, lr, mr, scheme, font, lph: phs(layout), mph: phs(master), accents: [1, 2, 3, 4, 5, 6].map(i => scheme('accent' + i)).filter(c => /^[0-9a-f]{6}$/i.test(c || '')).map(c => '#' + c) };
    d.bg = await background(layout, lr, d) || await background(master, mr, d) || { bg: '#FFFFFF' };
    src.under[layoutPath] = [...(isOn(layout.documentElement.getAttribute('showMasterSp') ?? '1') ? await elements(master, mr, d, true) : []), ...await elements(layout, lr, d, true)];
    return d;
  }
  async function background(doc, rels, d) {
    const bg = doc && deep(doc, 'bg')[0]; if (!bg) return null;
    const pr = kid(bg, 'bgPr'), ref = kid(bg, 'bgRef'), blip = pr && kid(kid(pr, 'blipFill'), 'blip');
    return { bg: (pr ? fillOf(pr, d.scheme) : colour(ref, d.scheme))?.slice(0, 7) || null, bgImg: blip ? await picture(rels.get(blip.getAttributeNS(REL, 'embed'))) : null };
  }

  /* ---------- text ---------- */
  /** What applies to a paragraph of level `lvl`, from the weakest source to the strongest. */
  function inherited(d, ph, sp, lvl) {
    const same = (list) => ph && (list.find(x => x.idx === ph.idx && ph.idx != null) || list.find(x => x.type === ph.type) || (/Title$/.test(ph.type) && list.find(x => x.type === (ph.type === 'subTitle' ? 'body' : 'title'))));
    const lay = same(d.lph), mas = ph && (d.mph.find(x => x.type === (lay?.type || ph.type)) || (/^(ctrTitle)$/.test(lay?.type || ph.type) && d.mph.find(x => x.type === 'title')) || (!/^(dt|ftr|sldNum)$/.test(ph.type) && d.mph.find(x => x.type === 'body')));
    const kind = !ph ? 'otherStyle' : /title/i.test(ph.type) && ph.type !== 'subTitle' ? 'titleStyle' : /^(dt|ftr|sldNum)$/.test(ph.type) ? 'otherStyle' : 'bodyStyle', L = (s) => kid(s, `lvl${lvl + 1}pPr`);
    const lists = [L(kid(pres.documentElement, 'defaultTextStyle')), L(kid(kid(d.master?.documentElement, 'txStyles'), kind)), ...[mas?.sp, lay?.sp, sp].map(s => L(kid(kid(s, 'txBody'), 'lstStyle')))].filter(Boolean);
    return { lay, mas, lists };
  }
  function runLook(rPr, d, was = {}, ph) {
    if (!rPr) return was; const o = { ...was }, b = rPr.getAttribute('b'), i = rPr.getAttribute('i'), u = rPr.getAttribute('u'), s = num(rPr, 'sz'), f = d.font(kid(rPr, 'latin')?.getAttribute('typeface')), c = fillOf(rPr, d.scheme, ph), hl = colour(kid(rPr, 'highlight'), d.scheme);
    if (b != null) o.bold = isOn(b); if (i != null) o.italic = isOn(i); if (u) o.underline = u !== 'none'; if (rPr.getAttribute('strike')) o.strike = rPr.getAttribute('strike') !== 'noStrike';
    if (s) o.size = s / 100 * PT; if (f) o.font = f; if (c) o.color = c.slice(0, 7); if (hl) o.bg = hl; if (rPr.getAttribute('baseline')) o.base = num(rPr, 'baseline'); return o;
  }
  const lookCss = (l, el) => [
    !!l.bold !== !!el.bold && `font-weight:${l.bold ? 'bold' : 'normal'}`, !!l.italic !== !!el.italic && `font-style:${l.italic ? 'italic' : 'normal'}`, (l.underline || l.strike) && !(el.underline && !l.strike) && `text-decoration:${[l.underline && 'underline', l.strike && 'line-through'].filter(Boolean).join(' ')}`,
    l.color && l.color !== el.color && `color:${l.color}`, l.size && Math.abs(l.size - el.fontSize) > 0.2 && `font-size:${Math.round(l.size / el.fontSize * 1000) / 1000}em`, l.font && l.font !== el.font && `font-family:'${cssVal(l.font)}'`, l.bg && `background-color:${l.bg}`,
  ].filter(Boolean).join(';');
  /** A text body → html, plus the settings of the box taken from its first letters. */
  function body(tx, d, ph, sp, at, start = {}) {
    const paras = kids(tx, 'p'), bodyPr = kid(tx, 'bodyPr'), scale = (num(kid(bodyPr, 'normAutofit'), 'fontScale') || 100000) / 100000, info = paras.map(p => {
      const pPr = kid(p, 'pPr'), lvl = Math.min(num(pPr, 'lvl') || 0, 8), inh = inherited(d, ph, sp, lvl), chain = [...inh.lists, pPr].filter(Boolean); let look = { size: 18 * PT, ...start };
      for (const l of inh.lists) look = runLook(kid(l, 'defRPr'), d, look); for (const q in start) if (start[q] !== undefined) look[q] = start[q]; // a shape's or table's own style wins over the defaults
      const pick = (fn) => { for (const l of [...chain].reverse()) { const v = fn(l); if (v != null) return v; } return null; };
      const bu = pick(l => (kid(l, 'buNone') ? 'none' : kid(l, 'buAutoNum') ? 'ol' : kid(l, 'buChar') || kid(l, 'buBlip') ? 'ul' : null)), ln = pick(l => num(kid(kid(l, 'lnSpc'), 'spcPct'), 'val')), before = pick(l => num(kid(kid(l, 'spcBef'), 'spcPts'), 'val'));
      const runs = Array.from(p.children).filter(r => /^(r|br|fld)$/.test(r.localName)).map(r => ({ r, look: ((l) => ({ ...l, size: l.size * scale }))(runLook(kid(r, 'rPr'), d, look)) }));
      return { p, runs, lvl, look: { ...look, size: look.size * scale }, align: pick(l => l.getAttribute('algn')), bu: bu && bu !== 'none' ? bu : null, ln, before };
    });
    const all = info.flatMap(x => x.runs).filter(x => x.r.localName !== 'br'), lead = (all[0] || info[0] || { look: {} }).look, ALIGN = { ctr: 'center', r: 'right', just: 'justify', dist: 'justify' };
    const el = { fontSize: Math.round((lead.size || 24) * 10) / 10, color: lead.color || start.color || '#000000', bold: all.length > 0 && all.every(x => x.look.bold), italic: all.length > 0 && all.every(x => x.look.italic), underline: all.length > 0 && all.every(x => x.look.underline), font: lead.font ? cssVal(lead.font) : undefined, align: ALIGN[info[0]?.align] || 'left' };
    let html = '', list = null; const close = () => { if (list) html += `</${list}>`; list = null; };
    for (const x of info) {
      const css = [ALIGN[x.align] !== (el.align === 'left' ? undefined : el.align) && `text-align:${ALIGN[x.align] || 'left'}`, x.ln && x.ln !== 100000 && `line-height:${Math.round(x.ln / 100000 * 120) / 100}`, x.before && html && `margin-top:${Math.round(x.before / 100 * PT)}px`, x.lvl && `margin-left:${x.lvl * 1.2}em`].filter(Boolean);
      const inner = x.runs.map(({ r, look }) => {
        if (r.localName === 'br') return `<br data-r="${at(r)}">`; const c = lookCss(look, el), t = r.localName === 'fld' ? `<span data-k="${at(r)}" contenteditable="false"${c ? ` style="${c}"` : ''}>${esc(text(r))}</span>` : `<span data-r="${at(r)}"${c ? ` style="${c}"` : ''}>${esc(text(r))}</span>`;
        return look.base ? (look.base > 0 ? `<sup>${t}</sup>` : `<sub>${t}</sub>`) : t;
      }).join(''), tag = x.bu && text(x.p).trim() ? 'li' : 'div', kind = tag === 'li' ? x.bu : null;
      if (kind !== list) { close(); if (kind) { html += `<${kind}>`; list = kind; } }
      html += `<${tag} data-p="${at(x.p)}"${css.length ? ` style="${css.join(';')}"` : ''}>${inner || '<br>'}</${tag}>`;
    }
    close(); return { ...el, html, empty: !all.some(x => text(x.r)) };
  }

  /* ---------- tables and charts ---------- */
  function table(tbl, d, at) {
    const pr = kid(tbl, 'tblPr'), id = kid(pr, 'tableStyleId')?.textContent, st = tableStyles && kids(tableStyles.documentElement, 'tblStyle').find(s => s.getAttribute('styleId') === id), on = (k) => isOn(pr?.getAttribute(k));
    const a1 = d.accents[0] || '#4472C4', guess = !st && id && !/^\{(2D5ABB26|5940675A)/.test(id); // PowerPoint's own styles are often left out of the file: show its default one
    const part = (n) => { const p = kid(st, n), tc = kid(p, 'tcStyle'), tx = kid(p, 'tcTxStyle'); return p ? { fill: fillOf(kid(tc, 'fill'), d.scheme), color: colour(tx, d.scheme) || undefined, bold: tx?.getAttribute('b') === 'on' } : null; };
    const pale = (v) => '#' + shift(a1.slice(1), [{ localName: 'tint', getAttribute: () => v }]);
    const look = { whole: part('wholeTbl') || (guess ? { fill: pale(20000) } : {}), band: part('band1H') || (guess ? { fill: pale(40000) } : {}), head: part('firstRow') || (guess ? { fill: a1, color: '#FFFFFF', bold: true } : {}), col: part('firstCol') || (guess ? { bold: true } : {}), last: part('lastRow') || {} };
    const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map(g => num(g, 'w') || 1), sum = cols.reduce((a, b) => a + b, 0) || 1, rows = kids(tbl, 'tr'); let first1 = null;
    const cells = rows.map((tr, i) => kids(tr, 'tc').map((tc, j) => {
      const own = [look.whole, on('bandRow') && (i - (on('firstRow') ? 1 : 0)) % 2 === 0 && look.band, on('firstCol') && j === 0 && look.col, on('lastRow') && i === rows.length - 1 && look.last, on('firstRow') && i === 0 && look.head].filter(Boolean).reduce((o, s) => ({ ...o, ...Object.fromEntries(Object.entries(s).filter(([, v]) => v !== undefined && v !== false)) }), {});
      const tp = kid(tc, 'tcPr'), f = fillOf(tp, d.scheme), b = body(kid(tc, 'txBody'), d, null, null, at, { color: own.color || '#' + (d.scheme('tx1') || '000000'), bold: own.bold || undefined }); if (!first1) first1 = b;
      return { tc, tp, fill: f === undefined ? own.fill : f, b, line: ['lnL', 'lnR', 'lnT', 'lnB'].map(k => kid(tp, k)).find(Boolean) };
    }));
    const box = { fontSize: first1?.fontSize || 18 * PT, color: first1?.color || '#000000', align: 'left', bold: false, italic: false, underline: false, valign: 'top' }, total = rows.reduce((a, r) => a + (num(r, 'h') || 0), 0) || 1;
    let html = `<table class="om-tbl" data-t="${at(tbl)}" style="border-collapse:collapse;width:100%;table-layout:fixed"><colgroup>${cols.map(c => `<col style="width:${Math.round(c / sum * 10000) / 100}%">`).join('')}</colgroup><tbody>`;
    rows.forEach((tr, i) => {
      html += `<tr style="height:${Math.round((num(tr, 'h') || 0) * sy)}px">`;
      for (const c of cells[i]) {
        if (isOn(c.tc.getAttribute('hMerge')) || isOn(c.tc.getAttribute('vMerge'))) continue;
        const va = c.tp?.getAttribute('anchor'), rs = num(c.tc, 'rowSpan'), cs = num(c.tc, 'gridSpan'), b = c.b, css = ['padding:4px 8px', `border:1px solid ${(c.line && fillOf(c.line, d.scheme)) || (guess ? '#FFFFFF' : '#99999966')}`, c.fill && `background:${c.fill}`, va && va !== 't' && `vertical-align:${va === 'ctr' ? 'middle' : 'bottom'}`, b.fontSize !== box.fontSize && `font-size:${Math.round(b.fontSize / box.fontSize * 1000) / 1000}em`, b.color !== box.color && `color:${b.color}`, b.bold && 'font-weight:bold', b.italic && 'font-style:italic', b.align !== 'left' && `text-align:${b.align}`, b.font && `font-family:'${b.font}'`].filter(Boolean).join(';');
        html += `<td data-c="${at(c.tc)}"${cs > 1 ? ` colspan="${cs}"` : ''}${rs > 1 ? ` rowspan="${rs}"` : ''} style="${css}">${b.html}</td>`;
      }
      html += '</tr>';
    });
    return { ...box, html: html + '</tbody></table>', h: total * sy };
  }
  function chart(doc, d) {
    const plot = deep(doc, 'plotArea')[0], c = plot && Array.from(plot.children).find(e => /Chart$/.test(e.localName)); if (!c) return null;
    const type = c.localName, kind = /^pie|^ofPie/.test(type) ? 'pie' : type === 'doughnutChart' ? 'doughnut' : /^bar/.test(type) ? (kid(c, 'barDir')?.getAttribute('val') === 'bar' ? 'bar' : 'column') : 'line';
    const points = (e) => { const o = []; for (const p of e ? deep(e, 'pt') : []) o[num(p, 'idx') || 0] = kid(p, 'v')?.textContent ?? ''; return Array.from(o, v => v ?? ''); }, all = Array.from(plot.children).filter(e => /Chart$/.test(e.localName)).flatMap(e => kids(e, 'ser'));
    const cats = points(kid(all[0], 'cat') || kid(all[0], 'xVal')), series = all.map((s, i) => ({ name: kid(s, 'tx') ? (points(kid(s, 'tx'))[0] || text(kid(s, 'tx')) || `Series ${i + 1}`) : `Series ${i + 1}`, values: points(kid(s, 'val') || kid(s, 'yVal')).map(v => +v || 0) })), title = kid(kid(doc.documentElement, 'chart'), 'title');
    if (!series.length) return null; const pie = kind === 'pie' || kind === 'doughnut', own = (pie ? kids(all[0], 'dPt') : all).map(s => { const p = kid(s, 'spPr'); return p && (fillOf(p, d.scheme) || fillOf(kid(p, 'ln'), d.scheme)); }), n = Math.max(1, pie ? cats.length : series.length);
    const labels = cats.length ? cats : series[0].values.map((_, i) => String(i + 1));
    return { kind, title: title ? text(title) : '', labels, series, colors: Array.from({ length: n }, (_, i) => own[i]?.slice(0, 7) || d.accents[i % (d.accents.length || 1)] || '#4472C4') };
  }

  /* ---------- the things on a slide ---------- */
  async function elements(doc, rels, d, decor) {
    const list = [], order = new Map(Array.from(doc.getElementsByTagName('*'), (e, i) => [e, i])), at = (e) => order.get(e);
    const box = (xf, g) => { // slide units → stage, through the groups around it
      const off = kid(xf, 'off'), ext = kid(xf, 'ext'); if (!off || !ext) return null;
      const w = num(ext, 'cx') * g.kx, h = num(ext, 'cy') * g.ky, cx = g.x + num(off, 'x') * g.kx + w / 2, cy = g.y + num(off, 'y') * g.ky + h / 2, a = g.rot * Math.PI / 180, dx = cx - g.cx, dy = cy - g.cy;
      return { x: (g.cx + dx * Math.cos(a) - dy * Math.sin(a) - w / 2) * sx, y: (g.cy + dx * Math.sin(a) + dy * Math.cos(a) - h / 2) * sy, w: w * sx, h: h * sy, rot: ((num(xf, 'rot') || 0) / 60000 + g.rot + 360) % 360 };
    };
    async function walk(parent, g, out, relations, locate) {
      for (const node of Array.from(parent.children)) {
        const tag = node.localName;
        if (tag === 'grpSp') {
          const xf = kid(kid(node, 'grpSpPr'), 'xfrm'), o = kid(xf, 'off'), e = kid(xf, 'ext'), co = kid(xf, 'chOff'), ce = kid(xf, 'chExt'); let q = g;
          if (o && e && co && ce) { const kx = g.kx * (num(e, 'cx') / (num(ce, 'cx') || 1)), ky = g.ky * (num(e, 'cy') / (num(ce, 'cy') || 1)), X = g.x + num(o, 'x') * g.kx, Y = g.y + num(o, 'y') * g.ky; q = { kx, ky, x: X - num(co, 'x') * kx, y: Y - num(co, 'y') * ky, cx: X + num(e, 'cx') * g.kx / 2, cy: Y + num(e, 'cy') * g.ky / 2, rot: g.rot + (num(xf, 'rot') || 0) / 60000 }; }
          await walk(node, q, out, relations, locate); continue;
        }
        if (tag === 'AlternateContent') { // e.g. newer charts, equations: shown through their fallback, kept as they are
          const parts = [], fb = kid(node, 'Fallback') || kid(node, 'Choice'); if (fb) await walk(fb, g, parts, relations, () => undefined);
          if (parts.length && !decor) { const x = Math.min(...parts.map(p => p.x)), y = Math.min(...parts.map(p => p.y)), w = Math.max(...parts.map(p => p.x + p.w)) - x, h = Math.max(...parts.map(p => p.y + p.h)) - y; out.push({ id: uid(), type: 'object', k: locate(node), x, y, w, h, rot: 0, pw: w, ph0: h, parts: parts.map(p => ({ ...p, x: p.x - x, y: p.y - y })) }); } else out.push(...parts);
          continue;
        }
        if (!/^(sp|pic|cxnSp|graphicFrame)$/.test(tag)) continue;
        const nv = Array.from(node.children).find(e => /^nv/.test(e.localName)), c = kid(nv, 'cNvPr'), name = c?.getAttribute('name') || ''; if (isOn(c?.getAttribute('hidden')) || name === 'om:foot') continue;
        const phEl = kid(kid(nv, 'nvPr'), 'ph'), ph = phEl && { type: phEl.getAttribute('type') || 'body', idx: phEl.getAttribute('idx') }; if (decor && ph) continue;
        const common = { id: name.startsWith('om:') ? cssVal(name.slice(3)) : 's' + (+c?.getAttribute('id') || uid()), k: locate(node) }, spPr = kid(node, 'spPr'), style = kid(node, 'style');
        if (tag === 'graphicFrame') {
          const pos = box(kid(node, 'xfrm'), g) || { x: 60, y: 150, w: 840, h: 340, rot: 0 }, data = kid(kid(node, 'graphic'), 'graphicData'), tbl = kid(data, 'tbl'), ref = data && deep(data, 'chart')[0], rel = ref && relations.get(ref.getAttributeNS(REL, 'id'));
          if (tbl) { const { h, ...t } = table(tbl, d, at); out.push({ ...common, type: 'text', tbl: true, ...pos, h: Math.max(pos.h, h), role: 'table', ...t }); continue; }
          const C = rel && chart(await pkg.doc(rel.path), d); if (C) { out.push({ ...common, type: 'chart', ...pos, chart: C }); continue; }
          const parts = [], draw = /diagram/.test(data?.getAttribute('uri') || '') && [...relations.values()].filter(r => r.type === 'diagramDrawing'), all = deep(doc, 'relIds'), dd = draw?.length && await pkg.doc(draw[Math.min(Math.max(0, all.indexOf(deep(data, 'relIds')[0])), draw.length - 1)].path);
          if (dd) { const tree = deep(dd, 'spTree')[0]; if (tree) await walk(tree, { x: 0, y: 0, kx: 1, ky: 1, rot: 0, cx: 0, cy: 0 }, parts, new Map(), () => undefined); }
          const pic = data && deep(data, 'pic')[0]; if (pic) { const im = await picture(relations.get(deep(pic, 'blip')[0]?.getAttributeNS(REL, 'embed'))); if (im) parts.push({ id: uid(), type: 'image', fit: 'fill', x: 0, y: 0, w: pos.w, h: pos.h, src: im }); }
          out.push({ ...common, type: 'object', label: dd ? 'SmartArt' : ref ? 'Chart' : /ole/.test(data?.getAttribute('uri') || '') ? 'Embedded file' : 'Object', ...pos, pw: pos.w, ph0: pos.h, parts }); continue;
        }
        const inh = ph && inherited(d, ph, node, 0), up = inh ? [inh.lay?.sp, inh.mas?.sp].filter(Boolean) : [];
        const pos = box(kid(spPr, 'xfrm'), g) || up.map(s => box(kid(kid(s, 'spPr'), 'xfrm'), { x: 0, y: 0, kx: 1, ky: 1, rot: 0, cx: 0, cy: 0 })).find(Boolean) || { x: 60, y: 150, w: 840, h: 340, rot: 0 };
        if (tag === 'pic') {
          const fill = kid(node, 'blipFill'), blip = kid(fill, 'blip'), im = await picture(relations.get(blip?.getAttributeNS(REL, 'embed'))), cr = kid(fill, 'srcRect'), g1 = kid(spPr, 'prstGeom')?.getAttribute('prst'), al = num(kid(blip, 'alphaModFix'), 'amt'), crop = cr && ['l', 't', 'r', 'b'].map(q => (num(cr, q) || 0) / 100000);
          out.push(im ? { ...common, type: 'image', ...pos, src: im, fit: 'fill', ...(crop?.some(Boolean) ? { crop } : {}), ...(al != null && al < 100000 ? { opacity: al / 100000 } : {}), ...(g1 === 'ellipse' ? { radius: 50 } : g1 === 'roundRect' ? { radius: 8 } : {}) } : { ...common, type: 'object', label: 'Picture', ...pos, pw: pos.w, ph0: pos.h, parts: [] }); continue;
        }
        const refClr = (n) => { const r = kid(style, n); return r && num(r, 'idx') > 0 ? colour(r, d.scheme) : null; }, first1 = (fn) => { for (const p of [spPr, ...up.map(s => kid(s, 'spPr'))]) { const v = fn(p); if (v !== undefined) return v; } return undefined; };
        const fill = first1(p => fillOf(p, d.scheme)) ?? (kid(spPr, 'noFill') ? null : refClr('fillRef')), lnEl = kid(spPr, 'ln'), stroke = first1(p => (kid(p, 'ln') ? fillOf(kid(p, 'ln'), d.scheme) : undefined)) ?? (kid(lnEl, 'noFill') ? null : refClr('lnRef')), geom = kid(spPr, 'prstGeom')?.getAttribute('prst') || 'rect', path = custom(kid(spPr, 'custGeom'));
        const bf = kid(spPr, 'blipFill'), bfi = bf && await picture(relations.get(kid(bf, 'blip')?.getAttributeNS(REL, 'embed'))); if (bfi) out.push({ id: uid(), type: 'image', ...pos, src: bfi, fit: 'cover', deco: true });
        const line = tag === 'cxnSp' || geom === 'line' || SHAPE_ALIAS[geom] === 'line', tx = kid(node, 'txBody'), b = !line && tx ? body(tx, d, ph, node, at, { color: refTx(style, d) || undefined }) : null, words = b && !b.empty;
        const anchor = kid(tx, 'bodyPr')?.getAttribute('anchor') || up.map(s => kid(kid(s, 'txBody'), 'bodyPr')?.getAttribute('anchor')).find(Boolean), valign = anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top', shadow = !!kid(kid(spPr, 'effectLst'), 'outerShdw');
        const t = words ? { html: b.html, fontSize: b.fontSize, color: b.color, bold: b.bold, italic: b.italic, underline: b.underline, align: b.align, valign, ...(b.font ? { font: b.font } : {}) } : {};
        if (fill || stroke || line) out.push({ ...common, type: 'shape', shape: line ? 'line' : shapes.has(geom) ? geom : SHAPE_ALIAS[geom] || 'rect', ...lineBox(pos, line, kid(spPr, 'xfrm')), fill: line ? null : fill || null, stroke: stroke || (line ? '#333333' : null), strokeW: stroke || line ? Math.max(1, (num(lnEl, 'w') || 12700) * sx) : 0, ...(path ? { path } : {}), ...(shadow ? { shadow } : {}), ...t });
        else if (words) out.push({ ...common, type: 'text', ...pos, ...t, role: ph && /title/i.test(ph.type) && ph.type !== 'subTitle' ? 'title' : ph ? 'body' : undefined, ...(shadow ? { shadow } : {}) });
        else if (ph && !decor && !/^(dt|ftr|sldNum|pic|media|tbl|chart|dgm|clipArt)$/.test(ph.type)) out.push({ ...common, type: 'text', ...pos, html: '', fontSize: b?.fontSize || 24, color: b?.color || '#333333', bold: false, italic: false, underline: false, align: b?.align || 'left', valign, role: /title/i.test(ph.type) && ph.type !== 'subTitle' ? 'title' : 'body', ph: /title/i.test(ph.type) ? 'Click to add title' : 'Add text', ...(b?.font ? { font: b.font } : {}) });
      }
    }
    const tree = doc && deep(doc, 'spTree')[0]; if (tree) await walk(tree, { x: 0, y: 0, kx: 1, ky: 1, rot: 0, cx: 0, cy: 0 }, list, rels, at);
    if (decor) list.forEach(e => { delete e.k; }); return list;
  }
  const refTx = (style, d) => { const r = kid(style, 'fontRef'); return r ? colour(r, d.scheme) : null; };
  /** The app draws lines level: a slanted one is turned instead. */
  function lineBox(p, line, xf) {
    if (!line || !xf || p.w < 1 && p.h < 1) return p; const up = isOn(xf.getAttribute('flipV')) !== isOn(xf.getAttribute('flipH')), len = Math.hypot(p.w, p.h), a = Math.atan2(up ? -p.h : p.h, p.w) * 180 / Math.PI;
    return p.h < 1 ? { ...p, y: p.y - 5, h: 10 } : { x: p.x + p.w / 2 - len / 2, y: p.y + p.h / 2 - 5, w: len, h: 10, rot: (p.rot + a + 360) % 360 };
  }
  /** Freeform outline → { d, w, h }, or null when it is built with formulas. */
  function custom(g) {
    const ps = g && kids(kid(g, 'pathLst'), 'path'); if (!ps?.length) return null; let out = ''; const w = num(ps[0], 'w'), h = num(ps[0], 'h'); if (!w || !h) return null;
    for (const p of ps) for (const c of Array.from(p.children)) { const pt = kids(c, 'pt').flatMap(q => [num(q, 'x'), num(q, 'y')]); if (pt.some(v => !Number.isFinite(v))) return null; const L = { moveTo: 'M', lnTo: 'L', cubicBezTo: 'C', quadBezTo: 'Q', close: 'Z' }[c.localName]; if (!L) return null; out += L + pt.join(' '); }
    return { d: out, w, h };
  }

  /* ---------- slides ---------- */
  const deck = { theme: 'office', bg: '#FFFFFF', slides: [] };
  for (const s of kids(kid(pres.documentElement, 'sldIdLst'), 'sldId')) {
    const path = presRels.get(s.getAttributeNS(REL, 'id'))?.path, doc = path && await pkg.doc(path); if (!doc) continue;
    const rels = await relMap(path), layout = first(rels, 'slideLayout'), d = await design(layout), root = doc.documentElement, k = src.slides.length, own = await background(doc, rels, d), bg = own || d.bg;
    const slide = { id: uid(), k, bg: bg.bg || (bg.bgImg ? null : '#FFFFFF'), elements: await elements(doc, rels, d), notes: '' }; if (bg.bgImg) slide.bgImg = bg.bgImg;
    if (isOn(root.getAttribute('showMasterSp') ?? '1')) slide.under = layout; if (root.getAttribute('show') === '0') slide.hidden = true;
    const tr = deep(doc, 'transition')[0];
    if (tr) { const kind = Array.from(tr.children).map(c => c.localName).find(n => n !== 'extLst' && n !== 'sndAc'), type = TRANSITION[kind] || (kind ? 'fade' : 'none'), spd = tr.getAttribute('spd'), adv = num(tr, 'advTm') || 0; slide.tr = { type, dur: spd === 'fast' ? 0.4 : spd === 'slow' ? 1.2 : 0.7, ...(adv ? { adv: adv / 1000 } : {}) }; }
    const nd = first(rels, 'notesSlide') && await pkg.doc(first(rels, 'notesSlide'));
    if (nd) slide.notes = deep(nd, 'sp').filter(sp => deep(sp, 'ph')[0]?.getAttribute('type') === 'body').map(sp => deep(sp, 'p').map(p => Array.from(p.children).map(r => (r.localName === 'br' ? '\n' : text(r))).join('')).join('\n')).join('\n').trim();
    src.slides.push({ path, foot: deep(doc, 'cNvPr').some(c => c.getAttribute('name') === 'om:foot') }); deck.slides.push(slide);
  }
  const core = (await pkg.rels('')).find(r => r.type === 'core-properties'), kw = core && kid((await pkg.doc(core.path))?.documentElement, 'keywords')?.textContent;
  let meta = null; if (kw?.startsWith('om-deck:')) try { meta = JSON.parse(kw.slice(8)); } catch { /* not ours after all */ }
  return { deck, src, meta };
}
