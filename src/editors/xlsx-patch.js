// Saves edits into the original .xlsx / .xlsm: only what changed is rewritten, everything the app does not know
// (charts, pictures, pivot tables, themes…) stays as it was. Throws when an edit cannot be expressed that way;
// the caller then rebuilds the file from the app's own model.
import { adjustRefs, adjustSpan, renameRefs, addr, colName } from './formula.js';
import { NS, REL, kids, kid, deep, isOn, parseXml, resolvePath, relsPath, parseArea, areaStr, dvRules } from './xlsx-read.js';
import { shiftLines, renameSheet } from './xlsx-shift.js';

const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships', TYPE = REL + '/', APP = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const META = '_officemate';
const isF = (v) => typeof v === 'string' && v[0] === '=' && v.length > 1;
const same = (a, b) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
const argb = (c) => 'FF' + String(c || '#000000').replace('#', '').toUpperCase().slice(-6);
// Order Excel insists on for the children of <worksheet> and <font>.
const ORDER = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];
const FONT = ['b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'];

const make = (parent, tag, attrs = {}) => { // same namespace and prefix as the parent
  const e = parent.ownerDocument.createElementNS(parent.namespaceURI, (parent.prefix ? parent.prefix + ':' : '') + tag);
  for (const k in attrs) if (attrs[k] != null) e.setAttribute(k, attrs[k]);
  return e;
};
const add = (parent, tag, attrs) => parent.appendChild(make(parent, tag, attrs));
/** Insert in schema order. */
function place(parent, el, order) {
  const i = order.indexOf(el.localName);
  return parent.insertBefore(el, Array.from(parent.children).find(c => order.indexOf(c.localName) > i) || null);
}
const need = (ws, tag) => kid(ws, tag) || place(ws, make(ws, tag), ORDER);
const setAttr = (el, k, v) => (v == null || v === false ? el.removeAttribute(k) : el.setAttribute(k, v));
/** Import a string of elements written without a prefix. */
const fromStr = (ws, str) => Array.from(parseXml(`<x xmlns="${ws.namespaceURI}">${str}</x>`).documentElement.children).map(e => ws.ownerDocument.importNode(e, true));

/* ---------- the package ---------- */
async function openPackage(buf) {
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(buf), docs = new Map();
  const pkg = {
    zip,
    has: (p) => docs.has(p) || !!zip.file(p),
    async doc(p) { if (!docs.has(p)) { const f = zip.file(p); docs.set(p, f ? parseXml(await f.async('string')) : null); } return docs.get(p); },
    put(p, xml) { const d = parseXml(xml); docs.set(p, d); return d; },
    text: async (p) => { const f = zip.file(p); return f ? f.async('string') : ''; },
    drop(p) { docs.delete(p); zip.remove(p); },
    /** Relationships of a part: [{ el, id, type, path }] */
    async rels(p) {
      const d = await pkg.doc(relsPath(p));
      return d ? Array.from(d.documentElement.children).map(el => ({ el, id: el.getAttribute('Id'), type: (el.getAttribute('Type') || '').split('/').pop(), ext: el.getAttribute('TargetMode') === 'External', path: el.getAttribute('TargetMode') === 'External' ? el.getAttribute('Target') : resolvePath(p, el.getAttribute('Target') || '') })) : [];
    },
    async relate(p, type, target, external) {
      const rp = relsPath(p), d = await pkg.doc(rp) || pkg.put(rp, `<Relationships xmlns="${PKG}"/>`), used = new Set(Array.from(d.documentElement.children).map(e => e.getAttribute('Id')));
      let n = 1; while (used.has('rIdOm' + n)) n++;
      add(d.documentElement, 'Relationship', { Id: 'rIdOm' + n, Type: TYPE + type, Target: external ? target : '/' + target, TargetMode: external ? 'External' : null });
      return 'rIdOm' + n;
    },
    async type(path, contentType) {
      const root = (await pkg.doc('[Content_Types].xml')).documentElement, name = '/' + path;
      Array.from(root.children).filter(e => e.getAttribute('PartName') === name).forEach(e => e.remove());
      if (contentType) add(root, 'Override', { PartName: name, ContentType: contentType });
    },
    async defaultType(ext, contentType) {
      const root = (await pkg.doc('[Content_Types].xml')).documentElement;
      if (!Array.from(root.children).some(e => e.localName === 'Default' && e.getAttribute('Extension').toLowerCase() === ext)) root.insertBefore(make(root, 'Default', { Extension: ext, ContentType: contentType }), root.firstChild);
    },
    free(pattern) { let n = 1; while (pkg.has(pattern.replace('#', n))) n++; return pattern.replace('#', n); },
    bytes() {
      const ser = new XMLSerializer();
      for (const [p, d] of docs) if (d) zip.file(p, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser.serializeToString(d).replace(/^<\?xml[^>]*\?>\s*/, ''));
      return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    },
  };
  return pkg;
}

/* ---------- styles ---------- */
function styleBook(doc, src, numFmt) {
  const root = doc.documentElement, list = (t) => kid(root, t), xfs = list('cellXfs'), cache = new Map();
  const push = (parent, el) => { parent.appendChild(el); parent.setAttribute('count', parent.children.length); return parent.children.length - 1; };
  const code = (c) => {
    let nf = list('numFmts'); if (!nf) nf = root.insertBefore(make(root, 'numFmts'), root.firstElementChild);
    const old = kids(nf, 'numFmt').find(e => e.getAttribute('formatCode') === c); if (old) return old.getAttribute('numFmtId');
    const id = Math.max(163, ...kids(nf, 'numFmt').map(e => +e.getAttribute('numFmtId'))) + 1;
    push(nf, make(nf, 'numFmt', { numFmtId: id, formatCode: c })); return id;
  };
  const isDate = (id) => { id = +id; if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47)) return true; const f = kids(list('numFmts'), 'numFmt').find(e => +e.getAttribute('numFmtId') === id); return !!f && /[dmyhs]/i.test(f.getAttribute('formatCode').replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '')); };
  /** Index of the cell style that looks like `s`. `from`: the index the cell has in the file. */
  function index(s, from, v) {
    const { _x, ...want } = s || {}, id = _x ?? from ?? 0, dated = v && typeof v === 'object' && 'date' in v && !want.fmt;
    const was = _x == null && from ? want : JSON.parse(src.styles[id] || '{}'); // a format the app never read is left alone
    const diff = {}; for (const k of new Set([...Object.keys(was), ...Object.keys(want)])) if (!same(was[k], want[k])) diff[k] = want[k] ?? null;
    if (dated && !isDate(xfs.children[id]?.getAttribute('numFmtId') || 0)) diff.fmt = 'date';
    if (!Object.keys(diff).length) return id;
    const ck = id + JSON.stringify(diff) + (('fmt' in diff || 'dec' in diff || 'nf' in diff) ? JSON.stringify([want.fmt, want.dec, want.nf]) : '') + (['bt', 'bb', 'bl', 'br', 'bcol'].some(k => k in diff) ? JSON.stringify(want) : '');
    if (cache.has(ck)) return cache.get(ck);
    const xf = (xfs.children[id] || xfs.children[0]).cloneNode(true), any = (...ks) => ks.some(k => k in diff);
    const clone = (tag, attr) => { const p = list(tag), e = p.children[+xf.getAttribute(attr) || 0].cloneNode(true); return [p, e]; };
    if (any('b', 'i', 'u', 'st', 'ff', 'color', 'fs')) {
      const [p, f] = clone('fonts', 'fontId');
      const put = (tag, val) => { kids(f, tag).forEach(e => e.remove()); if (val) place(f, make(f, tag, val === true ? {} : val), FONT); };
      if ('b' in diff) put('b', !!diff.b); if ('i' in diff) put('i', !!diff.i); if ('st' in diff) put('strike', !!diff.st); if ('u' in diff) put('u', !!diff.u);
      if ('fs' in diff) put('sz', { val: diff.fs || 11 });
      if ('color' in diff) put('color', diff.color ? { rgb: argb(diff.color) } : { theme: 1 });
      if ('ff' in diff) { put('name', { val: diff.ff || 'Calibri' }); put('scheme', null); put('family', null); }
      xf.setAttribute('fontId', push(p, f)); xf.setAttribute('applyFont', 1);
    }
    if (any('bg')) {
      const p = list('fills'), f = make(p, 'fill'), pf = add(f, 'patternFill', { patternType: diff.bg ? 'solid' : 'none' });
      if (diff.bg) { add(pf, 'fgColor', { rgb: argb(diff.bg) }); add(pf, 'bgColor', { indexed: 64 }); }
      xf.setAttribute('fillId', diff.bg ? push(p, f) : 0); xf.setAttribute('applyFill', 1);
    }
    if (any('bt', 'bb', 'bl', 'br', 'bcol')) {
      const [p, b] = clone('borders', 'borderId');
      for (const [k, side] of [['bl', 'left'], ['br', 'right'], ['bt', 'top'], ['bb', 'bottom']]) {
        if (!(k in diff) && !('bcol' in diff && want[k])) continue;
        const e = make(b, side, { style: want[k] || null }), old = kid(b, side); if (want[k]) add(e, 'color', { rgb: argb(want.bcol) });
        if (old) old.replaceWith(e); else place(b, e, ['start', 'left', 'end', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal']);
      }
      xf.setAttribute('borderId', push(p, b)); xf.setAttribute('applyBorder', 1);
    }
    if (any('al', 'wrap', 'va', 'rot', 'ind')) {
      const a = kid(xf, 'alignment') || xf.insertBefore(make(xf, 'alignment'), xf.firstElementChild);
      if ('al' in diff) setAttr(a, 'horizontal', diff.al); if ('wrap' in diff) setAttr(a, 'wrapText', diff.wrap ? 1 : null);
      if ('va' in diff) setAttr(a, 'vertical', diff.va === 'middle' ? 'center' : diff.va);
      if ('rot' in diff) setAttr(a, 'textRotation', { up: 90, down: 180, v: 255 }[diff.rot]); if ('ind' in diff) setAttr(a, 'indent', diff.ind);
      xf.setAttribute('applyAlignment', 1);
    }
    if (any('fmt', 'dec', 'nf')) { const c = numFmt(dated ? { fmt: 'date' } : want); xf.setAttribute('numFmtId', c ? code(c) : 0); xf.setAttribute('applyNumberFormat', 1); }
    const n = push(xfs, xf); cache.set(ck, n); return n;
  }
  function dxf(f) { // the look of a conditional rule
    let p = list('dxfs'); if (!p) p = place(root, make(root, 'dxfs'), ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst']);
    const d = make(p, 'dxf');
    if (f.color || f.b) { const e = add(d, 'font'); if (f.b) add(e, 'b'); if (f.color) add(e, 'color', { rgb: argb(f.color) }); }
    if (f.bg) { const e = add(add(d, 'fill'), 'patternFill', { patternType: 'solid' }); add(e, 'fgColor', { rgb: argb(f.bg) }); add(e, 'bgColor', { rgb: argb(f.bg) }); }
    return push(p, d);
  }
  return { index, dxf };
}

/* ---------- replaying inserted / deleted lines ---------- */
const shiftRef = (ref, axis, at, n) => ref.split(/\s+/).filter(Boolean).map(x => {
  const g = parseArea(x); if (!g) return x;
  if (axis === 'r' ? g.cols : g.rows) return x;
  const s = axis === 'r' ? adjustSpan(g.r1, g.r2, at, n) : adjustSpan(g.c1, g.c2, at, n); if (!s) return '';
  if (g.cols) return colName(s[0]) + ':' + colName(s[1]); if (g.rows) return (s[0] + 1) + ':' + (s[1] + 1);
  return areaStr(axis === 'r' ? { ...g, r1: s[0], r2: s[1] } : { ...g, c1: s[0], c2: s[1] });
}).filter(Boolean).join(' ');

async function shiftFile(book, op) {
  const { axis, at, n } = op, S = book.base.find(s => s.sid === op.sid), P = book.parts.get(op.sid); if (!S || !P) return;
  const ws = P.ws, text = (el, on) => { const t = el.textContent, x = adjustRefs(t, axis, at, n, on, S.name); if (x !== t) el.textContent = x; };
  // formulas outside the grid, in every sheet and chart
  for (const [sid, { ws: w }] of book.parts) {
    const on = sid === op.sid;
    for (const t of ['formula', 'formula1', 'formula2', 'f']) for (const e of deep(w, t)) if (e.parentNode.localName !== 'c') text(e, on);
  }
  for (const d of book.charts) for (const e of deep(d, 'f')) text(e, false);
  for (const e of deep(book.wb, 'definedName')) text(e, false);
  // the grid
  const data = kid(ws, 'sheetData');
  for (const row of kids(data, 'row')) {
    row.removeAttribute('spans');
    const r = +row.getAttribute('r') - 1; let nr = r;
    if (axis === 'r') { const x = adjustSpan(r, r, at, n); if (!x) { row.remove(); continue; } nr = x[0]; if (nr === r) continue; row.setAttribute('r', nr + 1); }
    for (const c of kids(row, 'c')) {
      const a = parseArea(c.getAttribute('r')); let nc = a.c1;
      if (axis === 'c') { const x = adjustSpan(nc, nc, at, n); if (!x) { c.remove(); continue; } nc = x[0]; }
      c.setAttribute('r', addr(nr, nc));
    }
  }
  for (const f of deep(data, 'f')) if (f.hasAttribute('ref') && f.getAttribute('t') === 'array') { const x = shiftRef(f.getAttribute('ref'), axis, at, n); if (x) f.setAttribute('ref', x); }
  kid(ws, 'dimension')?.remove();
  if (axis === 'c') for (const c of kids(kid(ws, 'cols'), 'col')) { const x = adjustSpan(c.getAttribute('min') - 1, c.getAttribute('max') - 1, at, n); if (!x) c.remove(); else { c.setAttribute('min', x[0] + 1); c.setAttribute('max', Math.min(16384, x[1] + 1)); } }
  // everything that names a range
  const drop = (el) => { const p = el.parentNode; el.remove(); if (p !== ws && !p.children.length) p.remove(); };
  for (const [tag, attr] of [['mergeCell', 'ref'], ['conditionalFormatting', 'sqref'], ['dataValidation', 'sqref'], ['hyperlink', 'ref'], ['autoFilter', 'ref'], ['sortState', 'ref'], ['sortCondition', 'ref'], ['protectedRange', 'sqref'], ['ignoredError', 'sqref']]) {
    for (const e of deep(ws, tag)) if (e.hasAttribute(attr)) { const x = shiftRef(e.getAttribute(attr), axis, at, n); if (x) e.setAttribute(attr, x); else drop(e); }
  }
  for (const e of deep(ws, 'sqref')) { const x = shiftRef(e.textContent, axis, at, n); if (x) e.textContent = x; else drop(e.parentNode); } // x14 rules, sparklines
  for (const e of deep(ws, 'selection')) e.remove();
  for (const e of deep(ws, axis === 'r' ? 'rowBreaks' : 'colBreaks')) for (const b of kids(e, 'brk')) { const x = adjustSpan(+b.getAttribute('id'), +b.getAttribute('id'), at, n); if (x) b.setAttribute('id', x[0]); else b.remove(); }
  if (deep(ws, 'autoFilter').length && axis === 'c') deep(ws, 'filterColumn').forEach(e => e.remove());
  // parts that hang off the sheet
  for (const rel of P.rels) {
    if (rel.type === 'table') shiftTable(await book.pkg.doc(rel.path), axis, at, n);
    else if (rel.type === 'drawing') for (const e of [...deep(await book.pkg.doc(rel.path), 'from'), ...deep(await book.pkg.doc(rel.path), 'to')]) {
      const i = kid(e, axis === 'r' ? 'row' : 'col'), v = i ? +i.textContent : 0; if (i && v >= at) i.textContent = n > 0 ? v + n : Math.max(at, v + n);
    }
    else if (rel.type === 'comments' || rel.type === 'threadedComment') for (const e of [...deep(await book.pkg.doc(rel.path), 'comment'), ...deep(await book.pkg.doc(rel.path), 'threadedComment')]) { const x = shiftRef(e.getAttribute('ref'), axis, at, n); if (x) e.setAttribute('ref', x); else e.remove(); }
    else if (rel.type === 'vmlDrawing') {
      const t = axis === 'r' ? 'Row' : 'Column';
      book.pkg.zip.file(rel.path, (await book.pkg.text(rel.path)).replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (sh) => {
        const m = new RegExp(`<x:${t}>\\s*(\\d+)\\s*</x:${t}>`).exec(sh); if (!m) return sh;
        const x = adjustSpan(+m[1], +m[1], at, n); return x ? sh.replace(m[0], `<x:${t}>${x[0]}</x:${t}>`) : '';
      }));
    } else if (rel.type === 'pivotTable') {
      const loc = deep(await book.pkg.doc(rel.path), 'location')[0], g = parseArea(loc.getAttribute('ref')), [a, b] = axis === 'r' ? [g.r1, g.r2] : [g.c1, g.c2];
      if (n > 0 ? at > a && at <= b : at <= b && at - n > a) throw new Error('This edit crosses a pivot table');
      loc.setAttribute('ref', shiftRef(loc.getAttribute('ref'), axis, at, n));
    }
  }
  for (const d of book.pivots) for (const e of deep(d, 'worksheetSource')) if (e.getAttribute('sheet') === S.name && e.hasAttribute('ref')) { const x = shiftRef(e.getAttribute('ref'), axis, at, n); if (x) e.setAttribute('ref', x); }
  shiftLines(book.base, S, axis, at, n);
}

function shiftTable(doc, axis, at, n) {
  const t = doc.documentElement, g = parseArea(t.getAttribute('ref')), end = at - n - 1; // last deleted line
  if (axis === 'r') {
    const head = t.getAttribute('headerRowCount') !== '0', total = +t.getAttribute('totalsRowCount') > 0;
    if (n < 0 && ((head && at <= g.r1 && end >= g.r1) || (total && at <= g.r2 && end >= g.r2) || g.r2 - g.r1 + 1 - Math.max(0, Math.min(end, g.r2) - Math.max(at, g.r1) + 1) < 1 + head + total)) throw new Error('This edit removes a table\'s header or last row');
  } else {
    const cols = kid(t, 'tableColumns');
    if (n < 0) {
      if (at <= g.c1 && end >= g.c2) throw new Error('This edit removes a table');
      kids(cols, 'tableColumn').slice(Math.max(0, at - g.c1), Math.max(0, end - g.c1 + 1)).forEach(e => e.remove());
    } else if (at > g.c1 && at <= g.c2) {
      const list = kids(cols, 'tableColumn'), names = new Set(list.map(e => e.getAttribute('name').toLowerCase())); let id = Math.max(...list.map(e => +e.getAttribute('id'))), k = 1;
      for (let i = 0; i < n; i++) { while (names.has('column' + k)) k++; names.add('column' + k); cols.insertBefore(make(cols, 'tableColumn', { id: ++id, name: 'Column' + k }), list[at - g.c1]); }
    }
    cols.setAttribute('count', kids(cols, 'tableColumn').length);
    deep(t, 'filterColumn').forEach(e => e.remove()); kid(t, 'sortState')?.remove();
  }
  for (const e of [t, ...deep(t, 'autoFilter'), ...deep(t, 'sortState'), ...deep(t, 'sortCondition')]) { const x = shiftRef(e.getAttribute('ref'), axis, at, n); if (x) e.setAttribute('ref', x); else e.remove(); }
}

/* ---------- one sheet ---------- */
function gridOf(ws) {
  const data = need(ws, 'sheetData'), rows = new Map(), cells = new Map();
  let lastRow = -1;
  for (const row of kids(data, 'row')) {
    const r = row.hasAttribute('r') ? row.getAttribute('r') - 1 : lastRow + 1; lastRow = r; row.setAttribute('r', r + 1); rows.set(r, row);
    let lastC = -1; for (const c of kids(row, 'c')) { const k = c.hasAttribute('r') ? parseArea(c.getAttribute('r')).c1 : lastC + 1; lastC = k; c.setAttribute('r', addr(r, k)); cells.set(r + ',' + k, c); }
  }
  const col = (c) => parseArea(c.getAttribute('r')).c1;
  const row = (r) => {
    if (rows.has(r)) return rows.get(r);
    const el = make(data, 'row', { r: r + 1 }); let next = null;
    for (let x = data.lastElementChild; x && x.getAttribute('r') - 1 > r; x = x.previousElementSibling) next = x;
    data.insertBefore(el, next); rows.set(r, el); return el;
  };
  const cell = (r, c) => {
    const k = r + ',' + c; if (cells.has(k)) return cells.get(k);
    const p = row(r), el = make(p, 'c', { r: addr(r, c) }); let next = null;
    p.removeAttribute('spans');
    for (let x = p.lastElementChild; x && (x.localName !== 'c' || col(x) > c); x = x.previousElementSibling) next = x;
    p.insertBefore(el, next); cells.set(k, el); return el;
  };
  return { rows, cells, row, cell, drop(k) { cells.get(k)?.remove(); cells.delete(k); } };
}
/** Style a new cell would take from its row or column. */
function inherited(ws, grid, r, c) {
  const row = grid.rows.get(r); if (row && isOn(row.getAttribute('customFormat')) && row.hasAttribute('s')) return +row.getAttribute('s');
  const col = kids(kid(ws, 'cols'), 'col').find(x => c + 1 >= +x.getAttribute('min') && c + 1 <= +x.getAttribute('max')); return +col?.getAttribute('style') || 0;
}
function setValue(c, v, formula) { // formula: the <f> to keep, or null
  for (const e of Array.from(c.children)) if (e !== formula && e.localName !== 'extLst') e.remove();
  c.removeAttribute('t'); if (!formula) { c.removeAttribute('cm'); c.removeAttribute('vm'); }
  if (v === '' && !formula) return;
  if (v && v.err) { c.setAttribute('t', 'e'); add(c, 'v').textContent = v.err; return; }
  if (typeof v === 'number' && !Number.isFinite(v)) { c.setAttribute('t', 'e'); add(c, 'v').textContent = '#NUM!'; return; }
  if (typeof v === 'number') { add(c, 'v').textContent = String(v); return; }
  if (typeof v === 'boolean') { c.setAttribute('t', 'b'); add(c, 'v').textContent = v ? '1' : '0'; return; }
  const text = String(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  if (formula) { c.setAttribute('t', 'str'); add(c, 'v').textContent = text; return; }
  c.setAttribute('t', 'inlineStr'); const t = add(add(c, 'is'), 't'); t.textContent = text;
  if (/^\s|\s$|\n/.test(text)) t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
}
const cachedOf = (c, shared) => { const v = kid(c, 'v')?.textContent; if (v == null) return undefined; const t = c.getAttribute('t'); return t === 'str' || t === 's' ? (t === 's' ? shared : v) : t === 'b' ? v === '1' : t === 'e' ? { err: v } : +v; };
const near = (a, b) => a === b || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b)));

function patchCells(P, sh, base, book, model) {
  const { ws } = P, grid = P.grid = gridOf(ws), keys = new Set([...Object.keys(base.cells), ...Object.keys(sh.cells)]);
  const val = (cl) => (cl && cl.v && typeof cl.v === 'object' && 'date' in cl.v ? cl.v.date : cl?.v ?? '');
  const edits = [];
  for (const k of keys) {
    const a = base.cells[k], b = sh.cells[k], c = grid.cells.get(k);
    const f = c && kid(c, 'f'), raw = a?.f, value = val(a) !== val(b), moved = !value && isF(b?.v) && raw && f && f.textContent && raw !== f.textContent;
    if (value || moved || !same(a?.s, b?.s) || (b && b.v && typeof b.v === 'object' && !same(a?.v, b.v))) edits.push([k, a, b, value, moved]);
  }
  // A formula written once for many cells: give each its own copy before touching any of them.
  if (book.ops.length || edits.some(([k, , , value]) => value && kid(grid.cells.get(k), 'f')?.getAttribute('t') === 'shared')) {
    for (const [k, c] of grid.cells) { const f = kid(c, 'f'); if (f?.getAttribute('t') !== 'shared') continue; const raw = base.cells[k]?.f; if (!raw) throw new Error('Shared formula without text'); ['t', 'ref', 'si'].forEach(x => f.removeAttribute(x)); f.textContent = raw; }
  }
  for (const [k, a, b, value, moved] of edits) {
    const [r, c] = k.split(',').map(Number), old = grid.cells.get(k), wasArray = kid(old, 'f')?.getAttribute('t') === 'array' ? parseArea(kid(old, 'f').getAttribute('ref')) : null;
    if (!b) { if (old) grid.drop(k); }
    else {
      const from = a ? undefined : old ? +old.getAttribute('s') || 0 : inherited(ws, grid, r, c);
      const s = book.styles.index(b.s, from, b.v), el = old || grid.cell(r, c);
      setAttr(el, 's', s || null);
      if (value || moved) {
        let f = null;
        if (isF(b.v)) {
          f = moved || !value ? kid(el, 'f') : null;
          if (!f) { f = make(el, 'f'); kid(el, 'f')?.remove(); el.insertBefore(f, el.firstChild); }
          f.textContent = moved ? a.f : model.xlfn(b.v.slice(1));
        }
        setValue(el, isF(b.v) ? model.result(sh, r, c) : val(b), f);
      }
    }
    if (wasArray && (value || !b)) for (let i = wasArray.r1; i <= wasArray.r2; i++) for (let j = wasArray.c1; j <= wasArray.c2; j++) if ((i !== r || j !== c) && !sh.cells[i + ',' + j]) grid.drop(i + ',' + j);
  }
  return edits.length;
}

/** Fresh results for formulas whose inputs changed (Excel recalculates anyway; other viewers show these). */
function patchResults(P, sh, model) {
  for (const k in sh.cells) {
    if (!isF(sh.cells[k].v)) continue;
    const [r, c] = k.split(',').map(Number), el = P.grid.cells.get(k), f = kid(el, 'f'); if (!f) continue;
    const v = model.result(sh, r, c), old = cachedOf(el);
    if (v && v.err ? old?.err !== v.err && !model.unsure(sh, r, c) : !near(v, old)) setValue(el, v, f);
  }
  for (const g of model.arrays(sh)) {
    const f = kid(P.grid.cells.get(g.r + ',' + g.c), 'f'); if (!f) continue;
    const old = f.getAttribute('t') === 'array' ? parseArea(f.getAttribute('ref')) : null;
    f.setAttribute('t', 'array'); f.setAttribute('ref', areaStr({ r1: g.r, c1: g.c, r2: g.r + g.h - 1, c2: g.c + g.w - 1 }));
    g.rows.forEach((row, i) => row.forEach((v, j) => { if (i || j) setValue(P.grid.cell(g.r + i, g.c + j), v, null); }));
    if (old) for (let i = old.r1; i <= old.r2; i++) for (let j = old.c1; j <= old.c2; j++) if ((i >= g.r + g.h || j >= g.c + g.w) && !sh.cells[i + ',' + j]) P.grid.drop(i + ',' + j);
  }
}

function patchLines(P, sh, base, model) {
  const { ws, grid } = P, filtered = model.hiddenRows(sh);
  const now = (r) => !!sh.hidR[r] || filtered.has(r), was = (r) => isOn(grid.rows.get(r)?.getAttribute('hidden'));
  const rows = new Set([...Object.keys(base.rowH), ...Object.keys(sh.rowH), ...Object.keys(sh.hidR), ...filtered, ...[...grid.rows.keys()].filter(was)].map(Number));
  for (const r of rows) {
    if (sh.rowH[r] !== base.rowH[r]) { const el = grid.row(r); setAttr(el, 'ht', sh.rowH[r] ? Math.round(sh.rowH[r] * 75) / 100 : null); setAttr(el, 'customHeight', sh.rowH[r] ? 1 : null); }
    if (now(r) !== was(r)) setAttr(grid.row(r), 'hidden', now(r) ? 1 : null);
  }
  const cols = new Set([...Object.keys(base.colW), ...Object.keys(sh.colW), ...Object.keys(base.hidC), ...Object.keys(sh.hidC)].map(Number));
  for (const c of cols) {
    const w = sh.colW[c] !== base.colW[c], h = !!sh.hidC[c] !== !!base.hidC[c]; if (!w && !h) continue;
    const parent = need(ws, 'cols'), n = c + 1; let el = kids(parent, 'col').find(x => n >= +x.getAttribute('min') && n <= +x.getAttribute('max'));
    if (!el) { el = make(parent, 'col', { min: n, max: n, width: 9.14 }); parent.insertBefore(el, kids(parent, 'col').find(x => +x.getAttribute('min') > n) || null); }
    else { // split the group this column belongs to
      const lo = +el.getAttribute('min'), hi = +el.getAttribute('max');
      if (lo < n) { const x = el.cloneNode(true); x.setAttribute('max', n - 1); parent.insertBefore(x, el); }
      if (hi > n) { const x = el.cloneNode(true); x.setAttribute('min', n + 1); parent.insertBefore(x, el.nextSibling); }
      el.setAttribute('min', n); el.setAttribute('max', n);
    }
    if (w) { setAttr(el, 'width', sh.colW[c] ? Math.round(((sh.colW[c] - 5) / 7) * 100) / 100 : 9.14); setAttr(el, 'customWidth', sh.colW[c] ? 1 : null); }
    if (h) setAttr(el, 'hidden', sh.hidC[c] ? 1 : null);
  }
}

function patchSettings(P, sh, base, book, model) {
  const { ws } = P, changed = (k) => !same(sh[k], base[k]);
  if (changed('merges')) {
    kid(ws, 'mergeCells')?.remove();
    if (sh.merges.length) { const m = need(ws, 'mergeCells'); m.setAttribute('count', sh.merges.length); sh.merges.forEach(g => add(m, 'mergeCell', { ref: areaStr(g) })); }
  }
  if (changed('freezeR') || changed('freezeC')) {
    const v = kid(need(ws, 'sheetViews'), 'sheetView') || add(kid(ws, 'sheetViews'), 'sheetView', { workbookViewId: 0 });
    kid(v, 'pane')?.remove(); kids(v, 'selection').forEach(e => e.remove());
    const r = +sh.freezeR || 0, c = +sh.freezeC || 0;
    if (r || c) v.insertBefore(make(v, 'pane', { xSplit: c || null, ySplit: r || null, topLeftCell: addr(r, c), activePane: r && c ? 'bottomRight' : r ? 'bottomLeft' : 'topRight', state: 'frozen' }), v.firstChild);
  }
  if (changed('tabColor')) { const pr = need(ws, 'sheetPr'); kid(pr, 'tabColor')?.remove(); if (sh.tabColor) pr.insertBefore(make(pr, 'tabColor', { rgb: argb(sh.tabColor) }), pr.firstChild); }
  if (changed('protect')) {
    kid(ws, 'sheetProtection')?.remove();
    if (sh.protect) { const e = need(ws, 'sheetProtection'); setAttr(e, 'password', sh.protect.pw ? model.hash(sh.protect.pw) : null); for (const k of ['sheet', 'objects', 'scenarios']) e.setAttribute(k, 1); }
  }
  if (changed('filter')) {
    kids(ws, 'autoFilter').forEach(e => e.remove());
    const i = book.sheetEls().findIndex(e => e === P.el);
    deep(book.wb, 'definedName').filter(e => e.getAttribute('name') === '_xlnm._FilterDatabase' && +e.getAttribute('localSheetId') === i).forEach(e => e.remove());
    if (sh.filter) need(ws, 'autoFilter').setAttribute('ref', areaStr({ r1: sh.filter.r, c1: sh.filter.c1, r2: Math.max(sh.filter.r2 ?? 0, ...Object.keys(sh.cells).map(k => +k.split(',')[0])), c2: sh.filter.c2 }));
  }
  if (changed('dv')) {
    const gone = base.dv.filter(x => !sh.dv.some(y => same(x, y))), fresh = sh.dv.filter(x => !base.dv.some(y => same(x, y))); let box = kid(ws, 'dataValidations');
    for (const d of kids(box, 'dataValidation')) { // one entry can cover several ranges: drop only the changed ones
      const rules = dvRules(d); if (!rules.some(r => gone.some(g => same(g, r)))) continue;
      const left = rules.filter(r => !gone.some(g => same(g, r))).map(r => areaStr(r.g)); if (left.length) d.setAttribute('sqref', left.join(' ')); else d.remove();
    }
    if (fresh.length) { box = need(ws, 'dataValidations'); fromStr(ws, fresh.map(model.dvXml).join('')).forEach(e => box.appendChild(e)); }
    if (box) { const n = kids(box, 'dataValidation').length; if (n) box.setAttribute('count', n); else box.remove(); }
  }
  if (changed('cf')) {
    const sign = (e) => { const c = e.cloneNode(true); c.removeAttribute('dxfId'); c.removeAttribute('priority'); return c.localName + Array.from(c.attributes).map(a => a.name + a.value).sort() + Array.from(c.children).map(x => x.localName + x.textContent + Array.from(x.attributes).map(a => a.value)); };
    const strip = ({ _st, ...x }) => x, gone = base.cf.filter(x => !sh.cf.some(y => same(strip(x), strip(y)))), fresh = sh.cf.filter(x => !base.cf.some(y => same(strip(x), strip(y))));
    for (const rule of gone) for (const w of fromStr(ws, model.cfXml(rule, -1, 1))) {
      const s = sign(w.firstElementChild), hit = kids(ws, 'conditionalFormatting').filter(e => e.getAttribute('sqref') === w.getAttribute('sqref')).flatMap(e => kids(e, 'cfRule')).find(e => sign(e) === s);
      if (hit) { const p = hit.parentNode; hit.remove(); if (!kid(p, 'cfRule')) p.remove(); }
    }
    let prio = Math.max(0, ...deep(ws, 'cfRule').map(e => +e.getAttribute('priority') || 0));
    for (const rule of fresh) for (const e of fromStr(ws, model.cfXml(rule, rule.fmt ? book.styles.dxf(rule.fmt) : -1, ++prio))) place(ws, e, ORDER);
  }
  if (changed('print')) {
    const p = sh.print, po = need(ws, 'printOptions'); setAttr(po, 'gridLines', p.grid ? 1 : null); setAttr(po, 'horizontalCentered', p.center ? 1 : null); if (!po.attributes.length) po.remove();
    if (p.orient || p.paper || p.fit) {
      const ps = need(ws, 'pageSetup'), fit = p.fit && p.fit !== 'none';
      if (p.paper) ps.setAttribute('paperSize', model.paper(p.paper)); if (p.orient) ps.setAttribute('orientation', p.orient);
      setAttr(ps, 'fitToWidth', fit ? 1 : null); setAttr(ps, 'fitToHeight', fit ? (p.fit === 'width' ? 0 : 1) : null);
      const pr = need(ws, 'sheetPr'); let up = kid(pr, 'pageSetUpPr'); if (fit && !up) up = add(pr, 'pageSetUpPr'); if (up) setAttr(up, 'fitToPage', fit ? 1 : null);
    }
  }
}

/** Notes and links of the cells that changed. */
async function patchNotes(P, sh, base, book) {
  const { ws } = P, { pkg } = book, keys = [...new Set([...Object.keys(base.cells), ...Object.keys(sh.cells)])];
  const links = keys.filter(k => base.cells[k]?.l !== sh.cells[k]?.l), notes = keys.filter(k => (base.cells[k]?.n || '') !== (sh.cells[k]?.n || ''));
  const at = (k) => addr(...k.split(',').map(Number));
  for (const k of links) {
    const ref = at(k); kids(kid(ws, 'hyperlinks'), 'hyperlink').filter(e => e.getAttribute('ref') === ref).forEach(e => e.remove());
    const l = sh.cells[k]?.l; if (!l) continue;
    const e = add(need(ws, 'hyperlinks'), 'hyperlink', { ref });
    if (l[0] === '#') e.setAttribute('location', l.slice(1)); else e.setAttributeNS(REL, 'r:id', await pkg.relate(P.path, 'hyperlink', l, true));
  }
  const box = kid(ws, 'hyperlinks'); if (box && !box.children.length) box.remove();
  if (!notes.length) return;
  let com = P.rels.find(r => r.type === 'comments'), vml = P.rels.find(r => r.type === 'vmlDrawing' && r.id === kid(ws, 'legacyDrawing')?.getAttributeNS(REL, 'id'));
  if (!com) {
    const path = pkg.free('xl/comments#.xml'); pkg.put(path, `<comments xmlns="${NS}"><authors><author>OfficeMate</author></authors><commentList/></comments>`);
    await pkg.type(path, APP + 'comments+xml'); await pkg.relate(P.path, 'comments', path); com = { path };
  }
  if (!vml) {
    const path = pkg.free('xl/drawings/vmlDrawing#.vml');
    pkg.zip.file(path, '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></xml>');
    await pkg.defaultType('vml', 'application/vnd.openxmlformats-officedocument.vmlDrawing');
    need(ws, 'legacyDrawing').setAttributeNS(REL, 'r:id', await pkg.relate(P.path, 'vmlDrawing', path)); vml = { path };
  }
  const root = (await pkg.doc(com.path)).documentElement, list = kid(root, 'commentList'); let shapes = await pkg.text(vml.path);
  for (const k of notes) {
    const ref = at(k), [r, c] = k.split(',').map(Number), n = sh.cells[k]?.n || ''; let e = kids(list, 'comment').find(x => x.getAttribute('ref') === ref);
    const shape = new RegExp(`<v:shape\\b(?:(?!</v:shape>)[\\s\\S])*?<x:Row>\\s*${r}\\s*</x:Row>\\s*<x:Column>\\s*${c}\\s*</x:Column>[\\s\\S]*?</v:shape>`);
    if (!n) { e?.remove(); shapes = shapes.replace(shape, ''); continue; }
    if (!e) {
      e = make(list, 'comment', { ref, authorId: 0 }); list.appendChild(e);
      shapes = shapes.replace(/<\/xml>\s*$/, `<v:shape id="_x0000_s${9000 + r * 64 + c}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:2pt;width:140pt;height:70pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${r}, 2, ${c + 3}, 60, ${r + 4}, 5</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape></xml>`);
    }
    kid(e, 'text')?.remove(); const t = add(add(add(e, 'text'), 'r'), 't'); t.textContent = n; t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
  }
  pkg.zip.file(vml.path, shapes);
}

/** A table's column names must equal its header cells, or Excel "repairs" the file. */
async function patchTables(P, sh, base, book) {
  for (const rel of P.rels.filter(r => r.type === 'table')) {
    const t = (await book.pkg.doc(rel.path)).documentElement; if (t.getAttribute('headerRowCount') === '0') continue;
    const g = parseArea(t.getAttribute('ref')), cols = kids(kid(t, 'tableColumns'), 'tableColumn'), names = cols.map(e => e.getAttribute('name'));
    cols.forEach((e, i) => {
      const k = g.r1 + ',' + (g.c1 + i), v = sh.cells[k]?.v; if (same(base.cells[k]?.v, v) && v != null && v !== '') return;
      const text = v == null || v === '' || typeof v === 'object' || isF(v) ? '' : String(v), old = names[i];
      if (text && !names.some((n, j) => j !== i && n.toLowerCase() === text.toLowerCase())) {
        names[i] = text; e.setAttribute('name', text);
        const cut = (f) => { if (f.textContent.includes(`[${old}]`)) f.textContent = f.textContent.split(`[${old}]`).join(`[${text}]`); };
        for (const { ws } of book.parts.values()) deep(ws, 'f').forEach(cut); deep(t, 'calculatedColumnFormula').forEach(cut);
      } else setValue(P.grid.cell(g.r1, g.c1 + i), old, null);
    });
  }
}

/** Charts carry a copy of their numbers; keep it in step with the cells. */
function patchCharts(book, sheets, model) {
  for (const d of book.charts) for (const f of deep(d, 'f')) {
    const m = /^(?:'((?:[^']|'')+)'|([^'!,()]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/i.exec(f.textContent.trim()), box = f.parentNode, data = m && (kid(box, 'numCache') || kid(box, 'strCache')); if (!data) continue;
    const sh = sheets.find(s => s.name === (m[1]?.replace(/''/g, "'") || m[2])), g = parseArea(m[3]); if (!sh || (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 5000) continue;
    const num = data.localName === 'numCache', vals = []; let bad = false;
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const v = model.result(sh, r, c); if (v && v.err) bad = true; vals.push(v); }
    if (bad) continue;
    kids(data, 'pt').forEach(e => e.remove()); const count = kid(data, 'ptCount'); if (count) count.setAttribute('val', vals.length);
    const ext = kid(data, 'extLst');
    vals.forEach((v, i) => { if (v === '' || (num && typeof v !== 'number')) return; const pt = make(data, 'pt', { idx: i }); add(pt, 'v').textContent = String(v); data.insertBefore(pt, ext); });
  }
}

/* ---------- everything ---------- */
/**
 * src:   { buf, base: [sheet models as opened], styles: { xfIndex: JSON of the app style }, macro }
 * model: what the editor has now, see excel.js
 */
export async function patchXlsx(src, model) {
  const pkg = await openPackage(src.buf), wb = await pkg.doc('xl/workbook.xml'), styles = await pkg.doc('xl/styles.xml');
  if (!wb || !styles || wb.documentElement.namespaceURI !== NS) throw new Error('Unusual workbook'); // e.g. the strict variant
  if (deep(wb, 'workbookProtection').some(e => isOn(e.getAttribute('lockStructure'))) && !same(model.sheets.map(s => [s.sid, s.name]), src.base.map(s => [s.sid, s.name]))) deep(wb, 'workbookProtection')[0].remove();
  const box = deep(wb, 'sheets')[0], wbRels = await pkg.rels('xl/workbook.xml'), base = JSON.parse(JSON.stringify(src.base)), ops = model.ops;
  const book = { pkg, wb, base, ops, parts: new Map(), charts: [], pivots: [], styles: styleBook(styles, src, model.numFmt), sheetEls: () => Array.from(box.children) };
  const files = Object.keys(pkg.zip.files);
  for (const p of files.filter(p => /^xl\/charts\/chart[^/]*\.xml$/.test(p))) book.charts.push(await pkg.doc(p));
  for (const p of files.filter(p => /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/.test(p))) book.pivots.push(await pkg.doc(p));
  const before = book.sheetEls();
  const partOf = async (el) => { const rel = wbRels.find(r => r.id === el.getAttributeNS(REL, 'id')); if (rel?.type !== 'worksheet') return null; const d = await pkg.doc(rel.path); return { el, rel, path: rel.path, ws: d.documentElement, rels: await pkg.rels(rel.path) }; };
  for (const b of base) { const el = before.find(e => e.getAttribute('name') === b.name), P = el && await partOf(el); if (P) book.parts.set(b.sid, P); }

  for (const op of ops) await shiftFile(book, op);
  for (const sh of model.sheets) { // renamed sheets
    const b = base.find(x => x.sid === sh.sid); if (!b || b.name === sh.name) continue;
    const from = b.name, fix = (e) => { const x = renameRefs(e.textContent, from, sh.name); if (x !== e.textContent) e.textContent = x; };
    for (const { ws } of book.parts.values()) for (const t of ['formula', 'formula1', 'formula2', 'f']) deep(ws, t).forEach(fix);
    book.charts.forEach(d => deep(d, 'f').forEach(fix)); deep(wb, 'definedName').forEach(fix);
    book.pivots.forEach(d => deep(d, 'worksheetSource').forEach(e => { if (e.getAttribute('sheet') === from) e.setAttribute('sheet', sh.name); }));
    book.parts.get(sh.sid)?.el.setAttribute('name', sh.name); renameSheet(base, b, sh.name);
  }

  const addSheet = async (name, state) => {
    const path = pkg.free('xl/worksheets/sheet#.xml'); pkg.put(path, `<worksheet xmlns="${NS}" xmlns:r="${REL}"><sheetData/></worksheet>`);
    await pkg.type(path, APP + 'worksheet+xml');
    const el = add(box, 'sheet', { name, sheetId: Math.max(0, ...book.sheetEls().map(e => +e.getAttribute('sheetId') || 0)) + 1, state });
    el.setAttributeNS(REL, 'r:id', await pkg.relate('xl/workbook.xml', 'worksheet', path));
    return { el, path, ws: (await pkg.doc(path)).documentElement, rels: [] };
  };
  const removeSheet = async (el) => {
    const rel = wbRels.find(r => r.id === el.getAttributeNS(REL, 'id')); el.remove(); if (!rel) return;
    rel.el.remove(); pkg.drop(rel.path); pkg.drop(relsPath(rel.path)); await pkg.type(rel.path, null);
  };

  const empty = { cells: {}, colW: {}, rowH: {}, hidR: {}, hidC: {}, merges: [], cf: [], dv: [], print: {}, freezeR: false, freezeC: false };
  let touched = ops.length; const work = [];
  for (const sh of model.sheets) {
    let P = book.parts.get(sh.sid), b = base.find(x => x.sid === sh.sid) || empty;
    if (!P) { P = await addSheet(sh.name); b = empty; touched++; }
    work.push([sh, P, b]);
  }
  for (const [sh, P, b] of work) { P.sh = sh; touched += patchCells(P, sh, b, book, model); }
  for (const [sh, P, b] of work) {
    if (touched) patchResults(P, sh, model);
    patchLines(P, sh, b, model); patchSettings(P, sh, b, book, model);
    await patchNotes(P, sh, b, book); await patchTables(P, sh, b, book);
    kid(P.ws, 'dimension')?.remove();
  }
  for (const b of base) if (!model.sheets.some(s => s.sid === b.sid)) { const P = book.parts.get(b.sid); if (P) { await removeSheet(P.el); touched++; } }

  // Sheets the app does not list (hidden settings, chart sheets) keep their place after the others.
  const own = book.sheetEls().find(e => e.getAttribute('name') === META), wanted = work.map(([, P]) => P.el);
  if (!same(before.filter(e => wanted.includes(e)).map(e => e.getAttribute('name')), wanted.map(e => e.getAttribute('name')))) { const rest = book.sheetEls().filter(e => !wanted.includes(e)); [...wanted, ...rest].forEach(e => box.appendChild(e)); }
  if (model.meta) {
    const P = own ? await partOf(own) : await addSheet(META, 'veryHidden'), text = JSON.stringify(model.meta);
    const g = gridOf(P.ws); setValue(g.cell(0, 0), text, null);
  } else if (own) await removeSheet(own);

  // names that belong to one sheet are numbered by its position
  const after = book.sheetEls();
  for (const n of deep(wb, 'definedName')) if (n.hasAttribute('localSheetId')) { const i = after.indexOf(before[+n.getAttribute('localSheetId')]); if (i < 0) n.remove(); else n.setAttribute('localSheetId', i); }
  const names = deep(wb, 'definedNames')[0]; if (names && !names.children.length) names.remove();
  const active = before[+(deep(wb, 'workbookView')[0]?.getAttribute('activeTab') || 0)], first = after.findIndex(e => !e.getAttribute('state') || e.getAttribute('state') === 'visible');
  if (first < 0) after[0].removeAttribute('state');
  for (const v of deep(wb, 'workbookView')) { const i = after.indexOf(active); setAttr(v, 'activeTab', i >= 0 ? i : Math.max(0, first)); v.removeAttribute('firstSheet'); }

  if (touched) {
    patchCharts(book, model.sheets, model);
    const chain = wbRels.find(r => r.type === 'calcChain'); if (chain) { chain.el.remove(); pkg.drop(chain.path); await pkg.type(chain.path, null); }
    let pr = deep(wb, 'calcPr')[0];
    if (!pr) { pr = make(wb.documentElement, 'calcPr'); place(wb.documentElement, pr, ['fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups', 'externalReferences', 'definedNames', 'calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'extLst']); }
    pr.setAttribute('fullCalcOnLoad', 1);
  }
  return pkg.bytes();
}
