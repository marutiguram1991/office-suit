// Spreadsheet editor: open .xlsx/.xls/.csv/.ods, formulas, formatting, sheets, sort, charts; save .xlsx/.csv/.pdf.
import XLSX from 'xlsx-js-style';
import { readXlsx } from './xlsx-read.js';
import { shiftLines, renameSheet } from './xlsx-shift.js';
import { cssVal } from '../core/safe.js';
import { readBook } from '../core/sheet-read.js';
import { createShell, tb, sep, sel } from './shell.js';
import { icon, h, esc, toast, pickColor, prompt, form, sheet as actionSheet, confirm, dialog, withLoading, isComposing, inTextField, onEnter } from '../core/ui.js';
import { extOf, baseName, pickFiles, ACCEPT } from '../core/io.js';
import { parse, evaluate, FErr, ERR, isErr, Range, colName, colIndex, addr, parseAddr, formatValue, shiftFormula, adjustRefs, renameRefs, FUNCTION_NAMES, toSerial } from './formula.js';
import { elementToPdf } from './pdf-export.js';
import { FN, CATEGORIES, POPULAR } from './fninfo.js';
import { numberToWords } from '../core/words.js';
import { getSettings } from '../core/store.js';
import * as Flash from './flashfill.js';

const DEF_W = 90, MIN_ROWS = 100, MIN_COLS = 26;
const key = (r, c) => r + ',' + c;
const FMT_OPTS = [['general', 'General'], ['num2', 'Number'], ['int', 'Whole no.'], ['inr', 'Currency ₹'], ['usd', 'Currency $'], ['eur', 'Currency €'], ['gbp', 'Currency £'], ['acct', 'Accounting'], ['percent', 'Percent'], ['frac', 'Fraction'], ['date', 'Short date'], ['ldate', 'Long date'], ['time', 'Time'], ['dtime', 'Date & time'], ['sci', 'Scientific'], ['text', 'Text'], ['custom', 'Custom…']];

function parseInput(raw) {
  if (raw == null) return '';
  if (typeof raw !== 'string') return raw;
  const s = raw.trim();
  if (s === '') return '';
  if (s[0] === "'") return raw.slice(1);
  if (/^(true|false)$/i.test(s)) return s.toUpperCase() === 'TRUE';
  const pct = /^-?[\d,]*\.?\d+%$/.test(s);
  const cleaned = s.replace(/^[₹$€£]/, '').replace(/,(?=\d{2,3}(\D|$))/g, '').replace(/%$/, '');
  if (/^-?\d*\.?\d+(e[+-]?\d+)?$/i.test(cleaned)) { const n = parseFloat(cleaned); return pct ? n / 100 : n; }
  let m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(s);
  if (m) return { date: toSerial(new Date(+m[3], +m[2] - 1, +m[1])) };
  m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (m) return { date: toSerial(new Date(+m[1], +m[2] - 1, +m[3])) };
  return raw;
}

function newSheet(name) { return { name, cells: {}, colW: {}, rowH: {}, rows: MIN_ROWS, cols: MIN_COLS, freezeR: false, freezeC: false, merges: [], hidR: {}, hidC: {}, cf: [], dv: [], print: {} }; }
const fixSheet = (s) => { s.merges ||= []; s.hidR ||= {}; s.hidC ||= {}; s.cf ||= []; s.dv ||= []; s.print ||= {}; return s; };
const META = '_officemate';
// Copied cells live here, outside any one workbook, so they can be pasted into another sheet or another file.
let clip = null;
const BSTYLES = ['thin', 'medium', 'thick', 'double', 'dashed', 'dotted', 'hair', 'mediumDashed'];

/* ---------- import ---------- */
async function loadWorkbook(file, opts) {
  if (opts.template && opts.template.rows) {
    const t = opts.template; const s = newSheet('Sheet1');
    t.rows.forEach((row, r) => row.forEach((v, c) => { if (v !== '' && v != null) s.cells[key(r, c)] = { v: typeof v === 'string' && v[0] === '=' ? v : parseInput(String(v)), s: {} }; }));
    (t.bold || []).forEach(r => { for (let c = 0; c < 10; c++) { const cl = s.cells[key(r, c)]; if (cl) cl.s.b = true; } });
    if (t.bold?.length) { const hr = t.bold[0] === 0 ? 0 : t.bold[1]; for (let c = 0; c < 10; c++) { const cl = s.cells[key(hr, c)]; if (cl) cl.s.bg = '#D9EAD3'; } }
    if (s.cells['0,0'] && t.rows[0].length === 1) s.cells['0,0'].s = { b: true, fs: 16, color: '#1E7145' };
    Object.entries(t.fmt || {}).forEach(([col, f]) => { const c = colIndex(col); for (let r = 0; r < t.rows.length; r++) { const cl = s.cells[key(r, c)]; if (cl) cl.s.fmt = f; } });
    Object.entries(t.widths || {}).forEach(([col, w]) => { s.colW[colIndex(col)] = w; });
    return { sheets: [s], active: 0 };
  }
  if (!file) return { sheets: [newSheet('Sheet1')], active: 0 };
  const ext = extOf(file.name);
  let wb;
  if (ext === 'csv' || ext === 'tsv') wb = await readBook(await file.text(), { type: 'string', raw: false, FS: ext === 'tsv' ? '\t' : undefined });
  let xs = { styles: {}, xf: {}, extra: null, names: {} }, buf = null;
  if (ext === 'csv' || ext === 'tsv') { /* plain text */ } else {
    buf = await file.arrayBuffer();
    wb = await readBook(buf, { type: 'array', cellFormula: true, cellStyles: true, cellNF: true, xlfn: true });
    try { xs = await readXlsx(buf); } catch (e) { console.warn('xlsx styles', e); } // fonts / borders / alignment, which SheetJS does not read
  }
  let meta = {};
  if (wb.Sheets[META]) { try { meta = cleanMeta(JSON.parse(wb.Sheets[META].A1?.v || '{}')); } catch { /* ignore */ } }
  const styleOf = {}, raw = {}; // what each style index of the file means here; each formula as the file has it
  const sheets = wb.SheetNames.filter(n => n !== META && (!xs.extra || xs.extra[n])).map(name => { // chart sheets have no cells to show
    const ws = wb.Sheets[name]; const s = newSheet(name); const sx = xs.styles[name] || {}, xi = xs.xf[name] || {}, fx = raw[name] = {};
    for (const a in sx) if (!ws[a] && styleWorthKeeping(sx[a])) ws[a] = { t: 'z' }; // styled empty cells (borders, fills)
    const range = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { e: { r: 0, c: 0 } };
    for (const k in ws) {
      if (k[0] === '!') continue;
      const cell = ws[k]; const a = XLSX.utils.decode_cell(k);
      if (cell.F && !cell.f) continue; // a cell inside an array formula's result: recomputed (spilled) here
      if (cell.t === 'z') cell.v = '';
      let v = cell.f ? '=' + cell.f.replace(/(?:_xlfn\.)?ANCHORARRAY\(([^()]+)\)/gi, '$1#').replace(/_xlfn\.|_xlws\./gi, '') : cell.t === 'd' ? toSerial(cell.v) : cell.v;
      if (v === undefined || v === null) continue;
      if (cell.t === 'e') v = cell.w || '#N/A';
      const st = {};
      const z = cell.z || '';
      if (typeof z === 'string' && z !== 'General') {
        if (/%/.test(z)) st.fmt = 'percent'; else if (/[dmy]{1,4}[/-]/i.test(z) || /[/-][dmy]/i.test(z)) st.fmt = 'date'; else if (/h+:mm/i.test(z)) st.fmt = 'time';
        else if (z === '@') st.fmt = 'text'; else if (/_\(|\* /.test(z)) st.fmt = 'acct'; else if (/\?\/\?/.test(z)) st.fmt = 'frac';
        else if (/₹|INR/.test(z)) st.fmt = 'inr'; else if (/\$/.test(z)) st.fmt = 'usd'; else if (/€/.test(z)) st.fmt = 'eur'; else if (/£/.test(z)) st.fmt = 'gbp'; else if (z === '#,##0.00' || z === '0.00') st.fmt = 'num2'; else if (z === '#,##0' || z === '0') st.fmt = 'int';
        else if (/E\+/i.test(z)) st.fmt = 'sci'; else { st.fmt = 'custom'; st.nf = z; }
      }
      const cs = sx[k] ? { ...(cell.s || {}), ...sx[k] } : cell.s;
      if (cs) {
        if (cs.font?.sz && Math.abs(cs.font.sz - 11) > 0.1) st.fs = cs.font.sz;
        if (cs.font?.bold || cs.bold) st.b = true;
        if (cs.font?.italic || cs.italic) st.i = true;
        if (cs.font?.underline) st.u = true;
        const fc = cs.font?.color?.rgb; if (fc && fc.length >= 6 && !/^(FF)?000000$/.test(fc)) st.color = '#' + fc.slice(-6);
        const bg = cs.fill?.fgColor?.rgb || cs.fgColor?.rgb; if (bg && bg.length >= 6 && (cs.fill?.patternType || cs.patternType) === 'solid') st.bg = '#' + bg.slice(-6);
        const al = cs.alignment?.horizontal; if (al === 'center' || al === 'right' || al === 'left') st.al = al;
        if (cs.alignment?.wrapText) st.wrap = true;
        const va = cs.alignment?.vertical; if (va === 'top' || va === 'center' || va === 'bottom') st.va = va === 'center' ? 'middle' : va;
        if (cs.font?.strike) st.st = true;
        const rot = +cs.alignment?.textRotation; if (rot === 90) st.rot = 'up'; else if (rot === 180) st.rot = 'down'; else if (rot === 255) st.rot = 'v';
        if (+cs.alignment?.indent) st.ind = +cs.alignment.indent;
        if (cs.font?.name && cs.font.name !== 'Calibri') st.ff = cs.font.name;
        const bd = cs.border; if (bd) for (const [side, k] of [['top', 'bt'], ['bottom', 'bb'], ['left', 'bl'], ['right', 'br']]) { const b = bd[side]; if (b?.style && BSTYLES.includes(b.style)) { st[k] = b.style; const rgb = b.color?.rgb; if (rgb && rgb.length >= 6) st.bcol = '#' + rgb.slice(-6); } }
      }
      for (const p of ['ff', 'color', 'bg', 'bcol']) if (st[p]) st[p] = cssVal(st[p]);
      if (xi[k]) { styleOf[xi[k]] ??= JSON.stringify(st); st._x = xi[k]; }
      const ce = s.cells[key(a.r, a.c)] = { v, s: st };
      if (cell.f) { fx[key(a.r, a.c)] = cell.f; if (cell.t !== 'e' && cell.v !== undefined) { ce.cf = v; ce.cv = cell.t === 'd' ? toSerial(cell.v) : cell.v; } } // the file's own result, for functions unknown here
      if (cell.c?.length) ce.n = cell.c.map(x => x.t).join('\n').trim();
      if (cell.l?.Target) ce.l = cell.l.Target;
    }
    s.rows = Math.max(MIN_ROWS, range.e.r + 20); s.cols = Math.max(MIN_COLS, range.e.c + 5);
    (ws['!cols'] || []).forEach((c, i) => { if (c && (c.wpx || c.wch)) s.colW[i] = Math.max(30, Math.round(c.wpx || c.wch * 7.5)); });
    (ws['!rows'] || []).forEach((r, i) => { if (r && r.hpx) s.rowH[i] = r.hpx; if (r?.hidden) s.hidR[i] = 1; });
    (ws['!cols'] || []).forEach((c, i) => { if (c?.hidden) s.hidC[i] = 1; });
    s.merges = (ws['!merges'] || []).map(m => ({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c }));
    if (meta[name]) { s.cf = meta[name].cf || []; s.dv = meta[name].dv || []; s.print = meta[name].print || {}; s.filter = meta[name].filter || null; if (meta[name].tabColor) s.tabColor = meta[name].tabColor; if (meta[name].protect) s.protect = meta[name].protect; }
    const ex = xs.extra?.[name]; if (ex) { s.dv = ex.dv; s.freezeR = ex.freezeR || false; s.freezeC = ex.freezeC || false; if (ex.tabColor) s.tabColor = cssVal(ex.tabColor); }
    return s;
  });
  if (!sheets.length) return { sheets: [newSheet('Sheet1')], active: 0 };
  let src = null;
  if ((ext === 'xlsx' || ext === 'xlsm') && xs.extra) { // edits can be saved into this very file, see xlsx-patch.js
    sheets.forEach((s, i) => { fixSheet(s); s.sid = i; });
    const base = JSON.parse(JSON.stringify(sheets)); base.forEach(b => { for (const k in raw[b.name]) if (b.cells[k]) b.cells[k].f = raw[b.name][k]; });
    src = { buf, base, styles: styleOf, macro: ext === 'xlsm' };
  }
  return { sheets, active: 0, src, names: xs.names };
}

// The hidden settings sheet can come from anyone: numbers stay numbers, colours stay colours.
function cleanMeta(meta) {
  const num = (o) => { if (o && typeof o === 'object') for (const k of Object.keys(o)) o[k] = +o[k] || 0; return o; };
  for (const m of Object.values(meta)) {
    if (!m || typeof m !== 'object') continue;
    if (m.tabColor) m.tabColor = cssVal(m.tabColor);
    num(m.filter?.g); for (const k of ['r', 'r2', 'c1', 'c2']) if (m.filter && m.filter[k] != null) m.filter[k] = +m.filter[k] || 0;
    for (const rule of [...(m.cf || []), ...(m.dv || [])]) { num(rule.g); if (rule.color) rule.color = cssVal(rule.color); for (const k of ['color', 'bg']) if (rule.fmt?.[k]) rule.fmt[k] = cssVal(rule.fmt[k]); }
  }
  return meta;
}
const styleWorthKeeping = (x) => !!(x.border && Object.keys(x.border).length) || (x.fill?.patternType === 'solid');
export async function mount(container, ctx, opts) {
  const wb = await loadWorkbook(opts.file, opts);
  wb.sheets.forEach(fixSheet); wb.ops = []; wb.names ||= {};
  let S = wb.sheets[wb.active];
  let cur = { r: 0, c: 0 }, anchor = { r: 0, c: 0 }, rangeMode = false;
  let editing = null; // { input, r, c }
  let selKind = 'cells'; // 'cells' | 'cols' | 'rows'
  let touchUI = false, showBar = false, fillMode = false;
  let zoom = 1, showFormulas = false;
  const undoStack = [], redoStack = [];
  const clipHere = () => !!clip && wb.sheets.includes(clip.sheet);
  const clipVal = (i, j) => { if (clipHere()) { const v = valueOf(clip.sheet, clip.r + i, clip.c + j); return isErr(v) ? v.code : v; } return clip.vals[i][j]; };

  /* ---------- computation ---------- */
  let cache = new Map();
  // Dynamic arrays: a formula whose result is a block "spills" into the empty cells right/below it.
  const spill = new Map();   // 'Sheet!r,c' -> anchor key, for spilled (non-anchor) cells
  const arrays = new Map();  // anchor key -> { h, w, rows }
  const spillDone = new Set();
  function resetCalc() { cache.clear(); spill.clear(); arrays.clear(); spillDone.clear(); }
  const ARRAYISH = /[A-Z]\$?\d+:\$?[A-Z]|[A-Z]:\$?[A-Z]|FILTER|SORT|UNIQUE|SEQUENCE|RANDARRAY|TRANSPOSE|STACK|TAKE|DROP|CHOOSE(COLS|ROWS)|TEXTSPLIT|OFFSET|INDIRECT|\{/i;
  function ensureSpills(sh) {
    if (spillDone.has(sh.name)) return; spillDone.add(sh.name);
    const ks = Object.keys(sh.cells).filter(k => { const v = sh.cells[k].v; return typeof v === 'string' && v[0] === '=' && ARRAYISH.test(v); })
      .map(k => k.split(',').map(Number)).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    for (const [r, c] of ks) valueOf(sh, r, c);
  }
  function rawOf(sh, r, c) { const cl = sh.cells[key(r, c)]; return cl ? cl.v : ''; }
  function makeCtx(r, c, stack = new Set(), own = S) { // own: the sheet the formula is on
    const sheetByName = (n) => (n ? wb.sheets.find(s => s.name.toLowerCase() === n.toLowerCase()) : own);
    return {
      self: { r, c },
      defined: (n) => { const t = wb.names[n]; if (!t || stack.has('=' + n)) return undefined; const st = new Set(stack).add('=' + n); return evaluate(parse(t), makeCtx(r, c, st, own)); },
      spillRows: (sn, a) => { const t = sheetByName(sn); if (!t) throw new FErr(ERR.REF); const x = valueOf(t, a.r, a.c, stack); if (isErr(x)) throw x; const g = arrays.get(t.name + '!' + a.r + ',' + a.c); return g ? g.rows : [[x]]; },
      cell: (sn, rr, cc) => { const t = sheetByName(sn); if (!t) throw new FErr(ERR.REF); const x = valueOf(t, rr, cc, stack); if (isErr(x)) throw x; return x; },
      range: (sn, a, b, whole) => {
        const t = sheetByName(sn); if (!t) throw new FErr(ERR.REF);
        const r1 = Math.min(a.r, b.r), r2 = whole ? usedRows(t) - 1 : Math.max(a.r, b.r), c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
        const out = [];
        for (let rr = r1; rr <= r2; rr++) { const row = []; for (let cc = c1; cc <= c2; cc++) row.push(valueOf(t, rr, cc, stack)); out.push(row); }
        return out;
      },
    };
  }
  /** Evaluate a formula (without the leading "=") as if it were in cell r,c. */
  function evalAt(f, r = 0, c = 0) { try { return evaluate(parse(f), makeCtx(r, c)); } catch (e) { return e instanceof FErr ? e : new FErr(ERR.VALUE); } }
  function valueOf(sh, r, c, stack = new Set()) {
    const ck = sh.name + '!' + r + ',' + c;
    if (cache.has(ck)) return cache.get(ck);
    let raw = rawOf(sh, r, c);
    if (raw === '' || raw == null) {
      if (!spill.has(ck)) ensureSpills(sh);
      const a = spill.get(ck); if (a) { const g = arrays.get(a); const [ar, ac] = a.split('!').pop().split(',').map(Number); return g.rows[r - ar][c - ac]; }
      return '';
    }
    if (raw && typeof raw === 'object' && 'date' in raw) raw = raw.date;
    let v = raw;
    if (typeof raw === 'string' && raw[0] === '=' && raw.length > 1) {
      if (stack.has(ck)) return new FErr(ERR.CIRC);
      stack.add(ck);
      try {
        const ast = parse(raw.slice(1));
        v = evaluate(ast, makeCtx(r, c, stack, sh));
        if (v instanceof Range) {
          const rows = v.rows, hh = rows.length, ww = rows[0]?.length || 0;
          if (hh === 1 && ww === 1) v = rows[0][0];
          else if (!hh || !ww) v = new FErr(ERR.CALC);
          else {
            let blocked = false;
            for (let i = 0; i < hh && !blocked; i++) for (let j = 0; j < ww; j++) {
              if (!i && !j) continue;
              const tk = sh.name + '!' + (r + i) + ',' + (c + j), raw2 = rawOf(sh, r + i, c + j);
              if ((raw2 !== '' && raw2 != null) || (spill.has(tk) && spill.get(tk) !== ck)) { blocked = true; break; }
            }
            if (blocked) v = new FErr(ERR.SPILL);
            else {
              const fixed = rows.map(row => row.map(x => (x === undefined || x === null ? 0 : x)));
              arrays.set(ck, { h: hh, w: ww, rows: fixed, r, c });
              for (let i = 0; i < hh; i++) for (let j = 0; j < ww; j++) if (i || j) { const tk = sh.name + '!' + (r + i) + ',' + (c + j); spill.set(tk, ck); cache.delete(tk); }
              v = fixed[0][0];
            }
          }
        }
        if (v === undefined || v === null) v = 0;
      } catch (e) { v = e instanceof FErr ? e : new FErr(ERR.VALUE); if (!(e instanceof FErr)) console.warn(e); }
      if (isErr(v) && v.code === ERR.NAME) { const cl = sh.cells[key(r, c)]; if (cl.cf === raw) v = cl.cv; } // a function OfficeMate does not know: show the file's result
      stack.delete(ck);
    }
    cache.set(ck, v);
    return v;
  }
  const usedRows = (sh) => { let m = 0; for (const k in sh.cells) { const r = +k.split(',')[0]; if (r + 1 > m) m = r + 1; } return m; };
  const usedCols = (sh) => { let m = 0; for (const k in sh.cells) { const c = +k.split(',')[1]; if (c + 1 > m) m = c + 1; } return m; };
  function display(r, c) {
    const cl = S.cells[key(r, c)];
    if (showFormulas && cl && typeof cl.v === 'string' && cl.v[0] === '=') return { text: cl.v, num: false };
    if (!cl) { const v = valueOf(S, r, c); return v === '' ? { text: '', num: false } : { text: formatValue(v, 'general'), num: typeof v === 'number', err: isErr(v), spill: true }; }
    const v = valueOf(S, r, c);
    let fmt = cl.s?.fmt || (cl.v && typeof cl.v === 'object' && 'date' in cl.v ? 'date' : 'general');
    if (fmt === 'custom' && typeof v === 'number') { try { return { text: XLSX.SSF.format(cl.s.nf || 'General', v), num: true }; } catch { /* bad code */ } }
    return { text: formatValue(v, fmt, cl.s?.dec), num: typeof v === 'number', err: isErr(v) };
  }

  /* ---------- undo ---------- */
  let unguard = false;
  const snap = () => JSON.stringify({ sheets: wb.sheets, active: wb.sheets.indexOf(S), ops: wb.ops, names: wb.names });
  function snapshot() { if (S.protect && !unguard) { toast('Sheet is protected — unprotect it in the Review tab'); throw new Protected(); } undoStack.push(snap()); if (undoStack.length > 60) undoStack.shift(); redoStack.length = 0; }
  function restoreSnap(js) { const o = JSON.parse(js); wb.sheets = o.sheets; wb.ops = o.ops; wb.names = o.names; S = wb.sheets[o.active] || wb.sheets[0]; renderAll(); changed(false); }
  const undo = () => { if (!undoStack.length) return toast('Nothing to undo'); redoStack.push(snap()); restoreSnap(undoStack.pop()); };
  const redo = () => { if (!redoStack.length) return; undoStack.push(snap()); restoreSnap(redoStack.pop()); };

  /* ---------- UI ---------- */
  const mergeAt = (r, c) => S.merges.find(m => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
  const expandMerges = (g) => {
    let ch = S.merges.length > 0;
    while (ch) { ch = false; for (const m of S.merges) if (m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1 && (m.r1 < g.r1 || m.r2 > g.r2 || m.c1 < g.c1 || m.c2 > g.c2)) { g = { r1: Math.min(g.r1, m.r1), r2: Math.max(g.r2, m.r2), c1: Math.min(g.c1, m.c1), c2: Math.max(g.c2, m.c2) }; ch = true; } }
    return g;
  };
  const selRange = () => expandMerges({ r1: Math.min(cur.r, anchor.r), r2: Math.max(cur.r, anchor.r), c1: Math.min(cur.c, anchor.c), c2: Math.max(cur.c, anchor.c) });
  const forSel = (fn) => { const g = selRange(); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c); };
  function styleSel(patch) {
    snapshot();
    forSel((r, c) => { const k = key(r, c); const cl = S.cells[k] || (S.cells[k] = { v: '', s: {} }); cl.s = { ...(cl.s || {}), ...patch }; Object.keys(cl.s).forEach(x => cl.s[x] === undefined && delete cl.s[x]); });
    refresh(); changed();
  }
  const curStyle = () => S.cells[key(cur.r, cur.c)]?.s || {};

  const shell = createShell(container, {
    kind: 'excel', ctx, undo, redo,
    build: buildFile,
    exports: [
      { label: 'Export sheet as CSV', icon: 'file-spreadsheet', run: () => shell.exportFile(new Blob(['﻿' + toCSV()], { type: 'text/csv' }), baseName(ctx.name) + (wb.sheets.length > 1 ? ' - ' + S.name : '') + '.csv') },
      { label: 'Print / Save as PDF…', icon: 'printer', run: printSetup },
    ],
    extraMenu: [
      { label: 'Find & replace', icon: 'search', run: findReplace },
      { label: 'Insert chart', icon: 'chart-column', run: chart },
    ],
    tabs: {
      Home(r) {
        const pb = tb(r, { icon: 'paintbrush', label: 'Painter', title: 'Format painter', onClick: () => formatPainter(pb) });
        tb(r, { icon: 'clipboard-list', label: 'Paste special', onClick: pasteSpecial });
        sep(r);
        tb(r, { icon: 'bold', onClick: () => styleSel({ b: !curStyle().b || undefined }) });
        tb(r, { icon: 'italic', onClick: () => styleSel({ i: !curStyle().i || undefined }) });
        tb(r, { icon: 'underline', onClick: () => styleSel({ u: !curStyle().u || undefined }) });
        tb(r, { icon: 'strikethrough', onClick: () => styleSel({ st: !curStyle().st || undefined }) });
        sel(r, [['', 'Calibri'], ['Arial', 'Arial'], ['Times New Roman', 'Times New Roman'], ['Georgia', 'Georgia'], ['Verdana', 'Verdana'], ['Courier New', 'Courier New'], ['Noto Sans Devanagari', 'Devanagari']], curStyle().ff || '', v => styleSel({ ff: v || undefined }), 104);
        sel(r, [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28].map(n => [n, n]), 11, v => styleSel({ fs: +v === 11 ? undefined : +v }), 56);
        tb(r, { icon: 'baseline', onClick: async () => { const c = await pickColor('Text color'); if (c) styleSel({ color: c === 'none' ? undefined : c }); } });
        tb(r, { icon: 'paint-bucket', onClick: async () => { const c = await pickColor('Fill color'); if (c) styleSel({ bg: c === 'none' ? undefined : c }); } });
        sep(r);
        tb(r, { icon: 'align-left', onClick: () => styleSel({ al: 'left' }) });
        tb(r, { icon: 'align-center', onClick: () => styleSel({ al: 'center' }) });
        tb(r, { icon: 'align-right', onClick: () => styleSel({ al: 'right' }) });
        sel(r, [['', 'V-align'], ['top', 'Top'], ['middle', 'Middle'], ['bottom', 'Bottom']], curStyle().va || '', v => styleSel({ va: v || undefined }), 84);
        tb(r, { icon: 'wrap-text', onClick: () => styleSel({ wrap: !curStyle().wrap || undefined }) });
        tb(r, { icon: 'rotate-ccw-square', label: 'Direction', onClick: textRotation });
        tb(r, { icon: 'combine', label: 'Merge', onClick: mergeMenu });
        tb(r, { icon: 'grid-3x3', label: 'Borders', onClick: bordersMenu });
        tb(r, { icon: 'highlighter', label: 'Conditional', onClick: cfMenu });
        tb(r, { icon: 'swatch-book', label: 'Cell styles', onClick: cellStyles });
        tb(r, { icon: 'table-2', label: 'As table', onClick: formatAsTable });
        sep(r);
        sel(r, FMT_OPTS, curStyle().fmt || 'general', v => (v === 'custom' ? moreFormats() : styleSel({ fmt: v === 'general' ? undefined : v })), 112);
        tb(r, { html: '<b style="font-size:12px">.0←</b>', onClick: () => styleSel({ dec: Math.max(0, (curStyle().dec ?? 2) - 1) }) });
        tb(r, { html: '<b style="font-size:12px">.00→</b>', onClick: () => styleSel({ dec: Math.min(10, (curStyle().dec ?? 2) + 1) }) });
        tb(r, { icon: 'settings-2', label: 'More formats', onClick: moreFormats });
        tb(r, { icon: 'eraser', title: 'Clear', onClick: clearMenu });
      },
      Insert(r) {
        tb(r, { icon: 'sigma', label: 'AutoSum', onClick: () => autoSum() });
        tb(r, { icon: 'square-function', label: 'Function', onClick: () => insertFunction() });
        tb(r, { icon: 'chart-column', label: 'Chart', onClick: () => chart() });
        tb(r, { icon: 'chart-spline', label: 'Sparkline', onClick: insertSparkline });
        tb(r, { icon: 'scan-text', label: 'Photo to table', onClick: photoToTable });
        tb(r, { icon: 'zap', label: 'Quick analysis', onClick: quickAnalysis });
        tb(r, { icon: 'table-properties', label: 'Pivot table', onClick: pivotTable });
        tb(r, { icon: 'link', label: 'Link', onClick: editLink });
        tb(r, { icon: 'message-square-plus', label: 'Note', onClick: editNote });
        tb(r, { icon: 'table-2', label: 'Table', onClick: formatAsTable });
        tb(r, { icon: 'calendar-clock', label: 'Date/Time', onClick: async () => { const w = await actionSheet('Insert', [{ label: "Today's date", value: 'd' }, { label: 'Current time', value: 't' }, { label: '=TODAY() (updates)', value: 'fd' }, { label: '=NOW() (updates)', value: 'ft' }]); if (!w) return; const now = new Date(); const d = toSerial(now); if (w === 'd') { setCell(cur.r, cur.c, formatValue(Math.floor(d), 'date')); } else if (w === 't') { setCell(cur.r, cur.c, ''); const cl = S.cells[key(cur.r, cur.c)] || (S.cells[key(cur.r, cur.c)] = { v: '', s: {} }); cl.v = d - Math.floor(d); cl.s.fmt = 'time'; } else { setCell(cur.r, cur.c, w === 'fd' ? '=TODAY()' : '=NOW()'); const cl = S.cells[key(cur.r, cur.c)]; cl.s.fmt = w === 'fd' ? 'date' : 'dtime'; } refresh(); changed(); } });
        sep(r);
        tb(r, { icon: 'arrow-up-to-line', label: 'Row above', onClick: () => insertRows(selRange().r1, 1) });
        tb(r, { icon: 'arrow-down-to-line', label: 'Row below', onClick: () => insertRows(selRange().r2 + 1, 1) });
        tb(r, { icon: 'arrow-left-to-line', label: 'Column left', onClick: () => insertCols(selRange().c1, 1) });
        tb(r, { icon: 'arrow-right-to-line', label: 'Column right', onClick: () => insertCols(selRange().c2 + 1, 1) });
        tb(r, { icon: 'trash', label: 'Delete row', onClick: () => { const g = selRange(); insertRows(g.r1, -(g.r2 - g.r1 + 1)); } });
        tb(r, { icon: 'trash-2', label: 'Delete column', onClick: () => { const g = selRange(); insertCols(g.c1, -(g.c2 - g.c1 + 1)); } });
      },
      Formulas(r) {
        tb(r, { icon: 'sigma', label: 'AutoSum', onClick: autoSumMenu });
        tb(r, { icon: 'square-function', label: 'Insert', onClick: () => insertFunction() });
        tb(r, { icon: 'star', label: 'Most used', onClick: () => insertFunction('*') });
        sep(r);
        for (const [c, ic] of [['Math', 'calculator'], ['Statistical', 'chart-column'], ['Logical', 'git-branch'], ['Lookup', 'search'], ['Array', 'table'], ['Text', 'type'], ['Date & Time', 'calendar'], ['Financial', 'indian-rupee']]) tb(r, { icon: ic, label: c, onClick: () => insertFunction(c) });
        sep(r);
        const sf = tb(r, { icon: 'eye', label: 'Show formulas', on: showFormulas, onClick: () => { showFormulas = !showFormulas; sf.classList.toggle('on', showFormulas); refresh(); } });
        tb(r, { icon: 'refresh-cw', label: 'Calculate now', onClick: () => { refresh(); toast('Recalculated'); } });
      },
      Data(r) {
        tb(r, { icon: 'arrow-down-a-z', label: 'Sort A→Z', onClick: () => sortSel(1) });
        tb(r, { icon: 'arrow-down-z-a', label: 'Sort Z→A', onClick: () => sortSel(-1) });
        tb(r, { icon: 'funnel', label: 'Filter', on: !!S.filter, onClick: () => filterCol() });
        tb(r, { icon: 'funnel-x', label: 'Remove filter', onClick: filterOff });
        tb(r, { icon: 'search', label: 'Find & replace', onClick: findReplace });
        tb(r, { icon: 'arrow-down-to-dot', label: 'Fill series', onClick: () => { fillMode = true; touchUI = true; showBar = false; placeSoon(); toast('Drag the arrow handle to fill'); } });
        tb(r, { icon: 'arrow-down-from-line', label: 'Fill down', onClick: () => fill('down') });
        tb(r, { icon: 'arrow-right-from-line', label: 'Fill right', onClick: () => fill('right') });
        tb(r, { icon: 'list-checks', label: 'Validation', onClick: dvMenu });
        tb(r, { icon: 'arrow-up-down', label: 'Custom sort', onClick: customSort });
        tb(r, { icon: 'copy-x', label: 'Remove duplicates', onClick: removeDupes });
        tb(r, { icon: 'table-properties', label: 'Pivot table', onClick: pivotTable });
        tb(r, { icon: 'target', label: 'Goal seek', onClick: goalSeek });
        tb(r, { icon: 'case-sensitive', label: 'Text tools', onClick: textTools });
        tb(r, { icon: 'columns-3', label: 'Text to columns', onClick: textToCols });
        tb(r, { icon: 'wand-sparkles', label: 'Flash fill', onClick: () => flashFill() });
        sep(r);
        tb(r, { icon: 'clipboard-list', label: 'Data form', onClick: dataForm });
        tb(r, { icon: 'zap', label: 'Quick analysis', onClick: quickAnalysis });
        tb(r, { icon: 'paint-bucket', label: 'Fill blanks', onClick: fillBlanks });
        tb(r, { icon: 'whole-word', label: 'Number to words', onClick: numToWords });
        tb(r, { icon: 'chart-no-axes-column', label: 'Statistics', onClick: statistics });
        tb(r, { icon: 'dices', label: 'Random numbers', onClick: randomFill });
        tb(r, { icon: 'shuffle', label: 'Shuffle rows', onClick: shuffleRows });
      },
      View(r) {
        tb(r, { icon: 'panel-top-dashed', label: 'Freeze panes', on: !!(S.freezeR || S.freezeC), onClick: freezeMenu });
        tb(r, { icon: 'panel-top', label: 'Freeze top row', on: S.freezeR === true || S.freezeR === 1, onClick: () => { S.freezeR = S.freezeR ? false : 1; renderAll(); changed(); } });
        tb(r, { icon: 'panel-left', label: 'Freeze first column', on: S.freezeC === true || S.freezeC === 1, onClick: () => { S.freezeC = S.freezeC ? false : 1; renderAll(); changed(); } });
        tb(r, { icon: 'locate', label: 'Go to', onClick: goTo });
        tb(r, { html: '<b style="font-size:12px">%</b>', label: 'Zoom', onClick: zoomMenu });
        tb(r, { icon: 'zoom-in', onClick: () => { zoom = Math.min(2, zoom + 0.15); applyZoom(); } });
        tb(r, { icon: 'zoom-out', onClick: () => { zoom = Math.max(0.5, zoom - 0.15); applyZoom(); } });
        tb(r, { icon: 'move-horizontal', label: 'Column width', onClick: colWidth });
        tb(r, { icon: 'move-vertical', label: 'Row height', onClick: rowHeight });
        tb(r, { icon: 'scan-eye', label: 'AutoFit', onClick: autoFit });
        tb(r, { icon: 'eye-off', label: 'Hide', onClick: hideMenu });
        tb(r, { icon: 'eye', label: 'Unhide all', onClick: async () => { const w = await actionSheet('Unhide', [{ label: 'All columns', value: 'cols' }, { label: 'All rows', value: 'rows' }]); if (w) { const k = selKind; selKind = 'cells'; unhideSel(w); selKind = k; } } });
        tb(r, { icon: 'printer', label: 'Print / PDF', onClick: printSetup });
        const gl = tb(r, { icon: 'grid-2x2', label: 'Gridlines', on: !S.print.noGrid, onClick: () => { S.print.noGrid = !S.print.noGrid; gl.classList.toggle('on', !S.print.noGrid); renderAll(); changed(); } });
        tb(r, { icon: 'text-select', label: 'Select range', on: rangeMode, onClick: () => toggleRange() });
      },
      Review(r) {
        tb(r, { icon: 'message-square-plus', label: 'Note', onClick: editNote });
        tb(r, { icon: 'messages-square', label: 'All notes', onClick: allNotes });
        tb(r, { icon: S.protect ? 'lock-open' : 'lock', label: S.protect ? 'Unprotect' : 'Protect sheet', on: !!S.protect, onClick: protectSheet });
        tb(r, { icon: 'search', label: 'Find & replace', onClick: findReplace });
        tb(r, { icon: 'spell-check', label: 'Text tools', onClick: textTools });
      },
    },
  });

  const fx = h(`<div class="fx-bar"><div class="ref">A1</div><span class="fx">fx</span><input enterkeyhint="done" autocomplete="off" autocapitalize="off" spellcheck="false"><button class="icon-btn" data-a="range" title="Select range">${icon('text-select')}</button></div>`);
  const refEl = fx.querySelector('.ref'), fxIn = fx.querySelector('input');
  const gridWrap = h('<div class="grid-wrap"></div>');
  const tabsBar = h('<div class="sheet-tabs"></div>');
  const statusBar = h('<div class="statusbar" style="padding-bottom:5px"><span class="agg"></span><span class="cnt"></span></div>');
  const gridBox = h('<div class="grid-box"></div>'); gridBox.append(gridWrap);
  const acc = h('<div class="fx-acc" style="display:none"><div class="acc-hint"></div><div class="acc-keys"></div><div class="acc-pad" style="display:none"></div></div>');
  container.append(fx, gridBox, acc, statusBar, tabsBar);
  let table;

  function colW(c) { return S.colW[c] || DEF_W; }
  function renderAll() {
    resetCalc();
    const rows = Math.max(S.rows, MIN_ROWS), cols = Math.max(S.cols, MIN_COLS);
    if (S.filter) computeFilter(); else filtered = new Set();
    const hc = (c) => S.hidC[c], hr = (r) => S.hidR[r] || filtered.has(r);
    let tw = 45; for (let c = 0; c < cols; c++) if (!hc(c)) tw += colW(c);
    const anchorOf = new Map(), covered = new Set();
    for (const m of S.merges) { anchorOf.set(key(m.r1, m.c1), m); for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(key(r, c)); }
    const at = { x: gridWrap.scrollLeft, y: gridWrap.scrollTop };
    let html = `<table class="grid ${S.freezeR ? 'freeze' : ''} ${S.freezeC ? 'freezec' : ''} ${S.print?.noGrid ? 'nogrid' : ''}" style="width:${tw}px"><colgroup><col style="width:45px">${Array.from({ length: cols }, (_, c) => (hc(c) ? '' : `<col data-c="${c}" style="width:${colW(c)}px">`)).join('')}</colgroup><tr><th class="rh corner"></th>`;
    for (let c = 0; c < cols; c++) html += `<th data-c="${c}"${hc(c) ? ' class="hx"' : c && hc(c - 1) ? ' class="hb"' : ''}>${colName(c)}</th>`;
    const gap = `<tr class="gap"><th colspan="${cols + 1}"></th></tr>`;
    gridWrap.innerHTML = `${html}</tr>${gap}${gap}</table>`;
    table = gridWrap.firstChild;
    V = makeView(rows, cols, hr, hc, anchorOf, covered);
    table.style.zoom = zoom;
    fillView(at.y);
    if (gridWrap.scrollTop !== at.y) gridWrap.scrollTop = at.y;
    if (gridWrap.scrollLeft !== at.x) gridWrap.scrollLeft = at.x;
    applyZoom();
    refresh();
    renderTabs();
  }

  /* ---------- only the rows on screen (and some around them) are in the page ----------
     A sheet of 2,500 rows used to keep 70,000 elements alive and scrolled at 12 frames a second.
     Two empty "gap" rows stand in for everything above and below. Frozen rows are always there. */
  let V = null;
  function makeView(rows, cols, hr, hc, anchorOf, covered) {
    const list = []; for (let r = 0; r < rows; r++) if (!hr(r)) list.push(r); // hidden and filtered rows take no part
    const tall = {}; // rows that can be higher than usual, with a first guess; only these are measured
    for (const k in S.cells) { const st = S.cells[k].s; if (st && (st.fs > 15 || st.wrap || st.rot)) { const r = +k.slice(0, k.indexOf(',')); tall[r] = Math.max(tall[r] || 28, st.fs > 15 ? Math.ceil(st.fs * 1.7) : 28); } }
    const frozen = S.freezeR === true ? 1 : +S.freezeR || 0;
    let head = 0; while (head < list.length && list[head] < frozen) head++;
    const spans = S.merges.filter(m => m.r2 > m.r1);
    for (const m of spans) if (m.r1 < frozen) while (head < list.length && list[head] <= m.r2) head++; // a merged cell is never cut in two
    return { list, cols, hr, hc, anchorOf, covered, tall, head, spans, size: {}, ys: null, a: head, b: head, rows: new Map() };
  }
  const rowEl = (r) => V?.rows.get(r);
  const rowH = (r) => V.size[r] || Math.max(S.rowH[r] || 28, V.tall[r] || 0);
  function rowYs() {
    if (V.ys) return V.ys;
    const ys = new Float64Array(V.list.length + 1); V.list.forEach((r, i) => { ys[i + 1] = ys[i] + rowH(r); });
    return (V.ys = ys);
  }
  const posOf = (r) => { let lo = 0, hi = V.list.length; while (lo < hi) { const m = (lo + hi) >> 1; if (V.list[m] < r) lo = m + 1; else hi = m; } return lo; }; // place of a row among the shown ones
  const posAt = (y) => { const ys = rowYs(); let lo = 0, hi = V.list.length; while (lo < hi) { const m = (lo + hi) >> 1; if (ys[m + 1] <= y) lo = m + 1; else hi = m; } return lo; };
  function rowHtml(r) {
    const { cols, hr, hc, anchorOf, covered } = V;
    let html = `<tr${S.rowH[r] ? ` style="height:${S.rowH[r]}px"` : ''}><th class="rh${r && hr(r - 1) ? ' hb' : ''}" data-r="${r}">${r + 1}</th>`;
    for (let c = 0; c < cols; c++) {
      const k = key(r, c), m = anchorOf.get(k);
      html += `<td data-r="${r}" data-c="${c}"${covered.has(k) || hc(c) ? ' class="hx"' : ''}${m ? ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"` : ''}></td>`;
    }
    return html + '</tr>';
  }
  /** Puts rows list[from..to) before `ref` and returns their numbers. */
  function addRows(from, to, ref) {
    const add = []; let html = '';
    for (let i = from; i < to; i++) { const r = V.list[i]; if (!V.rows.has(r)) { add.push(r); html += rowHtml(r); } }
    if (!add.length) return add;
    const t = document.createElement('template'); t.innerHTML = `<table><tbody>${html}</tbody></table>`;
    [...t.content.firstChild.rows].forEach((tr, i) => V.rows.set(add[i], tr));
    ref.before(...add.map(r => V.rows.get(r)));
    return add;
  }
  /** Brings the rows around scroll position y into the page. Returns the numbers of the new ones. */
  function fillView(y, dir = 0) {
    const n = V.list.length, [top, end] = table.querySelectorAll('tr.gap');
    const seen = posAt(Math.max(0, y / zoom - 29)), last = posAt((y + (gridWrap.clientHeight || innerHeight)) / zoom);
    // a few rows at a time, well before they are needed: many small steps instead of one long one
    if (V.b > V.a && (seen - (dir < 0 ? 18 : 4) >= V.a || V.a === V.head) && (last + (dir > 0 ? 18 : 4) <= V.b || V.b === n)) return [];
    let a = Math.max(V.head, seen - (dir > 0 ? 12 : 26)), b = Math.min(n, last + (dir < 0 ? 12 : 26));
    for (let again = true; again;) { // merged cells come in whole
      again = false;
      for (const m of V.spans) { const p = posOf(m.r1), q = posOf(m.r2 + 1); if (p >= V.head && p < b && q > a && (p < a || q > b)) { a = Math.min(a, p); b = Math.max(b, q); again = true; } }
    }
    b = Math.max(a, b);
    for (let i = V.a; i < V.b; i++) if (i < a || i >= b) { const r = V.list[i]; V.rows.get(r)?.remove(); V.rows.delete(r); }
    const fresh = addRows(0, V.head, top), keep = V.rows.get(V.list[Math.max(a, V.a)]);
    const join = keep && V.a < b && V.b > a; // old and new windows overlap
    fresh.push(...addRows(a, join ? Math.max(a, V.a) : b, join ? keep : end));
    if (join) fresh.push(...addRows(Math.min(b, V.b), b, end));
    V.a = a; V.b = b; setGaps(top, end);
    return fresh;
  }
  function setGaps(top, end) {
    const ys = rowYs(), put = (tr, px) => { tr.style.display = px > 0 ? '' : 'none'; tr.firstChild.style.height = px + 'px'; };
    put(top, ys[V.a] - ys[V.head]); put(end, ys[V.list.length] - ys[V.b]);
  }
  /** Learns the true height of new rows (wrapped text, big letters) and keeps what is on screen where it is. */
  function measureRows(list, y) {
    list = list.filter(r => V.tall[r]); if (!list.length) return;
    let above = 0, changedAny = false; const ys = rowYs(), y0 = y / zoom;
    const got = list.map(r => rowEl(r)?.offsetHeight || 0);
    list.forEach((r, i) => { const old = rowH(r), now = got[i]; if (!now || Math.abs(now - old) < 1 || V.spans.some(m => r >= m.r1 && r <= m.r2)) return; V.size[r] = now; changedAny = true; if (ys[posOf(r)] + old < y0) above += now - old; });
    if (!changedAny) return;
    V.ys = null; setGaps(...table.querySelectorAll('tr.gap'));
    if (above) gridWrap.scrollTop = y + above * zoom;
  }
  let lastY = 0;
  function scrollView() {
    if (!V) return;
    const y = gridWrap.scrollTop, dir = Math.sign(y - lastY); lastY = y;
    const fresh = fillView(y, dir); if (!fresh.length) return;
    paintRows(fresh); measureRows(fresh, y);
  }
  /** Draws the cells of these rows, with selection and frozen columns. */
  function paintRows(list) {
    const g = selRange(), many = g.r1 !== g.r2 || g.c1 !== g.c2, trs = list.map(rowEl).filter(Boolean);
    for (const tr of trs) for (const td of tr.cells) {
      const r = +td.dataset.r; if (td.tagName === 'TH') { td.classList.toggle('hsel', r >= g.r1 && r <= g.r2); continue; }
      const c = +td.dataset.c; paintCell(td, r, c);
      if (many && r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) td.classList.add('insel');
      if (r === cur.r && c === cur.c) td.classList.add('cur');
    }
    overflowText(trs); applyFreeze(trs);
  }
  /** Makes sure a row is in the page, scrolling to it when it is far away. */
  function bringRow(r) {
    if (!V || rowEl(r) || V.hr(r)) return;
    const y = Math.max(0, (rowYs()[posOf(r)] + 29) * zoom - gridWrap.clientHeight / 2);
    const fresh = fillView(y); gridWrap.scrollTop = lastY = y;
    paintRows(fresh); measureRows(fresh, y);
  }
  function paintCell(td, r, c) {
    const cl = S.cells[key(r, c)];
    const d = display(r, c);
    td.textContent = d.text;
    const s = cl?.s || {};
    const hx = td.classList.contains('hx');
    const cf = cfFor(r, c, valueOf(S, r, c));
    td.className = (hx ? 'hx ' : '') + (d.num && !s.al ? 'num' : '') + (d.err ? ' err' : '') + (s.wrap ? ' wrap' : '') + (d.spill ? ' spill' : '') + (dvAt(r, c)?.type === 'list' ? ' dd' : '') + (S.filter && r === S.filter.r && c >= S.filter.c1 && c <= S.filter.c2 ? (S.filter.cols[c] ? ' fh on' : ' fh') : '');
    const deco = [s.u && 'underline', s.st && 'line-through'].filter(Boolean).join(' ');
    const bg = cf.bg || s.bg, color = cf.color || s.color;
    let css = (s.b || cf.b ? 'font-weight:700;' : '') + (s.i ? 'font-style:italic;' : '') + (deco ? `text-decoration:${deco};` : '') + (color ? `color:${color};` : '') + (bg ? `background:${bg};` : '') + (s.al ? `text-align:${s.al};` : '') + (s.fs ? `font-size:${s.fs * 1.2}px;` : '') + (s.va ? `vertical-align:${s.va};` : '') + (s.ff ? `font-family:'${s.ff.replace(/'/g, '')}',sans-serif;` : '');
    // borders: a cell draws its right/bottom edge (merging with the neighbour's left/top); row 0 / col A draw their top/left too
    const m = mergeAt(r, c), R2 = m ? m.r2 : r, C2 = m ? m.c2 : c;
    const st = (rr, cc) => S.cells[key(rr, cc)]?.s || {};
    const right = strongest(st(r, C2).br, st(r, C2 + 1).bl, st(r, C2).bcol || st(r, C2 + 1).bcol), bottom = strongest(st(R2, c).bb, st(R2 + 1, c).bt, st(R2, c).bcol || st(R2 + 1, c).bcol);
    if (right) css += `border-right:${right};`; if (bottom) css += `border-bottom:${bottom};`;
    if (r === 0 && s.bt) css += `border-top:${BCSS[s.bt]} ${s.bcol || '#000'};`; if (c === 0 && s.bl) css += `border-left:${BCSS[s.bl]} ${s.bcol || '#000'};`;
    if (cf.bar != null) css += `background-image:linear-gradient(90deg,${cf.barColor} ${cf.bar}%,transparent ${cf.bar}%);background-size:100% 70%;background-repeat:no-repeat;background-position:0 50%;`;
    if (s.ind) css += `padding-${s.al === 'right' ? 'right' : 'left'}:${5 + s.ind * 12}px;`;
    if (cl?.l && !color) css += 'color:#1a5fd0;text-decoration:underline;';
    td.style.cssText = css;
    if (s.rot && d.text) { const sp = document.createElement('span'); sp.className = 'rot-' + s.rot; sp.textContent = d.text; td.textContent = ''; td.appendChild(sp); }
    if (!showFormulas && typeof cl?.v === 'string' && SPARK_RE.test(cl.v)) { const svg = sparkSvg(cl.v, r, c); if (svg) { td.textContent = ''; td.innerHTML = svg; td.classList.add('spark-td'); } }
    if (cl?.n) td.classList.add('note');
    if (cl?.l) td.classList.add('link');
  }
  /* Sparklines: =SPARKLINE(B2:G2, "line"|"column"|"winloss", "#color") drawn inside the cell */
  const SPARK_RE = /^=\s*SPARKLINE\s*\(/i;
  function sparkData(f) {
    const m = /^=\s*SPARKLINE\s*\(\s*(\$?[A-Z]{1,3}\$?\d+)\s*(?::\s*(\$?[A-Z]{1,3}\$?\d+))?\s*(?:[,;]\s*"?([A-Za-z-]*)"?\s*)?(?:[,;]\s*"?(#?[\w]+)"?\s*)?\)\s*$/i.exec(f);
    if (!m) return null;
    const a = parseAddr(m[1].replace(/\$/g, '').toUpperCase()), b = m[2] ? parseAddr(m[2].replace(/\$/g, '').toUpperCase()) : a;
    if (!a || !b) return null;
    const vals = [];
    for (let r = Math.min(a.r, b.r); r <= Math.max(a.r, b.r); r++) for (let c = Math.min(a.c, b.c); c <= Math.max(a.c, b.c); c++) { const v = valueOf(S, r, c); if (typeof v === 'number' && isFinite(v)) vals.push(v); }
    const t = (m[3] || 'line').toLowerCase().replace('-', '');
    return { vals, type: t === 'column' || t === 'bar' ? 'column' : t === 'winloss' ? 'winloss' : 'line', color: /^#?[0-9a-f]{3,8}$/i.test(m[4] || '') ? (m[4][0] === '#' ? m[4] : '#' + m[4]) : (m[4] && /^[a-z]+$/i.test(m[4]) ? m[4] : '') };
  }
  function sparkSvg(f, r, c) {
    const d = sparkData(f); if (!d || !d.vals.length) return '';
    const W = Math.max(24, colW(c) - 8), H = Math.max(14, rowH(r) - 8), v = d.vals, n = v.length, col = d.color || '#1A73E8';
    const lo = Math.min(0, ...v), hi = Math.max(...v), span = hi - lo || 1;
    let body = '';
    if (d.type === 'line') {
      const mn = Math.min(...v), mx = Math.max(...v), sp = mx - mn || 1;
      const pts = v.map((x, i) => [n === 1 ? W / 2 : (i * (W - 4)) / (n - 1) + 2, H - 2 - ((x - mn) / sp) * (H - 4)]);
      body = `<polyline fill="none" stroke="${col}" stroke-width="1.6" stroke-linejoin="round" stroke-linecap="round" points="${pts.map(p => p[0].toFixed(1) + ',' + p[1].toFixed(1)).join(' ')}"/>`;
      const last = pts[n - 1], hiI = v.indexOf(mx), loI = v.indexOf(mn);
      body += `<circle cx="${pts[hiI][0].toFixed(1)}" cy="${pts[hiI][1].toFixed(1)}" r="1.8" fill="#188038"/><circle cx="${pts[loI][0].toFixed(1)}" cy="${pts[loI][1].toFixed(1)}" r="1.8" fill="#D93025"/><circle cx="${last[0].toFixed(1)}" cy="${last[1].toFixed(1)}" r="2" fill="${col}"/>`;
    } else {
      const bw = W / n, gap = Math.min(2, bw * 0.25);
      v.forEach((x, i) => {
        let y, h;
        if (d.type === 'winloss') { h = (H - 2) / 2 - 1; y = x >= 0 ? 1 : H / 2 + 1; if (x === 0) return; }
        else { const z = H - 2 - ((0 - lo) / span) * (H - 4); const top = H - 2 - ((x - lo) / span) * (H - 4); y = Math.min(z, top); h = Math.max(1, Math.abs(z - top)); }
        body += `<rect x="${(i * bw + gap / 2).toFixed(1)}" y="${y.toFixed(1)}" width="${Math.max(1, bw - gap).toFixed(1)}" height="${h.toFixed(1)}" rx="1" fill="${x < 0 ? '#D93025' : col}"/>`;
      });
    }
    return `<svg class="spark" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" aria-label="Sparkline of ${n} values">${body}</svg>`;
  }
  /* Photo to table: read a printed table from a photo into cells, starting at the selected cell */
  async function photoToTable() {
    if (S.protect) { toast('Sheet is protected — unprotect it in the Review tab'); return; }
    const [f] = await pickFiles(ACCEPT.image); if (!f) return;
    let rows;
    try { const { readTable } = await import('../tools/ocr.js'); rows = await readTable(f); }
    catch (e) { console.error(e); toast(e.message || String(e), 5000); return; }
    if (!rows) return;
    if (!rows.length || !rows.some(r => r.some(Boolean))) { toast('No table was found. Try a sharper photo, straight from above'); return; }
    const K = Math.max(...rows.map(r => r.length)); let r0 = cur.r, c0 = cur.c;
    let busy = false; for (let r = 0; r < rows.length && !busy; r++) for (let c = 0; c < K; c++) if (S.cells[key(r0 + r, c0 + c)]?.v !== undefined && S.cells[key(r0 + r, c0 + c)]?.v !== '') { busy = true; break; }
    if (busy) {
      const w = await actionSheet('Cells there already have data', [{ icon: 'arrow-down-to-line', label: `Put the table below the data (row ${usedRows(S) + 2})`, value: 'below' }, { icon: 'replace', label: 'Write over those cells', value: 'over', danger: true }]);
      if (!w) return; if (w === 'below') { r0 = usedRows(S) + 1; c0 = 0; }
    }
    snapshot();
    rows.forEach((row, r) => row.forEach((t, c) => { if (t !== '') setCell(r0 + r, c0 + c, t.replace(/^[₹]\s?/, ''), { record: false }); }));
    const isNum = (t) => t !== '' && !isNaN(+t.replace(/[,₹\s]/g, ''));
    if (rows.length > 1 && !rows[0].some(isNum) && rows.slice(1).some(r => r.some(isNum))) for (let c = 0; c < K; c++) { const cl = S.cells[key(r0, c0 + c)]; if (cl) cl.s = { ...(cl.s || {}), b: true }; } // a header row
    refresh(); changed(); select(r0, c0); select(r0 + rows.length - 1, c0 + K - 1, true);
    toast(`Table added: ${rows.length} rows × ${K} columns. Check the numbers against the photo`, 6000);
  }
  async function insertSparkline() {
    const g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) { toast('Select the numbers first (a row or a column), then tap Sparkline'); return; }
    const t = await actionSheet('Sparkline', [{ icon: 'chart-spline', label: 'Line', value: 'line' }, { icon: 'chart-column', label: 'Column', value: 'column' }, { icon: 'chart-no-axes-column', label: 'Win / loss', value: 'winloss' }]);
    if (!t) return;
    snapshot(); const tq = t === 'line' ? '' : `, "${t}"`;
    let at;
    const empty = (r, c) => !S.cells[key(r, c)] || S.cells[key(r, c)].v === '' || S.cells[key(r, c)].v == null;
    if (g.r1 === g.r2 || g.c2 > g.c1) { // one sparkline per row, in the first empty column after the selection (nothing is written over)
      let tc = g.c2 + 1; while (tc < g.c2 + 60) { let free = true; for (let r = g.r1; r <= g.r2; r++) if (!empty(r, tc)) { free = false; break; } if (free) break; tc++; }
      for (let r = g.r1; r <= g.r2; r++) setCell(r, tc, `=SPARKLINE(${addr(r, g.c1)}:${addr(r, g.c2)}${tq})`, { record: false });
      at = [g.r1, tc];
    } else { let tr = g.r2 + 1; while (!empty(tr, g.c1) && tr < g.r2 + 200) tr++; setCell(tr, g.c1, `=SPARKLINE(${addr(g.r1, g.c1)}:${addr(g.r2, g.c1)}${tq})`, { record: false }); at = [tr, g.c1]; }
    refresh(); changed(); select(at[0], at[1]);
    toast(`Sparkline added in ${addr(at[0], at[1])}. It updates when the numbers change`);
  }
  // Excel-style overflow: long left-aligned text spills into empty cells on its right
  let pen = null, penFont = ''; const penBase = {};
  /** Width of a cell's text without asking the page, which would lay the whole grid out again while it scrolls. */
  function textWidth(text, st, weight) {
    if (!pen) { pen = document.createElement('canvas').getContext('2d'); const cs = getComputedStyle(table); penBase.ff = cs.fontFamily; penBase.fs = parseFloat(cs.fontSize); }
    const f = `${st.i ? 'italic ' : ''}${weight || 400} ${st.fs ? st.fs * 1.2 : penBase.fs}px ${st.ff ? `'${st.ff.replace(/'/g, '')}',sans-serif` : penBase.ff}`;
    if (f !== penFont) pen.font = penFont = f;
    return pen.measureText(text).width;
  }
  function overflowText(trs) {
    const cols = Math.max(S.cols, MIN_COLS), long = [];
    for (const tr of trs) for (const td of tr.cells) {
      if (td.tagName === 'TH' || !td.textContent || td.classList.contains('hx')) continue;
      const r = +td.dataset.r, c = +td.dataset.c, st = S.cells[key(r, c)]?.s || {};
      if (td.classList.contains('num') || td.classList.contains('err') || st.wrap || st.rot || (st.al && st.al !== 'left') || mergeAt(r, c) || td.colSpan > 1) continue;
      const w = colW(c) - 1, need = textWidth(td.textContent, st, td.style.fontWeight) + 10 + (st.ind || 0) * 12;
      if (need > w + 1) long.push([td, r, c, need, w]);
    }
    for (const [td, r, c, need, own] of long) {
      let w = own; const span = [td];
      for (let cc = c + 1; cc < cols && w < need; cc++) {
        if (S.hidC[cc]) continue;
        if (display(r, cc).text !== '' || mergeAt(r, cc)) break;
        w += colW(cc); const n = cellEl(r, cc); if (n) span.push(n);
      }
      if (w <= own) continue;
      span.slice(0, -1).forEach(n => n.classList.add('ovf-nb')); // hide gridlines inside the overflow, like Excel
      const sp = document.createElement('span'); sp.className = 'ovf'; sp.textContent = td.textContent; sp.style.width = (w - 10) + 'px';
      td.textContent = ''; td.appendChild(sp); td.classList.add('ovf-td');
    }
  }
  const BCSS = { thin: '1px solid', hair: '1px solid', dotted: '1px dotted', dashed: '1px dashed', mediumDashed: '2px dashed', medium: '2px solid', thick: '3px solid', double: '3px double' };
  const BRANK = { hair: 1, dotted: 1, dashed: 1, thin: 2, mediumDashed: 3, medium: 4, double: 5, thick: 6 };
  const strongest = (a, b, col) => { const x = (BRANK[a] || 0) >= (BRANK[b] || 0) ? a : b; return x ? `${BCSS[x]} ${col || '#000'}` : ''; };
  function refresh() {
    resetCalc(); prepCF();
    if (!table) return;
    const g = selRange();
    paintRows([...V.rows.keys()]); measureRows([...V.rows.keys()], gridWrap.scrollTop);
    table.querySelectorAll('th[data-c]').forEach(th => th.classList.toggle('hsel', +th.dataset.c >= g.c1 && +th.dataset.c <= g.c2));
    updateFx(); updateStatus(); placeSoon();
  }
  function paintSelection() {
    const g = selRange();
    table.querySelectorAll('td.insel,td.cur').forEach(td => td.classList.remove('insel', 'cur'));
    if (g.r1 !== g.r2 || g.c1 !== g.c2) for (const [r, tr] of V.rows) if (r >= g.r1 && r <= g.r2) for (let c = g.c1; c <= g.c2; c++) tr.cells[c + 1]?.classList.add('insel');
    cellEl(cur.r, cur.c)?.classList.add('cur');
    placeSoon();
    table.querySelectorAll('th[data-c]').forEach(th => th.classList.toggle('hsel', +th.dataset.c >= g.c1 && +th.dataset.c <= g.c2));
    table.querySelectorAll('th[data-r]').forEach(th => th.classList.toggle('hsel', +th.dataset.r >= g.r1 && +th.dataset.r <= g.r2));
    updateFx(); updateStatus();
  }
  const cellEl = (r, c) => rowEl(r)?.cells[c + 1];
  const visEl = (r, c) => { const m = mergeAt(r, c); return m ? cellEl(m.r1, m.c1) : cellEl(r, c); };
  function updateFx() {
    const g = selRange();
    refEl.textContent = g.r1 === g.r2 && g.c1 === g.c2 ? addr(cur.r, cur.c) : `${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}`;
    if (document.activeElement !== fxIn) fxIn.value = rawText(cur.r, cur.c);
  }
  function rawText(r, c) {
    const v = rawOf(S, r, c);
    if (v && typeof v === 'object' && 'date' in v) return formatValue(v.date, 'date');
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return v === '' || v == null ? '' : String(v);
  }
  function updateStatus() {
    const g = selRange(); const nums = []; let cnt = 0;
    if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 1) {
      forSel((r, c) => { if (S.hidR[r] || S.hidC[c] || filtered.has(r)) return; const v = valueOf(S, r, c); if (v !== '' && v != null) cnt++; if (typeof v === 'number') nums.push(v); });
      const sum = nums.reduce((a, b) => a + b, 0);
      statusBar.querySelector('.agg').textContent = nums.length ? `Sum: ${formatValue(sum)}   Avg: ${formatValue(Math.round(sum / nums.length * 1e4) / 1e4)}` : '';
      statusBar.querySelector('.cnt').textContent = `Count: ${cnt}`;
    } else { const nt = S.cells[key(cur.r, cur.c)]?.n; statusBar.querySelector('.agg').textContent = rangeMode ? 'Range select: tap the end cell' : nt ? '📝 ' + nt.replace(/\s+/g, ' ').slice(0, 80) : ''; statusBar.querySelector('.cnt').textContent = S.name; }
  }
  function applyZoom() { if (table) { table.style.zoom = zoom; scrollView(); } placeSoon(); }

  function renderTabs() {
    tabsBar.innerHTML = '';
    wb.sheets.forEach((s, i) => {
      const b = h(`<button class="tab ${s === S ? 'on' : ''}"${s.tabColor ? ` style="box-shadow:inset 0 -4px 0 ${s.tabColor}"` : ''}>${s.protect ? icon('lock') : ''}${esc(s.name)}</button>`);
      b.onclick = () => { if (s === S) sheetMenu(i); else { commitEdit(); S = s; cur = { r: 0, c: 0 }; anchor = { ...cur }; renderAll(); } };
      b.oncontextmenu = (e) => { e.preventDefault(); sheetMenu(i); };
      tabsBar.appendChild(b);
    });
    const add = h(`<button class="icon-btn">${icon('plus')}</button>`);
    add.onclick = () => { unguard = true; snapshot(); unguard = false; let n = wb.sheets.length + 1; while (wb.sheets.some(s => s.name === 'Sheet' + n)) n++; S = newSheet('Sheet' + n); wb.sheets.push(S); renderAll(); changed(); };
    tabsBar.appendChild(add);
  }
  async function sheetMenu(i) {
    const s = wb.sheets[i];
    const r = await actionSheet(s.name, [{ icon: 'pencil', label: 'Rename', value: 'ren' }, { icon: 'copy', label: 'Duplicate', value: 'dup' }, { icon: 'palette', label: 'Tab color', value: 'color' }, { icon: s.protect ? 'lock-open' : 'lock', label: s.protect ? 'Unprotect sheet' : 'Protect sheet', value: 'prot' }, { icon: 'arrow-left', label: 'Move left', value: 'l' }, { icon: 'arrow-right', label: 'Move right', value: 'r' }, { icon: 'trash-2', label: 'Delete sheet', value: 'del', danger: true }], { own: true });
    if (!r) return;
    if (r === 'color') return tabColor(i);
    if (r === 'prot') { const k = S; S = s; await protectSheet(); S = k; return; }
    unguard = true; snapshot(); unguard = false;
    if (r === 'ren') { const n = await prompt('Rename sheet', s.name); if (n && n.trim() && !wb.sheets.some(x => x !== s && x.name.toLowerCase() === n.trim().toLowerCase())) { const to = n.trim().replace(/[\\/?*[\]:]/g, ' ').slice(0, 31), from = s.name; renameSheet(wb.sheets, s, to); for (const k in wb.names) wb.names[k] = renameRefs(wb.names[k], from, to); } }
    else if (r === 'dup') { const c = JSON.parse(JSON.stringify(s)); delete c.sid; let k = 2; const nm = () => `${s.name.slice(0, 26)} (${k})`; while (wb.sheets.some(x => x.name === nm())) k++; c.name = nm(); wb.sheets.splice(i + 1, 0, c); S = c; }
    else if (r === 'l' && i > 0) { wb.sheets.splice(i - 1, 0, wb.sheets.splice(i, 1)[0]); }
    else if (r === 'r' && i < wb.sheets.length - 1) { wb.sheets.splice(i + 1, 0, wb.sheets.splice(i, 1)[0]); }
    else if (r === 'del') { if (wb.sheets.length === 1) return toast('A workbook needs at least one sheet'); if (!(await confirm('Delete sheet?', `Delete "${s.name}"?`, 'Delete', true))) return; wb.sheets.splice(i, 1); S = wb.sheets[Math.max(0, i - 1)]; }
    renderAll(); changed();
  }

  /* ---------- selection & editing ---------- */
  function select(r, c, extend = false) {
    r = Math.max(0, r); c = Math.max(0, c);
    if (r >= S.rows - 5) { commitEdit(); S.rows = r + 50; renderAll(); }
    if (c >= S.cols - 1) { commitEdit(); S.cols = c + 5; renderAll(); }
    if (!extend) { const m = mergeAt(r, c); if (m) { r = m.r1; c = m.c1; } }
    cur = { r, c }; if (!extend) { anchor = { r, c }; selKind = 'cells'; fillMode = false; }
    bringRow(r); paintSelection();
    const td = cellEl(r, c); if (td) scrollIntoView(td);
  }
  function scrollIntoView(td) {
    const wr = gridWrap.getBoundingClientRect(), tr = td.getBoundingClientRect();
    let top = 30, left = 46; for (let i = 0; i < (S.freezeR === true ? 1 : +S.freezeR || 0); i++) top += S.rowH[i] || 28; for (let i = 0; i < (S.freezeC === true ? 1 : +S.freezeC || 0); i++) left += colW(i);
    if (tr.top < wr.top + top) gridWrap.scrollTop -= wr.top + top - tr.top;
    else if (tr.bottom > wr.bottom) gridWrap.scrollTop += tr.bottom - wr.bottom + 4;
    if (tr.left < wr.left + left) gridWrap.scrollLeft -= wr.left + left - tr.left;
    else if (tr.right > wr.right) gridWrap.scrollLeft += tr.right - wr.right + 4;
  }
  function setCell(r, c, raw, { record = true } = {}) {
    if (record) snapshot();
    const k = key(r, c);
    const v = S.cells[k]?.s?.fmt === 'text' && typeof raw === 'string' ? raw : typeof raw === 'string' && raw.trim()[0] === '=' ? raw.trim() : parseInput(raw);
    if (v === '' && !S.cells[k]?.n && !S.cells[k]?.l && !(S.cells[k]?.s && Object.keys(S.cells[k].s).length)) delete S.cells[k];
    else { const cl = S.cells[k] || (S.cells[k] = { v: '', s: {} }); cl.v = v; if (v && typeof v === 'object' && 'date' in v && !cl.s.fmt) cl.s.fmt = 'date'; }
  }
  function startEdit(r, c, initial) {
    if (S.protect) { toast('Sheet is protected — unprotect it in the Review tab'); return; }
    commitEdit(); showBar = false; fillMode = false;
    bringRow(r); const td = cellEl(r, c); if (!td) return;
    const rc = td.getBoundingClientRect(), wr = gridWrap.getBoundingClientRect();
    const inp = h(`<input class="cell-input" enterkeyhint="next" autocomplete="off" autocapitalize="sentences" spellcheck="false">`);
    inp.style.left = (rc.left - wr.left + gridWrap.scrollLeft) / 1 + 'px';
    inp.style.top = (rc.top - wr.top + gridWrap.scrollTop) + 'px';
    inp.style.minWidth = Math.max(rc.width, 120) + 'px'; inp.style.height = rc.height + 'px';
    inp.value = initial ?? rawText(r, c);
    gridWrap.appendChild(inp);
    onEnter(inp, () => { if (editing?.input === inp) { commitEdit(); select(r + 1, c); } });
    editing = { input: inp, r, c };
    inp.focus(); const L = inp.value.length; inp.setSelectionRange(L, L);
    setTimeout(() => { if (editing?.input === inp) inp.scrollIntoView({ block: 'nearest', inline: 'nearest' }); }, 350);
    inp.oninput = () => { fxIn.value = inp.value; };
    inp.onkeydown = (e) => {
      e.stopPropagation();
      if (isComposing(e)) return;
      if (e.key === 'Tab') { e.preventDefault(); commitEdit(); select(r, c + (e.shiftKey ? -1 : 1)); }
      else if (e.key === 'Escape') { cancelEdit(); }
    };
    inp.onblur = () => setTimeout(() => { if (editing?.input === inp && document.activeElement !== fxIn && document.activeElement !== inp && !padSwitch) commitEdit(); }, 120);
  }
  function commitEdit() {
    if (!editing) return;
    const { input, r, c } = editing; editing = null;
    const old = rawText(r, c);
    if (input.value !== old) { if (validateInput(r, c, input.value)) { setCell(r, c, input.value); refresh(); changed(); if (input.value && input.value[0] !== '=') setTimeout(() => { try { maybeOfferFlash(r, c); } catch (e) { console.warn(e); } }, 60); } }
    (input.parentNode?.tagName === 'FORM' ? input.parentNode : input).remove();
    placeSoon();
  }
  function cancelEdit() { if (!editing) return; const i = editing.input; (i.parentNode?.tagName === 'FORM' ? i.parentNode : i).remove(); editing = null; updateFx(); placeSoon(); }
  function insertRefWhileEditing(r, c, extend) {
    const inp = editing ? editing.input : fxIn;
    const v = inp.value;
    if (!v.startsWith('=')) return false;
    const pos = inp.selectionStart ?? v.length;
    const before = v.slice(0, pos);
    const ref = addr(r, c);
    let nv;
    const m = /(\$?[A-Z]{1,3}\$?\d+)(:\$?[A-Z]{1,3}\$?\d+)?$/.exec(before);
    if (m && extend) nv = before.slice(0, m.index) + m[1] + ':' + ref + v.slice(pos);
    else if (/[=(,+\-*/^&<>:]$/.test(before)) nv = before + ref + v.slice(pos);
    else if (m) nv = before.slice(0, m.index) + ref + v.slice(pos);
    else return false;
    inp.value = nv; if (editing) fxIn.value = nv;
    const np = nv.length - (v.length - pos); inp.focus(); inp.setSelectionRange(np, np);
    return true;
  }

  // Touch: nothing is selected until the finger lifts without moving (a tap), so scrolling never selects.
  let downInfo = null;
  gridWrap.addEventListener('pointerdown', (e) => {
    const td = e.target.closest('td'), th = e.target.closest('th');
    if (!td && !th) { downInfo = null; return; }
    if (td) {
      const r = +td.dataset.r, c = +td.dataset.c;
      const editingFormula = (editing && editing.input.value.startsWith('=')) || (document.activeElement === fxIn && fxIn.value.startsWith('='));
      if (editingFormula) { e.preventDefault(); downInfo = null; if (insertRefWhileEditing(r, c, rangeMode)) return; }
      if (e.target === editing?.input) { downInfo = null; return; }
    }
    const wasCur = td ? (cur.r === +td.dataset.r && cur.c === +td.dataset.c && anchor.r === cur.r && anchor.c === cur.c) : false;
    downInfo = { td, th, x: e.clientX, y: e.clientY, wasCur, type: e.pointerType, shift: e.shiftKey, editingAtDown: !!editing };
    touchUI = e.pointerType !== 'mouse'; if (!touchUI) { showBar = false; placeSoon(); }
    clearTimeout(lpTimer);
    if (touchUI && td) {
      // Long-press a cell, then drag without lifting: selects a block (the grid does not scroll meanwhile).
      const d0 = downInfo;
      lpTimer = setTimeout(() => {
        if (downInfo !== d0 || d0.moved) return;
        d0.lp = true; if (editing) commitEdit();
        select(+td.dataset.r, +td.dataset.c); showBar = false;
        startDrag('lp', d0.x, d0.y); navigator.vibrate?.(15);
      }, 420);
    }
    if (e.pointerType === 'mouse' && td) {
      // Mouse: select at once and allow drag-select
      if (editing) commitEdit();
      if (rangeMode || e.shiftKey) select(+td.dataset.r, +td.dataset.c, true); else if (!wasCur) select(+td.dataset.r, +td.dataset.c);
      gridWrap.setPointerCapture(e.pointerId);
    }
  });
  gridWrap.addEventListener('pointermove', (e) => {
    if (!downInfo) return;
    if (downInfo.type !== 'mouse') { if (downInfo.lp) { moveDrag(e.clientX, e.clientY); return; } if (Math.abs(e.clientX - downInfo.x) > 10 || Math.abs(e.clientY - downInfo.y) > 10) { downInfo.moved = true; clearTimeout(lpTimer); } return; }
    if (!downInfo.td || !(e.buttons & 1)) return;
    const el = document.elementFromPoint(e.clientX, e.clientY)?.closest('td');
    if (el && (+el.dataset.r !== cur.r || +el.dataset.c !== cur.c)) { cur = { r: +el.dataset.r, c: +el.dataset.c }; paintSelection(); }
  });
  gridWrap.addEventListener('pointercancel', () => { clearTimeout(lpTimer); if (!downInfo?.lp) downInfo = null; });
  gridWrap.addEventListener('pointerup', (e) => {
    clearTimeout(lpTimer);
    if (!downInfo) return;
    const d = downInfo; downInfo = null;
    if (pinch || Date.now() - pinchEnd < 350) return;
    if (d.lp) { endDrag(); return; }
    const moved = d.moved || Math.abs(e.clientX - d.x) > 10 || Math.abs(e.clientY - d.y) > 10;
    if (moved) return;
    if (d.th) {
      commitEdit();
      const th = d.th;
      fillMode = false; showBar = d.type !== 'mouse';
      if (th.dataset.c) { const c = +th.dataset.c; selKind = 'cols'; anchor = { r: 0, c: d.shift ? anchor.c : c }; cur = { r: lastRow(), c }; paintSelection(); }
      else if (th.dataset.r) { const r = +th.dataset.r; selKind = 'rows'; anchor = { r: d.shift ? anchor.r : r, c: 0 }; cur = { r, c: lastCol() }; paintSelection(); }
      return;
    }
    const r = +d.td.dataset.r, c = +d.td.dataset.c;
    if (d.type !== 'mouse') {
      if (editing) commitEdit();
      if (rangeMode || d.shift) { select(r, c, true); showBar = true; placeSoon(); return; }
      if (d.wasCur && !d.editingAtDown && dvAt(r, c)?.type === 'list') { showBar = false; placeSoon(); pickFromList(r, c); return; }
      if (S.filter && r === S.filter.r && c >= S.filter.c1 && c <= S.filter.c2 && !d.editingAtDown) { const tr = d.td.getBoundingClientRect(); if (d.wasCur || d.x > tr.right - 26) { if (!d.wasCur) select(r, c); showBar = false; placeSoon(); filterMenu(c); return; } }
      if (d.wasCur && !d.editingAtDown && !showBar) { showBar = true; placeSoon(); } // 2nd tap: shortcuts
      else if (d.wasCur && !d.editingAtDown) startEdit(r, c); // 3rd tap (or tap while shortcuts show) = type
      else { select(r, c); showBar = true; placeSoon(); }
      return;
    }
    if (d.wasCur && !rangeMode && !editing) { if (dvAt(r, c)?.type === 'list') pickFromList(r, c); else startEdit(r, c); }
  });
  gridWrap.addEventListener('dblclick', (e) => { const td = e.target.closest('td'); if (td) startEdit(+td.dataset.r, +td.dataset.c); });
  gridWrap.addEventListener('contextmenu', (e) => { const td = e.target.closest('td'); if (!td) return; e.preventDefault(); if (touchUI) return; cellMenu(); });
  gridWrap.addEventListener('scroll', () => {
    // read first, change afterwards: the other way round the grid is laid out twice per frame
    const { scrollTop, clientHeight, scrollHeight, scrollLeft, clientWidth, scrollWidth } = gridWrap;
    scrollView(); placeSoon();
    if (editing) return;
    if (scrollTop + clientHeight > scrollHeight - 200 && S.rows < 20000) { const st = gridWrap.scrollTop; S.rows += 100; renderAll(); gridWrap.scrollTop = st; }
    else if (scrollLeft + clientWidth > scrollWidth - 100 && S.cols < 200) { const sl = gridWrap.scrollLeft, st = gridWrap.scrollTop; S.cols += 10; renderAll(); gridWrap.scrollLeft = sl; gridWrap.scrollTop = st; }
  }, { passive: true });





  /* ---------- formula keypad: symbols row, 123 pad, function suggestions, argument hints ---------- */
  const KEYS = ['=', '(', ')', ',', ':', '$', '+', '-', '*', '/', '^', '&', '"', '<', '>', '%', '!'];
  const accHint = acc.querySelector('.acc-hint'), accKeys = acc.querySelector('.acc-keys'), accPad = acc.querySelector('.acc-pad');
  accKeys.innerHTML = `<button class="ak mode" data-k="#pad">123</button><button class="ak fxk" data-k="#fx">fx</button><button class="ak" data-k="#sum">Σ</button>` + KEYS.map(k => `<button class="ak" data-k="${esc(k)}">${esc(k)}</button>`).join('');
  const PAD = [['7', '8', '9', '/', '('], ['4', '5', '6', '*', ')'], ['1', '2', '3', '-', ':'], ['0', '.', ',', '+', '=']];
  accPad.innerHTML = PAD.map(row => row.map(k => `<button class="pk${/\d/.test(k) ? ' num' : ''}" data-k="${k}">${k}</button>`).join('')).join('') +
    `<button class="pk" data-k="#left">${icon('arrow-left')}</button><button class="pk" data-k="#right">${icon('arrow-right')}</button><button class="pk" data-k="#bs">${icon('delete')}</button><button class="pk" data-k="#abc">ABC</button><button class="pk enter" data-k="#enter">${icon('corner-down-left')}</button>`;
  let padMode = false; var padSwitch = false;
  const activeInput = () => (editing?.input && document.activeElement === editing.input ? editing.input : document.activeElement === fxIn ? fxIn : editing?.input || null);
  function insertText(t, back = 0) {
    const inp = activeInput(); if (!inp) return;
    const a = inp.selectionStart ?? inp.value.length, b = inp.selectionEnd ?? a;
    inp.setRangeText(t, a, b, 'end'); if (back) { const p = inp.selectionStart - back; inp.setSelectionRange(p, p); }
    inp.dispatchEvent(new Event('input', { bubbles: true })); updateAcc();
  }
  function setPad(on) {
    padMode = on; const inp = activeInput();
    accPad.style.display = on ? '' : 'none'; accKeys.querySelector('.mode').textContent = on ? 'ABC' : '123';
    if (inp) { padSwitch = true; inp.setAttribute('inputmode', on ? 'none' : 'text'); inp.blur(); setTimeout(() => { inp.focus(); updateAcc(); setTimeout(() => { padSwitch = false; }, 200); }, 30); }
  }
  acc.addEventListener('pointerdown', (e) => { if (e.target.closest('button')) e.preventDefault(); });
  acc.addEventListener('click', async (e) => {
    const b = e.target.closest('button'); if (!b) return; const k = b.dataset.k, inp = activeInput();
    if (b.dataset.ac != null && inp) { // typed-before suggestion
      inp.value = b.dataset.ac; inp.dispatchEvent(new Event('input', { bubbles: true }));
      if (editing && inp === editing.input) { const { r, c } = editing; commitEdit(); select(r + 1, c); startEdit(r + 1, c, ''); }
      else { inp.setSelectionRange(inp.value.length, inp.value.length); updateAcc(); }
      return;
    }
    if (b.dataset.fn) { // autocomplete chip
      const v = inp.value, pos = inp.selectionStart; const m = /([A-Za-z][A-Za-z0-9.]*)$/.exec(v.slice(0, pos));
      inp.setSelectionRange(pos - (m ? m[1].length : 0), pos); insertText(b.dataset.fn + '()', 1); return;
    }
    if (!k) return;
    if (k === '#pad') return setPad(!padMode);
    if (k === '#abc') return setPad(false);
    if (k === '#sum') { if (inp && !inp.value) insertText('=SUM()', 1); else insertText('SUM()', 1); return; }
    if (k === '#fx') { const cat = await actionSheet('Insert function', [{ label: 'Most used', value: '*' }, ...CATEGORIES.map(c => ({ label: c, value: c }))]); if (!cat) return; const names = cat === '*' ? POPULAR : FUNCTION_NAMES.filter(n => FN[n]?.cat === cat); const f = await actionSheet(cat, names.map(n => ({ html: `<b>${n}</b><br><small style="opacity:.7;font-weight:400">${esc(FN[n]?.desc || '')}</small>`, value: n }))); const i2 = activeInput() || inp; if (f && i2) { i2.focus(); if (!i2.value) insertText('=' + f + '()', 1); else insertText(f + '()', 1); } return; }
    if (k === '#bs') { if (!inp) return; const a = inp.selectionStart, z = inp.selectionEnd; if (a !== z) inp.setRangeText('', a, z, 'end'); else if (a > 0) inp.setRangeText('', a - 1, a, 'end'); inp.dispatchEvent(new Event('input', { bubbles: true })); updateAcc(); return; }
    if (k === '#left' || k === '#right') { if (!inp) return; const p = Math.max(0, Math.min(inp.value.length, inp.selectionStart + (k === '#left' ? -1 : 1))); inp.setSelectionRange(p, p); updateAcc(); return; }
    if (k === '#enter') { if (inp === fxIn) { fxIn.form ? fxIn.form.requestSubmit() : fxIn.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' })); } else if (editing) { const { r, c } = editing; commitEdit(); select(r + 1, c); if (padMode) startEdit(r + 1, c); } return; }
    if (k === '"') return insertText('""', 1);
    insertText(k);
  });
  function argHint(v, pos) {
    let depth = 0, inStr = false, commas = 0;
    for (let i = pos - 1; i >= 0; i--) {
      const ch = v[i];
      if (ch === '"') { inStr = !inStr; continue; } if (inStr) continue;
      if (ch === ')') depth++;
      else if (ch === '(') { if (depth) { depth--; continue; } const m = /([A-Za-z][A-Za-z0-9.]*)$/.exec(v.slice(0, i)); return m ? { name: m[1].toUpperCase(), idx: commas } : null; }
      else if (ch === ',' && !depth) commas++;
    }
    return null;
  }
  function updateAcc() {
    const inp = activeInput();
    const on = !!inp && container.isConnected;
    acc.style.display = on ? '' : 'none'; if (!on) return;
    const v = inp.value, pos = inp.selectionStart ?? v.length;
    accKeys.style.display = '';
    let html = '';
    if (v.startsWith('=')) {
      const m = /(^=|[=(,+\-*/^&<>:;\s])([A-Za-z][A-Za-z0-9.]*)$/.exec(v.slice(0, pos));
      if (m && !/^[A-Z]{1,3}\d+$/i.test(m[2])) {
        const pre = m[2].toUpperCase();
        const list = FUNCTION_NAMES.filter(n => n.startsWith(pre)).sort((a, b) => (POPULAR.indexOf(b) >= 0) - (POPULAR.indexOf(a) >= 0) || a.length - b.length).slice(0, 14);
        if (list.length) html = list.map(n => `<button class="chip" data-fn="${n}">${n}</button>`).join('') + (list.length === 1 && FN[list[0]] ? `<span class="hint-desc">${esc(FN[list[0]].desc)}</span>` : '');
      }
      if (!html) {
        const hnt = argHint(v, pos);
        if (hnt && FN[hnt.name]) {
          const parts = FN[hnt.name].args.split(/,\s*/);
          const rep = parts.findIndex(p => p.includes('…'));
          const idx = rep >= 0 && hnt.idx >= rep ? Math.min(hnt.idx, parts.length - 1) : hnt.idx;
          html = `<span class="sig"><b>${hnt.name}</b>(${parts.map((p, i) => (i === idx || (rep >= 0 && i === rep && hnt.idx > rep) ? `<u>${esc(p)}</u>` : esc(p))).join(', ')})</span><span class="hint-desc">${esc(FN[hnt.name].desc)}</span>`;
        } else if (v === '=') html = POPULAR.slice(0, 10).map(n => `<button class="chip" data-fn="${n}">${n}</button>`).join('');
      }
    }
    else if (getSettings().xlAutoComplete !== false) html = autoCompleteChips(v);
    accHint.innerHTML = html; accHint.style.display = html ? '' : 'none';
  }
  /* AutoComplete: words already typed in this column (nearest rows first), like Excel */
  function columnEntries(c, skipR) {
    const seen = new Map();
    for (const k in S.cells) {
      const [r, cc] = k.split(',').map(Number); if (cc !== c || r === skipR) continue;
      const v = S.cells[k].v; if (typeof v !== 'string') continue;
      const t = v.trim(); if (!t || t[0] === '=' || t.length > 80) continue;
      const lk = t.toLowerCase(), d = Math.abs(r - skipR) + (r > skipR ? 0.5 : 0);
      const o = seen.get(lk); if (!o || d < o.d) seen.set(lk, { t, d, n: (o?.n || 0) + 1 }); else o.n++;
    }
    return [...seen.values()];
  }
  function autoCompleteChips(v) {
    const pos = editing ? editing : cur; const typed = v.trim().toLowerCase();
    let list = columnEntries(pos.c, pos.r);
    if (typed) list = list.filter(e => e.t.toLowerCase().startsWith(typed) && e.t.toLowerCase() !== typed);
    if (!list.length) return '';
    list.sort((a, b) => typed ? (b.n - a.n) || (a.d - b.d) : (a.d - b.d)).splice(8);
    return `<span class="ac-ic" title="Typed before in this column">${icon('history', 'sm')}</span>` + list.map(e => `<button class="chip ac-chip no-tr" data-ac="${esc(e.t)}">${typed ? `<b>${esc(e.t.slice(0, typed.length))}</b>${esc(e.t.slice(typed.length))}` : esc(e.t)}</button>`).join('');
  }
  const onSel = () => { if (activeInput()) updateAcc(); };
  document.addEventListener('selectionchange', onSel);
  container.addEventListener('input', (e) => { if (e.target === fxIn || e.target.classList?.contains('cell-input')) updateAcc(); });
  const coarse = matchMedia('(pointer: coarse)').matches;
  container.addEventListener('focusin', (e) => { if (e.target === fxIn || e.target.classList?.contains('cell-input')) { if (padMode) e.target.setAttribute('inputmode', 'none'); if (coarse) { container.classList.add('typing'); if (e.target !== fxIn) fxIn.value = e.target.value; } updateAcc(); } });
  container.addEventListener('focusout', () => setTimeout(() => { if (!activeInput() || (document.activeElement !== fxIn && !document.activeElement?.classList?.contains('cell-input'))) { acc.style.display = 'none'; container.classList.remove('typing'); if (padMode && !activeInput()) { padMode = false; accPad.style.display = 'none'; accKeys.querySelector('.mode').textContent = '123'; } } }, 180));

  /* ---------- conditional formatting ---------- */
  const inG = (g, r, c) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
  const gStr = (g) => addr(g.r1, g.c1) + (g.r1 !== g.r2 || g.c1 !== g.c2 ? ':' + addr(g.r2, g.c2) : '');
  const CF_FMTS = [
    ['red', 'Light red fill, dark red text', { bg: '#FFC7CE', color: '#9C0006' }], ['yellow', 'Yellow fill, dark yellow text', { bg: '#FFEB9C', color: '#9C5700' }],
    ['green', 'Green fill, dark green text', { bg: '#C6EFCE', color: '#006100' }], ['lred', 'Light red fill', { bg: '#FFC7CE' }],
    ['rtext', 'Red text', { color: '#C00000' }], ['bold', 'Bold', { b: true }], ['blue', 'Light blue fill', { bg: '#DDEBF7' }],
  ];
  const SCALES = { gyr: ['#63BE7B', '#FFEB84', '#F8696B'], ryg: ['#F8696B', '#FFEB84', '#63BE7B'], wg: ['#FFFFFF', '#63BE7B'], wr: ['#FFFFFF', '#F8696B'], bwr: ['#5A8AC6', '#FFFFFF', '#F8696B'] };
  const numVals = (g) => { const out = []; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const v = valueOf(S, r, c); if (typeof v === 'number') out.push(v); } return out; };
  function prepCF() {
    for (const rule of S.cf) {
      const g = rule.g, st = {};
      if (rule.type === 'dup' || rule.type === 'uniq') { st.cnt = new Map(); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const v = valueOf(S, r, c); if (v === '' || v == null) continue; const k = String(v).toLowerCase(); st.cnt.set(k, (st.cnt.get(k) || 0) + 1); } }
      else if (rule.type === 'top' || rule.type === 'bottom') { const n = numVals(g).sort((a, b) => (rule.type === 'top' ? b - a : a - b)); st.th = n[Math.min(n.length, Math.max(1, +rule.a || 10)) - 1]; }
      else if (rule.type === 'above' || rule.type === 'below') { const n = numVals(g); st.avg = n.length ? n.reduce((a, b) => a + b, 0) / n.length : null; }
      else if (rule.type === 'scale' || rule.type === 'bar') { const n = numVals(g); st.min = Math.min(...n); st.max = Math.max(...n); st.mid = n.length ? n.reduce((a, b) => a + b, 0) / n.length : 0; if (rule.type === 'scale') { const s2 = n.slice().sort((a, b) => a - b); st.mid = s2.length ? s2[(s2.length - 1) >> 1] : 0; } }
      rule._st = st;
    }
  }
  const mix = (a, b, t) => { const p = (x) => [1, 3, 5].map(i => parseInt(x.slice(i, i + 2), 16)); const A = p(a), B = p(b); return '#' + A.map((v, i) => Math.round(v + (B[i] - v) * t).toString(16).padStart(2, '0')).join(''); };
  const asNum = (x) => (typeof x === 'number' ? x : x !== '' && x != null && !isNaN(+x) ? +x : null);
  function cfTest(rule, r, c, v) {
    const n = typeof v === 'number' ? v : null, a = asNum(rule.a), b = asNum(rule.b);
    const eqv = (x, y) => (typeof x === 'number' && y != null ? x === y : String(x ?? '').toLowerCase() === String(rule.a ?? '').toLowerCase());
    switch (rule.type) {
      case 'gt': return n != null && a != null && n > a; case 'lt': return n != null && a != null && n < a;
      case 'ge': return n != null && a != null && n >= a; case 'le': return n != null && a != null && n <= a;
      case 'between': return n != null && a != null && b != null && n >= Math.min(a, b) && n <= Math.max(a, b);
      case 'eq': return v !== '' && eqv(v, a); case 'ne': return v !== '' && !eqv(v, a);
      case 'text': return v !== '' && String(v).toLowerCase().includes(String(rule.a || '').toLowerCase());
      case 'dup': return v !== '' && v != null && (rule._st.cnt.get(String(v).toLowerCase()) || 0) > 1;
      case 'uniq': return v !== '' && v != null && rule._st.cnt.get(String(v).toLowerCase()) === 1;
      case 'blank': return v === '' || v == null; case 'notblank': return !(v === '' || v == null);
      case 'top': return n != null && rule._st.th != null && n >= rule._st.th; case 'bottom': return n != null && rule._st.th != null && n <= rule._st.th;
      case 'above': return n != null && rule._st.avg != null && n > rule._st.avg; case 'below': return n != null && rule._st.avg != null && n < rule._st.avg;
      case 'formula': { const f = shiftFormula(String(rule.a).replace(/^=/, ''), r - rule.g.r1, c - rule.g.c1); const x = evalAt(f, r, c); return !isErr(x) && (x === true || (typeof x === 'number' && x !== 0)); }
    }
    return false;
  }
  function cfFor(r, c, v) {
    const out = {}; if (!S.cf.length) return out;
    for (const rule of S.cf) {
      if (!inG(rule.g, r, c)) continue;
      if (!rule._st) prepCF();
      if (rule.type === 'scale') { const n = typeof v === 'number' ? v : null; if (n == null || out.bg) continue; const st = rule._st, cols = SCALES[rule.a] || SCALES.gyr; if (st.max === st.min) { out.bg = cols[0]; continue; } if (cols.length === 2) out.bg = mix(cols[0], cols[1], (n - st.min) / (st.max - st.min)); else out.bg = n <= st.mid ? mix(cols[0], cols[1], st.mid === st.min ? 1 : (n - st.min) / (st.mid - st.min)) : mix(cols[1], cols[2], st.max === st.mid ? 1 : (n - st.mid) / (st.max - st.mid)); continue; }
      if (rule.type === 'bar') { const n = typeof v === 'number' ? v : null; if (n == null || out.bar != null) continue; const st = rule._st; const lo = Math.min(0, st.min); out.bar = st.max === lo ? 100 : Math.max(2, Math.round((n - lo) / (st.max - lo) * 100)); out.barColor = rule.color || '#638EC6'; continue; }
      if (out.done) continue;
      if (cfTest(rule, r, c, v)) { const f = rule.fmt || {}; if (f.bg) out.bg = f.bg; if (f.color) out.color = f.color; if (f.b) out.b = true; out.done = true; }
    }
    return out;
  }
  const fmtChoice = (key = 'red') => ({ key: 'fmt', label: 'Format with', type: 'select', value: key, options: CF_FMTS.map(([k, l]) => [k, l]).concat([['custom', 'Custom fill color…']]) });
  async function fmtFrom(k) { if (k !== 'custom') return { ...CF_FMTS.find(x => x[0] === k)[2] }; const c = await pickColor('Fill color', false); return c ? { bg: c } : null; }
  async function cfMenu() {
    const g = selRange();
    const r = await actionSheet('Conditional formatting · ' + gStr(g), [
      { icon: 'chevron-right', label: 'Greater than…', value: 'gt' }, { icon: 'chevron-left', label: 'Less than…', value: 'lt' },
      { icon: 'move-horizontal', label: 'Between…', value: 'between' }, { icon: 'equal', label: 'Equal to…', value: 'eq' },
      { icon: 'text-search', label: 'Text that contains…', value: 'text' }, { icon: 'copy', label: 'Duplicate values', value: 'dup' }, { icon: 'fingerprint', label: 'Unique values', value: 'uniq' },
      { icon: 'square-dashed', label: 'Blank cells', value: 'blank' },
      '-',
      { icon: 'arrow-up-wide-narrow', label: 'Top 10 items…', value: 'top' }, { icon: 'arrow-down-wide-narrow', label: 'Bottom 10 items…', value: 'bottom' },
      { icon: 'trending-up', label: 'Above average', value: 'above' }, { icon: 'trending-down', label: 'Below average', value: 'below' },
      '-',
      { icon: 'chart-bar-big', label: 'Data bars', value: 'bar' }, { icon: 'palette', label: 'Color scale', value: 'scale' },
      { icon: 'square-function', label: 'Use a formula…', value: 'formula' },
      '-',
      { icon: 'list', label: `Manage rules (${S.cf.length})`, value: 'manage' },
      { icon: 'eraser', label: 'Clear rules from selected cells', value: 'clrsel' }, { icon: 'trash-2', label: 'Clear rules from entire sheet', value: 'clrall' },
    ]);
    if (!r) return;
    if (r === 'manage') return manageCF();
    if (r === 'clrsel' || r === 'clrall') { snapshot(); S.cf = r === 'clrall' ? [] : S.cf.filter(x => !(x.g.r1 >= g.r1 && x.g.r2 <= g.r2 && x.g.c1 >= g.c1 && x.g.c2 <= g.c2)); refresh(); changed(); return; }
    let rule = { g: { ...g }, type: r };
    if (r === 'bar') { const c = await actionSheet('Data bar color', [['#638EC6', 'Blue'], ['#63C384', 'Green'], ['#FF555A', 'Red'], ['#FFB628', 'Orange'], ['#008AEF', 'Light blue'], ['#D6007B', 'Purple']].map(([v, l]) => ({ html: `<span style="display:inline-block;width:60px;height:12px;border-radius:2px;background:${v};margin-right:10px"></span>${l}`, value: v }))); if (!c) return; rule.color = c; }
    else if (r === 'scale') { const c = await actionSheet('Color scale', Object.entries({ gyr: 'Green – Yellow – Red', ryg: 'Red – Yellow – Green', wg: 'White – Green', wr: 'White – Red', bwr: 'Blue – White – Red' }).map(([k, l]) => ({ html: `<span style="display:inline-block;width:60px;height:12px;border-radius:2px;background:linear-gradient(90deg,${SCALES[k].join(',')});margin-right:10px"></span>${l}`, value: k }))); if (!c) return; rule.a = c; }
    else {
      const fields = [];
      if (['gt', 'lt', 'eq', 'text'].includes(r)) fields.push({ key: 'a', label: { gt: 'Format cells greater than', lt: 'Format cells less than', eq: 'Format cells equal to', text: 'Format cells that contain' }[r], value: r === 'text' ? '' : String(numVals(g)[0] ?? '') });
      if (r === 'between') fields.push({ key: 'a', label: 'From', type: 'number' }, { key: 'b', label: 'To', type: 'number' });
      if (r === 'top' || r === 'bottom') fields.push({ key: 'a', label: 'Number of items', type: 'number', value: 10 });
      if (r === 'formula') fields.push({ key: 'a', label: `Formula for ${addr(g.r1, g.c1)} (true = format)`, value: `=${addr(g.r1, g.c1)}>100`, placeholder: '=$B2>100' });
      fields.push(fmtChoice(r === 'uniq' || r === 'above' || r === 'top' ? 'green' : 'red'));
      const o = await form('Conditional formatting · ' + gStr(g), fields, 'Apply'); if (!o) return;
      const fmt = await fmtFrom(o.fmt); if (!fmt) return;
      rule = { ...rule, a: o.a, b: o.b, fmt };
      if (r === 'formula' && isErr(evalAt(String(o.a).replace(/^=/, ''), g.r1, g.c1)) && /#NAME|#VALUE/.test(evalAt(String(o.a).replace(/^=/, ''), g.r1, g.c1).code)) return toast('That formula has an error');
    }
    snapshot(); S.cf.push(rule); refresh(); changed();
  }
  const cfLabel = (x) => ({ gt: `Value > ${x.a}`, lt: `Value < ${x.a}`, ge: `Value ≥ ${x.a}`, le: `Value ≤ ${x.a}`, between: `Between ${x.a} and ${x.b}`, eq: `Equal to ${x.a}`, ne: `Not equal to ${x.a}`, text: `Contains "${x.a}"`, dup: 'Duplicate values', uniq: 'Unique values', blank: 'Blank cells', notblank: 'Not blank', top: `Top ${x.a}`, bottom: `Bottom ${x.a}`, above: 'Above average', below: 'Below average', bar: 'Data bars', scale: 'Color scale', formula: `Formula ${x.a}` }[x.type] || x.type);
  async function manageCF() {
    if (!S.cf.length) return toast('No rules on this sheet');
    const r = await actionSheet('Rules (first one wins)', S.cf.map((x, i) => ({ icon: 'trash-2', html: `<b>${esc(cfLabel(x))}</b> &nbsp;<span style="opacity:.65">${gStr(x.g)}</span> <span style="display:inline-block;width:14px;height:14px;border-radius:3px;vertical-align:-2px;background:${x.fmt?.bg || x.color || '#ccc'}"></span>`, value: 'd' + i })));
    if (!r) return;
    snapshot(); S.cf.splice(+r.slice(1), 1); refresh(); changed(); if (S.cf.length) manageCF();
  }

  /* ---------- data validation (dropdown lists, number rules) ---------- */
  const dvAt = (r, c) => { for (let i = S.dv.length - 1; i >= 0; i--) if (inG(S.dv[i].g, r, c)) return S.dv[i]; return null; };
  function dvItems(rule) {
    const src = String(rule.list || '').trim();
    if (src.startsWith('=')) { const v = evalAt(src.slice(1)); if (isErr(v)) return []; const flat = v instanceof Range ? v.rows.flat() : [v]; return [...new Set(flat.filter(x => x !== '' && x != null).map(x => formatValue(x)))]; }
    return src.split(',').map(x => x.trim()).filter(Boolean);
  }
  function validateInput(r, c, raw) {
    const rule = dvAt(r, c); if (!rule || raw === '' || String(raw).startsWith('=')) return true;
    if (rule.soft) return true;
    let ok = true; const v = parseInput(raw);
    if (rule.type === 'list') ok = dvItems(rule).some(x => x.toLowerCase() === String(raw).trim().toLowerCase());
    else if (rule.type === 'whole' || rule.type === 'decimal') ok = typeof v === 'number' && (rule.type === 'decimal' || Number.isInteger(v)) && (rule.min === '' || rule.min == null || v >= +rule.min) && (rule.max === '' || rule.max == null || v <= +rule.max);
    else if (rule.type === 'length') { const L = String(raw).length; ok = (rule.min === '' || L >= +rule.min) && (rule.max === '' || L <= +rule.max); }
    if (!ok) {
      const msg = rule.msg || (rule.type === 'list' ? 'Choose a value from the list.' : rule.type === 'length' ? `Text length must be ${rule.min || 0}–${rule.max || '∞'} characters.` : `Enter a ${rule.type === 'whole' ? 'whole number' : 'number'}${rule.min !== '' && rule.min != null ? ' ≥ ' + rule.min : ''}${rule.max !== '' && rule.max != null ? ' and ≤ ' + rule.max : ''}.`);
      dialog({ title: 'Value not allowed', body: `<p>${esc(msg)}</p>`, buttons: [{ label: 'OK', value: true, kind: 'primary' }] });
    }
    return ok;
  }
  async function pickFromList(r, c) {
    const rule = dvAt(r, c); const items = dvItems(rule);
    if (!items.length) return toast('The list is empty');
    const cur0 = display(r, c).text;
    const v = await actionSheet(addr(r, c), items.map(x => ({ icon: x === cur0 ? 'check' : '', label: x, own: true, value: '\u0001' + x })).concat([{ icon: 'eraser', label: 'Clear', value: '\u0002' }]));
    if (!v) return;
    setCell(r, c, v === '\u0002' ? '' : v.slice(1)); refresh(); changed();
  }
  async function dvMenu() {
    const g = selRange(), ex = dvAt(g.r1, g.c1);
    const r = await actionSheet('Data validation · ' + gStr(g), [
      { icon: 'list', label: 'Dropdown list…', value: 'list' }, { icon: 'hash', label: 'Whole number between…', value: 'whole' },
      { icon: 'percent', label: 'Decimal between…', value: 'decimal' }, { icon: 'text-cursor-input', label: 'Text length…', value: 'length' },
      ex && { icon: 'trash-2', label: 'Remove validation', value: 'del' },
    ]);
    if (!r) return;
    if (r === 'del') { snapshot(); S.dv = S.dv.filter(x => !(x.g.r1 <= g.r2 && x.g.r2 >= g.r1 && x.g.c1 <= g.c2 && x.g.c2 >= g.c1)); refresh(); changed(); return; }
    const fields = r === 'list'
      ? [{ key: 'list', label: 'Items, separated by commas — or a range like =$F$1:$F$10', value: ex?.type === 'list' ? ex.list : 'Yes, No', placeholder: 'Paid, Pending, Cancelled' }]
      : [{ key: 'min', label: r === 'length' ? 'Minimum length' : 'Minimum', type: 'number', value: ex?.min ?? '' }, { key: 'max', label: r === 'length' ? 'Maximum length' : 'Maximum', type: 'number', value: ex?.max ?? '' }];
    fields.push({ key: 'msg', label: 'Error message (optional)', value: ex?.msg || '' });
    const o = await form(r === 'list' ? 'Dropdown list' : 'Allowed values', fields, 'Apply'); if (!o) return;
    snapshot(); S.dv = S.dv.filter(x => !(x.g.r1 >= g.r1 && x.g.r2 <= g.r2 && x.g.c1 >= g.c1 && x.g.c2 <= g.c2));
    S.dv.push({ g: { ...g }, type: r, ...o }); refresh(); changed();
    if (r === 'list') toast('Tap a cell twice to pick from the list');
  }

  /* ---------- borders ---------- */
  let borderColor = '#000000';
  function setStyles(list) { // list of [r, c, patch]
    for (const [r, c, patch] of list) {
      const k = key(r, c); const cl = S.cells[k] || (S.cells[k] = { v: '', s: {} }); cl.s = { ...(cl.s || {}), ...patch };
      Object.keys(cl.s).forEach(x => cl.s[x] === undefined && delete cl.s[x]);
      if (cl.v === '' && !Object.keys(cl.s).length) delete S.cells[k];
    }
  }
  async function bordersMenu() {
    const r = await actionSheet('Borders', [
      { icon: 'grid-3x3', label: 'All borders', value: 'all' }, { icon: 'square', label: 'Outside borders', value: 'out' },
      { icon: 'square', label: 'Thick outside borders', value: 'thick' }, { icon: 'grid-2x2', label: 'Inside borders', value: 'in' },
      { icon: 'panel-bottom', label: 'Bottom border', value: 'b' }, { icon: 'panel-top', label: 'Top border', value: 't' },
      { icon: 'panel-left', label: 'Left border', value: 'l' }, { icon: 'panel-right', label: 'Right border', value: 'r' },
      { icon: 'minus', label: 'Thick bottom border', value: 'tb' }, { icon: 'equal', label: 'Double bottom border (totals)', value: 'db' },
      { icon: 'square-dashed', label: 'Dashed outside', value: 'dash' },
      { icon: 'palette', html: `Border color <span style="display:inline-block;width:14px;height:14px;border-radius:3px;vertical-align:-2px;margin-left:6px;background:${borderColor}"></span>`, value: 'color' },
      { icon: 'square-x', label: 'No border', value: 'none' },
    ]);
    if (!r) return;
    if (r === 'color') { const c = await pickColor('Border color', false); if (c) borderColor = c; return bordersMenu(); }
    applyBorders(r);
  }
  function applyBorders(kind) {
    const g = selRange(); snapshot(); const L = [], col = borderColor === '#000000' ? undefined : borderColor;
    const each = (fn) => { for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c); };
    const outside = (sty) => each((r, c) => { const p = {}; if (r === g.r1) p.bt = sty; if (r === g.r2) p.bb = sty; if (c === g.c1) p.bl = sty; if (c === g.c2) p.br = sty; if (Object.keys(p).length) L.push([r, c, { ...p, bcol: col }]); });
    if (kind === 'none') {
      each((r, c) => L.push([r, c, { bt: undefined, bb: undefined, bl: undefined, br: undefined, bcol: undefined }]));
      for (let c = g.c1; c <= g.c2; c++) { if (g.r1) L.push([g.r1 - 1, c, { bb: undefined }]); L.push([g.r2 + 1, c, { bt: undefined }]); }
      for (let r = g.r1; r <= g.r2; r++) { if (g.c1) L.push([r, g.c1 - 1, { br: undefined }]); L.push([r, g.c2 + 1, { bl: undefined }]); }
    }
    else if (kind === 'all') each((r, c) => L.push([r, c, { bt: 'thin', bb: 'thin', bl: 'thin', br: 'thin', bcol: col }]));
    else if (kind === 'out') outside('thin'); else if (kind === 'thick') outside('medium'); else if (kind === 'dash') outside('dashed');
    else if (kind === 'in') each((r, c) => { const p = {}; if (r < g.r2) p.bb = 'thin'; if (c < g.c2) p.br = 'thin'; if (Object.keys(p).length) L.push([r, c, { ...p, bcol: col }]); });
    else if (kind === 'b' || kind === 'tb' || kind === 'db') { for (let c = g.c1; c <= g.c2; c++) L.push([g.r2, c, { bb: kind === 'b' ? 'thin' : kind === 'tb' ? 'medium' : 'double', bcol: col }]); }
    else if (kind === 't') { for (let c = g.c1; c <= g.c2; c++) L.push([g.r1, c, { bt: 'thin', bcol: col }]); }
    else if (kind === 'l') { for (let r = g.r1; r <= g.r2; r++) L.push([r, g.c1, { bl: 'thin', bcol: col }]); }
    else if (kind === 'r') { for (let r = g.r1; r <= g.r2; r++) L.push([r, g.c2, { br: 'thin', bcol: col }]); }
    setStyles(L); refresh(); changed();
  }

  /* ---------- merge ---------- */
  async function mergeMenu() {
    const g = selRange(), any = S.merges.some(m => m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1);
    const r = await actionSheet('Merge', [
      { icon: 'combine', label: 'Merge & Center', value: 'center' }, { icon: 'rows-3', label: 'Merge across (each row)', value: 'across' },
      { icon: 'merge', label: 'Merge cells', value: 'merge' }, any && { icon: 'split', label: 'Unmerge cells', value: 'un' },
    ]);
    if (r) mergeCells(r);
  }
  async function mergeCells(mode) {
    const g = selRange();
    const hit = (m) => m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1;
    if (mode === 'un') { snapshot(); S.merges = S.merges.filter(m => !hit(m)); renderAll(); changed(); return; }
    if (g.r1 === g.r2 && g.c1 === g.c2) return toast('Select two or more cells to merge');
    if (mode === 'across' && g.c1 === g.c2) return toast('Select two or more columns to merge across');
    const keepAt = (r, c) => (mode === 'across' ? c === g.c1 : r === g.r1 && c === g.c1);
    let lost = 0; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (!keepAt(r, c) && rawOf(S, r, c) !== '') lost++;
    if (lost && !(await confirm('Merge cells', 'Merging keeps only the upper-left value and removes the other values.', 'Merge'))) return;
    snapshot();
    S.merges = S.merges.filter(m => !hit(m));
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (!keepAt(r, c)) { const cl = S.cells[key(r, c)]; if (cl) { cl.v = ''; if (!Object.keys(cl.s || {}).length) delete S.cells[key(r, c)]; } }
    if (mode === 'across') { for (let r = g.r1; r <= g.r2; r++) S.merges.push({ r1: r, r2: r, c1: g.c1, c2: g.c2 }); }
    else S.merges.push({ ...g });
    if (mode === 'center') setStyles([[g.r1, g.c1, { al: 'center', va: 'middle' }]]);
    cur = { r: g.r2, c: g.c2 }; anchor = { r: g.r1, c: g.c1 };
    renderAll(); changed();
  }

  /* ---------- hide / unhide, sizes ---------- */
  function hideSel() {
    const g = selRange(); snapshot();
    if (selKind === 'rows') { for (let r = g.r1; r <= g.r2; r++) S.hidR[r] = 1; }
    else { for (let c = g.c1; c <= g.c2; c++) S.hidC[c] = 1; }
    if (selKind === 'cells') toast('Columns hidden'); renderAll(); changed();
  }
  function unhideSel(all) {
    const g = selRange(); snapshot();
    const rows = selKind === 'rows' || (selKind === 'cells' && all === 'rows');
    const map = rows ? S.hidR : S.hidC;
    if (all) { for (const k in map) delete map[k]; }
    else {
      let lo = rows ? g.r1 : g.c1, hi = rows ? g.r2 : g.c2;
      while (lo > 0 && map[lo - 1]) lo--; while (map[hi + 1]) hi++;
      for (let i = lo; i <= hi; i++) delete map[i];
    }
    renderAll(); changed();
  }
  const measureCtx = document.createElement('canvas').getContext('2d');
  function autoFit() {
    const g = selRange(); snapshot(); const ur = Math.max(usedRows(S), 1);
    for (let c = g.c1; c <= g.c2; c++) {
      let w = 0;
      for (let r = 0; r < ur; r++) {
        if (mergeAt(r, c)) continue; const t = display(r, c).text; if (!t) continue; const st = S.cells[key(r, c)]?.s || {};
        measureCtx.font = `${st.b ? 700 : 400} ${st.fs ? st.fs * 1.2 : 13.5}px system-ui, sans-serif`;
        const extra = (S.filter && r === S.filter.r && c >= S.filter.c1 && c <= S.filter.c2) || dvAt(r, c)?.type === 'list' ? 22 : 0;
        w = Math.max(w, measureCtx.measureText(t).width + extra);
      }
      if (w) S.colW[c] = Math.max(36, Math.min(480, Math.ceil(w + 16))); else delete S.colW[c];
    }
    renderAll(); changed();
  }
  async function rowHeight() {
    const g = selRange(); const v = await prompt(`Row height (${g.r1 + 1}${g.r2 > g.r1 ? '–' + (g.r2 + 1) : ''})`, String(S.rowH[g.r1] || 28), { type: 'number', label: 'Pixels' });
    if (!v) return; snapshot(); for (let r = g.r1; r <= g.r2; r++) { const x = Math.max(12, Math.min(400, +v)); if (x === 28) delete S.rowH[r]; else S.rowH[r] = x; } renderAll(); changed();
  }

  /* ---------- touch selection: handles, long-press drag, shortcut bar, autofill ---------- */
  const lastRow = () => Math.max(usedRows(S), 1) - 1, lastCol = () => Math.max(usedCols(S), 1) - 1;
  let lpTimer = 0;
  const selLayer = h(`<div class="sel-layer"><div class="clip-box"></div><div class="sel-box"></div><div class="fill-box"></div><div class="sel-h tl"><i></i></div><div class="sel-h br"><i>${icon('arrow-down')}</i></div></div>`);
  const BARS = {
    cells: [['cut', 'Cut'], ['copy', 'Copy'], ['paste', 'Paste'], ['clear', 'Clear'], ['fill', 'Fill'], ['del', 'Delete'], ['edit', 'Edit'], ['more', '•••']],
    cols: [['cut', 'Cut'], ['copy', 'Copy'], ['paste', 'Paste'], ['clear', 'Clear'], ['ins', 'Insert'], ['del', 'Delete'], ['hide', 'Hide'], ['unhide', 'Unhide'], ['fit', 'AutoFit'], ['width', 'Width'], ['more', '•••']],
    rows: [['cut', 'Cut'], ['copy', 'Copy'], ['paste', 'Paste'], ['clear', 'Clear'], ['ins', 'Insert'], ['del', 'Delete'], ['hide', 'Hide'], ['unhide', 'Unhide'], ['height', 'Height'], ['more', '•••']],
  };
  const bar = h('<div class="sel-bar"></div>');
  const grip = h('<div class="rs-grip"><i></i></div>');
  gridBox.append(selLayer, bar, grip);
  const [clipBox, selBox, fillBox] = selLayer.querySelectorAll('.clip-box,.sel-box,.fill-box');
  const hTL = selLayer.querySelector('.sel-h.tl'), hBR = selLayer.querySelector('.sel-h.br');
  const show = (el, on) => { el.style.display = on ? '' : 'none'; };
  var placeRaf; // var: placeSoon may run before this block (hoisted)
  function placeSoon() { cancelAnimationFrame(placeRaf); placeRaf = requestAnimationFrame(placeSel); }
  function rectOf(g) {
    // a corner in a row that is not in the page: the nearest row that is (it lies outside the view anyway)
    let p = posOf(g.r1), q = posOf(g.r2 + 1) - 1;
    if (p >= V.head) p = Math.max(p, V.a); if (q >= V.head) q = Math.min(q, V.b - 1); if (q >= V.head && q < V.a) q = V.head - 1;
    if (p > q) return null;
    const a = visEl(V.list[p], g.c1), b = visEl(V.list[q], g.c2); if (!a || !b) return null;
    const box = gridBox.getBoundingClientRect(), ra = a.getBoundingClientRect(), rb = b.getBoundingClientRect();
    return { x1: ra.left - box.left, y1: ra.top - box.top, x2: rb.right - box.left, y2: rb.bottom - box.top };
  }
  const putBox = (el, q) => { el.style.left = q.x1 + 'px'; el.style.top = q.y1 + 'px'; el.style.width = Math.max(0, q.x2 - q.x1) + 'px'; el.style.height = Math.max(0, q.y2 - q.y1) + 'px'; };
  function viewArea() {
    const hr = table.rows[0].getBoundingClientRect().height, rw = table.rows[0].cells[0].getBoundingClientRect().width;
    return { x1: rw, y1: hr, x2: gridWrap.clientWidth, y2: gridWrap.clientHeight };
  }
  function placeSel() {
    const on = !!table && touchUI && !editing;
    show(selLayer, on); if (!on) { show(bar, false); show(grip, false); return; }
    const v = viewArea();
    selLayer.style.clipPath = `inset(${v.y1}px 0 0 ${v.x1}px)`;
    const q = rectOf(selRange()); if (!q) { show(selLayer, false); show(bar, false); return; }
    putBox(selBox, q);
    const cq = clip && clip.sheet === S ? rectOf({ r1: clip.r, c1: clip.c, r2: clip.r + clip.cells.length - 1, c2: clip.c + clip.cells[0].length - 1 }) : null;
    show(clipBox, !!cq); if (cq) putBox(clipBox, cq);
    const ft = drag?.kind === 'fill' && drag.target ? rectOf(drag.target) : null;
    show(fillBox, !!ft); if (ft) putBox(fillBox, ft);
    const inView = (x, y) => x >= v.x1 - 2 && x <= v.x2 + 2 && y >= v.y1 - 2 && y <= v.y2 + 2;
    hTL.style.left = q.x1 + 'px'; hTL.style.top = q.y1 + 'px'; show(hTL, !fillMode && inView(q.x1, q.y1));
    hBR.style.left = q.x2 + 'px'; hBR.style.top = q.y2 + 'px'; show(hBR, inView(q.x2, q.y2)); hBR.classList.toggle('fill', fillMode);
    // shortcut bar: above the selection, else below it, else pinned to the top of the grid
    const visible = q.x2 > v.x1 && q.x1 < v.x2 && q.y2 > v.y1 && q.y1 < v.y2;
    // resize grip on the edge of the last selected column / row header
    const gripOn = (selKind === 'cols' || selKind === 'rows') && !drag && !rs;
    show(grip, gripOn);
    if (gripOn) {
      const box = gridBox.getBoundingClientRect(), g = selRange();
      const th = selKind === 'cols' ? table.rows[0].cells[g.c2 + 1] : rowEl(g.r2)?.cells[0];
      const tr = th?.getBoundingClientRect();
      if (!tr || !tr.width) show(grip, false);
      else { grip.className = 'rs-grip ' + selKind; grip.style.left = (selKind === 'cols' ? tr.right : tr.left + tr.width / 2) - box.left + 'px'; grip.style.top = (selKind === 'cols' ? tr.top + tr.height / 2 : tr.bottom) - box.top + 'px'; }
    }
    const barOn = showBar && !drag && !fillMode && visible && !rs; show(bar, barOn); if (!barOn) return;
    if (bar.dataset.kind !== selKind) { bar.dataset.kind = selKind; bar.innerHTML = BARS[selKind].map(([a, l]) => `<button data-a="${a}">${l}</button>`).join(''); }
    const bw = bar.offsetWidth, bh = bar.offsetHeight, W = gridBox.clientWidth;
    let by = q.y1 - bh - 12;
    if (by < v.y1 + 2) by = q.y2 + 18;
    if (by + bh > v.y2 - 4) by = Math.max(v.y1 + 4, Math.min(q.y1, v.y2) - bh - 12, v.y1 + 4);
    bar.style.left = Math.max(4, Math.min(W - bw - 4, (q.x1 + q.x2) / 2 - bw / 2)) + 'px'; bar.style.top = by + 'px';
  }
  new ResizeObserver(() => { scrollView(); placeSoon(); }).observe(gridWrap);
  const boxRO = new ResizeObserver(placeSoon); boxRO.observe(gridBox);

  // Which cell is under a screen point (clamped into the cell area, below the sticky headers)
  function cellAt(x, y) {
    const wr = gridWrap.getBoundingClientRect(), v = viewArea();
    x = Math.min(Math.max(x, wr.left + v.x1 + 2), wr.left + v.x2 - 2); y = Math.min(Math.max(y, wr.top + v.y1 + 2), wr.top + v.y2 - 2);
    for (const el of document.elementsFromPoint(x, y)) if (el.tagName === 'TD' && el.closest('table') === table) return { r: +el.dataset.r, c: +el.dataset.c };
    return null;
  }
  let showBarBefore = false;
  let drag = null; // { kind: 'tl'|'br'|'lp'|'fill', x, y, src, target }
  function startDrag(kind, x, y) {
    const g = selRange();
    drag = { kind, x, y, x0: x, y0: y, src: g };
    if (kind === 'tl') { anchor = selKind === 'cells' ? { r: g.r2, c: g.c2 } : anchor; }
    if (kind === 'br') { anchor = selKind === 'cells' ? { r: g.r1, c: g.c1 } : anchor; }
    if (kind === 'tl' || kind === 'br') { if (selKind === 'cols') anchor = { r: 0, c: kind === 'tl' ? g.c2 : g.c1 }; if (selKind === 'rows') anchor = { r: kind === 'tl' ? g.r2 : g.r1, c: 0 }; }
    autoScroll(); placeSoon();
  }
  function moveDrag(x, y) {
    if (!drag) return; drag.x = x; drag.y = y;
    if (!drag.moved && Math.hypot(x - drag.x0, y - drag.y0) < 8) return;
    drag.moved = true;
    const p = cellAt(x, y); if (!p) return;
    if (drag.kind === 'fill') {
      const g = drag.src, dn = p.r - g.r2, up = g.r1 - p.r, rt = p.c - g.c2, lf = g.c1 - p.c, m = Math.max(dn, up, rt, lf);
      drag.target = m <= 0 ? null : m === dn ? { ...g, r2: p.r } : m === up ? { ...g, r1: p.r } : m === rt ? { ...g, c2: p.c } : { ...g, c1: p.c };
      placeSoon(); return;
    }
    let n = p;
    if (selKind === 'cols') n = { r: lastRow(), c: p.c }; else if (selKind === 'rows') n = { r: p.r, c: lastCol() };
    if (n.r !== cur.r || n.c !== cur.c) { cur = n; paintSelection(); }
  }
  function endDrag() {
    if (!drag) return;
    const d = drag; drag = null; cancelAnimationFrame(scrollRaf);
    if (d.kind === 'fill') { fillMode = false; if (d.target) autofill(d.src, d.target); }
    else if (!d.moved && d.kind !== 'lp') { // a handle tapped, not dragged: same as tapping the cell under it
      const g = d.src; anchor = { r: g.r1, c: g.c1 }; cur = { r: g.r2, c: g.c2 };
      if (g.r1 === g.r2 && g.c1 === g.c2) { if (showBarBefore) return startEdit(g.r1, g.c1); }
      paintSelection();
    }
    showBar = true; placeSoon();
  }
  let scrollRaf = 0;
  function autoScroll() {
    cancelAnimationFrame(scrollRaf);
    const step = () => {
      if (!drag) return;
      const wr = gridWrap.getBoundingClientRect(), v = viewArea(), E = 36;
      let dx = 0, dy = 0;
      if (drag.y > wr.top + v.y2 - E) dy = (drag.y - (wr.top + v.y2 - E)) / 2.5; else if (drag.y < wr.top + v.y1 + E) dy = -((wr.top + v.y1 + E) - drag.y) / 2.5;
      if (drag.x > wr.left + v.x2 - E) dx = (drag.x - (wr.left + v.x2 - E)) / 2.5; else if (drag.x < wr.left + v.x1 + E) dx = -((wr.left + v.x1 + E) - drag.x) / 2.5;
      if (dx || dy) { const sl = gridWrap.scrollLeft, st = gridWrap.scrollTop; gridWrap.scrollLeft += Math.round(dx); gridWrap.scrollTop += Math.round(dy); if (sl !== gridWrap.scrollLeft || st !== gridWrap.scrollTop) moveDrag(drag.x, drag.y); }
      scrollRaf = requestAnimationFrame(step);
    };
    scrollRaf = requestAnimationFrame(step);
  }
  for (const [el, kind] of [[hTL, 'tl'], [hBR, 'br']]) {
    el.addEventListener('pointerdown', (e) => { e.preventDefault(); e.stopPropagation(); el.setPointerCapture(e.pointerId); showBarBefore = showBar; showBar = false; startDrag(kind === 'br' && fillMode ? 'fill' : kind, e.clientX, e.clientY); });
    el.addEventListener('pointermove', (e) => { if (drag) moveDrag(e.clientX, e.clientY); });
    el.addEventListener('pointerup', endDrag); el.addEventListener('pointercancel', endDrag);
  }
  // While a long-press drag is running, stop the page from scrolling and follow the finger.
  gridWrap.addEventListener('touchmove', (e) => { if (drag?.kind === 'lp') { e.preventDefault(); const t = e.touches[0]; moveDrag(t.clientX, t.clientY); } }, { passive: false });
  gridWrap.addEventListener('touchend', () => { if (drag?.kind === 'lp') { downInfo = null; endDrag(); } });
  const onDocDown = (e) => { if (showBar && !gridBox.contains(e.target)) { showBar = false; placeSoon(); } };
  document.addEventListener('pointerdown', onDocDown, true);
  bar.addEventListener('pointerdown', (e) => e.preventDefault());
  bar.addEventListener('click', async (e) => {
    const a = e.target.closest('button')?.dataset.a; if (!a) return;
    showBar = false; placeSoon();
    if (a === 'cut') copy(true); else if (a === 'copy') copy(false); else if (a === 'paste') await paste();
    else if (a === 'clear') clearSel('contents');
    else if (a === 'fill') { fillMode = true; placeSoon(); toast('Drag the arrow handle to fill (series like 1, 2, 3 / Mon, Tue / Jan, Feb continue automatically)'); }
    else if (a === 'del') deleteMenu();
    else if (a === 'ins') { const g = selRange(); if (selKind === 'rows') insertRows(g.r1, g.r2 - g.r1 + 1); else insertCols(g.c1, g.c2 - g.c1 + 1); }
    else if (a === 'hide') hideSel(); else if (a === 'unhide') unhideSel(); else if (a === 'fit') autoFit(); else if (a === 'width') colWidth(); else if (a === 'height') rowHeight();
    else if (a === 'edit') startEdit(cur.r, cur.c);
    else if (a === 'more') cellMenu();
  });

  async function deleteMenu() {
    const g = selRange(), nr = g.r2 - g.r1 + 1, nc = g.c2 - g.c1 + 1;
    if (selKind === 'cols') return insertCols(g.c1, -nc);
    if (selKind === 'rows') return insertRows(g.r1, -nr);
    const r = await actionSheet('Delete', [
      { icon: 'arrow-up', label: 'Shift cells up', value: 'up' }, { icon: 'arrow-left', label: 'Shift cells left', value: 'left' },
      { icon: 'trash', label: nr > 1 ? `Delete ${nr} rows` : 'Delete entire row', value: 'row' }, { icon: 'trash-2', label: nc > 1 ? `Delete ${nc} columns` : 'Delete entire column', value: 'col' },
    ]);
    if (r === 'row') insertRows(g.r1, -nr); else if (r === 'col') insertCols(g.c1, -nc);
    else if (r === 'up' || r === 'left') {
      snapshot(); const out = {};
      for (const k in S.cells) {
        const [rr, cc] = k.split(',').map(Number);
        if (rr >= g.r1 && rr <= g.r2 && cc >= g.c1 && cc <= g.c2) continue;
        if (r === 'up' && cc >= g.c1 && cc <= g.c2 && rr > g.r2) out[key(rr - nr, cc)] = S.cells[k];
        else if (r === 'left' && rr >= g.r1 && rr <= g.r2 && cc > g.c2) out[key(rr, cc - nc)] = S.cells[k];
        else out[k] = S.cells[k];
      }
      S.cells = out; refresh(); changed();
    }
  }


  /* ---------- resize columns / rows by dragging ---------- */
  let rs = null; // { axis, x0, y0, list: [[index, size0]] }
  function startResize(axis, x, y) {
    const g = selRange(); snapshot();
    const list = axis === 'c' ? Array.from({ length: g.c2 - g.c1 + 1 }, (_, i) => [g.c1 + i, colW(g.c1 + i)]) : Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => [g.r1 + i, S.rowH[g.r1 + i] || 28]);
    rs = { axis, x0: x, y0: y, list }; showBar = false; placeSoon();
  }
  function moveResize(x, y) {
    if (!rs) return;
    const d = (rs.axis === 'c' ? x - rs.x0 : y - rs.y0) / zoom;
    for (const [i, s0] of rs.list) {
      const v = Math.round(Math.max(rs.axis === 'c' ? 20 : 12, Math.min(rs.axis === 'c' ? 800 : 400, s0 + d)));
      if (rs.axis === 'c') { S.colW[i] = v; const ce = table.querySelector(`col[data-c="${i}"]`); if (ce) ce.style.width = v + 'px'; }
      else { S.rowH[i] = v; const tr = rowEl(i); if (tr) tr.style.height = v + 'px'; }
    }
    if (rs.axis === 'c') { let tw = 45; table.querySelectorAll('col[data-c]').forEach(ce => { tw += parseFloat(ce.style.width); }); table.style.width = tw + 'px'; }
    placeSel();
  }
  function endResize() { if (!rs) return; rs = null; renderAll(); changed(); showBar = touchUI; placeSoon(); }
  grip.addEventListener('pointerdown', (e) => { e.preventDefault(); e.stopPropagation(); grip.setPointerCapture(e.pointerId); startResize(selKind === 'rows' ? 'r' : 'c', e.clientX, e.clientY); });
  grip.addEventListener('pointermove', (e) => moveResize(e.clientX, e.clientY));
  grip.addEventListener('pointerup', endResize); grip.addEventListener('pointercancel', endResize);
  // Mouse: drag the right edge of a column header / bottom edge of a row header
  gridWrap.addEventListener('pointerdown', (e) => {
    if (e.pointerType !== 'mouse') return; const th = e.target.closest('th'); if (!th || th.classList.contains('corner')) return;
    const r = th.getBoundingClientRect(), isC = th.dataset.c != null;
    if (isC ? e.clientX < r.right - 6 : e.clientY < r.bottom - 5) return;
    e.stopImmediatePropagation(); e.preventDefault();
    const i = +(isC ? th.dataset.c : th.dataset.r);
    const g = selRange(); const inSel = isC ? selKind === 'cols' && i >= g.c1 && i <= g.c2 : selKind === 'rows' && i >= g.r1 && i <= g.r2;
    if (!inSel) { if (isC) { selKind = 'cols'; anchor = { r: 0, c: i }; cur = { r: lastRow(), c: i }; } else { selKind = 'rows'; anchor = { r: i, c: 0 }; cur = { r: i, c: lastCol() }; } paintSelection(); }
    startResize(isC ? 'c' : 'r', e.clientX, e.clientY);
    const mv = (ev) => moveResize(ev.clientX, ev.clientY), up = () => { window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); endResize(); };
    window.addEventListener('pointermove', mv); window.addEventListener('pointerup', up);
  }, true);
  gridWrap.addEventListener('mousemove', (e) => {
    const th = e.target.closest('th'); if (!th || th.classList.contains('corner')) { gridWrap.style.cursor = ''; return; }
    const r = th.getBoundingClientRect();
    gridWrap.style.cursor = th.dataset.c != null && e.clientX >= r.right - 6 ? 'col-resize' : th.dataset.r != null && e.clientY >= r.bottom - 5 ? 'row-resize' : '';
  });

  /* ---------- pinch to zoom ---------- */
  let pinch = null, pinchEnd = 0;
  const tdist = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  gridWrap.addEventListener('touchstart', (e) => {
    if (e.touches.length !== 2) return;
    clearTimeout(lpTimer); downInfo = null; if (drag?.kind === 'lp') { drag = null; cancelAnimationFrame(scrollRaf); }
    pinch = { d0: tdist(e.touches), z0: zoom };
  }, { passive: true });
  gridWrap.addEventListener('touchmove', (e) => {
    if (!pinch || e.touches.length !== 2) return; e.preventDefault();
    const wr = gridWrap.getBoundingClientRect();
    const mx = (e.touches[0].clientX + e.touches[1].clientX) / 2 - wr.left, my = (e.touches[0].clientY + e.touches[1].clientY) / 2 - wr.top;
    const cx = (gridWrap.scrollLeft + mx) / zoom, cy = (gridWrap.scrollTop + my) / zoom;
    const nz = Math.round(Math.max(0.4, Math.min(2.5, pinch.z0 * tdist(e.touches) / pinch.d0)) * 100) / 100;
    if (nz === zoom) return;
    zoom = nz; applyZoom(); gridWrap.scrollLeft = cx * zoom - mx; gridWrap.scrollTop = cy * zoom - my;
    statusBar.querySelector('.cnt').textContent = Math.round(zoom * 100) + '%';
  }, { passive: false });
  gridWrap.addEventListener('touchend', (e) => { if (pinch && e.touches.length < 2) { pinch = null; pinchEnd = Date.now(); setTimeout(updateStatus, 900); } });

  /* ---------- autofill (series) ---------- */
  const NAME_LISTS = [
    ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'],
    ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'],
    ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'],
    ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'],
    ['रविवार', 'सोमवार', 'मंगळवार', 'बुधवार', 'गुरुवार', 'शुक्रवार', 'शनिवार'],
    ['जानेवारी', 'फेब्रुवारी', 'मार्च', 'एप्रिल', 'मे', 'जून', 'जुलै', 'ऑगस्ट', 'सप्टेंबर', 'ऑक्टोबर', 'नोव्हेंबर', 'डिसेंबर'],
  ];
  const mod = (a, n) => ((a % n) + n) % n;
  function seqInfo(v) {
    if (typeof v === 'number') return { t: 'num', n: v };
    if (v && typeof v === 'object' && 'date' in v) return { t: 'date', n: v.date };
    if (typeof v !== 'string' || v[0] === '=' || !v.trim()) return null;
    const low = v.trim().toLowerCase();
    for (const list of NAME_LISTS) { const i = list.indexOf(low); if (i >= 0) return { t: 'name', list, n: i, cs: v === v.toUpperCase() && v !== low ? 'up' : v[0] !== low[0] ? 'cap' : 'low' }; }
    const m = /^(.*?)(\d+)$/.exec(v); if (m) return { t: 'tn', pre: m[1], n: +m[2], w: m[2][0] === '0' ? m[2].length : 0 };
    return null;
  }
  // Returns k -> cell for position k along the line (0..n-1 are the source cells; k may be negative).
  function seriesFor(src, shiftAt) {
    const n = src.length, inf = src.map(cl => (cl ? seqInfo(cl.v) : null)), f = inf[0];
    const same = f && inf.every(i => i && i.t === f.t && (i.t !== 'tn' || i.pre === f.pre) && (i.t !== 'name' || i.list === f.list));
    const styleAt = (k) => ({ ...(src[mod(k, n)]?.s || {}) });
    if (same && !(n === 1 && f.t === 'num')) {
      let a = f.n, b = f.t === 'num' ? 0 : 1; // value(k) = a + b*k
      if (n > 1) { const mk = (n - 1) / 2, mx = inf.reduce((s, i) => s + i.n, 0) / n; let sxy = 0, sxx = 0; inf.forEach((i, k) => { sxy += (k - mk) * (i.n - mx); sxx += (k - mk) ** 2; }); b = sxy / sxx; a = mx - b * mk; }
      const fix = (x) => Math.round(x * 1e10) / 1e10;
      return (k) => {
        const x = fix(a + b * k); let v;
        if (f.t === 'num') v = x;
        else if (f.t === 'date') v = { date: Math.round(x) };
        else if (f.t === 'tn') { const num = Math.abs(Math.round(x)); v = f.pre + (f.w ? String(num).padStart(f.w, '0') : num); }
        else { const w = f.list[mod(Math.round(x), f.list.length)]; v = f.cs === 'up' ? w.toUpperCase() : f.cs === 'cap' ? w[0].toUpperCase() + w.slice(1) : w; }
        return { v, s: styleAt(k) };
      };
    }
    return (k) => {
      const j = mod(k, n), cl = src[j]; if (!cl) return null;
      let v = cl.v; if (typeof v === 'string' && v[0] === '=') v = shiftAt(v, k - j);
      return { v: v && typeof v === 'object' ? { ...v } : v, s: { ...(cl.s || {}) } };
    };
  }
  function autofill(g, t) {
    snapshot();
    const vert = t.r1 !== g.r1 || t.r2 !== g.r2;
    const put = (r, c, o) => { const k = key(r, c); if (!o || (o.v === '' && !Object.keys(o.s || {}).length)) delete S.cells[k]; else S.cells[k] = o; };
    if (vert) {
      for (let c = g.c1; c <= g.c2; c++) {
        const fn = seriesFor(Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => S.cells[key(g.r1 + i, c)] || null), (v, d) => shiftFormula(v, d, 0));
        for (let r = t.r1; r <= t.r2; r++) if (r < g.r1 || r > g.r2) put(r, c, fn(r - g.r1));
      }
    } else {
      for (let r = g.r1; r <= g.r2; r++) {
        const fn = seriesFor(Array.from({ length: g.c2 - g.c1 + 1 }, (_, i) => S.cells[key(r, g.c1 + i)] || null), (v, d) => shiftFormula(v, 0, d));
        for (let c = t.c1; c <= t.c2; c++) if (c < g.c1 || c > g.c2) put(r, c, fn(c - g.c1));
      }
    }
    anchor = { r: t.r1, c: t.c1 }; cur = { r: t.r2, c: t.c2 }; selKind = 'cells';
    let grow = false;
    if (t.r2 >= S.rows - 5) { S.rows = t.r2 + 50; grow = true; } if (t.c2 >= S.cols - 1) { S.cols = t.c2 + 5; grow = true; }
    grow ? renderAll() : refresh(); paintSelection(); changed();
  }

  fxIn.addEventListener('focus', () => { if (S.protect) { toast('Sheet is protected — unprotect it in the Review tab'); fxIn.blur(); return; } if (editing) { const ed = editing; editing = null; const i = ed.input; (i.parentNode?.tagName === 'FORM' ? i.parentNode : i).remove(); fxIn.value = ed.input.value; } });
  onEnter(fxIn, () => { if (fxIn.value !== rawText(cur.r, cur.c) && validateInput(cur.r, cur.c, fxIn.value)) { setCell(cur.r, cur.c, fxIn.value); refresh(); changed(); } fxIn.blur(); select(cur.r + 1, cur.c); });
  fxIn.addEventListener('keydown', (e) => {
    if (isComposing(e)) return;
    if (e.key === 'Escape') { fxIn.value = rawText(cur.r, cur.c); fxIn.blur(); }
  });
  fxIn.addEventListener('blur', () => { setTimeout(() => { if (S.protect) { fxIn.value = rawText(cur.r, cur.c); return; } if (document.activeElement !== fxIn && fxIn.value !== rawText(cur.r, cur.c)) { setCell(cur.r, cur.c, fxIn.value); refresh(); changed(); } }, 150); });
  const toggleRange = () => { rangeMode = !rangeMode; fx.querySelector('[data-a=range]').classList.toggle('active', rangeMode); updateStatus(); toast(rangeMode ? 'Range mode: tap another cell to select a block' : 'Range mode off'); };
  fx.querySelector('[data-a=range]').onclick = toggleRange;

  // Keyboard (hardware keyboards / desktop)
  const onKey = (e) => {
    if (editing || document.activeElement === fxIn || document.querySelector('.scrim') || inTextField(e) || isComposing(e)) return;
    if (!container.isConnected) return;
    const mod = e.ctrlKey || e.metaKey;
    const mv = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], Enter: [1, 0], Tab: [0, 1] }[e.key];
    if (mv) { e.preventDefault(); showBar = false; select(cur.r + mv[0], cur.c + mv[1], e.shiftKey && e.key.startsWith('Arrow')); return; }
    if (mod && e.key === 'z') { e.preventDefault(); undo(); } else if (mod && e.key === 'y') { e.preventDefault(); redo(); }
    else if (mod && e.key === 'c') { e.preventDefault(); copy(false); } else if (mod && e.key === 'x') { e.preventDefault(); copy(true); } else if (mod && e.key === 'v') { e.preventDefault(); paste(); }
    else if (mod && e.key === 'b') { e.preventDefault(); styleSel({ b: !curStyle().b || undefined }); }
    else if (mod && e.key === 's') { e.preventDefault(); shell.save(); }
    else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); clearSel('contents'); }
    else if (e.key === 'F2') { e.preventDefault(); startEdit(cur.r, cur.c); }
    else if (e.key.length === 1 && !mod) { e.preventDefault(); startEdit(cur.r, cur.c, e.key); }
  };
  document.addEventListener('keydown', onKey);

  /* ---------- operations ---------- */
  async function cellMenu() {
    const r = await actionSheet(refEl.textContent, [
      { icon: 'pencil', label: 'Edit cell', value: 'edit' },
      { icon: 'scissors', label: 'Cut', value: 'cut' }, { icon: 'copy', label: 'Copy', value: 'copy' }, { icon: 'clipboard-paste', label: 'Paste', value: 'paste' },
      { icon: 'clipboard-type', label: 'Paste values only', value: 'pastev' }, { icon: 'clipboard-list', label: 'Paste special…', value: 'pastes' },
      '-',
      ...(S.cells[key(cur.r, cur.c)]?.l ? [{ icon: 'external-link', label: 'Open link', value: 'olink' }] : []),
      ...(S.cells[key(cur.r, cur.c)]?.n ? [{ icon: 'message-square', label: 'Note: ' + S.cells[key(cur.r, cur.c)].n.slice(0, 60), value: 'note' }] : [{ icon: 'message-square-plus', label: 'Add note', value: 'note' }]),
      { icon: 'link', label: 'Hyperlink…', value: 'link' }, { icon: 'paintbrush', label: 'Format painter', value: 'paint' },
      '-',
      { icon: 'arrow-down-to-dot', label: 'Fill series (drag handle)', value: 'fills' }, { icon: 'arrow-down-from-line', label: 'Fill down', value: 'fd' }, { icon: 'arrow-right-from-line', label: 'Fill right', value: 'fr' },
      { icon: 'arrow-down-a-z', label: 'Sort A→Z', value: 'sa' }, { icon: 'arrow-down-z-a', label: 'Sort Z→A', value: 'sz' },
      '-',
      { icon: 'arrow-up-to-line', label: 'Insert row above', value: 'ira' }, { icon: 'arrow-left-to-line', label: 'Insert column left', value: 'icl' },
      { icon: 'trash', label: 'Delete row', value: 'dr' }, { icon: 'trash-2', label: 'Delete column', value: 'dc' },
      { icon: 'eraser', label: 'Clear', value: 'clear' },
      { icon: 'text-select', label: rangeMode ? 'Exit range select' : 'Select range', value: 'range' },
    ]);
    const g = selRange();
    if (r === 'edit') startEdit(cur.r, cur.c);
    else if (r === 'cut') copy(true); else if (r === 'copy') copy(false); else if (r === 'paste') paste(); else if (r === 'pastev') paste(true); else if (r === 'pastes') pasteSpecial(); else if (r === 'olink') openLink(); else if (r === 'note') editNote(); else if (r === 'link') editLink(); else if (r === 'paint') formatPainter();
    else if (r === 'ira') insertRows(g.r1, 1); else if (r === 'icl') insertCols(g.c1, 1);
    else if (r === 'dr') insertRows(g.r1, -(g.r2 - g.r1 + 1)); else if (r === 'dc') insertCols(g.c1, -(g.c2 - g.c1 + 1));
    else if (r === 'clear') clearMenu(); else if (r === 'range') toggleRange();
    else if (r === 'fills') { fillMode = true; touchUI = true; placeSoon(); toast('Drag the arrow handle to fill'); }
    else if (r === 'fd') fill('down'); else if (r === 'fr') fill('right'); else if (r === 'sa') sortSel(1); else if (r === 'sz') sortSel(-1);
  }
  async function clearMenu() {
    const r = await actionSheet('Clear', [{ icon: 'eraser', label: 'Clear contents', value: 'contents' }, { icon: 'paintbrush', label: 'Clear formatting', value: 'format' }, { icon: 'trash-2', label: 'Clear all', value: 'all' }]);
    if (r) clearSel(r);
  }
  function clearSel(what) {
    snapshot();
    forSel((r, c) => { const k = key(r, c); const cl = S.cells[k]; if (!cl) return; if (what === 'all') delete S.cells[k]; else if (what === 'format') { cl.s = {}; if (cl.v === '') delete S.cells[k]; } else { cl.v = ''; if (!Object.keys(cl.s || {}).length) delete S.cells[k]; } });
    refresh(); changed();
  }
  function copy(cut) {
    const g = selRange(); const cells = [];
    for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(JSON.parse(JSON.stringify(S.cells[key(r, c)] || null))); cells.push(row); }
    const vals = cells.map((row, i) => row.map((_, j) => { const v = valueOf(S, g.r1 + i, g.c1 + j); return isErr(v) ? v.code : v; }));
    const tsv = cells.map((row, i) => row.map((_, j) => display(g.r1 + i, g.c1 + j).text).join('\t')).join('\n');
    clip = { cells, vals, tsv, r: g.r1, c: g.c1, cut, sheet: S };
    navigator.clipboard?.writeText(tsv).catch(() => {});
    toast(cut ? 'Cut' : 'Copied'); placeSoon();
  }
  async function paste(valuesOnly = false) {
    snapshot();
    // Text copied in another app since our last copy wins over our own copied cells.
    let sys = null;
    try { sys = await Promise.race([navigator.clipboard.readText(), new Promise(r => setTimeout(() => r(null), 400))]); } catch { sys = null; }
    if (clip && sys != null && sys.trim() && sys.replace(/\r/g, '').trim() !== clip.tsv.trim()) clip = null;
    if (clip) {
      const dr = cur.r - clip.r, dc = cur.c - clip.c;
      clip.cells.forEach((row, i) => row.forEach((cl, j) => {
        const k = key(cur.r + i, cur.c + j);
        if (!cl) { delete S.cells[k]; return; }
        let v = cl.v;
        if (valuesOnly) v = clipVal(i, j);
        else if (typeof v === 'string' && v[0] === '=' && !clip.cut) v = shiftFormula(v, dr, dc);
        const st = { ...(cl.s || {}) }; if (!clipHere()) delete st._x; // style numbers belong to their own file
        S.cells[k] = { v, s: st, ...(cl.n ? { n: cl.n } : {}), ...(cl.l ? { l: cl.l } : {}) };
      }));
      if (clip.cut && !clipHere()) clip = { ...clip, cut: false }; // moved from another file: that file is already closed, keep it as a copy
      else if (clip.cut) { clip.cells.forEach((row, i) => row.forEach((_, j) => { const rr = clip.r + i, cc = clip.c + j; if (clip.sheet !== S || rr < cur.r || rr >= cur.r + clip.cells.length || cc < cur.c || cc >= cur.c + row.length) delete clip.sheet.cells[key(rr, cc)]; })); clip = null; }
    } else {
      const text = sys;
      if (!text) return toast('Nothing to paste. Copy cells first');
      text.replace(/\r/g, '').split('\n').filter((l, i, a) => l || i < a.length - 1).forEach((line, i) => line.split('\t').forEach((v, j) => setCell(cur.r + i, cur.c + j, v, { record: false })));
    }
    refresh(); changed();
  }
  function insertLines(axis, at, n) {
    if (n === 0) return; snapshot();
    shiftLines(wb.sheets, S, axis, at, n);
    for (const k in wb.names) wb.names[k] = adjustRefs(wb.names[k], axis, at, n, false, S.name);
    if (S.sid != null) wb.ops.push({ sid: S.sid, axis, at, n }); // replayed on the original file when saving
    if (axis === 'r') { S.rows = Math.max(MIN_ROWS, S.rows + n); if (n < 0) cur.r = anchor.r = Math.max(0, Math.min(at, S.rows - 1)); }
    else S.cols = Math.max(MIN_COLS, S.cols + n);
    renderAll(); changed();
  }
  const insertRows = (at, n) => insertLines('r', at, n), insertCols = (at, n) => insertLines('c', at, n);
  async function sortSel(dir) {
    let g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) { // sort the whole data region by this column
      const ur = usedRows(S), uc = usedCols(S); if (ur < 2) return;
      const cr = currentRegion(cur.r, cur.c);
      const hasHeader = await confirm('Sort', `Sort rows ${cr.r1 + 1}–${cr.r2 + 1} by column ${colName(cur.c)}. Does row ${cr.r1 + 1} contain headers?`, `Yes, keep row ${cr.r1 + 1}`);
      g = { ...cr, r1: hasHeader ? cr.r1 + 1 : cr.r1 };
    }
    snapshot();
    const sc = cur.c;
    const rows = [];
    for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(S.cells[key(r, c)]); rows.push({ row, v: valueOf(S, r, sc) }); }
    rows.sort((a, b) => {
      const x = a.v, y = b.v; const ex = x === '' || x == null, ey = y === '' || y == null;
      if (ex || ey) return ex - ey;
      if (typeof x === 'number' && typeof y === 'number') return (x - y) * dir;
      return String(x).localeCompare(String(y), undefined, { numeric: true, sensitivity: 'base' }) * dir;
    });
    rows.forEach((o, i) => o.row.forEach((cl, j) => { const k = key(g.r1 + i, g.c1 + j); if (cl) S.cells[k] = cl; else delete S.cells[k]; }));
    refresh(); changed(); toast('Sorted');
  }
  /* ---------- AutoFilter: header dropdowns with value checklist, search, conditions ---------- */
  // S.filter = { r: headerRow, c1, c2, r2, cols: { [c]: { vals: [text…] | null, op, a, b } } }
  let filtered = new Set();
  function computeFilter() {
    filtered = new Set(); const F = S.filter; if (!F) return;
    const r2 = filterEnd();
    for (const [cs, rule] of Object.entries(F.cols || {})) {
      const c = +cs; const nums = []; for (let r = F.r + 1; r <= r2; r++) { const v = valueOf(S, r, c); if (typeof v === 'number') nums.push(v); }
      const avg = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0, sorted = nums.slice().sort((a, b) => b - a);
      const vals = rule.vals ? new Set(rule.vals) : null;
      for (let r = F.r + 1; r <= r2; r++) {
        const v = valueOf(S, r, c), t = display(r, c).text; let ok = true;
        if (vals && !vals.has(t)) ok = false;
        if (ok && rule.op) {
          const n = typeof v === 'number' ? v : null, a = asNum(rule.a), b = asNum(rule.b), ts = t.toLowerCase(), as = String(rule.a ?? '').toLowerCase();
          switch (rule.op) {
            case 'gt': ok = n != null && n > a; break; case 'lt': ok = n != null && n < a; break; case 'ge': ok = n != null && n >= a; break; case 'le': ok = n != null && n <= a; break;
            case 'eq': ok = a != null && n != null ? n === a : ts === as; break; case 'ne': ok = a != null && n != null ? n !== a : ts !== as; break;
            case 'between': ok = n != null && n >= Math.min(a, b) && n <= Math.max(a, b); break;
            case 'contains': ok = ts.includes(as); break; case 'begins': ok = ts.startsWith(as); break; case 'ends': ok = ts.endsWith(as); break;
            case 'top': ok = n != null && n >= (sorted[Math.min(sorted.length, Math.max(1, a || 10)) - 1] ?? Infinity); break;
            case 'above': ok = n != null && n > avg; break; case 'below': ok = n != null && n < avg; break;
          }
        }
        if (!ok) filtered.add(r);
      }
    }
  }
  const computeFilterFor = (sh) => { const k = S; S = sh; computeFilter(); const out = filtered; S = k; computeFilter(); return out; };
  const filterEnd = () => { // the filter range grows with rows typed right below it (like Excel), and stops at the first empty row
    const F = S.filter; let r2 = F.r2 ?? F.r;
    const hasData = (r) => { for (let c = F.c1; c <= F.c2; c++) { const x = S.cells[r + ',' + c]; if (x && x.v !== '' && x.v != null) return true; } return false; };
    while (r2 < 1048575 && hasData(r2 + 1)) r2++;
    return r2;
  };
  async function filterCol(c = cur.c) {
    if (!S.filter) {
      const g = selRange(); const ur = usedRows(S); if (ur < 2) return toast('Add a header row and some data first');
      const multi = g.r2 > g.r1 || g.c2 > g.c1;
      S.filter = multi ? { r: g.r1, c1: g.c1, c2: g.c2, r2: g.r2, cols: {} } : { r: 0, c1: 0, c2: Math.max(usedCols(S), 1) - 1, r2: 0, cols: {} };
      snapshot(); renderAll(); changed(); toast('Filter on: tap a header cell twice for its options'); return;
    }
    const F = S.filter;
    if (c < F.c1 || c > F.c2) c = F.c1;
    return filterMenu(c);
  }
  async function filterMenu(c) {
    const F = S.filter, r2 = filterEnd(), rule = F.cols[c] || {};
    const counts = new Map(); for (let r = F.r + 1; r <= r2; r++) { const t = display(r, c).text; counts.set(t, (counts.get(t) || 0) + 1); }
    const vals = [...counts.keys()].sort((a, b) => cmpText(a, b)).slice(0, 1000);
    const sel = new Set(rule.vals || vals);
    const body = h(`<div class="flt">
      <div class="flt-sort"><button class="btn tonal" data-s="1">${icon('arrow-down-a-z')} Sort A→Z</button><button class="btn tonal" data-s="-1">${icon('arrow-down-z-a')} Sort Z→A</button></div>
      <label class="field"><span>Condition</span><select class="op">${[['', '— none —'], ['gt', 'Greater than'], ['lt', 'Less than'], ['ge', 'Greater or equal'], ['le', 'Less or equal'], ['eq', 'Equals'], ['ne', 'Does not equal'], ['between', 'Between'], ['contains', 'Text contains'], ['begins', 'Begins with'], ['ends', 'Ends with'], ['top', 'Top N'], ['above', 'Above average'], ['below', 'Below average']].map(([v, l]) => `<option value="${v}" ${rule.op === v ? 'selected' : ''}>${l}</option>`).join('')}</select></label>
      <div class="flt-ab"><input class="a" placeholder="Value" value="${esc(rule.a ?? '')}"><input class="b" placeholder="and" value="${esc(rule.b ?? '')}"></div>
      <input class="flt-q" placeholder="Search values">
      <label class="flt-all"><input type="checkbox" class="all"> <b>(Select all)</b></label>
      <div class="flt-list">${vals.map((v, i) => `<label data-t="${esc(v.toLowerCase())}"><input type="checkbox" data-i="${i}" ${sel.has(v) ? 'checked' : ''}> <span${v ? ' class="no-tr"' : ''}>${esc(v || '(Blanks)')}</span><small>${counts.get(v)}</small></label>`).join('')}</div></div>`);
    const boxes = [...body.querySelectorAll('.flt-list input')], all = body.querySelector('.all'), opSel = body.querySelector('.op');
    const syncAll = () => { const vis = boxes.filter(b => b.parentNode.style.display !== 'none'); all.checked = vis.every(b => b.checked); all.indeterminate = !all.checked && vis.some(b => b.checked); };
    const syncAB = () => { const op = opSel.value; body.querySelector('.flt-ab').style.display = op && !['above', 'below'].includes(op) ? '' : 'none'; body.querySelector('.b').style.display = op === 'between' ? '' : 'none'; };
    syncAll(); syncAB(); opSel.onchange = syncAB;
    all.onchange = () => boxes.forEach(b => { if (b.parentNode.style.display !== 'none') b.checked = all.checked; });
    boxes.forEach(b => b.onchange = syncAll);
    body.querySelector('.flt-q').oninput = (e) => { const q = e.target.value.toLowerCase(); boxes.forEach(b => { b.parentNode.style.display = !q || b.parentNode.dataset.t.includes(q) ? '' : 'none'; if (q) b.checked = b.parentNode.style.display !== 'none'; }); syncAll(); };
    const res = await dialog({ title: `Filter · ${display(F.r, c).text || colName(c)}`, body, buttons: [{ label: 'Clear', value: 'clear' }, { label: 'Cancel', value: null }, { label: 'OK', value: 'ok', kind: 'primary' }],
      onOpen: (el, finish) => body.querySelectorAll('[data-s]').forEach(b => b.onclick = () => finish('sort' + b.dataset.s)) });
    if (!res) return;
    snapshot();
    if (res.startsWith('sort')) { sortRange({ r1: F.r + 1, r2, c1: F.c1, c2: F.c2 }, c, +res.slice(4)); renderAll(); changed(); return; }
    if (res === 'clear') delete F.cols[c];
    else {
      const chosen = vals.filter((_, i) => boxes[i].checked), op = opSel.value;
      const nr = { vals: chosen.length === vals.length ? null : chosen, ...(op ? { op, a: body.querySelector('.a').value, b: body.querySelector('.b').value } : {}) };
      if (!nr.vals && !nr.op) delete F.cols[c]; else F.cols[c] = nr;
    }
    renderAll(); changed();
    const shown = r2 - F.r - filtered.size; toast(Object.keys(F.cols).length ? `${shown} of ${r2 - F.r} rows shown` : 'Showing all rows');
  }
  async function filterOff() { if (!S.filter) return; snapshot(); S.filter = null; renderAll(); changed(); toast('Filter removed'); }
  const cmpText = (a, b) => { const x = parseFloat(a.replace(/[₹$,%]/g, '')), y = parseFloat(b.replace(/[₹$,%]/g, '')); if (!isNaN(x) && !isNaN(y) && /^[-₹$\d.,%\s]+$/.test(a) && /^[-₹$\d.,%\s]+$/.test(b)) return x - y; return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }); };
  function sortRange(g, sc, dir) {
    const rows = [];
    for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(S.cells[key(r, c)]); rows.push({ row, v: valueOf(S, r, sc) }); }
    rows.sort((a, b) => { const x = a.v, y = b.v; const ex = x === '' || x == null, ey = y === '' || y == null; if (ex || ey) return ex - ey; if (typeof x === 'number' && typeof y === 'number') return (x - y) * dir; return String(x).localeCompare(String(y), undefined, { numeric: true, sensitivity: 'base' }) * dir; });
    rows.forEach((o, i) => o.row.forEach((cl, j) => { const k = key(g.r1 + i, g.c1 + j); if (cl) S.cells[k] = cl; else delete S.cells[k]; }));
  }
  function fill(dir) {
    const g = selRange(); snapshot();
    if (dir === 'down') { for (let c = g.c1; c <= g.c2; c++) { const src = S.cells[key(g.r1, c)]; for (let r = g.r1 + 1; r <= g.r2; r++) { if (!src) { delete S.cells[key(r, c)]; continue; } const v = typeof src.v === 'string' && src.v[0] === '=' ? shiftFormula(src.v, r - g.r1, 0) : src.v; S.cells[key(r, c)] = { v, s: { ...src.s } }; } } }
    else { for (let r = g.r1; r <= g.r2; r++) { const src = S.cells[key(r, g.c1)]; for (let c = g.c1 + 1; c <= g.c2; c++) { if (!src) { delete S.cells[key(r, c)]; continue; } const v = typeof src.v === 'string' && src.v[0] === '=' ? shiftFormula(src.v, 0, c - g.c1) : src.v; S.cells[key(r, c)] = { v, s: { ...src.s } }; } } }
    if (g.r1 === g.r2 && g.c1 === g.c2) toast('Select a range first (Select range button), then Fill');
    refresh(); changed();
  }
  async function removeDupes() {
    const ur = usedRows(S), uc = usedCols(S); if (ur < 2) return;
    if (!(await confirm('Remove duplicates', 'Remove rows that are exact duplicates of an earlier row (row 1 is kept as header)?', 'Remove'))) return;
    snapshot(); const seen = new Set(); const keep = [];
    for (let r = 0; r < ur; r++) { const sig = Array.from({ length: uc }, (_, c) => display(r, c).text).join('\u0001'); if (r === 0 || !seen.has(sig)) { seen.add(sig); keep.push(r); } }
    const out = {}; keep.forEach((r, i) => { for (let c = 0; c < uc; c++) { const cl = S.cells[key(r, c)]; if (cl) out[key(i, c)] = cl; } });
    for (const k in S.cells) { const [r, c] = k.split(',').map(Number); if (r >= ur || c >= uc) out[k] = S.cells[k]; }
    const removed = ur - keep.length; S.cells = out; refresh(); changed(); toast(`Removed ${removed} duplicate row(s)`);
  }
  /* Flash fill: learn the pattern of a column from the examples typed in it, fill the empty cells below */
  function flashPlan(c) {
    const ur = usedRows(S), uc = Math.min(usedCols(S), 40);
    const cols = []; for (let k = 0; k < uc; k++) if (k !== c) cols.push(k);
    const rowOf = (r) => { const o = {}; for (const k of cols) { const t = display(r, k).text; if (t !== '') o[k] = String(t); } return o; };
    const rows = []; for (let r = 0; r < ur; r++) { const row = rowOf(r); if (Object.keys(row).length) rows.push({ r, row, out: String(display(r, c).text ?? '') }); }
    const ex = rows.filter(x => x.out !== '' && !S.cells[key(x.r, c)]?.v?.toString().startsWith?.('=')).slice(0, 6);
    const todo = rows.filter(x => x.out === '' && x.r > (ex[0]?.r ?? 0));
    if (!ex.length || !todo.length) return { ex, todo, prog: null };
    const near = cols.slice().sort((a, b) => Math.abs(a - c) - Math.abs(b - c)).slice(0, 12);
    let prog = Flash.learn(ex.map(x => ({ row: x.row, out: x.out })), near), used = ex;
    if (!prog && ex.length > 1) { used = ex.slice(1); prog = Flash.learn(used.map(x => ({ row: x.row, out: x.out })), near); } // the first one was a header
    return { ex: used, todo, prog };
  }
  function flashFill(quiet = false) {
    if (S.protect) { toast('Sheet is protected — unprotect it in the Review tab'); return false; }
    commitEdit(); const c = cur.c, { ex, todo, prog } = flashPlan(c);
    if (!ex.length) { if (!quiet) toast('Type an example in this column first: how the cell next to it should look'); return false; }
    if (!todo.length) { if (!quiet) toast('Nothing left to fill in this column'); return false; }
    if (!prog) { if (!quiet) toast('No pattern found yet. Type one more example, then try again'); return false; }
    snapshot(); let n = 0, r1 = Infinity, r2 = -1;
    for (const x of todo) { const v = Flash.apply(prog, x.row); if (v == null || v === '') continue; setCell(x.r, c, v, { record: false }); n++; r1 = Math.min(r1, x.r); r2 = Math.max(r2, x.r); }
    if (!n) { if (!quiet) toast('No pattern found yet. Type one more example, then try again'); return false; }
    refresh(); changed(); select(r1, c); select(r2, c, true);
    toast(`Flash fill: ${n} cell(s) filled`, 4000, { label: 'Undo', run: () => undo() });
    return true;
  }
  // After a second example is typed in a column, offer Flash fill (like Excel's grey preview)
  let flashOffered = '';
  function maybeOfferFlash(r, c) {
    if (getSettings().xlFlashOffer === false) return;
    const sig = S.name + ':' + c; if (flashOffered === sig) return;
    const { ex, todo, prog } = flashPlan(c);
    if (ex.length < 2 || todo.length < 2 || !prog || !ex.some(x => x.r === r)) return;
    const preview = Flash.apply(prog, todo[0].row); if (!preview) return;
    flashOffered = sig;
    toast(`Fill the rest like "${preview.length > 24 ? preview.slice(0, 23) + '…' : preview}"?`, 6000, { label: 'Flash fill', run: () => { select(r, c); flashFill(); } });
  }
  async function textToCols() {
    const r = await form('Split text to columns', [{ key: 'd', label: 'Separator', type: 'select', value: ',', options: [[',', 'Comma'], [';', 'Semicolon'], [' ', 'Space'], ['\t', 'Tab'], ['-', 'Dash'], ['|', 'Pipe']] }], 'Split');
    if (!r) return; snapshot(); const g = selRange();
    for (let row = g.r1; row <= g.r2; row++) { const t = rawText(row, g.c1); if (!t) continue; t.split(r.d).forEach((p, j) => setCell(row, g.c1 + j, p.trim(), { record: false })); }
    refresh(); changed();
  }
  async function colWidth() {
    const g = selRange(); const w = await prompt(`Column width (${colName(g.c1)}${g.c2 > g.c1 ? '–' + colName(g.c2) : ''})`, String(colW(g.c1)), { type: 'number', label: 'Pixels' });
    if (!w) return; snapshot(); for (let c = g.c1; c <= g.c2; c++) S.colW[c] = Math.max(20, Math.min(600, +w)); renderAll(); changed();
  }
  async function autoSumMenu() {
    const f = await actionSheet('AutoSum', [['SUM', 'Sum'], ['AVERAGE', 'Average'], ['COUNT', 'Count numbers'], ['MAX', 'Max'], ['MIN', 'Min']].map(([v, l]) => ({ label: l, value: v })));
    if (f) autoSum(f);
  }
  async function hideMenu() {
    const w = await actionSheet('Hide', [{ icon: 'columns-3', label: 'Hide selected columns', value: 'cols' }, { icon: 'rows-3', label: 'Hide selected rows', value: 'rows' }]);
    if (!w) return; const k = selKind; selKind = w; hideSel(); selKind = k;
  }
  function autoSum(fn = 'SUM') {
    let g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      let r = cur.r - 1; while (r >= 0 && typeof valueOf(S, r, cur.c) === 'number') r--;
      if (r < cur.r - 1) { setCell(cur.r, cur.c, `=${fn}(${addr(r + 1, cur.c)}:${addr(cur.r - 1, cur.c)})`); refresh(); changed(); return; }
      let c = cur.c - 1; while (c >= 0 && typeof valueOf(S, cur.r, c) === 'number') c--;
      if (c < cur.c - 1) { setCell(cur.r, cur.c, `=${fn}(${addr(cur.r, c + 1)}:${addr(cur.r, cur.c - 1)})`); refresh(); changed(); return; }
      startEdit(cur.r, cur.c, `=${fn}(`); return;
    }
    setCell(g.r2 + 1, g.c1, `=${fn}(${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)})`); select(g.r2 + 1, g.c1); refresh(); changed();
  }
  async function insertFunction(cat) {
    if (!cat) {
      cat = await actionSheet('Insert function', [{ icon: 'star', label: 'Most used', value: '*' }, ...CATEGORIES.map(c => ({ icon: { Math: 'calculator', Statistical: 'chart-column', Logical: 'git-branch', Lookup: 'search', Array: 'table', Text: 'type', 'Date & Time': 'calendar', Financial: 'indian-rupee', Information: 'info' }[c], label: c, value: c })), { icon: 'list', label: 'All functions (A–Z)', value: 'all' }]);
      if (!cat) return;
    }
    const names = cat === '*' ? POPULAR : FUNCTION_NAMES.filter(n => cat === 'all' || FN[n]?.cat === cat);
    const r = await actionSheet(cat === '*' ? 'Most used' : cat === 'all' ? 'All functions' : cat, names.map(n => ({ html: `<b>${n}</b><br><small style="opacity:.7;font-weight:400">${esc(FN[n]?.desc || '')}</small>`, value: n })));
    if (r) startEdit(cur.r, cur.c, `=${r}(`);
  }
  async function findReplace() {
    const r = await form('Find & replace', [{ key: 'f', label: 'Find' }, { key: 'r', label: 'Replace with (leave empty to only find)' }, { key: 'all', label: 'Search all sheets', type: 'checkbox', value: false }], 'Go');
    if (!r || !r.f) return;
    const sheets = r.all ? wb.sheets : [S]; let n = 0, first = null;
    if (r.r !== '') snapshot();
    for (const sh of sheets) for (const k in sh.cells) {
      const cl = sh.cells[k]; const t = typeof cl.v === 'object' ? '' : String(cl.v);
      if (t.toLowerCase().includes(r.f.toLowerCase())) { n++; if (!first) first = { sh, k }; if (r.r !== '') { cl.v = parseInput(t.replace(new RegExp(r.f.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'), r.r)); } }
    }
    if (first && first.sh !== S) { S = first.sh; renderAll(); }
    if (first) { const [rr, cc] = first.k.split(',').map(Number); select(rr, cc); }
    refresh(); if (r.r !== '') changed();
    toast(n ? (r.r !== '' ? `Replaced in ${n} cell(s)` : `Found ${n} cell(s)`) : 'No matches');
  }

  async function chart() {
    let g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) { const ur = usedRows(S), uc = usedCols(S); if (!ur) return toast('Add some data first'); g = { r1: 0, r2: ur - 1, c1: 0, c2: uc - 1 }; }
    const { default: Chart } = await import('chart.js/auto');
    const cols = []; for (let c = g.c1; c <= g.c2; c++) cols.push(c);
    const firstColText = Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => valueOf(S, g.r1 + i, g.c1)).slice(1).some(v => typeof v === 'string');
    // row 1 is a header only when it holds text and no numbers in the value columns
    const firstRowText = cols.some(c => typeof valueOf(S, g.r1, c) === 'string') && !cols.some(c => !(firstColText && c === g.c1) && typeof valueOf(S, g.r1, c) === 'number');
    const dataStart = firstRowText ? g.r1 + 1 : g.r1;
    const labelCol = firstColText ? g.c1 : null;
    const valueCols = cols.filter(c => c !== labelCol);
    const rowsUsed = []; for (let r = dataStart; r <= g.r2; r++) if (!S.hidR[r] && !filtered.has(r)) rowsUsed.push(r); // hidden / filtered-out rows are left out, like Excel
    const labels = rowsUsed.map(r => labelCol != null ? display(r, labelCol).text : String(r + 1));
    const COLORS = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E'];
    const datasets = valueCols.map((c, i) => ({ label: firstRowText ? display(g.r1, c).text : colName(c), data: rowsUsed.map((r) => { const v = valueOf(S, r, c); return typeof v === 'number' ? v : null; }), backgroundColor: COLORS[i % 8], borderColor: COLORS[i % 8], borderWidth: 2 }));
    if (!datasets.length) return toast('Select numbers to chart');
    const body = h(`<div><label class="field"><span>Chart type</span><select class="ctype">${[['bar', 'Column'], ['stacked', 'Stacked column'], ['pct', '100% stacked column'], ['barh', 'Bar'], ['stackedh', 'Stacked bar'], ['line', 'Line'], ['area', 'Area'], ['stackedarea', 'Stacked area'], ['combo', 'Column + line (combo)'], ['pie', 'Pie'], ['doughnut', 'Doughnut'], ['polarArea', 'Polar area'], ['radar', 'Radar'], ['scatter', 'Scatter (X–Y)']].map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select></label>
      <div style="display:flex;gap:8px"><label class="field" style="flex:1"><span>Legend</span><select class="leg"><option value="top">Top</option><option value="bottom">Bottom</option><option value="right">Right</option><option value="none">Hide</option></select></label>
      <label class="field" style="flex:1;display:flex;gap:8px;align-items:center;margin-top:18px"><input type="checkbox" class="lbl" style="width:auto"> <b style="font-weight:550">Data labels</b></label></div>
      <label class="field"><span>Title</span><input class="ttl" value="${esc(S.name)}"></label><div class="chart-box"><canvas width="600" height="400"></canvas></div></div>`);
    let ch;
    const labelsPlugin = { id: 'omLabels', afterDatasetsDraw(chart) {
      if (!body.querySelector('.lbl').checked) return; const g = chart.ctx; g.save(); g.font = '600 11px system-ui, sans-serif'; g.textAlign = 'center'; g.textBaseline = 'bottom';
      chart.data.datasets.forEach((ds, i) => { const meta = chart.getDatasetMeta(i); if (meta.hidden) return; meta.data.forEach((el, j) => { const v = ds.data[j]; if (v == null) return; const p = el.tooltipPosition(); const val = typeof v === 'object' ? v.y : v; g.fillStyle = ['pie', 'doughnut', 'polarArea'].includes(chart.config.type) ? '#fff' : '#333'; g.fillText(ds._pct ? Math.round(val) + '%' : formatValue(Math.round(val * 100) / 100), p.x, p.y - 2); }); });
      g.restore(); } };
    const draw = () => {
      ch?.destroy(); const t = body.querySelector('.ctype').value, leg = body.querySelector('.leg').value;
      const pie = t === 'pie' || t === 'doughnut' || t === 'polarArea';
      const stacked = ['stacked', 'stackedh', 'pct', 'stackedarea'].includes(t);
      let ds;
      if (pie) ds = [{ ...datasets[0], backgroundColor: labels.map((_, i) => COLORS[i % 8] + (t === 'polarArea' ? 'CC' : '')), borderColor: '#fff' }];
      else if (t === 'scatter') { const xs = datasets[0].data; ds = datasets.slice(1).map(d => ({ ...d, data: xs.map((x, j) => (x != null && d.data[j] != null ? { x, y: d.data[j] } : null)).filter(Boolean), pointRadius: 5 })); if (!ds.length) ds = [{ ...datasets[0], data: xs.map((y, j) => ({ x: j + 1, y })), pointRadius: 5 }]; }
      else if (t === 'pct') { const tot = labels.map((_, j) => datasets.reduce((s2, d) => s2 + Math.abs(d.data[j] || 0), 0)); ds = datasets.map(d => ({ ...d, _pct: true, data: d.data.map((v, j) => (tot[j] ? (Math.abs(v || 0) / tot[j]) * 100 : 0)) })); }
      else if (t === 'combo') ds = datasets.map((d, i) => (i === datasets.length - 1 && datasets.length > 1 ? { ...d, type: 'line', backgroundColor: d.borderColor, tension: 0.3, order: 0 } : { ...d, type: 'bar', order: 1 }));
      else ds = datasets.map(d => ({ ...d, fill: t === 'area' || t === 'stackedarea', backgroundColor: t === 'area' || t === 'stackedarea' || t === 'radar' ? d.backgroundColor + '55' : d.backgroundColor, tension: 0.3 }));
      const type = { barh: 'bar', stacked: 'bar', stackedh: 'bar', pct: 'bar', area: 'line', stackedarea: 'line', combo: 'bar' }[t] || t;
      const horiz = t === 'barh' || t === 'stackedh';
      const scales = pie || t === 'radar' ? undefined : { x: { stacked, type: t === 'scatter' ? 'linear' : undefined }, y: { stacked, beginAtZero: true, ...(t === 'pct' ? { max: 100, ticks: { callback: v => v + '%' } } : {}) } };
      ch = new Chart(body.querySelector('canvas'), { type, data: { labels, datasets: ds }, plugins: [labelsPlugin], options: { indexAxis: horiz ? 'y' : 'x', animation: false, responsive: true, scales, plugins: { title: { display: true, text: body.querySelector('.ttl').value, font: { size: 16 } }, legend: { display: leg !== 'none' && (pie || datasets.length > 1 || t === 'scatter'), position: leg === 'none' ? 'top' : leg } } } });
    };
    body.querySelectorAll('select, .lbl').forEach(x => x.onchange = draw); body.querySelector('.ttl').oninput = draw;
    setTimeout(draw, 30);
    const r = await dialog({ title: 'Chart', body, buttons: [{ label: 'Close', value: null }, { label: 'Save image', value: 'img', kind: 'primary' }] });
    if (r === 'img') {
      const c = body.querySelector('canvas'); const out = document.createElement('canvas'); out.width = c.width; out.height = c.height;
      const g2 = out.getContext('2d'); g2.fillStyle = '#fff'; g2.fillRect(0, 0, out.width, out.height); g2.drawImage(c, 0, 0);
      const blob = await new Promise(res => out.toBlob(res, 'image/png'));
      await shell.exportFile(blob, baseName(ctx.name) + ' chart.png');
    }
    ch?.destroy();
  }

  /* ---------- export ---------- */
  function cellTypeVal(sh, r, c) {
    const cl = sh.cells[key(r, c)]; const v = valueOf(sh, r, c);
    const o = {};
    if (typeof cl.v === 'string' && cl.v[0] === '=') {
      o.f = xlfn(cl.v.slice(1));
      const g = arrays.get(sh.name + '!' + r + ',' + c); if (g) o.F = XLSX.utils.encode_range({ s: { r, c }, e: { r: r + g.h - 1, c: c + g.w - 1 } });
    }
    if (isErr(v)) { o.t = 'e'; o.v = 0; o.w = v.code; return o; }
    if (typeof v === 'number') { o.t = 'n'; o.v = v; }
    else if (typeof v === 'boolean') { o.t = 'b'; o.v = v; }
    else { o.t = 's'; o.v = String(v ?? ''); }
    return o;
  }
  const NEWFN = { FILTER: '_xlfn._xlws.FILTER', SORT: '_xlfn._xlws.SORT', SORTBY: '_xlfn.SORTBY', UNIQUE: '_xlfn.UNIQUE', SEQUENCE: '_xlfn.SEQUENCE', RANDARRAY: '_xlfn.RANDARRAY', XLOOKUP: '_xlfn.XLOOKUP', XMATCH: '_xlfn.XMATCH', IFS: '_xlfn.IFS', MAXIFS: '_xlfn.MAXIFS', MINIFS: '_xlfn.MINIFS', SWITCH: '_xlfn.SWITCH', CONCAT: '_xlfn.CONCAT', TEXTJOIN: '_xlfn.TEXTJOIN', LET: '_xlfn.LET', IFNA: '_xlfn.IFNA', DAYS: '_xlfn.DAYS', XOR: '_xlfn.XOR', VSTACK: '_xlfn.VSTACK', HSTACK: '_xlfn.HSTACK', TAKE: '_xlfn.TAKE', DROP: '_xlfn.DROP', CHOOSECOLS: '_xlfn.CHOOSECOLS', CHOOSEROWS: '_xlfn.CHOOSEROWS', TEXTSPLIT: '_xlfn.TEXTSPLIT', TEXTBEFORE: '_xlfn.TEXTBEFORE', TEXTAFTER: '_xlfn.TEXTAFTER', UNICHAR: '_xlfn.UNICHAR', UNICODE: '_xlfn.UNICODE', 'STDEV.S': '_xlfn.STDEV.S', 'STDEV.P': '_xlfn.STDEV.P', 'VAR.S': '_xlfn.VAR.S', 'VAR.P': '_xlfn.VAR.P', 'PERCENTILE.INC': '_xlfn.PERCENTILE.INC', 'QUARTILE.INC': '_xlfn.QUARTILE.INC', 'MODE.SNGL': '_xlfn.MODE.SNGL', 'RANK.EQ': '_xlfn.RANK.EQ', 'CEILING.MATH': '_xlfn.CEILING.MATH', 'FLOOR.MATH': '_xlfn.FLOOR.MATH', 'FORECAST.LINEAR': '_xlfn.FORECAST.LINEAR', TOCOL: '_xlfn.TOCOL', TOROW: '_xlfn.TOROW', WRAPCOLS: '_xlfn.WRAPCOLS', WRAPROWS: '_xlfn.WRAPROWS', 'PERCENTRANK.INC': '_xlfn.PERCENTRANK.INC', BITAND: '_xlfn.BITAND', BITOR: '_xlfn.BITOR', BITXOR: '_xlfn.BITXOR', ARABIC: '_xlfn.ARABIC', BASE: '_xlfn.BASE', DECIMAL: '_xlfn.DECIMAL', NUMBERVALUE: '_xlfn.NUMBERVALUE', ISOWEEKNUM: '_xlfn.ISOWEEKNUM', VALUETOTEXT: '_xlfn.VALUETOTEXT', ARRAYTOTEXT: '_xlfn.ARRAYTOTEXT', REGEXEXTRACT: '_xlfn.REGEXEXTRACT', REGEXREPLACE: '_xlfn.REGEXREPLACE', TRANSPOSE: 'TRANSPOSE' };
  const xlfn = (f) => f.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : p.replace(/([A-Za-z][A-Za-z0-9.]*)\(/g, (m, n) => (NEWFN[n.toUpperCase()] || n) + '(').replace(/((?:'[^']+'|[A-Za-z0-9_.]+)!)?(\$?[A-Za-z]{1,3}\$?\d+)#/g, '_xlfn.ANCHORARRAY($1$2)'))).join('');
  const Z = { num2: '#,##0.00', int: '#,##0', inr: '"₹"#,##0.00', usd: '"$"#,##0.00', eur: '"€"#,##0.00', gbp: '"£"#,##0.00', acct: '_("₹"* #,##0.00_);_("₹"* (#,##0.00);_("₹"* "-"??_);_(@_)', frac: '# ?/?', text: '@', percent: '0%', date: 'dd/mm/yyyy', ldate: 'dddd, d mmmm yyyy', dtime: 'dd/mm/yyyy hh:mm', time: 'hh:mm', sci: '0.00E+00' };
  /** Excel's number format code for a cell style, null for General. */
  const numFmt = (s) => (s.fmt === 'custom' && s.nf ? s.nf : s.fmt && Z[s.fmt] ? (s.dec != null && /0\.00/.test(Z[s.fmt]) ? Z[s.fmt].replace('0.00', '0' + (s.dec ? '.' + '0'.repeat(s.dec) : '')) : Z[s.fmt]) : null);
  const xmlEsc = (t) => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const argb = (c) => 'FF' + String(c || '#000000').replace('#', '').toUpperCase();
  const PAPER = { Letter: 1, Legal: 5, A3: 8, A4: 9, A5: 11 };
  /** One conditional rule / input rule as Excel writes it. dxf: index of its look, or -1. */
  function cfXml(rule, dxf, prio) {
    const ref = gStr(rule.g), tl = addr(rule.g.r1, rule.g.c1);
    const d = dxf >= 0 ? ` dxfId="${dxf}"` : '';
    const num = (v) => (asNum(v) != null ? asNum(v) : `"${xmlEsc(String(v ?? '').replace(/"/g, '""'))}"`);
    const cellIs = { gt: 'greaterThan', lt: 'lessThan', ge: 'greaterThanOrEqual', le: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual', between: 'between' }[rule.type];
    let body = '';
    if (cellIs) body = `<cfRule type="cellIs"${d} priority="${prio}" operator="${cellIs}"><formula>${num(rule.a)}</formula>${rule.type === 'between' ? `<formula>${num(rule.b)}</formula>` : ''}</cfRule>`;
    else if (rule.type === 'text') body = `<cfRule type="containsText"${d} priority="${prio}" operator="containsText" text="${xmlEsc(rule.a)}"><formula>NOT(ISERROR(SEARCH("${xmlEsc(String(rule.a).replace(/"/g, '""'))}",${tl})))</formula></cfRule>`;
    else if (rule.type === 'dup' || rule.type === 'uniq') body = `<cfRule type="${rule.type === 'dup' ? 'duplicateValues' : 'uniqueValues'}"${d} priority="${prio}"/>`;
    else if (rule.type === 'blank' || rule.type === 'notblank') body = `<cfRule type="${rule.type === 'blank' ? 'containsBlanks' : 'notContainsBlanks'}"${d} priority="${prio}"><formula>${rule.type === 'blank' ? '' : 'NOT('}LEN(TRIM(${tl}))=0${rule.type === 'blank' ? '' : ')'}</formula></cfRule>`;
    else if (rule.type === 'top' || rule.type === 'bottom') body = `<cfRule type="top10"${d} priority="${prio}" rank="${Math.max(1, +rule.a || 10)}"${rule.type === 'bottom' ? ' bottom="1"' : ''}/>`;
    else if (rule.type === 'above' || rule.type === 'below') body = `<cfRule type="aboveAverage"${d} priority="${prio}"${rule.type === 'below' ? ' aboveAverage="0"' : ''}/>`;
    else if (rule.type === 'formula') body = `<cfRule type="expression"${d} priority="${prio}"><formula>${xmlEsc(xlfn(String(rule.a).replace(/^=/, '')))}</formula></cfRule>`;
    else if (rule.type === 'scale') { const cols = SCALES[rule.a] || SCALES.gyr; body = `<cfRule type="colorScale" priority="${prio}"><colorScale><cfvo type="min"/>${cols.length === 3 ? '<cfvo type="percentile" val="50"/>' : ''}<cfvo type="max"/>${cols.map(c => `<color rgb="${argb(c)}"/>`).join('')}</colorScale></cfRule>`; }
    else if (rule.type === 'bar') body = `<cfRule type="dataBar" priority="${prio}"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="${argb(rule.color || '#638EC6')}"/></dataBar></cfRule>`;
    return body && `<conditionalFormatting sqref="${ref}">${body}</conditionalFormatting>`;
  }
  function dvXml(rule) {
    const ref = gStr(rule.g), err = rule.msg ? ` errorTitle="Value not allowed" error="${xmlEsc(rule.msg)}"` : '';
    if (rule.type === 'list') {
      const src = String(rule.list || '').trim();
      const f1 = src.startsWith('=') ? xmlEsc(src.slice(1)) : `"${xmlEsc(dvItems(rule).join(','))}"`;
      return `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1"${err} sqref="${ref}"><formula1>${f1}</formula1></dataValidation>`;
    } else {
      const t = rule.type === 'length' ? 'textLength' : rule.type, has1 = rule.min !== '' && rule.min != null, has2 = rule.max !== '' && rule.max != null;
      const op = has1 && has2 ? 'between' : has1 ? 'greaterThanOrEqual' : has2 ? 'lessThanOrEqual' : null; if (!op) return '';
      return `<dataValidation type="${t}" operator="${op}" allowBlank="1" showErrorMessage="1"${err} sqref="${ref}"><formula1>${has1 ? +rule.min : +rule.max}</formula1>${op === 'between' ? `<formula2>${+rule.max}</formula2>` : ''}</dataValidation>`;
    }
  }
  // Write the parts SheetJS cannot: conditional formatting, data validation and page setup, so Excel shows them too.
  async function injectXml(buf) {
    const need = wb.sheets.some(sh => sh.cf.length || sh.dv.length || Object.keys(sh.print).length || sh.freezeR || sh.freezeC || sh.tabColor);
    if (!need) return buf;
    const { default: JSZip } = await import('jszip');
    const zip = await JSZip.loadAsync(buf);
    let styles = await zip.file('xl/styles.xml').async('string');
    const dxfs = [];
    for (let i = 0; i < wb.sheets.length; i++) {
      const sh = wb.sheets[i]; const path = `xl/worksheets/sheet${i + 1}.xml`; const f = zip.file(path); if (!f) continue;
      let x = await f.async('string');
      let cf = '', prio = 1;
      for (const rule of sh.cf) { if (rule.fmt) dxfs.push(rule.fmt); const x1 = cfXml(rule, rule.fmt ? dxfs.length - 1 : -1, prio); if (x1) { cf += x1; prio++; } }
      let dv = sh.dv.map(dvXml).join('');
      if (dv) dv = `<dataValidations count="${(dv.match(/<dataValidation /g) || []).length}">${dv}</dataValidations>`;
      const later = ['<hyperlinks', '<printOptions', '<pageMargins', '<pageSetup', '<headerFooter', '<rowBreaks', '<colBreaks', '<drawing', '<legacyDrawing', '<tableParts', '<extLst', '</worksheet>'];
      const insertBefore = (str, add) => { let at = -1; for (const t of later) { const k = str.indexOf(t); if (k >= 0 && (at < 0 || k < at)) at = k; } return str.slice(0, at) + add + str.slice(at); };
      if (cf || dv) x = insertBefore(x, cf + dv);
      const fr = sh.freezeR === true ? 1 : +sh.freezeR || 0, fc = sh.freezeC === true ? 1 : +sh.freezeC || 0;
      if ((fr || fc) && !/<pane /.test(x)) {
        const tl = addr(fr, fc), pane = `<pane${fc ? ` xSplit="${fc}"` : ''}${fr ? ` ySplit="${fr}"` : ''} topLeftCell="${tl}" activePane="${fr && fc ? 'bottomRight' : fr ? 'bottomLeft' : 'topRight'}" state="frozen"/>`;
        if (/<sheetView[^>]*\/>/.test(x)) x = x.replace(/<sheetView([^>]*)\/>/, `<sheetView$1>${pane}</sheetView>`);
        else if (/<sheetView[^>]*>/.test(x)) x = x.replace(/(<sheetView[^>]*>)/, `$1${pane}`);
        else x = x.replace(/(<dimension[^>]*\/>)/, `$1<sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews>`);
      }
      if (sh.tabColor) { const tc = `<tabColor rgb="${argb(sh.tabColor)}"/>`; x = /<sheetPr[^>]*\/>/.test(x) ? x.replace(/<sheetPr([^>]*)\/>/, `<sheetPr$1>${tc}</sheetPr>`) : /<sheetPr[^>]*>/.test(x) ? x.replace(/(<sheetPr[^>]*>)/, `$1${tc}`) : x.replace(/<dimension /, `<sheetPr>${tc}</sheetPr><dimension `); }
      const P = sh.print;
      if (P.grid || P.center) x = insertBefore(x.replace(/<printOptions[^>]*\/>/, ''), `<printOptions${P.grid ? ' gridLines="1"' : ''}${P.center ? ' horizontalCentered="1"' : ''}/>`);
      if (P.orient || P.paper || P.fit) {
        const ps = `<pageSetup paperSize="${PAPER[P.paper] || 9}" orientation="${P.orient === 'landscape' ? 'landscape' : 'portrait'}"${P.fit === 'width' ? ' fitToWidth="1" fitToHeight="0"' : P.fit === 'page' ? ' fitToWidth="1" fitToHeight="1"' : ''}/>`;
        x = x.replace(/<pageSetup[^>]*\/>/, '');
        const pm = x.match(/<pageMargins[^>]*\/>/);
        x = pm ? x.replace(pm[0], pm[0] + ps) : insertBefore(x, ps);
        if (P.fit && P.fit !== 'none') { x = /<sheetPr[\s>/]/.test(x) ? x.replace(/<sheetPr([^>]*)\/>/, '<sheetPr$1><pageSetUpPr fitToPage="1"/></sheetPr>').replace(/<sheetPr([^>]*)>(?!<pageSetUpPr)/, '<sheetPr$1><pageSetUpPr fitToPage="1"/>') : x.replace(/<dimension /, '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension '); }
      }
      zip.file(path, x);
    }
    if (dxfs.length) {
      const dx = dxfs.map(f => `<dxf>${f.color || f.b ? `<font>${f.b ? '<b/>' : ''}${f.color ? `<color rgb="${argb(f.color)}"/>` : ''}</font>` : ''}${f.bg ? `<fill><patternFill patternType="solid"><fgColor rgb="${argb(f.bg)}"/><bgColor rgb="${argb(f.bg)}"/></patternFill></fill>` : ''}</dxf>`).join('');
      const tag = `<dxfs count="${dxfs.length}">${dx}</dxfs>`;
      if (/<dxfs[^>]*\/>/.test(styles)) styles = styles.replace(/<dxfs[^>]*\/>/, tag);
      else if (/<dxfs[\s\S]*?<\/dxfs>/.test(styles)) styles = styles.replace(/<dxfs[\s\S]*?<\/dxfs>/, tag);
      else styles = styles.replace(/(<tableStyles|<colors|<extLst|<\/styleSheet>)/, tag + '$1');
      zip.file('xl/styles.xml', styles);
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }
  // App-only settings (rules, print setup, filters), kept in a hidden sheet so they come back when reopened here.
  function appMeta() {
    const meta = {}; for (const sh of wb.sheets) if (sh.cf.length || sh.dv.length || Object.keys(sh.print).length || sh.filter || sh.tabColor || sh.protect) meta[sh.name] = { cf: sh.cf.map(({ _st, ...x }) => x), dv: sh.dv, print: sh.print, filter: sh.filter || null, ...(sh.tabColor ? { tabColor: sh.tabColor } : {}), ...(sh.protect ? { protect: sh.protect } : {}) };
    return meta;
  }
  /** Save into the opened file itself, so charts, pictures and everything else unknown here stay. null: not possible. */
  async function patchOriginal() {
    if (!wb.src) return null;
    try {
      const { patchXlsx } = await import('./xlsx-patch.js');
      const meta = appMeta(), had = wb.src.base.some(b => Object.keys(b.print).length || b.cf.length || b.filter || b.protect);
      for (const n in meta) { const m = meta[n]; if (!m.cf.length && !Object.keys(m.print).length && !m.filter && !m.protect) delete meta[n]; } // dropdowns and tab colours are read from the sheet itself
      const plain = (v) => (isErr(v) ? { err: v.code } : v ?? '');
      const bytes = await patchXlsx(wb.src, {
        sheets: wb.sheets, ops: wb.ops, xlfn, numFmt, cfXml, dvXml, meta: Object.keys(meta).length || had ? meta : null,
        result: (sh, r, c) => plain(valueOf(sh, r, c)), unsure: (sh, r, c) => valueOf(sh, r, c)?.code === ERR.NAME,
        arrays: (sh) => { ensureSpills(sh); return [...arrays].filter(([k]) => k.startsWith(sh.name + '!')).map(([, g]) => ({ ...g, rows: g.rows.map(row => row.map(plain)) })); },
        hiddenRows: (sh) => (sh.filter ? new Set(computeFilterFor(sh)) : new Set()), paper: (p) => PAPER[p] || 9, hash: pwHash,
      });
      return new Blob([bytes], { type: wb.src.macro ? 'application/vnd.ms-excel.sheet.macroEnabled.12' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    } catch (e) { console.warn('xlsx patch', e); return null; }
  }
  const pwHash = (pw) => { let h = 0; for (let i = pw.length - 1; i >= 0; i--) h = (((h >> 14) & 1) | ((h << 1) & 0x7fff)) ^ pw.charCodeAt(i); return (((((h >> 14) & 1) | ((h << 1) & 0x7fff)) ^ pw.length ^ 0xCE4B) >>> 0).toString(16).toUpperCase().padStart(4, '0'); };
  async function buildFile() {
    commitEdit(); resetCalc();
    const kept = await patchOriginal(); ctx.patched = !!kept;
    return kept ? { blob: kept, ext: wb.src.macro ? 'xlsm' : 'xlsx' } : { blob: await buildXlsx(), ext: 'xlsx' };
  }
  async function buildXlsx() {
    commitEdit(); resetCalc();
    const book = XLSX.utils.book_new();
    for (const sh of wb.sheets) {
      const ws = {}; let mr = 0, mc = 0;
      for (const k in sh.cells) {
        const [r, c] = k.split(',').map(Number); const cl = sh.cells[k];
        if ((cl.v === '' || cl.v == null) && !Object.keys(cl.s || {}).length && !cl.n && !cl.l) continue;
        const o = cl.v === '' ? { t: 's', v: '' } : cellTypeVal(sh, r, c);
        const s = cl.s || {}, nf = numFmt(s); if (nf) o.z = nf;
        if (cl.v && typeof cl.v === 'object' && 'date' in cl.v) o.z = o.z || Z.date;
        const st = {};
        if (s.b || s.i || s.u || s.st || s.ff || s.color || s.fs) st.font = { bold: !!s.b, italic: !!s.i, underline: !!s.u, strike: !!s.st, sz: s.fs || 11, ...(s.ff ? { name: s.ff } : {}), ...(s.color ? { color: { rgb: s.color.replace('#', '').toUpperCase() } } : {}) };
        if (s.bg) st.fill = { patternType: 'solid', fgColor: { rgb: s.bg.replace('#', '').toUpperCase() } };
        if (s.al || s.wrap || s.va || s.rot || s.ind) st.alignment = { ...(s.al ? { horizontal: s.al } : {}), ...(s.wrap ? { wrapText: true } : {}), ...(s.va ? { vertical: s.va === 'middle' ? 'center' : s.va } : {}), ...(s.rot ? { textRotation: { up: 90, down: 180, v: 255 }[s.rot] } : {}), ...(s.ind ? { indent: s.ind } : {}) };
        if (cl.n) { o.c = [{ a: 'OfficeMate', t: cl.n }]; o.c.hidden = true; }
        if (cl.l) o.l = { Target: cl.l };
        if (s.bt || s.bb || s.bl || s.br) { const col = { rgb: 'FF' + (s.bcol || '#000000').replace('#', '').toUpperCase() }; st.border = {}; for (const [k, side] of [['bt', 'top'], ['bb', 'bottom'], ['bl', 'left'], ['br', 'right']]) if (s[k]) st.border[side] = { style: s[k], color: col }; }
        if (o.z) st.numFmt = o.z;
        if (Object.keys(st).length) o.s = st;
        ws[XLSX.utils.encode_cell({ r, c })] = o; mr = Math.max(mr, r); mc = Math.max(mc, c);
      }
      for (const [ak, g] of arrays) {
        if (!ak.startsWith(sh.name + '!')) continue;
        for (let i = 0; i < g.h; i++) for (let j = 0; j < g.w; j++) {
          if (!i && !j) continue; const v = g.rows[i][j], rr = g.r + i, cc = g.c + j;
          ws[XLSX.utils.encode_cell({ r: rr, c: cc })] = isErr(v) ? { t: 'e', v: 0, w: v.code } : typeof v === 'number' ? { t: 'n', v } : typeof v === 'boolean' ? { t: 'b', v } : { t: 's', v: String(v) };
          mr = Math.max(mr, rr); mc = Math.max(mc, cc);
        }
      }
      ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: mr, c: mc } });
      for (const m of sh.merges) { mr = Math.max(mr, m.r2); mc = Math.max(mc, m.c2); }
      ws['!cols'] = Array.from({ length: mc + 1 }, (_, c) => ({ wpx: sh.colW[c] || DEF_W, ...(sh.hidC[c] ? { hidden: true } : {}) }));
      const rowsInfo = []; for (const r in sh.rowH) rowsInfo[r] = { ...(rowsInfo[r] || {}), hpx: sh.rowH[r] }; for (const r in sh.hidR) rowsInfo[r] = { ...(rowsInfo[r] || {}), hidden: true };
      if (rowsInfo.length) ws['!rows'] = rowsInfo;
      if (sh.filter) ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: sh.filter.r, c: sh.filter.c1 }, e: { r: Math.max(sh.filter.r2 ?? 0, mr), c: sh.filter.c2 } }) };
      if (sh.filter) { computeFilterFor(sh).forEach(r => { rowsInfo[r] = { ...(rowsInfo[r] || {}), hidden: true }; }); if (rowsInfo.length) ws['!rows'] = rowsInfo; }
      if (sh.protect) ws['!protect'] = { ...(sh.protect.pw ? { password: sh.protect.pw } : {}) };
      if (sh.merges.length) ws['!merges'] = sh.merges.map(m => ({ s: { r: m.r1, c: m.c1 }, e: { r: m.r2, c: m.c2 } }));
      if (sh.freezeR || sh.freezeC) ws['!freeze'] = { xSplit: sh.freezeC === true ? 1 : +sh.freezeC || 0, ySplit: sh.freezeR === true ? 1 : +sh.freezeR || 0 };
      XLSX.utils.book_append_sheet(book, ws, sh.name.slice(0, 31));
    }
    const meta = appMeta();
    if (Object.keys(meta).length) {
      XLSX.utils.book_append_sheet(book, { A1: { t: 's', v: JSON.stringify(meta) }, '!ref': 'A1' }, META);
      book.Workbook = { Sheets: book.SheetNames.map(n => ({ Hidden: n === META ? 2 : 0 })) };
    }
    book.Props = { Title: baseName(ctx.name), Author: 'OfficeMate' };
    const out = XLSX.write(book, { type: 'array', bookType: 'xlsx', compression: true });
    const fixed = await injectXml(out).catch((e) => { console.warn('xlsx extras', e); return out; });
    return new Blob([fixed], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  function toCSV() {
    const ur = usedRows(S), uc = usedCols(S); const lines = [];
    for (let r = 0; r < ur; r++) { const row = []; for (let c = 0; c < uc; c++) { const t = display(r, c).text; row.push(/[",\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t); } lines.push(row.join(',')); }
    return lines.join('\r\n');
  }
  const PAPER_PX = { A4: [794, 1123], Letter: [816, 1056], Legal: [816, 1344], A3: [1123, 1587], A5: [559, 794] };
  async function printSetup() {
    const P = S.print, g = selRange(), hasSel = g.r1 !== g.r2 || g.c1 !== g.c2;
    const o = await form('Print / PDF setup', [
      { key: 'area', label: 'Print what', type: 'select', value: 'used', options: [['used', 'Whole sheet (used area)'], ...(hasSel ? [['sel', `Selection ${gStr(g)}`]] : []), ['all', 'All sheets']] },
      { key: 'orient', label: 'Orientation', type: 'select', value: P.orient || 'auto', options: [['auto', 'Automatic'], ['portrait', 'Portrait'], ['landscape', 'Landscape']] },
      { key: 'paper', label: 'Paper size', type: 'select', value: P.paper || 'A4', options: Object.keys(PAPER_PX).map(k => [k, k]) },
      { key: 'fit', label: 'Scaling', type: 'select', value: P.fit || 'width', options: [['none', 'Actual size'], ['width', 'Fit all columns on one page'], ['page', 'Fit sheet on one page']] },
      { key: 'margin', label: 'Margins', type: 'select', value: P.margin || 'normal', options: [['normal', 'Normal'], ['narrow', 'Narrow'], ['wide', 'Wide']] },
      { key: 'grid', label: 'Print gridlines', type: 'checkbox', value: P.grid ?? true },
      { key: 'heads', label: 'Print row & column headings (A, B, 1, 2)', type: 'checkbox', value: !!P.heads },
      { key: 'title', label: 'Show file & sheet name at top', type: 'checkbox', value: P.title ?? true },
      { key: 'center', label: 'Center on page horizontally', type: 'checkbox', value: !!P.center },
    ], 'Create PDF');
    if (!o) return;
    Object.assign(S.print, { orient: o.orient, paper: o.paper, fit: o.fit, margin: o.margin, grid: o.grid, heads: o.heads, title: o.title, center: o.center }); changed();
    const sheets = o.area === 'all' ? wb.sheets : [S];
    const area = o.area === 'sel' ? g : null;
    await exportPdf({ sheets, area });
  }
  function sheetHtml(sh, area, P, scale) {
    const k = S; S = sh; computeFilter(); resetCalc(); prepCF();
    const ur = Math.max(1, usedRows(sh)); let uc = Math.max(1, usedCols(sh)); for (const m of sh.merges) uc = Math.max(uc, m.c2 + 1);
    const g = area || { r1: 0, c1: 0, r2: ur - 1, c2: uc - 1 };
    const cols = []; for (let c = g.c1; c <= g.c2; c++) if (!sh.hidC[c]) cols.push(c);
    const covered = new Set(), anchorOf = new Map();
    for (const m of sh.merges) { anchorOf.set(key(m.r1, m.c1), m); for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(key(r, c)); }
    const fs = 13 * scale, gridB = P.grid ? `${Math.max(0.5, scale)}px solid #bbb` : '';
    let w = P.heads ? 34 : 0; cols.forEach(c => { w += (sh.colW[c] || DEF_W); });
    let html = `<table style="border-collapse:collapse;table-layout:fixed;width:${Math.round(w * scale)}px;font-size:${fs}px;font-family:Calibri,Arial,sans-serif${P.center ? ';margin:0 auto' : ''}"><colgroup>${P.heads ? `<col style="width:${34 * scale}px">` : ''}${cols.map(c => `<col style="width:${(sh.colW[c] || DEF_W) * scale}px">`).join('')}</colgroup>`;
    const hd = `background:#f1f3f4;color:#555;font-weight:600;text-align:center;border:${Math.max(0.5, scale)}px solid #bbb;padding:${2 * scale}px`;
    if (P.heads) html += `<tr><th style="${hd}"></th>${cols.map(c => `<th style="${hd}">${colName(c)}</th>`).join('')}</tr>`;
    for (let r = g.r1; r <= g.r2; r++) {
      if (sh.hidR[r] || filtered.has(r)) continue;
      html += `<tr style="height:${(sh.rowH[r] || 24) * scale}px">` + (P.heads ? `<th style="${hd}">${r + 1}</th>` : '');
      for (const c of cols) {
        const kk = key(r, c); if (covered.has(kk)) continue;
        const td = document.createElement('td'); paintCell(td, r, c);
        const m = anchorOf.get(kk); if (m) { td.rowSpan = Math.min(m.r2, g.r2) - r + 1; td.colSpan = cols.filter(x => x >= m.c1 && x <= m.c2).length; }
        for (const side of ['Right', 'Bottom', 'Top', 'Left']) if (!td.style['border' + side] && gridB) td.style['border' + side] = gridB;
        td.style.padding = `${2 * scale}px ${5 * scale}px`; td.style.whiteSpace = td.classList.contains('wrap') ? 'normal' : 'nowrap'; td.style.overflow = 'hidden';
        if (td.style.fontSize) td.style.fontSize = parseFloat(td.style.fontSize) * scale + 'px';
        if (td.classList.contains('num') && !td.style.textAlign) td.style.textAlign = 'right';
        if (td.classList.contains('err')) td.style.color = '#C00000';
        td.removeAttribute('class'); td.removeAttribute('data-r'); td.removeAttribute('data-c');
        html += td.outerHTML;
      }
      html += '</tr>';
    }
    S = k; computeFilter(); resetCalc(); prepCF();
    return html + '</table>';
  }
  async function exportPdf({ sheets = [S], area = null } = {}) {
    const P = { grid: true, title: true, fit: 'width', ...S.print };
    if (!sheets.some(sh => usedRows(sh))) return toast('Sheet is empty');
    const blob = await withLoading('Creating PDF…', async () => {
      const parts = [];
      let landAny = false;
      for (const sh of sheets) {
        if (!usedRows(sh) && sheets.length > 1) continue;
        const [pw, ph] = PAPER_PX[P.paper] || PAPER_PX.A4;
        const natural = sheetHtml(sh, area, P, 1);
        const probe = document.createElement('div'); probe.style.cssText = 'position:fixed;left:-20000px;top:0;'; probe.innerHTML = natural; document.body.appendChild(probe);
        const tw = probe.firstChild.scrollWidth, th = probe.firstChild.scrollHeight; probe.remove();
        const land = P.orient === 'landscape' || (P.orient !== 'portrait' && (!P.orient || P.orient === 'auto') && tw > pw - 96 && tw > th * 0.9);
        landAny = landAny || land;
        const margin = P.margin === 'narrow' ? 24 : P.margin === 'wide' ? 96 : 48;
        const W = (land ? ph : pw) - margin * 2, H = (land ? pw : ph) - margin * 2 - (P.title ? 30 : 0);
        let scale = 1;
        if (P.fit === 'width' && tw > W) scale = W / tw;
        if (P.fit === 'page') scale = Math.min(1, W / tw, H / th);
        parts.push({ land, margin, html: (P.title ? `<h3 style="font-family:Calibri,Arial;margin:0 0 10px;font-size:16px">${esc(baseName(ctx.name))} – ${esc(sh.name)}</h3>` : '') + (scale === 1 ? natural : sheetHtml(sh, area, P, scale)) });
      }
      const land = parts.length ? parts[0].land : landAny; const [pw, ph] = PAPER_PX[P.paper] || PAPER_PX.A4;
      return elementToPdf(parts.map(p => p.html).join('<hr class="pagebreak">'), { width: land ? ph : pw, height: land ? pw : ph, margin: parts[0]?.margin ?? 48 });
    });
    await shell.exportFile(blob, baseName(ctx.name) + '.pdf');
  }

  /* ---------- pro features: painter, notes, links, protect, pivot, goal seek, styles ---------- */
  // Excel's "current region": the block of filled cells around (r, c), bounded by empty rows/columns.
  function currentRegion(r, c) {
    const filled = (rr, cc) => rr >= 0 && cc >= 0 && valueOf(S, rr, cc) !== '' && valueOf(S, rr, cc) != null;
    const g = { r1: r, r2: r, c1: c, c2: c }; let grow = true;
    while (grow) {
      grow = false;
      const rowHas = (rr) => { for (let cc = g.c1 - 1; cc <= g.c2 + 1; cc++) if (filled(rr, cc)) return true; return false; };
      const colHas = (cc) => { for (let rr = g.r1 - 1; rr <= g.r2 + 1; rr++) if (filled(rr, cc)) return true; return false; };
      if (g.r1 > 0 && rowHas(g.r1 - 1)) { g.r1--; grow = true; }
      if (rowHas(g.r2 + 1)) { g.r2++; grow = true; }
      if (g.c1 > 0 && colHas(g.c1 - 1)) { g.c1--; grow = true; }
      if (colHas(g.c2 + 1)) { g.c2++; grow = true; }
    }
    return g;
  }
  let painter = null, painterBtn = null;
  function formatPainter(btn) {
    if (painter) { // second tap: paint the selection
      const g = selRange(), src = painter; snapshot();
      for (let r = g.r1, i = 0; r <= g.r2; r++, i++) for (let c = g.c1, j = 0; c <= g.c2; c++, j++) {
        const s = src.cells[i % src.cells.length][j % src.cells[0].length]; const k = key(r, c);
        const cl = S.cells[k] || (S.cells[k] = { v: '', s: {} }); cl.s = { ...s };
        if (cl.v === '' && !Object.keys(cl.s).length && !cl.n && !cl.l) delete S.cells[k];
      }
      painter = null; (btn || painterBtn)?.classList.remove('on'); refresh(); changed(); toast('Format applied');
      return;
    }
    const g = selRange(); const cells = [];
    for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push({ ...(S.cells[key(r, c)]?.s || {}) }); cells.push(row); }
    painter = { cells }; painterBtn = btn; btn?.classList.add('on');
    toast('Format copied — select cells, then tap Painter again');
  }
  async function editNote() {
    const cl = S.cells[key(cur.r, cur.c)];
    const o = await form(`Note – ${addr(cur.r, cur.c)}`, [{ key: 'n', label: 'Note / comment', type: 'textarea', value: cl?.n || '' }], 'Save');
    if (!o) return; snapshot();
    const k = key(cur.r, cur.c); const c2 = S.cells[k] || (S.cells[k] = { v: '', s: {} });
    if (o.n.trim()) c2.n = o.n.trim(); else { delete c2.n; if (c2.v === '' && !Object.keys(c2.s || {}).length && !c2.l) delete S.cells[k]; }
    refresh(); changed();
  }
  async function editLink() {
    const k = key(cur.r, cur.c), cl = S.cells[k];
    const o = await form('Hyperlink', [
      { key: 'url', label: 'Link (web address, email or #Sheet!A1)', value: cl?.l || 'https://' },
      { key: 'text', label: 'Text to display', value: cl ? rawText(cur.r, cur.c) : '' },
    ], 'Insert');
    if (!o) return; snapshot();
    let url = o.url.trim(); if (url === 'https://') url = '';
    if (url && /^[^@\s]+@[^@\s]+\.\w+$/.test(url)) url = 'mailto:' + url;
    const c2 = S.cells[k] || (S.cells[k] = { v: '', s: {} });
    if (url) { c2.l = url; c2.v = o.text.trim() || url.replace(/^mailto:/, ''); } else delete c2.l;
    refresh(); changed();
  }
  function openLink() {
    const u = S.cells[key(cur.r, cur.c)]?.l; if (!u) return;
    if (u[0] === '#') { const m = /^#(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+)/i.exec(u); if (!m) return; const sh = m[1] ? wb.sheets.find(s => s.name === m[1]) : S; if (!sh) return; S = sh; renderAll(); select(+m[3] - 1, colIndex(m[2].toUpperCase())); return; }
    if (!/^(https?|mailto|tel):/i.test(u)) return toast('This link cannot be opened');
    window.open(u, '_blank');
  }
  class Protected extends Error { constructor() { super('Sheet is protected'); this.protected = true; } }
  const swallow = (e) => { const x = e.error || e.reason; if (x?.protected) e.preventDefault(); };
  window.addEventListener('error', swallow); window.addEventListener('unhandledrejection', swallow);
  async function protectSheet() {
    if (S.protect) {
      if (S.protect.pw) { const p = await prompt('Unprotect sheet', '', { type: 'password', label: 'Password' }); if (p == null) return; if (p !== S.protect.pw) return toast('Wrong password'); }
      delete S.protect; toast('Sheet unprotected');
    } else {
      const o = await form('Protect sheet', [{ key: 'pw', label: 'Password (optional)', type: 'password', value: '' }], 'Protect', 'Nobody can change cells, formatting, rows or columns until the sheet is unprotected.');
      if (!o) return; S.protect = { pw: o.pw || '' }; toast('Sheet protected');
    }
    renderAll(); changed(); shell.refreshRibbon();
  }
  function tabColor(i) {
    return pickColor('Tab color').then(c => { if (!c) return; unguard = true; snapshot(); unguard = false; const s = wb.sheets[i]; if (c === 'none') delete s.tabColor; else s.tabColor = c; renderTabs(); changed(); });
  }
  const CELL_STYLES = {
    Good: { bg: '#C6EFCE', color: '#006100' }, Bad: { bg: '#FFC7CE', color: '#9C0006' }, Neutral: { bg: '#FFEB9C', color: '#9C5700' },
    Title: { fs: 18, b: true, color: '#44546A' }, 'Heading 1': { fs: 15, b: true, color: '#44546A', bb: 'thick', bcol: '#4472C4' }, 'Heading 2': { fs: 13, b: true, color: '#44546A', bb: 'medium', bcol: '#A2B8E1' },
    Total: { b: true, bt: 'thin', bb: 'double', bcol: '#4472C4' }, Note: { bg: '#FFFFCC', bt: 'thin', bb: 'thin', bl: 'thin', br: 'thin', bcol: '#B2B2B2' },
    Input: { bg: '#FFCC99', color: '#3F3F76', bt: 'thin', bb: 'thin', bl: 'thin', br: 'thin', bcol: '#7F7F7F' }, Output: { bg: '#F2F2F2', color: '#3F3F3F', b: true, bt: 'thin', bb: 'thin', bl: 'thin', br: 'thin', bcol: '#3F3F3F' },
    'Warning text': { color: '#FF0000' }, Accent: { bg: '#4472C4', color: '#FFFFFF' },
  };
  async function cellStyles() {
    const k = await actionSheet('Cell styles', Object.keys(CELL_STYLES).map(n => ({ label: n, value: n, html: `<span style="display:inline-block;padding:2px 10px;border-radius:4px;${CELL_STYLES[n].bg ? 'background:' + CELL_STYLES[n].bg + ';' : ''}${CELL_STYLES[n].color ? 'color:' + CELL_STYLES[n].color + ';' : ''}${CELL_STYLES[n].b ? 'font-weight:700;' : ''}">${n}</span>` })).concat([{ icon: 'eraser', label: 'Normal (clear style)', value: '_n' }]));
    if (!k) return;
    if (k === '_n') { snapshot(); forSel((r, c) => { const cl = S.cells[key(r, c)]; if (cl) cl.s = cl.s?.fmt ? { fmt: cl.s.fmt, dec: cl.s.dec } : {}; }); refresh(); changed(); return; }
    styleSel(CELL_STYLES[k]);
  }
  const TABLE_THEMES = { Blue: ['#4472C4', '#D9E1F2'], Green: ['#70AD47', '#E2EFDA'], Orange: ['#ED7D31', '#FCE4D6'], Gray: ['#7F7F7F', '#EDEDED'], Gold: ['#FFC000', '#FFF2CC'], Purple: ['#7030A0', '#E4DFEC'], Dark: ['#262626', '#D9D9D9'] };
  async function formatAsTable() {
    let g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) { if (!usedRows(S)) return toast('Type some data first'); g = currentRegion(cur.r, cur.c); }
    const t = await actionSheet('Format as table', Object.entries(TABLE_THEMES).map(([n, [a, b]]) => ({ label: n, value: n, html: `<span style="display:inline-flex;gap:0;border-radius:4px;overflow:hidden;vertical-align:middle;margin-right:8px"><i style="width:18px;height:16px;background:${a}"></i><i style="width:18px;height:16px;background:${b}"></i><i style="width:18px;height:16px;background:#fff;border:1px solid ${b}"></i></span>${n}` })));
    if (!t) return; const [hc, band] = TABLE_THEMES[t];
    snapshot();
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
      const k = key(r, c); const cl = S.cells[k] || (S.cells[k] = { v: '', s: {} });
      const base = { ...(cl.s || {}) }; delete base.bg; delete base.color;
      cl.s = r === g.r1 ? { ...base, b: true, bg: hc, color: '#FFFFFF', bb: 'thin', bcol: hc } : { ...base, ...((r - g.r1) % 2 === 0 ? { bg: band } : {}), bb: 'thin', bcol: band };
    }
    S.filter = { r: g.r1, c1: g.c1, c2: g.c2, r2: g.r2, cols: {} };
    renderAll(); changed(); toast('Table formatted with filter buttons');
  }
  async function textRotation() {
    const v = await actionSheet('Text direction', [
      { label: 'Horizontal (normal)', value: 'none' }, { icon: 'arrow-up', label: 'Rotate text up', value: 'up' }, { icon: 'arrow-down', label: 'Rotate text down', value: 'down' },
      { icon: 'arrow-down-to-line', label: 'Vertical (stacked)', value: 'v' }, '-',
      { icon: 'indent-increase', label: 'Increase indent', value: 'in+' }, { icon: 'indent-decrease', label: 'Decrease indent', value: 'in-' },
    ]);
    if (!v) return;
    if (v === 'in+' || v === 'in-') { const n = Math.max(0, Math.min(15, (curStyle().ind || 0) + (v === 'in+' ? 1 : -1))); styleSel({ ind: n || undefined, al: n ? (curStyle().al === 'right' ? 'right' : 'left') : curStyle().al }); return; }
    styleSel({ rot: v === 'none' ? undefined : v });
  }
  async function customSort() {
    const ur = usedRows(S), uc = usedCols(S); if (ur < 2) return toast('Not enough data to sort');
    let g = selRange(); const whole = g.r1 === g.r2 && g.c1 === g.c2;
    if (whole) g = currentRegion(cur.r, cur.c);
    const head = (c) => { const t = display(g.r1, c).text; return `${colName(c)}${t ? ' – ' + t.slice(0, 20) : ''}`; };
    const colsOpt = []; for (let c = g.c1; c <= g.c2; c++) colsOpt.push([String(c), head(c)]);
    const dirs = [['1', 'A → Z / smallest first'], ['-1', 'Z → A / largest first']];
    const o = await form('Custom sort', [
      { key: 'hdr', label: 'My data has headers (keep row ' + (g.r1 + 1) + ')', type: 'checkbox', value: true },
      { key: 'c1', label: 'Sort by', type: 'select', value: String(cur.c >= g.c1 && cur.c <= g.c2 ? cur.c : g.c1), options: colsOpt }, { key: 'd1', label: 'Order', type: 'select', value: '1', options: dirs },
      { key: 'c2', label: 'Then by', type: 'select', value: '', options: [['', '(none)'], ...colsOpt] }, { key: 'd2', label: 'Order', type: 'select', value: '1', options: dirs },
      { key: 'c3', label: 'Then by', type: 'select', value: '', options: [['', '(none)'], ...colsOpt] }, { key: 'd3', label: 'Order', type: 'select', value: '1', options: dirs },
    ], 'Sort');
    if (!o) return;
    const levels = [[o.c1, o.d1], [o.c2, o.d2], [o.c3, o.d3]].filter(([c]) => c !== '').map(([c, d]) => [+c, +d]);
    const r1 = o.hdr ? g.r1 + 1 : g.r1; if (r1 > g.r2) return;
    snapshot();
    const rows = [];
    for (let r = r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(S.cells[key(r, c)]); rows.push({ row, vals: levels.map(([c]) => valueOf(S, r, c)) }); }
    const cmp = (x, y, dir) => { const ex = x === '' || x == null, ey = y === '' || y == null; if (ex || ey) return ex - ey; if (typeof x === 'number' && typeof y === 'number') return (x - y) * dir; return String(x).localeCompare(String(y), undefined, { numeric: true, sensitivity: 'base' }) * dir; };
    rows.sort((a, b) => { for (let i = 0; i < levels.length; i++) { const d = cmp(a.vals[i], b.vals[i], levels[i][1]); if (d) return d; } return 0; });
    rows.forEach(({ row }, i) => row.forEach((cl, j) => { const k = key(r1 + i, g.c1 + j); if (cl) S.cells[k] = cl; else delete S.cells[k]; }));
    refresh(); changed(); toast('Sorted');
  }
  async function pivotTable() {
    const ur = usedRows(S), uc = usedCols(S); if (ur < 2) return toast('Select data with a header row first');
    let g = selRange(); if (g.r1 === g.r2 && g.c1 === g.c2) g = currentRegion(cur.r, cur.c);
    const colsOpt = []; for (let c = g.c1; c <= g.c2; c++) colsOpt.push([String(c), display(g.r1, c).text || colName(c)]);
    const o = await form('Pivot table', [
      { key: 'rows', label: 'Rows (group by)', type: 'select', value: colsOpt[0][0], options: colsOpt },
      { key: 'cols', label: 'Columns (optional)', type: 'select', value: '', options: [['', '(none)'], ...colsOpt] },
      { key: 'val', label: 'Values', type: 'select', value: colsOpt[colsOpt.length - 1][0], options: colsOpt },
      { key: 'fn', label: 'Summarize by', type: 'select', value: 'sum', options: [['sum', 'Sum'], ['count', 'Count'], ['avg', 'Average'], ['max', 'Max'], ['min', 'Min']] },
    ], 'Create');
    if (!o) return;
    const rc = +o.rows, cc = o.cols === '' ? null : +o.cols, vc = +o.val;
    const agg = new Map(), rk = [], ck = [];
    const keyOf = (v) => (v === '' || v == null ? '(blank)' : typeof v === 'number' ? v : String(v));
    for (let r = g.r1 + 1; r <= g.r2; r++) {
      if (filtered.has(r)) continue;
      const a = keyOf(valueOf(S, r, rc)), b = cc == null ? 'Total' : keyOf(valueOf(S, r, cc)), v = valueOf(S, r, vc);
      if (!rk.includes(a)) rk.push(a); if (!ck.includes(b)) ck.push(b);
      const kk = a + '\u0001' + b; const e = agg.get(kk) || { s: 0, n: 0, cnt: 0, mx: -Infinity, mn: Infinity };
      if (v !== '' && v != null) e.cnt++; if (typeof v === 'number') { e.s += v; e.n++; e.mx = Math.max(e.mx, v); e.mn = Math.min(e.mn, v); }
      agg.set(kk, e);
    }
    const sortK = (a, b) => (typeof a === 'number' && typeof b === 'number' ? a - b : String(a).localeCompare(String(b), undefined, { numeric: true }));
    rk.sort(sortK); if (cc != null) ck.sort(sortK);
    const val = (e) => !e ? '' : o.fn === 'sum' ? e.s : o.fn === 'count' ? e.cnt : o.fn === 'avg' ? (e.n ? Math.round(e.s / e.n * 1e6) / 1e6 : '') : o.fn === 'max' ? (e.n ? e.mx : '') : (e.n ? e.mn : '');
    snapshot();
    let n = 1; while (wb.sheets.some(s => s.name === 'Pivot' + n)) n++;
    const P = newSheet('Pivot' + n); const set = (r, c, v, s = {}) => { P.cells[key(r, c)] = { v, s }; };
    const fnName = { sum: 'Sum', count: 'Count', avg: 'Average', max: 'Max', min: 'Min' }[o.fn];
    const hdr = { b: true, bg: '#D9E1F2', bb: 'thin', bcol: '#4472C4' };
    set(0, 0, `${fnName} of ${display(g.r1, vc).text || colName(vc)}`, { b: true, fs: 13 });
    set(1, 0, display(g.r1, rc).text || colName(rc), hdr);
    const showCols = cc == null ? ['Total'] : ck;
    showCols.forEach((c, j) => set(1, j + 1, c, { ...hdr, al: 'right' }));
    if (cc != null) set(1, showCols.length + 1, 'Grand total', { ...hdr, al: 'right' });
    const L = colName(1), R = colName(showCols.length);
    rk.forEach((a, i) => {
      set(i + 2, 0, a);
      showCols.forEach((c, j) => { const v = val(agg.get(a + '\u0001' + c)); if (v !== '') set(i + 2, j + 1, v, { fmt: o.fn === 'count' ? 'int' : 'num2' }); });
      if (cc != null) set(i + 2, showCols.length + 1, `=${o.fn === 'avg' ? 'AVERAGE' : o.fn === 'max' ? 'MAX' : o.fn === 'min' ? 'MIN' : 'SUM'}(${L}${i + 3}:${R}${i + 3})`, { b: true, fmt: o.fn === 'count' ? 'int' : 'num2' });
    });
    const tr = rk.length + 2, last = cc != null ? showCols.length + 1 : showCols.length;
    set(tr, 0, 'Grand total', { b: true, bt: 'thin', bb: 'double', bcol: '#4472C4' });
    for (let j = 1; j <= last; j++) set(tr, j, `=${o.fn === 'avg' ? 'AVERAGE' : o.fn === 'max' ? 'MAX' : o.fn === 'min' ? 'MIN' : 'SUM'}(${colName(j)}3:${colName(j)}${tr})`, { b: true, bt: 'thin', bb: 'double', bcol: '#4472C4', fmt: o.fn === 'count' ? 'int' : 'num2' });
    P.colW[0] = 140; for (let j = 1; j <= last; j++) P.colW[j] = 100;
    wb.sheets.push(P); S = P; cur = { r: 0, c: 0 }; anchor = { ...cur }; renderAll(); changed(); toast('Pivot table created on a new sheet');
  }
  async function goalSeek() {
    const o = await form('Goal seek', [
      { key: 'set', label: 'Set cell (has a formula)', value: addr(cur.r, cur.c) },
      { key: 'to', label: 'To value', type: 'number', value: '' },
      { key: 'by', label: 'By changing cell', value: '' },
    ], 'Solve');
    if (!o) return;
    const a = parseAddr(o.set.trim().toUpperCase().replace(/\$/g, '')), b = parseAddr(o.by.trim().toUpperCase().replace(/\$/g, ''));
    if (!a || !b) return toast('Enter cell addresses like B5');
    const target = +o.to; if (!Number.isFinite(target)) return toast('Enter the target value');
    const kb = key(b.r, b.c); const orig = S.cells[kb] ? JSON.parse(JSON.stringify(S.cells[kb])) : null;
    if (typeof orig?.v === 'string' && orig.v[0] === '=') return toast('The changing cell must hold a number, not a formula');
    const f = (x) => { const cl = S.cells[kb] || (S.cells[kb] = { v: 0, s: {} }); cl.v = x; resetCalc(); const y = valueOf(S, a.r, a.c); return typeof y === 'number' ? y - target : NaN; };
    let x0 = typeof orig?.v === 'number' ? orig.v : 0, x1 = x0 ? x0 * 1.1 : 1, f0 = f(x0), f1 = f(x1), ok = false;
    for (let i = 0; i < 200 && Number.isFinite(f0) && Number.isFinite(f1); i++) {
      if (Math.abs(f1) < 1e-9) { ok = true; break; }
      const d = f1 - f0; const x2 = d === 0 ? x1 + 1 : x1 - f1 * (x1 - x0) / d;
      x0 = x1; f0 = f1; x1 = x2; f1 = f(x1);
    }
    if (orig) S.cells[kb] = orig; else delete S.cells[kb];
    resetCalc();
    if (!ok) { refresh(); return toast('No solution found'); }
    const x = Math.round(x1 * 1e9) / 1e9;
    snapshot(); const cl = S.cells[kb] || (S.cells[kb] = { v: 0, s: {} }); cl.v = x;
    refresh(); changed(); toast(`${addr(b.r, b.c)} = ${formatValue(x)}`);
  }
  async function pasteSpecial() {
    if (!clip) return toast('Copy cells first');
    const w = await actionSheet('Paste special', [
      { icon: 'clipboard-paste', label: 'All', value: 'all' }, { icon: 'clipboard-type', label: 'Values only', value: 'vals' }, { icon: 'sigma', label: 'Formulas only', value: 'f' },
      { icon: 'paintbrush', label: 'Formats only', value: 'fmt' }, { icon: 'message-square', label: 'Notes only', value: 'n' }, { icon: 'arrow-down-up', label: 'Transpose (rows ↔ columns)', value: 'tr' },
      { icon: 'plus', label: 'Add to existing values', value: 'add' }, { icon: 'x', label: 'Multiply existing values', value: 'mul' },
    ]);
    if (!w) return; if (w === 'all') return paste(); if (w === 'vals') return paste(true);
    snapshot();
    const dr = cur.r - clip.r, dc = cur.c - clip.c;
    clip.cells.forEach((row, i) => row.forEach((cl, j) => {
      const tr = w === 'tr', r = cur.r + (tr ? j : i), c = cur.c + (tr ? i : j), k = key(r, c);
      const dst = S.cells[k] || (S.cells[k] = { v: '', s: {} });
      if (w === 'tr') { if (!cl) { delete S.cells[k]; return; } let v = cl.v; if (typeof v === 'string' && v[0] === '=') { v = clipVal(i, j); } S.cells[k] = { v, s: { ...(cl.s || {}) }, ...(cl.n ? { n: cl.n } : {}) }; return; }
      if (w === 'fmt') dst.s = { ...(cl?.s || {}) };
      else if (w === 'n') { if (cl?.n) dst.n = cl.n; }
      else if (w === 'f') { if (cl) dst.v = typeof cl.v === 'string' && cl.v[0] === '=' ? shiftFormula(cl.v, dr, dc) : cl.v; }
      else if (w === 'add' || w === 'mul') { const a = clipVal(i, j), b = valueOf(S, r, c); if (typeof a === 'number') dst.v = w === 'add' ? (typeof b === 'number' ? b : 0) + a : (typeof b === 'number' ? b * a : b); }
      if (dst.v === '' && !Object.keys(dst.s || {}).length && !dst.n && !dst.l) delete S.cells[k];
    }));
    refresh(); changed();
  }
  async function freezeMenu() {
    const w = await actionSheet('Freeze panes', [
      { icon: 'panel-top-dashed', label: `Freeze panes at ${addr(cur.r, cur.c)} (rows above, columns left)`, value: 'sel' },
      { icon: 'panel-top', label: 'Freeze top row', value: 'row' }, { icon: 'panel-left', label: 'Freeze first column', value: 'col' },
      { icon: 'x', label: 'Unfreeze panes', value: 'off' },
    ]);
    if (!w) return;
    if (w === 'sel') { S.freezeR = Math.min(cur.r, 20) || false; S.freezeC = Math.min(cur.c, 5) || false; }
    else if (w === 'row') { S.freezeR = 1; S.freezeC = false; } else if (w === 'col') { S.freezeC = 1; S.freezeR = false; } else { S.freezeR = S.freezeC = false; }
    renderAll(); changed();
  }
  // Sticky rows/columns for freeze panes of any size (true = 1 for older files).
  function applyFreeze(trs) {
    const fr = S.freezeR === true ? 1 : +S.freezeR || 0, fc = S.freezeC === true ? 1 : +S.freezeC || 0;
    table.classList.remove('freeze', 'freezec');
    if (!fr && !fc) return;
    let top = 29; const tops = []; for (let r = 0; r < fr; r++) { tops.push(top); if (!S.hidR[r] && !filtered.has(r)) top += S.rowH[r] || 28; }
    let left = 45; const lefts = {}; for (let c = 0; c < fc; c++) { lefts[c] = left; if (!S.hidC[c]) left += colW(c); }
    for (let r = 0; r < fr; r++) { const tr = rowEl(r); if (!tr || !trs.includes(tr)) continue; for (const td of tr.cells) { td.style.position = 'sticky'; td.style.top = tops[r] + 'px'; td.style.zIndex = td.tagName === 'TH' ? 4 : 2; if (r === fr - 1) td.style.boxShadow = '0 2px 0 var(--border)'; } }
    if (fc) for (const tr of trs) {
      const r = +tr.cells[0].dataset.r;
      for (let c = 0; c < fc; c++) { const td = tr.cells[c + 1]; if (!td || td.dataset.c != c) continue; td.style.position = 'sticky'; td.style.left = lefts[c] + 'px'; td.style.zIndex = r < fr ? 4 : 2; if (r < fr) td.style.top = tops[r] + 'px'; if (c === fc - 1) td.style.boxShadow = (r === fr - 1 ? '0 2px 0 var(--border),' : '') + '2px 0 0 var(--border)'; }
    }
    for (let c = 0; c < fc; c++) { const th = table.rows[0]?.querySelector(`th[data-c="${c}"]`); if (th) { th.style.left = lefts[c] + 'px'; th.style.zIndex = 5; th.style.position = 'sticky'; } }
  }
  async function textTools() {
    const w = await actionSheet('Text tools', [
      { icon: 'case-upper', label: 'UPPER CASE', value: 'up' }, { icon: 'case-lower', label: 'lower case', value: 'lo' }, { icon: 'case-sensitive', label: 'Proper Case', value: 'pr' },
      { icon: 'space', label: 'Trim extra spaces', value: 'tr' }, { icon: 'hash', label: 'Convert text to numbers', value: 'num' },
    ]);
    if (!w) return; snapshot();
    forSel((r, c) => {
      const cl = S.cells[key(r, c)]; if (!cl || typeof cl.v !== 'string' || cl.v[0] === '=') return;
      const t = cl.v;
      cl.v = w === 'up' ? t.toUpperCase() : w === 'lo' ? t.toLowerCase() : w === 'pr' ? t.toLowerCase().replace(/(^|[\s\-(/])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()) : w === 'tr' ? t.replace(/\s+/g, ' ').trim() : parseInput(t);
    });
    refresh(); changed();
  }
  async function allNotes() {
    const list = []; for (const sh of wb.sheets) for (const k in sh.cells) { const cl = sh.cells[k]; if (cl.n) { const [r, c] = k.split(',').map(Number); list.push({ sh, r, c, n: cl.n }); } }
    if (!list.length) return toast('No notes in this workbook');
    const i = await actionSheet('Notes', list.map((o, i) => ({ icon: 'message-square', label: `${wb.sheets.length > 1 ? o.sh.name + '!' : ''}${addr(o.r, o.c)} — ${o.n.slice(0, 70)}`, own: true, value: String(i) })));
    if (i == null) return; const o = list[+i]; if (o.sh !== S) { S = o.sh; renderAll(); } select(o.r, o.c);
  }
  async function goTo() {
    const v = await prompt('Go to cell', addr(cur.r, cur.c), { placeholder: 'e.g. B12 or Sheet2!A1' });
    if (!v) return; const m = /^(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+)$/i.exec(v.trim()); if (!m) return toast('Not a cell address');
    if (m[1]) { const sh = wb.sheets.find(s => s.name.toLowerCase() === m[1].toLowerCase()); if (!sh) return toast('No such sheet'); S = sh; renderAll(); }
    select(+m[3] - 1, colIndex(m[2].toUpperCase()));
  }
  async function zoomMenu() {
    const z = await actionSheet('Zoom', [50, 75, 100, 125, 150, 200].map(p => ({ label: p + '%', value: String(p) })));
    if (z) { zoom = +z / 100; applyZoom(); }
  }
  async function moreFormats() {
    const o = await form('Number format', [
      { key: 'f', label: 'Category', type: 'select', value: curStyle().fmt || 'general', options: FMT_OPTS },
      { key: 'nf', label: 'Custom code (for Custom, e.g. 0.0 "kg" or dd-mmm-yy)', value: curStyle().nf || '' },
      { key: 'dec', label: 'Decimal places', type: 'number', value: curStyle().dec ?? '' },
    ], 'Apply');
    if (!o) return;
    styleSel({ fmt: o.f === 'general' ? undefined : (o.nf.trim() && o.f === 'general' ? 'custom' : o.f), nf: o.f === 'custom' || (o.nf.trim() && o.f === 'general') ? o.nf.trim() || '0.00' : undefined, dec: o.dec === '' ? undefined : Math.max(0, Math.min(10, +o.dec)) });
  }

  /* ---------- v2.19 Quick analysis: one tap totals, % of total, running total, rank ---------- */
  async function quickAnalysis() {
    let g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) { g = { r1: 0, r2: Math.max(0, usedRows(S) - 1), c1: 0, c2: Math.max(0, usedCols(S) - 1) }; }
    const cols = []; for (let c = g.c1; c <= g.c2; c++) { let n = 0; for (let r = g.r1; r <= g.r2; r++) if (typeof valueOf(S, r, c) === 'number') n++; if (n) cols.push(c); }
    if (!cols.length) return toast('Select a range with numbers first');
    const hdr = cols.some(c => typeof valueOf(S, g.r1, c) !== 'number' && !isBlank(g.r1, c)); // first row looks like headings
    const d1 = hdr ? g.r1 + 1 : g.r1; let d2 = g.r2;
    const isTotalRow = (r) => /^(total|grand total|average|sum)$/i.test(String(valueOf(S, r, g.c1) ?? '').trim()) || cols.some(c => /^=(SUM|AVERAGE)\(/i.test(String(S.cells[key(r, c)]?.v ?? '')));
    while (d2 > d1 && isTotalRow(d2)) d2--; // leave an existing totals row out of the maths
    if (d2 < d1) return toast('Select at least one row of numbers');
    let sum = 0, cnt = 0, mx = -Infinity, mn = Infinity;
    cols.forEach(c => { for (let r = d1; r <= d2; r++) { const v = valueOf(S, r, c); if (typeof v === 'number') { sum += v; cnt++; mx = Math.max(mx, v); mn = Math.min(mn, v); } } });
    const f = (v) => (Math.round(v * 100) / 100).toLocaleString('en-IN');
    const D = String.fromCharCode(36);
    const tc = cols[cols.length - 1], ref = (r, c, abs) => abs ? `${D}${colName(c)}${D}${r + 1}` : `${colName(c)}${r + 1}`, rng = (c) => `${ref(d1, c, true)}:${ref(d2, c, true)}`;
    const v = await actionSheet(`Sum ${f(sum)} · Avg ${f(sum / cnt)} · Max ${f(mx)} · Min ${f(mn)} · ${cnt} numbers`, [
      { icon: 'sigma', label: 'Totals row (SUM)', value: 'sum' }, { icon: 'divide', label: 'Average row', value: 'avg' },
      { icon: 'percent', label: `% of total column (for ${colName(tc)})`, value: 'pct' }, { icon: 'trending-up', label: `Running total column (for ${colName(tc)})`, value: 'run' },
      { icon: 'trophy', label: `Rank column (for ${colName(tc)})`, value: 'rank' }, { icon: 'chart-column', label: 'Chart of this data', value: 'chart' },
    ]);
    if (!v) return;
    if (v === 'chart') return chart();
    snapshot(); const style = (r, c, st) => { const cl = S.cells[key(r, c)]; if (cl) cl.s = { ...(cl.s || {}), ...st }; };
    if (v === 'sum' || v === 'avg') {
      const r = d2 + 1, fn = v === 'sum' ? 'SUM' : 'AVERAGE';
      if (g.c1 < cols[0] && isBlank(r, g.c1)) { setCell(r, g.c1, v === 'sum' ? 'Total' : 'Average', { record: false }); style(r, g.c1, { b: true }); }
      cols.forEach(c => { setCell(r, c, `=${fn}(${ref(d1, c)}:${ref(d2, c)})`, { record: false }); style(r, c, { b: true }); });
      toast(v === 'sum' ? 'Totals row added' : 'Average row added');
    } else {
      const oc = g.c2 + 1, label = { pct: '% of total', run: 'Running total', rank: 'Rank' }[v];
      if (hdr) { setCell(g.r1, oc, label, { record: false }); style(g.r1, oc, { b: true }); }
      for (let r = d1; r <= d2; r++) {
        if (typeof valueOf(S, r, tc) !== 'number') continue;
        const fm = v === 'pct' ? `=${ref(r, tc)}/SUM(${rng(tc)})` : v === 'run' ? `=SUM(${ref(d1, tc, true)}:${ref(r, tc)})` : `=RANK(${ref(r, tc)},${rng(tc)})`;
        setCell(r, oc, fm, { record: false }); if (v === 'pct') style(r, oc, { fmt: 'percent' });
      }
      toast(`${label} added in column ${colName(oc)}`);
    }
    refresh(); changed();
  }

  /* ---------- v2.12 data tools ---------- */
  const isBlank = (r, c) => { const cl = S.cells[key(r, c)]; return !cl || cl.v === '' || cl.v == null; };
  function fillBlanks() {
    let g = selRange(); if (g.r1 === g.r2 && g.c1 === g.c2) g = { r1: 0, r2: usedRows(S) - 1, c1: g.c1, c2: g.c2 };
    if (g.r2 <= g.r1) return toast('Select a column with blank cells');
    snapshot(); let n = 0;
    for (let c = g.c1; c <= g.c2; c++) {
      let lastR = -1;
      for (let r = g.r1; r <= g.r2; r++) {
        if (!isBlank(r, c)) { lastR = r; continue; }
        if (lastR < 0) continue;
        const src = S.cells[key(lastR, c)], v = typeof src.v === 'string' && src.v[0] === '=' ? shiftFormula(src.v, r - lastR, 0) : src.v;
        S.cells[key(r, c)] = { ...(S.cells[key(r, c)] || {}), v, s: { ...(src.s || {}) } }; n++;
      }
    }
    refresh(); changed(); toast(n ? `Filled ${n} blank cell(s) with the value above` : 'No blank cells below a value');
  }
  async function numToWords() {
    const g = selRange();
    const o = await form('Number to words', [
      { key: 'style', label: 'Style', type: 'select', value: 'inr', options: [['inr', 'Rupees … Only (for cheques & invoices)'], ['plain', 'Plain words']] },
      { key: 'sys', label: 'Number system', type: 'select', value: 'indian', options: [['indian', 'Indian (Lakh, Crore)'], ['intl', 'International (Million)']] },
      { key: 'where', label: 'Write the words in', type: 'select', value: 'right', options: [['right', `Column ${colName(g.c2 + 1)} (next to the numbers)`], ['same', 'The same cells (replace numbers)']] },
    ], 'Convert', 'Select the cells with amounts first.');
    if (!o) return;
    snapshot(); let n = 0;
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
      const v = valueOf(S, r, c); if (typeof v !== 'number') continue;
      const w = numberToWords(v, { style: o.style, system: o.sys });
      setCell(r, o.where === 'same' ? c : g.c2 + 1 + (c - g.c1), w, { record: false }); n++;
    }
    if (o.where !== 'same' && n) { for (let c = g.c2 + 1; c <= g.c2 + 1 + (g.c2 - g.c1); c++) S.colW[c] = Math.max(colW(c), 320); renderAll(); } else refresh();
    changed(); toast(n ? `Converted ${n} number(s) to words` : 'No numbers in the selection');
  }
  async function dataForm() {
    const uc = Math.max(1, usedCols(S));
    const hdr = Array.from({ length: uc }, (_, c) => display(0, c).text || `Column ${colName(c)}`);
    const last = () => Math.max(0, usedRows(S) - 1);
    let i = Math.min(Math.max(1, cur.r), Math.max(1, last()));
    await dialog({
      title: 'Data entry form',
      body: `<p class="hint" style="margin:0 0 6px">Row 1 is used as the field names. Fill in a record, then tap Save.</p>
        <div class="dform-nav"><button class="btn tonal" data-a="prev">${icon('chevron-left', 'sm')}</button><b class="dform-pos"></b><button class="btn tonal" data-a="next">${icon('chevron-right', 'sm')}</button></div>
        <div class="dform-f">${hdr.map((t, c) => `<label class="field"><span>${esc(t)}</span><input data-c="${c}"></label>`).join('')}</div>
        <div class="dform-act"><button class="btn tonal" data-a="new">${icon('plus', 'sm')} New</button><button class="btn tonal" data-a="del">${icon('trash-2', 'sm')} Delete</button><button class="btn primary" data-a="save">${icon('check', 'sm')} Save</button></div>`,
      buttons: [{ label: 'Close', value: null }],
      onOpen(el) {
        const ins = [...el.querySelectorAll('[data-c]')];
        const load = () => {
          const isNew = i > last();
          el.querySelector('.dform-pos').textContent = isNew ? `New record · row ${i + 1}` : `Record ${i} of ${last()} · row ${i + 1}`;
          ins.forEach(x => { x.value = isNew ? '' : rawText(i, +x.dataset.c); });
          el.querySelector('[data-a=del]').disabled = isNew;
        };
        const dirty = () => ins.some(x => x.value !== (i > last() ? '' : rawText(i, +x.dataset.c)));
        const save = () => {
          if (!dirty()) return false;
          if (i > last() && ins.every(x => !x.value.trim())) return false;
          snapshot(); ins.forEach(x => { const c = +x.dataset.c; if (x.value !== rawText(i, c)) setCell(i, c, x.value, { record: false }); });
          refresh(); changed(); return true;
        };
        el.querySelector('[data-a=prev]').onclick = () => { save(); if (i > 1) i--; load(); };
        el.querySelector('[data-a=next]').onclick = () => { save(); if (i <= last()) i++; load(); };
        el.querySelector('[data-a=new]').onclick = () => { save(); i = last() + 1; load(); ins[0]?.focus(); };
        el.querySelector('[data-a=save]').onclick = () => { const wasNew = i > last(); if (save()) { toast(wasNew ? `Added at row ${i + 1}` : 'Record saved'); if (wasNew) { i = last() + 1; load(); ins[0]?.focus(); } } else toast('Nothing to save'); };
        el.querySelector('[data-a=del]').onclick = async () => {
          if (i > last()) return; snapshot();
          const out = {}; for (const k in S.cells) { const [r, c] = k.split(',').map(Number); if (r < i) out[k] = S.cells[k]; else if (r > i) out[key(r - 1, c)] = S.cells[k]; }
          S.cells = out; refresh(); changed(); if (i > last()) i = Math.max(1, last()); load(); toast('Record deleted');
        };
        load();
      },
    });
  }
  function statistics() {
    let g = selRange(); if (g.r1 === g.r2 && g.c1 === g.c2) g = { r1: 0, r2: usedRows(S) - 1, c1: g.c1, c2: g.c1 };
    const nums = []; let cells = 0, text = 0;
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { if (isBlank(r, c)) continue; cells++; const v = valueOf(S, r, c); if (typeof v === 'number') nums.push(v); else text++; }
    if (!nums.length) return toast('No numbers in the selection');
    const n = nums.length, sum = nums.reduce((a, b) => a + b, 0), mean = sum / n, srt = [...nums].sort((a, b) => a - b);
    const median = n % 2 ? srt[(n - 1) / 2] : (srt[n / 2 - 1] + srt[n / 2]) / 2;
    const q = (p) => { const x = (n - 1) * p, lo = Math.floor(x); return srt[lo] + (srt[Math.min(n - 1, lo + 1)] - srt[lo]) * (x - lo); };
    const freq = new Map(); nums.forEach(v => freq.set(v, (freq.get(v) || 0) + 1)); let mode = null, best = 1; freq.forEach((k, v) => { if (k > best) { best = k; mode = v; } });
    const vari = n > 1 ? nums.reduce((a, v) => a + (v - mean) ** 2, 0) / (n - 1) : 0;
    const rows = [['Count (numbers)', n], ['Text cells', text], ['Sum', sum], ['Average (mean)', mean], ['Median', median], ['Mode (most frequent)', mode ?? '—'], ['Minimum', srt[0]], ['Maximum', srt[n - 1]], ['Range', srt[n - 1] - srt[0]], ['Lower quartile (Q1)', q(0.25)], ['Upper quartile (Q3)', q(0.75)], ['Standard deviation', Math.sqrt(vari)], ['Variance', vari]];
    const f = (v) => (typeof v === 'number' ? v.toLocaleString('en-IN', { maximumFractionDigits: 4 }) : v);
    const range = `${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}`;
    dialog({
      title: `Statistics · ${range}`,
      body: `<div class="stat-grid">${rows.map(([k, v]) => `<span>${k}</span><b>${esc(String(f(v)))}</b>`).join('')}</div>`,
      buttons: [{ label: 'Close', value: null }, { label: 'Copy', value: 'copy' }, { label: 'To new sheet', value: 'sheet', kind: 'primary' }],
    }).then(async (w) => {
      if (w === 'copy') { const t = rows.map(([k, v]) => `${k}\t${f(v)}`).join('\n'); try { await navigator.clipboard.writeText(t); toast('Copied'); } catch { toast('Copy is not available'); } }
      if (w === 'sheet') {
        let k = 1; while (wb.sheets.some(x => x.name === 'Statistics' + k)) k++;
        const P = newSheet('Statistics' + k);
        P.cells[key(0, 0)] = { v: `Statistics of ${S.name}!${range}`, s: { b: true, fs: 14 } };
        rows.forEach(([a, b], r) => { P.cells[key(r + 2, 0)] = { v: a, s: {} }; P.cells[key(r + 2, 1)] = { v: typeof b === 'number' ? Math.round(b * 1e6) / 1e6 : b, s: {} }; });
        P.colW[0] = 190; P.colW[1] = 130;
        wb.sheets.push(P); S = P; cur = { r: 0, c: 0 }; anchor = { ...cur }; renderAll(); changed(); toast('Statistics added on a new sheet');
      }
    });
  }
  async function randomFill() {
    const g = selRange();
    const o = await form(`Random numbers · ${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}`, [
      { key: 'min', label: 'From', type: 'number', value: 1 }, { key: 'max', label: 'To', type: 'number', value: 100 },
      { key: 'dp', label: 'Decimal places', type: 'select', value: '0', options: [['0', 'Whole numbers'], ['1', '1'], ['2', '2']] },
      { key: 'uniq', label: 'No repeats (whole numbers only)', type: 'checkbox', value: false },
    ], 'Fill', 'Fills the selected cells with random values (not a formula, so they stay the same).');
    if (!o) return;
    const lo = Math.min(+o.min, +o.max), hi = Math.max(+o.min, +o.max), dp = +o.dp, total = (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1);
    if (!Number.isFinite(lo) || !Number.isFinite(hi)) return toast('Enter From and To');
    let pool = null;
    if (o.uniq && dp === 0) { const a = Math.ceil(lo), b = Math.floor(hi); if (b - a + 1 < total) return toast(`Only ${b - a + 1} different numbers between ${a} and ${b}`); pool = new Set(); while (pool.size < total) pool.add(a + Math.floor(Math.random() * (b - a + 1))); pool = [...pool]; }
    snapshot(); let i = 0;
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
      const v = pool ? pool[i++] : dp === 0 ? Math.ceil(lo) + Math.floor(Math.random() * (Math.floor(hi) - Math.ceil(lo) + 1)) : Math.round((lo + Math.random() * (hi - lo)) * 10 ** dp) / 10 ** dp;
      const cl = S.cells[key(r, c)] || (S.cells[key(r, c)] = { v: '', s: {} }); cl.v = v;
    }
    refresh(); changed(); toast(`Filled ${total} cell(s)`);
  }
  async function shuffleRows() {
    let g = selRange(); const whole = g.r1 === g.r2;
    if (whole) g = { r1: 1, r2: usedRows(S) - 1 };
    if (g.r2 - g.r1 < 1) return toast('Select at least 2 rows');
    if (!(await confirm('Shuffle rows', `Put rows ${g.r1 + 1}–${g.r2 + 1} in a random order?${whole ? ' Row 1 is kept as the header.' : ''} You can undo this.`, 'Shuffle'))) return;
    snapshot();
    const order = Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => g.r1 + i);
    for (let i = order.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [order[i], order[j]] = [order[j], order[i]]; }
    const out = {}; for (const k in S.cells) { const [r, c] = k.split(',').map(Number); if (r < g.r1 || r > g.r2) out[k] = S.cells[k]; }
    order.forEach((src, i) => { for (const k in S.cells) { const [r, c] = k.split(',').map(Number); if (r === src) out[key(g.r1 + i, c)] = S.cells[k]; } });
    S.cells = out; refresh(); changed(); toast('Rows shuffled');
  }
  function changed(mark = true) { if (mark) shell.markDirty(); }

  renderAll();
  if (opts.file && extOf(opts.file.name) === 'xlsx') { shell.setDirty(false); if (!opts.id) ctx.keep(); }
  else if (opts.file) { shell.setDirty(false); if (!opts.id) ctx.keep(); }
  else shell.setDirty(true);

  return {
    save: (...a) => { commitEdit(); return shell.save(...a); }, isDirty: shell.isDirty,
    onBack: () => { if (editing) { cancelEdit(); return true; } if (rangeMode) { toggleRange(); return true; } return false; },
    destroy() { window.removeEventListener('error', swallow); window.removeEventListener('unhandledrejection', swallow); shell.destroy(); document.removeEventListener('keydown', onKey); document.removeEventListener('selectionchange', onSel); document.removeEventListener('pointerdown', onDocDown, true); boxRO.disconnect(); },
  };
}
