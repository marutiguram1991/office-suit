// Spreadsheet editor: open .xlsx/.xls/.csv/.ods, formulas, formatting, sheets, sort, charts; save .xlsx/.csv/.pdf.
import XLSX from 'xlsx-js-style';
import { createShell, tb, sep, sel } from './shell.js';
import { icon, h, esc, toast, pickColor, prompt, form, sheet as actionSheet, confirm, dialog, withLoading, isComposing, inTextField, onEnter } from '../core/ui.js';
import { extOf, baseName } from '../core/io.js';
import { parse, evaluate, FErr, ERR, isErr, colName, colIndex, addr, parseAddr, formatValue, shiftFormula, adjustRefs, FUNCTION_NAMES, toSerial } from './formula.js';
import { elementToPdf } from './pdf-export.js';

const DEF_W = 90, MIN_ROWS = 100, MIN_COLS = 26;
const key = (r, c) => r + ',' + c;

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

function newSheet(name) { return { name, cells: {}, colW: {}, rowH: {}, rows: MIN_ROWS, cols: MIN_COLS, freezeR: false, freezeC: false }; }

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
  if (ext === 'csv' || ext === 'tsv') wb = XLSX.read(await file.text(), { type: 'string', raw: false, FS: ext === 'tsv' ? '\t' : undefined });
  else wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellFormula: true, cellStyles: true, cellNF: true });
  const sheets = wb.SheetNames.map(name => {
    const ws = wb.Sheets[name]; const s = newSheet(name);
    const range = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { e: { r: 0, c: 0 } };
    for (const k in ws) {
      if (k[0] === '!') continue;
      const cell = ws[k]; const a = XLSX.utils.decode_cell(k);
      let v = cell.f ? '=' + cell.f : cell.t === 'd' ? toSerial(cell.v) : cell.v;
      if (v === undefined || v === null) continue;
      if (cell.t === 'e') v = cell.w || '#N/A';
      const st = {};
      const z = cell.z || '';
      if (typeof z === 'string' && z !== 'General') {
        if (/%/.test(z)) st.fmt = 'percent'; else if (/[dmy]{1,4}[/-]/i.test(z) || /[/-][dmy]/i.test(z)) st.fmt = 'date'; else if (/h+:mm/i.test(z)) st.fmt = 'time';
        else if (/₹|INR/.test(z)) st.fmt = 'inr'; else if (/\$/.test(z)) st.fmt = 'usd'; else if (/0\.00/.test(z)) st.fmt = 'num2'; else if (/#,##0|^0$/.test(z)) st.fmt = 'int';
      }
      const cs = cell.s;
      if (cs) {
        if (cs.font?.bold || cs.bold) st.b = true;
        if (cs.font?.italic || cs.italic) st.i = true;
        if (cs.font?.underline) st.u = true;
        const fc = cs.font?.color?.rgb; if (fc && fc.length >= 6 && !/^(FF)?000000$/.test(fc)) st.color = '#' + fc.slice(-6);
        const bg = cs.fill?.fgColor?.rgb || cs.fgColor?.rgb; if (bg && bg.length >= 6 && (cs.fill?.patternType || cs.patternType) === 'solid') st.bg = '#' + bg.slice(-6);
        const al = cs.alignment?.horizontal; if (al === 'center' || al === 'right' || al === 'left') st.al = al;
        if (cs.alignment?.wrapText) st.wrap = true;
      }
      s.cells[key(a.r, a.c)] = { v, s: st };
    }
    s.rows = Math.max(MIN_ROWS, range.e.r + 20); s.cols = Math.max(MIN_COLS, range.e.c + 5);
    (ws['!cols'] || []).forEach((c, i) => { if (c && (c.wpx || c.wch)) s.colW[i] = Math.max(30, Math.round(c.wpx || c.wch * 7.5)); });
    (ws['!rows'] || []).forEach((r, i) => { if (r && r.hpx) s.rowH[i] = r.hpx; });
    return s;
  });
  return { sheets: sheets.length ? sheets : [newSheet('Sheet1')], active: 0 };
}

export async function mount(container, ctx, opts) {
  const wb = await loadWorkbook(opts.file, opts);
  let S = wb.sheets[wb.active];
  let cur = { r: 0, c: 0 }, anchor = { r: 0, c: 0 }, rangeMode = false;
  let editing = null; // { input, r, c }
  let selKind = 'cells'; // 'cells' | 'cols' | 'rows'
  let touchUI = false, showBar = false, fillMode = false;
  let zoom = 1;
  const undoStack = [], redoStack = [];
  let clip = null;

  /* ---------- computation ---------- */
  let cache = new Map();
  const sheetByName = (n) => (n ? wb.sheets.find(s => s.name.toLowerCase() === n.toLowerCase()) : S);
  function rawOf(sh, r, c) { const cl = sh.cells[key(r, c)]; return cl ? cl.v : ''; }
  function valueOf(sh, r, c, stack = new Set()) {
    const ck = sh.name + '!' + r + ',' + c;
    if (cache.has(ck)) return cache.get(ck);
    let raw = rawOf(sh, r, c);
    if (raw && typeof raw === 'object' && 'date' in raw) raw = raw.date;
    let v = raw;
    if (typeof raw === 'string' && raw[0] === '=' && raw.length > 1) {
      if (stack.has(ck)) return new FErr(ERR.CIRC);
      stack.add(ck);
      try {
        const ast = parse(raw.slice(1));
        v = evaluate(ast, {
          cell: (sn, rr, cc) => { const t = sheetByName(sn); if (!t) throw new FErr(ERR.REF); const x = valueOf(t, rr, cc, stack); if (isErr(x)) throw x; return x; },
          range: (sn, a, b, whole) => {
            const t = sheetByName(sn); if (!t) throw new FErr(ERR.REF);
            const r1 = Math.min(a.r, b.r), r2 = whole ? usedRows(t) - 1 : Math.max(a.r, b.r), c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
            const out = [];
            for (let rr = r1; rr <= r2; rr++) { const row = []; for (let cc = c1; cc <= c2; cc++) { const x = valueOf(t, rr, cc, stack); row.push(x); } out.push(row); }
            return out;
          },
        });
        if (v && typeof v === 'object' && v.rows) v = v.rows[0]?.[0] ?? '';
        if (v === undefined || v === null) v = 0;
      } catch (e) { v = e instanceof FErr ? e : new FErr(ERR.VALUE); if (!(e instanceof FErr)) console.warn(e); }
      stack.delete(ck);
    }
    cache.set(ck, v);
    return v;
  }
  const usedRows = (sh) => { let m = 0; for (const k in sh.cells) { const r = +k.split(',')[0]; if (r + 1 > m) m = r + 1; } return m; };
  const usedCols = (sh) => { let m = 0; for (const k in sh.cells) { const c = +k.split(',')[1]; if (c + 1 > m) m = c + 1; } return m; };
  function display(r, c) {
    const cl = S.cells[key(r, c)]; if (!cl) return { text: '', num: false };
    const v = valueOf(S, r, c);
    let fmt = cl.s?.fmt || (cl.v && typeof cl.v === 'object' && 'date' in cl.v ? 'date' : 'general');
    return { text: formatValue(v, fmt, cl.s?.dec), num: typeof v === 'number', err: isErr(v) };
  }

  /* ---------- undo ---------- */
  function snapshot() { undoStack.push(JSON.stringify({ sheets: wb.sheets, active: wb.sheets.indexOf(S) })); if (undoStack.length > 60) undoStack.shift(); redoStack.length = 0; }
  function restoreSnap(js) { const o = JSON.parse(js); wb.sheets = o.sheets; S = wb.sheets[o.active] || wb.sheets[0]; renderAll(); changed(false); }
  const undo = () => { if (!undoStack.length) return toast('Nothing to undo'); redoStack.push(JSON.stringify({ sheets: wb.sheets, active: wb.sheets.indexOf(S) })); restoreSnap(undoStack.pop()); };
  const redo = () => { if (!redoStack.length) return; undoStack.push(JSON.stringify({ sheets: wb.sheets, active: wb.sheets.indexOf(S) })); restoreSnap(redoStack.pop()); };

  /* ---------- UI ---------- */
  const selRange = () => ({ r1: Math.min(cur.r, anchor.r), r2: Math.max(cur.r, anchor.r), c1: Math.min(cur.c, anchor.c), c2: Math.max(cur.c, anchor.c) });
  const forSel = (fn) => { const g = selRange(); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c); };
  function styleSel(patch) {
    snapshot();
    forSel((r, c) => { const k = key(r, c); const cl = S.cells[k] || (S.cells[k] = { v: '', s: {} }); cl.s = { ...(cl.s || {}), ...patch }; Object.keys(cl.s).forEach(x => cl.s[x] === undefined && delete cl.s[x]); });
    refresh(); changed();
  }
  const curStyle = () => S.cells[key(cur.r, cur.c)]?.s || {};

  const shell = createShell(container, {
    kind: 'excel', ctx, undo, redo,
    build: async () => ({ blob: buildXlsx(), ext: 'xlsx' }),
    exports: [
      { label: 'Export sheet as CSV', icon: 'file-spreadsheet', run: () => shell.exportFile(new Blob(['﻿' + toCSV()], { type: 'text/csv' }), baseName(ctx.name) + (wb.sheets.length > 1 ? ' - ' + S.name : '') + '.csv') },
      { label: 'Export as PDF', icon: 'file-type', run: exportPdf },
    ],
    extraMenu: [
      { label: 'Find & replace', icon: 'search', run: findReplace },
      { label: 'Insert chart', icon: 'chart-column', run: chart },
    ],
    tabs: {
      Home(r) {
        tb(r, { icon: 'bold', onClick: () => styleSel({ b: !curStyle().b || undefined }) });
        tb(r, { icon: 'italic', onClick: () => styleSel({ i: !curStyle().i || undefined }) });
        tb(r, { icon: 'underline', onClick: () => styleSel({ u: !curStyle().u || undefined }) });
        sel(r, [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28].map(n => [n, n]), 11, v => styleSel({ fs: +v === 11 ? undefined : +v }), 56);
        tb(r, { icon: 'baseline', onClick: async () => { const c = await pickColor('Text color'); if (c) styleSel({ color: c === 'none' ? undefined : c }); } });
        tb(r, { icon: 'paint-bucket', onClick: async () => { const c = await pickColor('Fill color'); if (c) styleSel({ bg: c === 'none' ? undefined : c }); } });
        sep(r);
        tb(r, { icon: 'align-left', onClick: () => styleSel({ al: 'left' }) });
        tb(r, { icon: 'align-center', onClick: () => styleSel({ al: 'center' }) });
        tb(r, { icon: 'align-right', onClick: () => styleSel({ al: 'right' }) });
        tb(r, { icon: 'wrap-text', onClick: () => styleSel({ wrap: !curStyle().wrap || undefined }) });
        sep(r);
        sel(r, [['general', 'General'], ['num2', 'Number'], ['int', 'Whole no.'], ['inr', 'Currency ₹'], ['usd', 'Currency $'], ['percent', 'Percent'], ['date', 'Date'], ['time', 'Time'], ['sci', 'Scientific']], 'general', v => styleSel({ fmt: v === 'general' ? undefined : v }), 112);
        tb(r, { html: '<b style="font-size:12px">.0←</b>', onClick: () => styleSel({ dec: Math.max(0, (curStyle().dec ?? 2) - 1) }) });
        tb(r, { html: '<b style="font-size:12px">.00→</b>', onClick: () => styleSel({ dec: Math.min(10, (curStyle().dec ?? 2) + 1) }) });
        tb(r, { icon: 'eraser', title: 'Clear', onClick: clearMenu });
      },
      Insert(r) {
        tb(r, { icon: 'sigma', label: 'AutoSum', onClick: autoSum });
        tb(r, { icon: 'square-function', label: 'Function', onClick: insertFunction });
        tb(r, { icon: 'chart-column', label: 'Chart', onClick: chart });
        sep(r);
        tb(r, { icon: 'arrow-up-to-line', label: 'Row above', onClick: () => insertRows(selRange().r1, 1) });
        tb(r, { icon: 'arrow-down-to-line', label: 'Row below', onClick: () => insertRows(selRange().r2 + 1, 1) });
        tb(r, { icon: 'arrow-left-to-line', label: 'Column left', onClick: () => insertCols(selRange().c1, 1) });
        tb(r, { icon: 'arrow-right-to-line', label: 'Column right', onClick: () => insertCols(selRange().c2 + 1, 1) });
        tb(r, { icon: 'trash', label: 'Delete row', onClick: () => { const g = selRange(); insertRows(g.r1, -(g.r2 - g.r1 + 1)); } });
        tb(r, { icon: 'trash-2', label: 'Delete column', onClick: () => { const g = selRange(); insertCols(g.c1, -(g.c2 - g.c1 + 1)); } });
      },
      Data(r) {
        tb(r, { icon: 'arrow-down-a-z', label: 'Sort A→Z', onClick: () => sortSel(1) });
        tb(r, { icon: 'arrow-down-z-a', label: 'Sort Z→A', onClick: () => sortSel(-1) });
        tb(r, { icon: 'funnel', label: 'Filter', onClick: filterCol });
        tb(r, { icon: 'search', label: 'Find & replace', onClick: findReplace });
        tb(r, { icon: 'arrow-down-to-dot', label: 'Fill series', onClick: () => { fillMode = true; touchUI = true; showBar = false; placeSoon(); toast('Drag the arrow handle to fill'); } });
        tb(r, { icon: 'arrow-down-from-line', label: 'Fill down', onClick: () => fill('down') });
        tb(r, { icon: 'arrow-right-from-line', label: 'Fill right', onClick: () => fill('right') });
        tb(r, { icon: 'copy-x', label: 'Remove duplicates', onClick: removeDupes });
        tb(r, { icon: 'columns-3', label: 'Text to columns', onClick: textToCols });
      },
      View(r) {
        tb(r, { icon: 'panel-top', label: 'Freeze top row', on: S.freezeR, onClick: () => { S.freezeR = !S.freezeR; renderAll(); changed(); } });
        tb(r, { icon: 'panel-left', label: 'Freeze first column', on: S.freezeC, onClick: () => { S.freezeC = !S.freezeC; renderAll(); changed(); } });
        tb(r, { icon: 'zoom-in', onClick: () => { zoom = Math.min(2, zoom + 0.15); applyZoom(); } });
        tb(r, { icon: 'zoom-out', onClick: () => { zoom = Math.max(0.5, zoom - 0.15); applyZoom(); } });
        tb(r, { icon: 'move-horizontal', label: 'Column width', onClick: colWidth });
        tb(r, { icon: 'text-select', label: 'Select range', on: rangeMode, onClick: () => toggleRange() });
      },
    },
  });

  const fx = h(`<div class="fx-bar"><div class="ref">A1</div><span class="fx">fx</span><input enterkeyhint="done" autocomplete="off" autocapitalize="off" spellcheck="false"><button class="icon-btn" data-a="range" title="Select range">${icon('text-select')}</button></div>`);
  const refEl = fx.querySelector('.ref'), fxIn = fx.querySelector('input');
  const gridWrap = h('<div class="grid-wrap"></div>');
  const tabsBar = h('<div class="sheet-tabs"></div>');
  const statusBar = h('<div class="statusbar" style="padding-bottom:5px"><span class="agg"></span><span class="cnt"></span></div>');
  const gridBox = h('<div class="grid-box"></div>'); gridBox.append(gridWrap);
  container.append(fx, gridBox, statusBar, tabsBar);
  let table;

  function colW(c) { return S.colW[c] || DEF_W; }
  function renderAll() {
    cache.clear();
    const rows = Math.max(S.rows, MIN_ROWS), cols = Math.max(S.cols, MIN_COLS);
    let tw = 45; for (let c = 0; c < cols; c++) tw += colW(c);
    let html = `<table class="grid ${S.freezeR ? 'freeze' : ''} ${S.freezeC ? 'freezec' : ''}" style="width:${tw}px"><colgroup><col style="width:45px">${Array.from({ length: cols }, (_, c) => `<col style="width:${colW(c)}px">`).join('')}</colgroup><tr><th class="rh corner"></th>`;
    for (let c = 0; c < cols; c++) html += `<th data-c="${c}">${colName(c)}</th>`;
    html += '</tr>';
    for (let r = 0; r < rows; r++) {
      html += `<tr${S.rowH[r] ? ` style="height:${S.rowH[r]}px"` : ''}><th class="rh" data-r="${r}">${r + 1}</th>`;
      for (let c = 0; c < cols; c++) html += `<td data-r="${r}" data-c="${c}"></td>`;
      html += '</tr>';
    }
    gridWrap.innerHTML = html + '</table>';
    table = gridWrap.firstChild;
    applyZoom();
    refresh();
    renderTabs();
  }
  function paintCell(td, r, c) {
    const cl = S.cells[key(r, c)];
    const d = display(r, c);
    td.textContent = d.text;
    const s = cl?.s || {};
    td.className = (d.num && !s.al ? 'num' : '') + (d.err ? ' err' : '') + (s.wrap ? ' wrap' : '');
    td.style.cssText = (s.b ? 'font-weight:700;' : '') + (s.i ? 'font-style:italic;' : '') + (s.u ? 'text-decoration:underline;' : '') + (s.color ? `color:${s.color};` : '') + (s.bg ? `background:${s.bg};` : '') + (s.al ? `text-align:${s.al};` : '') + (s.fs ? `font-size:${s.fs * 1.2}px;` : '');
  }
  function refresh() {
    cache.clear();
    if (!table) return;
    const g = selRange();
    table.querySelectorAll('td').forEach(td => {
      const r = +td.dataset.r, c = +td.dataset.c;
      paintCell(td, r, c);
      if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2 && (g.r1 !== g.r2 || g.c1 !== g.c2)) td.classList.add('insel');
      if (r === cur.r && c === cur.c) td.classList.add('cur');
    });
    table.querySelectorAll('th[data-c]').forEach(th => th.classList.toggle('hsel', +th.dataset.c >= g.c1 && +th.dataset.c <= g.c2));
    table.querySelectorAll('th[data-r]').forEach(th => th.classList.toggle('hsel', +th.dataset.r >= g.r1 && +th.dataset.r <= g.r2));
    updateFx(); updateStatus(); placeSoon();
  }
  function paintSelection() {
    const g = selRange();
    table.querySelectorAll('td.insel,td.cur').forEach(td => td.classList.remove('insel', 'cur'));
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
      const td = cellEl(r, c); if (!td) continue;
      if (g.r1 !== g.r2 || g.c1 !== g.c2) td.classList.add('insel');
    }
    cellEl(cur.r, cur.c)?.classList.add('cur');
    placeSoon();
    table.querySelectorAll('th[data-c]').forEach(th => th.classList.toggle('hsel', +th.dataset.c >= g.c1 && +th.dataset.c <= g.c2));
    table.querySelectorAll('th[data-r]').forEach(th => th.classList.toggle('hsel', +th.dataset.r >= g.r1 && +th.dataset.r <= g.r2));
    updateFx(); updateStatus();
  }
  const cellEl = (r, c) => table.rows[r + 1]?.cells[c + 1];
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
      forSel((r, c) => { const v = valueOf(S, r, c); if (v !== '' && v != null) cnt++; if (typeof v === 'number') nums.push(v); });
      const sum = nums.reduce((a, b) => a + b, 0);
      statusBar.querySelector('.agg').textContent = nums.length ? `Sum: ${formatValue(sum)}   Avg: ${formatValue(Math.round(sum / nums.length * 1e4) / 1e4)}` : '';
      statusBar.querySelector('.cnt').textContent = `Count: ${cnt}`;
    } else { statusBar.querySelector('.agg').textContent = rangeMode ? 'Range select: tap the end cell' : ''; statusBar.querySelector('.cnt').textContent = S.name; }
  }
  function applyZoom() { if (table) table.style.zoom = zoom; placeSoon(); }

  function renderTabs() {
    tabsBar.innerHTML = '';
    wb.sheets.forEach((s, i) => {
      const b = h(`<button class="tab ${s === S ? 'on' : ''}">${esc(s.name)}</button>`);
      b.onclick = () => { if (s === S) sheetMenu(i); else { commitEdit(); S = s; cur = { r: 0, c: 0 }; anchor = { ...cur }; renderAll(); } };
      b.oncontextmenu = (e) => { e.preventDefault(); sheetMenu(i); };
      tabsBar.appendChild(b);
    });
    const add = h(`<button class="icon-btn">${icon('plus')}</button>`);
    add.onclick = () => { snapshot(); let n = wb.sheets.length + 1; while (wb.sheets.some(s => s.name === 'Sheet' + n)) n++; S = newSheet('Sheet' + n); wb.sheets.push(S); renderAll(); changed(); };
    tabsBar.appendChild(add);
  }
  async function sheetMenu(i) {
    const s = wb.sheets[i];
    const r = await actionSheet(s.name, [{ icon: 'pencil', label: 'Rename', value: 'ren' }, { icon: 'copy', label: 'Duplicate', value: 'dup' }, { icon: 'arrow-left', label: 'Move left', value: 'l' }, { icon: 'arrow-right', label: 'Move right', value: 'r' }, { icon: 'trash-2', label: 'Delete sheet', value: 'del', danger: true }]);
    if (!r) return;
    snapshot();
    if (r === 'ren') { const n = await prompt('Rename sheet', s.name); if (n && n.trim() && !wb.sheets.some(x => x !== s && x.name === n.trim())) s.name = n.trim().slice(0, 31); }
    else if (r === 'dup') { const c = JSON.parse(JSON.stringify(s)); c.name = s.name + ' (2)'; wb.sheets.splice(i + 1, 0, c); S = c; }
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
    cur = { r, c }; if (!extend) { anchor = { r, c }; selKind = 'cells'; fillMode = false; }
    paintSelection();
    const td = cellEl(r, c); if (td) scrollIntoView(td);
  }
  function scrollIntoView(td) {
    const wr = gridWrap.getBoundingClientRect(), tr = td.getBoundingClientRect();
    const top = 30 + (S.freezeR ? 30 : 0), left = 46 + (S.freezeC ? colW(0) : 0);
    if (tr.top < wr.top + top) gridWrap.scrollTop -= wr.top + top - tr.top;
    else if (tr.bottom > wr.bottom) gridWrap.scrollTop += tr.bottom - wr.bottom + 4;
    if (tr.left < wr.left + left) gridWrap.scrollLeft -= wr.left + left - tr.left;
    else if (tr.right > wr.right) gridWrap.scrollLeft += tr.right - wr.right + 4;
  }
  function setCell(r, c, raw, { record = true } = {}) {
    if (record) snapshot();
    const k = key(r, c);
    const v = typeof raw === 'string' && raw.trim()[0] === '=' ? raw.trim() : parseInput(raw);
    if (v === '' && !(S.cells[k]?.s && Object.keys(S.cells[k].s).length)) delete S.cells[k];
    else { const cl = S.cells[k] || (S.cells[k] = { v: '', s: {} }); cl.v = v; if (v && typeof v === 'object' && 'date' in v && !cl.s.fmt) cl.s.fmt = 'date'; }
  }
  function startEdit(r, c, initial) {
    commitEdit(); showBar = false; fillMode = false;
    const td = cellEl(r, c); if (!td) return;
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
    inp.onblur = () => setTimeout(() => { if (editing?.input === inp && document.activeElement !== fxIn) commitEdit(); }, 120);
  }
  function commitEdit() {
    if (!editing) return;
    const { input, r, c } = editing; editing = null;
    const old = rawText(r, c);
    if (input.value !== old) { setCell(r, c, input.value); refresh(); changed(); }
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
      if (d.wasCur && !d.editingAtDown && !showBar) { showBar = true; placeSoon(); } // 2nd tap: shortcuts
      else if (d.wasCur && !d.editingAtDown) startEdit(r, c); // 3rd tap (or tap while shortcuts show) = type
      else { select(r, c); showBar = true; placeSoon(); }
      return;
    }
    if (d.wasCur && !rangeMode && !editing) startEdit(r, c);
  });
  gridWrap.addEventListener('dblclick', (e) => { const td = e.target.closest('td'); if (td) startEdit(+td.dataset.r, +td.dataset.c); });
  gridWrap.addEventListener('contextmenu', (e) => { const td = e.target.closest('td'); if (!td) return; e.preventDefault(); if (touchUI) return; cellMenu(); });
  gridWrap.addEventListener('scroll', () => {
    placeSoon();
    if (editing) return;
    if (gridWrap.scrollTop + gridWrap.clientHeight > gridWrap.scrollHeight - 200 && S.rows < 20000) { const st = gridWrap.scrollTop; S.rows += 100; renderAll(); gridWrap.scrollTop = st; }
    else if (gridWrap.scrollLeft + gridWrap.clientWidth > gridWrap.scrollWidth - 100 && S.cols < 200) { const sl = gridWrap.scrollLeft, st = gridWrap.scrollTop; S.cols += 10; renderAll(); gridWrap.scrollLeft = sl; gridWrap.scrollTop = st; }
  }, { passive: true });


  /* ---------- touch selection: handles, long-press drag, shortcut bar, autofill ---------- */
  const lastRow = () => Math.max(usedRows(S), 1) - 1, lastCol = () => Math.max(usedCols(S), 1) - 1;
  let lpTimer = 0;
  const selLayer = h(`<div class="sel-layer"><div class="clip-box"></div><div class="sel-box"></div><div class="fill-box"></div><div class="sel-h tl"><i></i></div><div class="sel-h br"><i>${icon('arrow-down')}</i></div></div>`);
  const BAR = [['cut', 'Cut'], ['copy', 'Copy'], ['paste', 'Paste'], ['clear', 'Clear'], ['fill', 'Fill'], ['del', 'Delete'], ['edit', 'Edit'], ['more', '•••']];
  const bar = h(`<div class="sel-bar">${BAR.map(([a, l]) => `<button data-a="${a}">${l}</button>`).join('')}</div>`);
  gridBox.append(selLayer, bar);
  const [clipBox, selBox, fillBox] = selLayer.querySelectorAll('.clip-box,.sel-box,.fill-box');
  const hTL = selLayer.querySelector('.sel-h.tl'), hBR = selLayer.querySelector('.sel-h.br');
  const show = (el, on) => { el.style.display = on ? '' : 'none'; };
  var placeRaf; // var: placeSoon may run before this block (hoisted)
  function placeSoon() { cancelAnimationFrame(placeRaf); placeRaf = requestAnimationFrame(placeSel); }
  function rectOf(g) {
    const a = cellEl(g.r1, g.c1), b = cellEl(g.r2, g.c2); if (!a || !b) return null;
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
    show(selLayer, on); if (!on) { show(bar, false); return; }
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
    const barOn = showBar && !drag && !fillMode && visible; show(bar, barOn); if (!barOn) return;
    const bw = bar.offsetWidth, bh = bar.offsetHeight, W = gridBox.clientWidth;
    let by = q.y1 - bh - 12;
    if (by < v.y1 + 2) by = q.y2 + 18;
    if (by + bh > v.y2 - 4) by = Math.max(v.y1 + 4, Math.min(q.y1, v.y2) - bh - 12, v.y1 + 4);
    bar.style.left = Math.max(4, Math.min(W - bw - 4, (q.x1 + q.x2) / 2 - bw / 2)) + 'px'; bar.style.top = by + 'px';
  }
  new ResizeObserver(placeSoon).observe(gridWrap);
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

  fxIn.addEventListener('focus', () => { if (editing) { const ed = editing; editing = null; const i = ed.input; (i.parentNode?.tagName === 'FORM' ? i.parentNode : i).remove(); fxIn.value = ed.input.value; } });
  onEnter(fxIn, () => { if (fxIn.value !== rawText(cur.r, cur.c)) { setCell(cur.r, cur.c, fxIn.value); refresh(); changed(); } fxIn.blur(); select(cur.r + 1, cur.c); });
  fxIn.addEventListener('keydown', (e) => {
    if (isComposing(e)) return;
    if (e.key === 'Escape') { fxIn.value = rawText(cur.r, cur.c); fxIn.blur(); }
  });
  fxIn.addEventListener('blur', () => { setTimeout(() => { if (document.activeElement !== fxIn && fxIn.value !== rawText(cur.r, cur.c)) { setCell(cur.r, cur.c, fxIn.value); refresh(); changed(); } }, 150); });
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
      { icon: 'clipboard-type', label: 'Paste values only', value: 'pastev' },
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
    else if (r === 'cut') copy(true); else if (r === 'copy') copy(false); else if (r === 'paste') paste(); else if (r === 'pastev') paste(true);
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
    clip = { cells, r: g.r1, c: g.c1, cut, sheet: S };
    const tsv = cells.map((row, i) => row.map((_, j) => display(g.r1 + i, g.c1 + j).text).join('\t')).join('\n');
    navigator.clipboard?.writeText(tsv).catch(() => {});
    toast(cut ? 'Cut' : 'Copied'); placeSoon();
  }
  async function paste(valuesOnly = false) {
    snapshot();
    if (clip) {
      const dr = cur.r - clip.r, dc = cur.c - clip.c;
      clip.cells.forEach((row, i) => row.forEach((cl, j) => {
        const k = key(cur.r + i, cur.c + j);
        if (!cl) { delete S.cells[k]; return; }
        let v = cl.v;
        if (valuesOnly) { v = valueOf(clip.sheet, clip.r + i, clip.c + j); if (isErr(v)) v = v.code; }
        else if (typeof v === 'string' && v[0] === '=' && !clip.cut) v = shiftFormula(v, dr, dc);
        S.cells[k] = { v, s: { ...(cl.s || {}) } };
      }));
      if (clip.cut) { clip.cells.forEach((row, i) => row.forEach((_, j) => { const rr = clip.r + i, cc = clip.c + j; if (clip.sheet !== S || rr < cur.r || rr >= cur.r + clip.cells.length || cc < cur.c || cc >= cur.c + row.length) delete clip.sheet.cells[key(rr, cc)]; })); clip = null; }
    } else {
      let text = '';
      try { text = await navigator.clipboard.readText(); } catch { return toast('Nothing to paste'); }
      text.replace(/\r/g, '').split('\n').filter((l, i, a) => l || i < a.length - 1).forEach((line, i) => line.split('\t').forEach((v, j) => setCell(cur.r + i, cur.c + j, v, { record: false })));
    }
    refresh(); changed();
  }
  function insertRows(at, n) {
    if (n === 0) return; snapshot();
    const out = {};
    for (const k in S.cells) {
      const [r, c] = k.split(',').map(Number);
      if (n < 0 && r >= at && r < at - n) continue;
      out[key(r >= at ? r + n : r, c)] = S.cells[k];
    }
    S.cells = out;
    wb.sheets.forEach(sh => { for (const k in sh.cells) { const cl = sh.cells[k]; if (typeof cl.v === 'string' && cl.v[0] === '=') cl.v = adjustRefs(cl.v, 'r', at, n, sh === S, S.name); } });
    S.rows = Math.max(MIN_ROWS, S.rows + n);
    if (n < 0) { cur.r = anchor.r = Math.max(0, at - 1 < 0 ? 0 : Math.min(at, S.rows - 1)); }
    renderAll(); changed();
  }
  function insertCols(at, n) {
    if (n === 0) return; snapshot();
    const out = {}; const w = {};
    for (const k in S.cells) {
      const [r, c] = k.split(',').map(Number);
      if (n < 0 && c >= at && c < at - n) continue;
      out[key(r, c >= at ? c + n : c)] = S.cells[k];
    }
    for (const c in S.colW) { const ci = +c; if (n < 0 && ci >= at && ci < at - n) continue; w[ci >= at ? ci + n : ci] = S.colW[c]; }
    S.cells = out; S.colW = w;
    wb.sheets.forEach(sh => { for (const k in sh.cells) { const cl = sh.cells[k]; if (typeof cl.v === 'string' && cl.v[0] === '=') cl.v = adjustRefs(cl.v, 'c', at, n, sh === S, S.name); } });
    S.cols = Math.max(MIN_COLS, S.cols + n);
    renderAll(); changed();
  }
  async function sortSel(dir) {
    let g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) { // sort the whole data region by this column
      const ur = usedRows(S), uc = usedCols(S); if (ur < 2) return;
      const hasHeader = await confirm('Sort', `Sort all rows by column ${colName(cur.c)}. Does row 1 contain headers?`, 'Yes, keep row 1');
      g = { r1: hasHeader ? 1 : 0, r2: ur - 1, c1: 0, c2: uc - 1 };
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
  async function filterCol() {
    const c = cur.c; const ur = usedRows(S);
    const hidden = S._hidden || (S._hidden = new Set());
    const vals = [...new Set(Array.from({ length: Math.max(0, ur - 1) }, (_, i) => display(i + 1, c).text))].slice(0, 60);
    if (hidden.size) { hidden.clear(); table.querySelectorAll('tr').forEach(tr => tr.style.display = ''); toast('Filter cleared'); return; }
    const r = await actionSheet(`Show only rows where ${colName(c)} =`, vals.map(v => ({ label: v || '(blank)', value: '\u0001' + v })));
    if (!r) return;
    const want = r.slice(1);
    for (let i = 1; i < ur; i++) { if (display(i, c).text !== want) { hidden.add(i); table.rows[i + 1].style.display = 'none'; } }
    toast(`Filter on. Tap Filter again to clear.`);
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
  function autoSum() {
    let g = selRange();
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      let r = cur.r - 1; while (r >= 0 && typeof valueOf(S, r, cur.c) === 'number') r--;
      if (r < cur.r - 1) { setCell(cur.r, cur.c, `=SUM(${addr(r + 1, cur.c)}:${addr(cur.r - 1, cur.c)})`); refresh(); changed(); return; }
      let c = cur.c - 1; while (c >= 0 && typeof valueOf(S, cur.r, c) === 'number') c--;
      if (c < cur.c - 1) { setCell(cur.r, cur.c, `=SUM(${addr(cur.r, c + 1)}:${addr(cur.r, cur.c - 1)})`); refresh(); changed(); return; }
      startEdit(cur.r, cur.c, '=SUM('); return;
    }
    setCell(g.r2 + 1, g.c1, `=SUM(${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)})`); select(g.r2 + 1, g.c1); refresh(); changed();
  }
  async function insertFunction() {
    const common = ['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'XLOOKUP', 'SUMIF', 'COUNTIF', 'ROUND', 'CONCAT', 'TODAY', 'IFERROR'];
    const r = await actionSheet('Insert function', [...common, '-', ...FUNCTION_NAMES.filter(f => !common.includes(f))].map(f => (f === '-' ? '-' : { label: f, value: f })));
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
    const firstRowText = cols.some(c => typeof valueOf(S, g.r1, c) === 'string');
    const firstColText = Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => valueOf(S, g.r1 + i, g.c1)).slice(1).some(v => typeof v === 'string');
    const dataStart = firstRowText ? g.r1 + 1 : g.r1;
    const labelCol = firstColText ? g.c1 : null;
    const valueCols = cols.filter(c => c !== labelCol);
    const labels = []; for (let r = dataStart; r <= g.r2; r++) labels.push(labelCol != null ? display(r, labelCol).text : String(r + 1));
    const COLORS = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E'];
    const datasets = valueCols.map((c, i) => ({ label: firstRowText ? display(g.r1, c).text : colName(c), data: labels.map((_, j) => { const v = valueOf(S, dataStart + j, c); return typeof v === 'number' ? v : null; }), backgroundColor: COLORS[i % 8], borderColor: COLORS[i % 8], borderWidth: 2 }));
    if (!datasets.length) return toast('Select numbers to chart');
    const body = h(`<div><label class="field"><span>Chart type</span><select><option value="bar">Column</option><option value="barh">Bar</option><option value="line">Line</option><option value="pie">Pie</option><option value="doughnut">Doughnut</option><option value="area">Area</option></select></label>
      <label class="field"><span>Title</span><input value="${esc(S.name)}"></label><div class="chart-box"><canvas width="600" height="400"></canvas></div></div>`);
    let ch;
    const draw = () => {
      ch?.destroy(); const t = body.querySelector('select').value;
      const pie = t === 'pie' || t === 'doughnut';
      const ds = pie ? [{ ...datasets[0], backgroundColor: labels.map((_, i) => COLORS[i % 8]) }] : datasets.map(d => ({ ...d, fill: t === 'area', backgroundColor: t === 'area' ? d.backgroundColor + '55' : d.backgroundColor, tension: 0.3 }));
      ch = new Chart(body.querySelector('canvas'), { type: t === 'barh' ? 'bar' : t === 'area' ? 'line' : t, data: { labels, datasets: ds }, options: { indexAxis: t === 'barh' ? 'y' : 'x', animation: false, responsive: true, plugins: { title: { display: true, text: body.querySelector('input').value, font: { size: 16 } }, legend: { display: pie || datasets.length > 1 } } } });
    };
    body.querySelector('select').onchange = draw; body.querySelector('input').oninput = draw;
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
    if (typeof cl.v === 'string' && cl.v[0] === '=') o.f = cl.v.slice(1);
    if (isErr(v)) { o.t = 'e'; o.v = 0; o.w = v.code; return o; }
    if (typeof v === 'number') { o.t = 'n'; o.v = v; }
    else if (typeof v === 'boolean') { o.t = 'b'; o.v = v; }
    else { o.t = 's'; o.v = String(v ?? ''); }
    return o;
  }
  const Z = { num2: '#,##0.00', int: '#,##0', inr: '"₹"#,##0.00', usd: '"$"#,##0.00', percent: '0%', date: 'dd/mm/yyyy', time: 'hh:mm', sci: '0.00E+00' };
  function buildXlsx() {
    commitEdit(); cache.clear();
    const book = XLSX.utils.book_new();
    for (const sh of wb.sheets) {
      const ws = {}; let mr = 0, mc = 0;
      for (const k in sh.cells) {
        const [r, c] = k.split(',').map(Number); const cl = sh.cells[k];
        if ((cl.v === '' || cl.v == null) && !Object.keys(cl.s || {}).length) continue;
        const o = cl.v === '' ? { t: 's', v: '' } : cellTypeVal(sh, r, c);
        const s = cl.s || {};
        if (s.fmt && Z[s.fmt]) o.z = s.dec != null && /0\.00/.test(Z[s.fmt]) ? Z[s.fmt].replace('0.00', '0' + (s.dec ? '.' + '0'.repeat(s.dec) : '')) : Z[s.fmt];
        if (cl.v && typeof cl.v === 'object' && 'date' in cl.v) o.z = o.z || Z.date;
        const st = {};
        if (s.b || s.i || s.u || s.color || s.fs) st.font = { bold: !!s.b, italic: !!s.i, underline: !!s.u, sz: s.fs || 11, ...(s.color ? { color: { rgb: s.color.replace('#', '').toUpperCase() } } : {}) };
        if (s.bg) st.fill = { patternType: 'solid', fgColor: { rgb: s.bg.replace('#', '').toUpperCase() } };
        if (s.al || s.wrap) st.alignment = { ...(s.al ? { horizontal: s.al } : {}), ...(s.wrap ? { wrapText: true } : {}) };
        if (o.z) st.numFmt = o.z;
        if (Object.keys(st).length) o.s = st;
        ws[XLSX.utils.encode_cell({ r, c })] = o; mr = Math.max(mr, r); mc = Math.max(mc, c);
      }
      ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: mr, c: mc } });
      ws['!cols'] = Array.from({ length: mc + 1 }, (_, c) => ({ wpx: colW(c) }));
      if (sh.freezeR || sh.freezeC) ws['!freeze'] = { xSplit: sh.freezeC ? 1 : 0, ySplit: sh.freezeR ? 1 : 0 };
      XLSX.utils.book_append_sheet(book, ws, sh.name.slice(0, 31));
    }
    book.Props = { Title: baseName(ctx.name), Author: 'OfficeMate' };
    const out = XLSX.write(book, { type: 'array', bookType: 'xlsx', compression: true });
    return new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  function toCSV() {
    const ur = usedRows(S), uc = usedCols(S); const lines = [];
    for (let r = 0; r < ur; r++) { const row = []; for (let c = 0; c < uc; c++) { const t = display(r, c).text; row.push(/[",\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t); } lines.push(row.join(',')); }
    return lines.join('\r\n');
  }
  async function exportPdf() {
    const ur = usedRows(S), uc = usedCols(S); if (!ur) return toast('Sheet is empty');
    let html = '<table style="border-collapse:collapse;font-size:10pt;font-family:Calibri,Arial">';
    for (let r = 0; r < ur; r++) {
      html += '<tr>';
      for (let c = 0; c < uc; c++) { const td = document.createElement('td'); paintCell(td, r, c); td.style.border = '1px solid #ccc'; td.style.padding = '3px 6px'; td.style.minWidth = Math.min(colW(c), 260) * 0.8 + 'px'; if (td.classList.contains('num')) td.style.textAlign = td.style.textAlign || 'right'; html += td.outerHTML; }
      html += '</tr>';
    }
    html += '</table>';
    const totalW = Array.from({ length: uc }, (_, c) => colW(c)).reduce((a, b) => a + b, 0);
    const land = totalW > 700;
    const blob = await withLoading('Creating PDF…', () => elementToPdf(`<h3 style="font-family:Calibri,Arial;margin:0 0 8px">${esc(baseName(ctx.name))} – ${esc(S.name)}</h3>` + html, { width: land ? 1123 : 794, height: land ? 794 : 1123, margin: 48 }));
    await shell.exportFile(blob, baseName(ctx.name) + '.pdf');
  }

  function changed(mark = true) { if (mark) shell.markDirty(); }

  renderAll();
  if (opts.file && extOf(opts.file.name) === 'xlsx') { shell.setDirty(false); if (!opts.id) ctx.persist(opts.file, 'xlsx'); }
  else shell.setDirty(true);

  return {
    save: () => { commitEdit(); return shell.save(); }, isDirty: shell.isDirty,
    onBack: () => { if (editing) { cancelEdit(); return true; } if (rangeMode) { toggleRange(); return true; } return false; },
    destroy() { shell.destroy(); document.removeEventListener('keydown', onKey); document.removeEventListener('pointerdown', onDocDown, true); boxRO.disconnect(); },
  };
}
