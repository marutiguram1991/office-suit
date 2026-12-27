// Reads the parts of an .xlsx file that SheetJS skips: full cell styles, frozen panes, tab colours,
// dropdowns and named ranges. The save (xlsx-patch.js) uses the same helpers.
import { colIndex, addr } from './formula.js';

export const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const kids = (el, tag) => (el ? Array.from(el.children).filter(e => e.localName === tag) : []);
export const kid = (el, tag) => (el ? Array.from(el.children).find(e => e.localName === tag) || null : null);
export const deep = (el, tag) => Array.from(el.getElementsByTagNameNS('*', tag));
export const isOn = (v) => v === '1' || v === 'true';
export function parseXml(x) {
  const d = new DOMParser().parseFromString(x, 'application/xml');
  if (d.getElementsByTagName('parsererror').length) throw new Error('Damaged XML part');
  return d;
}
/** "a/b/c.xml" + "../d.xml" → "a/d.xml" */
export function resolvePath(from, target) {
  if (target[0] === '/') return target.slice(1);
  const out = from.split('/').slice(0, -1);
  for (const p of target.split('/')) { if (p === '..') out.pop(); else if (p !== '.') out.push(p); }
  return out.join('/');
}
export const relsPath = (p) => p.replace(/([^/]*)$/, '_rels/$1.rels');

/** "A1", "A1:B4", "A:B", "2:5" → { r1, c1, r2, c2, cols?, rows? } */
export function parseArea(ref) {
  const [a, b = a] = ref.replace(/\$/g, '').split(':');
  const x = /^([A-Za-z]*)(\d*)$/.exec(a), y = /^([A-Za-z]*)(\d*)$/.exec(b); if (!x || !y) return null;
  return { r1: x[2] ? x[2] - 1 : 0, c1: x[1] ? colIndex(x[1]) : 0, r2: y[2] ? y[2] - 1 : 1048575, c2: y[1] ? colIndex(y[1]) : 16383, ...(x[2] ? {} : { cols: true }), ...(x[1] ? {} : { rows: true }) };
}
export const areaStr = (g) => addr(g.r1, g.c1) + (g.r1 !== g.r2 || g.c1 !== g.c2 ? ':' + addr(g.r2, g.c2) : '');

/* ---------- colours ---------- */
const hex = (n) => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0').toUpperCase();
/** Excel's tint: moves the HLS lightness towards white (>0) or black (<0). */
function tint(rgb, t) {
  if (!t) return rgb;
  const [r, g, b] = [0, 2, 4].map(i => parseInt(rgb.substr(i, 2), 16) / 255), mx = Math.max(r, g, b), mn = Math.min(r, g, b);
  let l = (mx + mn) / 2, hue = 0, s = 0;
  if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); hue = (mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4) / 6; }
  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const ch = (x) => { x = (x + 1) % 1; return x < 1 / 6 ? p + (q - p) * 6 * x : x < 0.5 ? q : x < 2 / 3 ? p + (q - p) * (2 / 3 - x) * 6 : p; };
  return hex(ch(hue + 1 / 3) * 255) + hex(ch(hue) * 255) + hex(ch(hue - 1 / 3) * 255);
}
const INDEXED = '000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF800000008000000080808000800080008080C0C0C08080809999FF993366FFFFCCCCFFFF660066FF80800066CCCCCCFF000080FF00FFFFFF0000FFFF8000808000000080800000FF00CCFFCCFFFFCCFFCCFFFF9999CCFFFF99CCCC99FFFFCC993366FF33CCCC99CC00FFCC00FF9900FF6600666699969696003366339966003300333300993300993366333399333333'.match(/.{6}/g);
/** Theme colours in the order cell styles use them (light 1 first). */
export function themeColors(doc) {
  const s = doc && deep(doc, 'clrScheme')[0]; if (!s) return [];
  const get = (t) => { const c = kid(s, t)?.firstElementChild; return (c?.getAttribute('lastClr') || c?.getAttribute('val') || '000000').slice(-6).toUpperCase(); };
  return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(get);
}

/** → { styles: {name:{A1:style}}, xf: {name:{A1:index}}, extra: {name:{…}}, names: {NAME: ref} } */
export async function readXlsx(buf) {
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(buf);
  const xml = async (n) => { const f = zip.file(n); return f ? parseXml(await f.async('string')) : null; };
  const [sd, wbd, rels] = await Promise.all([xml('xl/styles.xml'), xml('xl/workbook.xml'), xml('xl/_rels/workbook.xml.rels')]);
  const target = {}; let themePath = null;
  for (const r of rels ? Array.from(rels.documentElement.children) : []) { const p = resolvePath('xl/workbook.xml', r.getAttribute('Target') || ''); target[r.getAttribute('Id')] = p; if (/\/theme$/.test(r.getAttribute('Type'))) themePath = p; }
  const theme = themeColors(themePath && await xml(themePath));
  const rgbOf = (el) => {
    if (!el) return undefined;
    const t = +el.getAttribute('tint') || 0; let v = el.getAttribute('rgb');
    if (!v && el.hasAttribute('theme')) v = theme[+el.getAttribute('theme')];
    if (!v && el.hasAttribute('indexed')) v = INDEXED[+el.getAttribute('indexed')];
    return v ? { rgb: 'FF' + tint(v.slice(-6), t) } : undefined;
  };
  const top = (tag) => sd && kid(sd.documentElement, tag);
  const fonts = kids(top('fonts'), 'font').map(f => {
    const o = {}, flag = (t) => { const e = kid(f, t); return e && e.getAttribute('val') !== '0' && e.getAttribute('val') !== 'false'; };
    if (flag('b')) o.bold = true; if (flag('i')) o.italic = true; if (flag('strike')) o.strike = true;
    const u = kid(f, 'u'); if (u && u.getAttribute('val') !== 'none') o.underline = true;
    const sz = kid(f, 'sz'); if (sz) o.sz = +sz.getAttribute('val');
    const nm = kid(f, 'name'); if (nm) o.name = nm.getAttribute('val');
    const c = rgbOf(kid(f, 'color')); if (c) o.color = c;
    return o;
  });
  const fills = kids(top('fills'), 'fill').map(f => { const pf = kid(f, 'patternFill'); return pf && { patternType: pf.getAttribute('patternType') || 'none', fgColor: rgbOf(kid(pf, 'fgColor')) }; });
  const borders = kids(top('borders'), 'border').map(b => {
    const o = {}; for (const side of ['left', 'right', 'top', 'bottom']) { const e = kid(b, side), st = e?.getAttribute('style'); if (st) o[side] = { style: st, color: rgbOf(kid(e, 'color')) }; }
    return o;
  });
  const xfs = kids(top('cellXfs'), 'xf').map(x => {
    const o = {}, fo = fonts[+x.getAttribute('fontId') || 0], fi = fills[+x.getAttribute('fillId') || 0], bo = borders[+x.getAttribute('borderId') || 0], al = kid(x, 'alignment');
    if (fo && Object.keys(fo).length) o.font = fo;
    if (fi?.patternType === 'solid') o.fill = fi;
    if (bo && Object.keys(bo).length) o.border = bo;
    if (al) o.alignment = { horizontal: al.getAttribute('horizontal') || undefined, vertical: al.getAttribute('vertical') || undefined, wrapText: isOn(al.getAttribute('wrapText')), textRotation: al.getAttribute('textRotation') || undefined, indent: al.getAttribute('indent') || undefined };
    return o;
  });

  const out = { styles: {}, xf: {}, extra: {}, names: {} };
  for (const n of deep(wbd, 'definedName')) if (!n.hasAttribute('localSheetId') && !/^_xlnm\./.test(n.getAttribute('name'))) out.names[n.getAttribute('name').toUpperCase()] = n.textContent;
  for (const sh of deep(wbd, 'sheet')) {
    const name = sh.getAttribute('name'), f = zip.file(target[sh.getAttributeNS(REL, 'id')] || '');
    if (!f) continue;
    const x = await f.async('string'), styles = out.styles[name] = {}, xf = out.xf[name] = {};
    for (const m of x.matchAll(/<(?:\w+:)?c\s([^>]*)>/g)) {
      const r = /\br="([A-Z]+\d+)"/.exec(m[1]), s = /\bs="(\d+)"/.exec(m[1]); if (!r || !s) continue;
      xf[r[1]] = +s[1]; const st = xfs[+s[1]]; if (st && Object.keys(st).length) styles[r[1]] = st;
    }
    out.extra[name] = sheetExtra(x, rgbOf);
  }
  return out;
}

// Only the small parts around the cell data are parsed: a big sheet stays fast.
function sheetExtra(x, rgbOf) {
  const part = (tag) => { const m = new RegExp(`<((?:\\w+:)?${tag})\\b[^>]*?(?:/>|>[\\s\\S]*?</\\1>)`).exec(x); if (!m) return null; const root = /<(?:\w+:)?worksheet\b[^>]*>/.exec(x)[0]; try { return parseXml(root.replace(/\/?>$/, '>') + m[0] + `</${/<([\w:]+)/.exec(root)[1]}>`).documentElement.firstElementChild; } catch { return null; } };
  const o = { dv: [] };
  const pane = part('pane'); // rows / columns kept on screen; a phone shows only so many
  if (pane && /^frozen/.test(pane.getAttribute('state') || '')) { o.freezeR = Math.min(+pane.getAttribute('ySplit') || 0, 20) || false; o.freezeC = Math.min(+pane.getAttribute('xSplit') || 0, 5) || false; }
  const tab = rgbOf(kid(part('sheetPr'), 'tabColor')); if (tab) o.tabColor = '#' + tab.rgb.slice(-6);
  for (const d of kids(part('dataValidations'), 'dataValidation')) o.dv.push(...dvRules(d));
  return o;
}

/** One <dataValidation> → the app's rules (one per range); [] for a kind the app has no form for. */
export function dvRules(d) {
  const type = d.getAttribute('type'), op = d.getAttribute('operator') || 'between', f1 = kid(d, 'formula1')?.textContent?.trim() ?? '', f2 = kid(d, 'formula2')?.textContent?.trim() ?? '';
  let rule;
  if (type === 'list') { if (!f1) return []; rule = { type: 'list', list: f1[0] === '"' ? f1.slice(1, -1).replace(/""/g, '"') : '=' + f1 }; }
  else if (['whole', 'decimal', 'textLength'].includes(type) && f1 !== '' && !isNaN(+f1)) {
    const lim = { between: [+f1, +f2], greaterThanOrEqual: [+f1, ''], lessThanOrEqual: ['', +f1], equal: [+f1, +f1] }[op]; if (!lim || lim.some(v => Number.isNaN(v))) return [];
    rule = { type: type === 'textLength' ? 'length' : type, min: lim[0], max: lim[1] };
  } else return [];
  // a warning, or no message at all: Excel accepts other values too
  if (!isOn(d.getAttribute('showErrorMessage')) || (d.getAttribute('errorStyle') || 'stop') !== 'stop') { if (type !== 'list') return []; rule.soft = true; }
  const msg = d.getAttribute('error') || '';
  return (d.getAttribute('sqref') || '').split(/\s+/).map(parseArea).filter(Boolean).map(({ r1, c1, r2, c2 }) => ({ g: { r1, c1, r2, c2 }, ...rule, msg }));
}
