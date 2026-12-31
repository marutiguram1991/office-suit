// Spreadsheet formula engine: tokenizer → parser (AST) → evaluator, with ~70 Excel functions.
export const ERR = { DIV0: '#DIV/0!', NAME: '#NAME?', REF: '#REF!', VALUE: '#VALUE!', NA: '#N/A', CIRC: '#CIRC!', NUM: '#NUM!', SPILL: '#SPILL!', CALC: '#CALC!' };
import { numberToWords } from '../core/words.js';
export class FErr { constructor(code) { this.code = code; } toString() { return this.code; } }
const isErr = (v) => v instanceof FErr;

export function colName(i) { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
export function colIndex(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
export const addr = (r, c) => colName(c) + (r + 1);
export function parseAddr(a) { const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(a); return m ? { r: +m[2] - 1, c: colIndex(m[1]) } : null; }

/* ---------- Tokenizer ---------- */
function tokenize(src) {
  const t = []; let i = 0, brace = 0;
  const refRe = /^(?:(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{M}\p{N}_.]*))!)?(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?(?![\p{L}\p{N}_])/u;
  const colRangeRe = /^(?:(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{M}\p{N}_.]*))!)?\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![\p{L}\p{N}_(])/u;
  const sheetOf = (m) => (m[1] ? m[1].replace(/''/g, "'") : m[2]);
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') { let j = i + 1, s = ''; while (j < src.length) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j++]; } t.push({ k: 'str', v: s }); i = j + 1; continue; }
    const rest = src.slice(i);
    let m = /^\d+(\.\d+)?([eE][+-]?\d+)?|^\.\d+/.exec(rest);
    if (m) { t.push({ k: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
    m = colRangeRe.exec(rest);
    if (m) { t.push({ k: 'range', sheet: sheetOf(m), a: { r: 0, c: colIndex(m[3]) }, b: { r: 1048575, c: colIndex(m[4]) }, whole: true }); i += m[0].length; continue; }
    m = refRe.exec(rest);
    if (m && !/^[A-Za-z_][\w.]*\(/.test(rest.slice(0, m[0].length + 1).replace(/!.*/, '')) && !/^[\w.]*\(/.test(rest.slice(m[0].length))) {
      const sheet = sheetOf(m); const a = parseAddr(m[3]);
      i += m[0].length;
      if (m[4]) t.push({ k: 'range', sheet, a, b: parseAddr(m[4]) }); else if (src[i] === '#') { t.push({ k: 'spill', sheet, a }); i++; } else t.push({ k: 'ref', sheet, a });
      continue;
    }
    m = /^[\p{L}_][\p{L}\p{M}\p{N}_.]*/u.exec(rest);
    if (m) {
      const w = m[0].toUpperCase(); i += m[0].length;
      if (src[i] === '(') t.push({ k: 'fn', v: w });
      else if (w === 'TRUE' || w === 'FALSE') t.push({ k: 'bool', v: w === 'TRUE' });
      else t.push({ k: 'name', v: w });
      continue;
    }
    m = /^(<=|>=|<>|[-+*/^&=<>%(),:;{}])/.exec(rest);
    if (m) { if (m[0] === '{') brace++; if (m[0] === '}') brace--; t.push({ k: 'op', v: m[0] === ';' && !brace ? ',' : m[0] }); i += m[0].length; continue; }
    throw new FErr(ERR.NAME);
  }
  return t;
}

/* ---------- Parser ---------- */
export function parse(src) {
  const t = tokenize(src); let p = 0;
  const peek = () => t[p]; const next = () => t[p++];
  const isOp = (v) => t[p] && t[p].k === 'op' && t[p].v === v;
  const expect = (v) => { if (!isOp(v)) throw new FErr(ERR.VALUE); p++; };
  function cmp() { let l = cat(); while (t[p] && t[p].k === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(t[p].v)) { const o = next().v; l = { k: 'bin', o, l, r: cat() }; } return l; }
  function cat() { let l = add(); while (isOp('&')) { next(); l = { k: 'bin', o: '&', l, r: add() }; } return l; }
  function add() { let l = mul(); while (isOp('+') || isOp('-')) { const o = next().v; l = { k: 'bin', o, l, r: mul() }; } return l; }
  function mul() { let l = pow(); while (isOp('*') || isOp('/')) { const o = next().v; l = { k: 'bin', o, l, r: pow() }; } return l; }
  function pow() { let l = un(); while (isOp('^')) { next(); l = { k: 'bin', o: '^', l, r: un() }; } return l; }
  function un() { if (isOp('-')) { next(); return { k: 'neg', e: un() }; } if (isOp('+')) { next(); return un(); } return post(); }
  function post() { let e = prim(); while (isOp('%')) { next(); e = { k: 'bin', o: '/', l: e, r: { k: 'num', v: 100 } }; } return e; }
  function prim() {
    const tk = next(); if (!tk) throw new FErr(ERR.VALUE);
    if (tk.k === 'num' || tk.k === 'str' || tk.k === 'bool') return tk;
    if (tk.k === 'ref' || tk.k === 'range' || tk.k === 'spill') return tk;
    if (tk.k === 'name') return tk;
    if (tk.k === 'fn') {
      expect('('); const args = [];
      if (!isOp(')')) { do { if (isOp(',') || isOp(')')) args.push({ k: 'empty' }); else args.push(cmp()); } while (isOp(',') && next()); }
      expect(')'); return { k: 'call', f: tk.v, args };
    }
    if (tk.k === 'op' && tk.v === '(') { const e = cmp(); expect(')'); return e; }
    if (tk.k === 'op' && tk.v === '{') { const rows = [[]]; while (!isOp('}')) { rows[rows.length - 1].push(cmp()); if (isOp(',')) next(); else if (isOp(';')) { next(); rows.push([]); } else if (!isOp('}')) throw new FErr(ERR.VALUE); } next(); return { k: 'array', rows }; }
    throw new FErr(ERR.VALUE);
  }
  const ast = cmp();
  if (p < t.length) throw new FErr(ERR.VALUE);
  return ast;
}

/* ---------- Values ---------- */
class Range { constructor(rows) { this.rows = rows; } flat() { return this.rows.flat(); } }
const num = (v) => {
  if (isErr(v)) throw v;
  if (v instanceof Range) v = v.rows[0]?.[0];
  if (v === '' || v == null) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'number') return v;
  const n = Number(String(v).replace(/,/g, '')); if (isNaN(n)) throw new FErr(ERR.VALUE); return n;
};
const str = (v) => { if (isErr(v)) throw v; if (v instanceof Range) v = v.rows[0]?.[0]; if (v == null) return ''; if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; if (typeof v === 'number') return fmtNum(v); return String(v); };
const bool = (v) => { if (isErr(v)) throw v; if (v instanceof Range) v = v.rows[0]?.[0]; if (typeof v === 'string') { if (v.toUpperCase() === 'TRUE') return true; if (v.toUpperCase() === 'FALSE') return false; return v !== ''; } return !!v; };
function fmtNum(n) { return String(Math.round(n * 1e10) / 1e10); }
const scalar = (v) => (v instanceof Range ? v.rows[0]?.[0] ?? '' : v);
function flatNums(args, countText = false) {
  const out = [];
  for (const a of args) {
    if (a instanceof Range) { for (const v of a.flat()) { if (isErr(v)) throw v; if (typeof v === 'number') out.push(v); else if (countText && typeof v === 'boolean') out.push(+v); } }
    else { out.push(num(a)); }
  }
  return out;
}
function flatAll(args) { const out = []; for (const a of args) { if (a instanceof Range) out.push(...a.flat()); else out.push(a); } return out; }

// Excel serial dates
const EPOCH = Date.UTC(1899, 11, 30);
export const toSerial = (d) => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - EPOCH) / 86400000 + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400;
export const fromSerial = (s) => { const ms = EPOCH + Math.round(s * 86400000); const d = new Date(ms); return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes()); };

function criteria(c) {
  if (typeof c === 'number') return v => v === c || num2(v) === c;
  const s = String(c); const m = /^(<=|>=|<>|<|>|=)?(.*)$/.exec(s); const op = m[1] || '='; const rhs = m[2];
  const rn = rhs !== '' && !isNaN(Number(rhs)) ? Number(rhs) : null;
  const wild = /[*?]/.test(rhs) ? new RegExp('^' + rhs.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i') : null;
  return (v) => {
    const vn = typeof v === 'number' ? v : null;
    if (rn != null && vn != null) { switch (op) { case '=': return vn === rn; case '<>': return vn !== rn; case '<': return vn < rn; case '>': return vn > rn; case '<=': return vn <= rn; case '>=': return vn >= rn; } }
    const vs = String(v ?? '').toLowerCase(), rs = rhs.toLowerCase();
    if (op === '=') return wild ? wild.test(String(v ?? '')) : vs === rs;
    if (op === '<>') return wild ? !wild.test(String(v ?? '')) : vs !== rs;
    if (rn != null) return false;
    switch (op) { case '<': return vs < rs; case '>': return vs > rs; case '<=': return vs <= rs; case '>=': return vs >= rs; }
    return false;
  };
}
const num2 = (v) => { const n = Number(v); return isNaN(n) ? null : n; };
const round = (n, d) => { const f = Math.pow(10, d); return Math.round((n + Number.EPSILON * Math.sign(n)) * f) / f; };

const F = {
  SUM: (a) => flatNums(a).reduce((x, y) => x + y, 0),
  AVERAGE: (a) => { const n = flatNums(a); if (!n.length) throw new FErr(ERR.DIV0); return n.reduce((x, y) => x + y, 0) / n.length; },
  MIN: (a) => { const n = flatNums(a); return n.length ? Math.min(...n) : 0; },
  MAX: (a) => { const n = flatNums(a); return n.length ? Math.max(...n) : 0; },
  COUNT: (a) => flatAll(a).filter(v => typeof v === 'number').length,
  COUNTA: (a) => flatAll(a).filter(v => v !== '' && v != null).length,
  COUNTBLANK: (a) => flatAll(a).filter(v => v === '' || v == null).length,
  PRODUCT: (a) => flatNums(a).reduce((x, y) => x * y, 1),
  MEDIAN: (a) => { const n = flatNums(a).sort((x, y) => x - y); if (!n.length) throw new FErr(ERR.NUM); const m = n.length >> 1; return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2; },
  MODE: (a) => { const n = flatNums(a); const c = {}; let best = null, bc = 1; n.forEach(x => { c[x] = (c[x] || 0) + 1; if (c[x] > bc) { bc = c[x]; best = x; } }); if (best == null) throw new FErr(ERR.NA); return best; },
  STDEV: (a) => { const n = flatNums(a); if (n.length < 2) throw new FErr(ERR.DIV0); const m = n.reduce((x, y) => x + y, 0) / n.length; return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - 1)); },
  VAR: (a) => F.STDEV(a) ** 2,
  LARGE: ([r, k]) => { const n = flatNums([r]).sort((x, y) => y - x); const i = num(k) - 1; if (i < 0 || i >= n.length) throw new FErr(ERR.NUM); return n[i]; },
  SMALL: ([r, k]) => { const n = flatNums([r]).sort((x, y) => x - y); const i = num(k) - 1; if (i < 0 || i >= n.length) throw new FErr(ERR.NUM); return n[i]; },
  RANK: ([v, r, o]) => { const x = num(v); const n = flatNums([r]); const asc = o && num(o) !== 0; return n.filter(y => (asc ? y < x : y > x)).length + 1; },
  ABS: ([a]) => Math.abs(num(a)),
  ROUND: ([a, d]) => round(num(a), d ? num(d) : 0),
  ROUNDUP: ([a, d]) => { const f = 10 ** (d ? num(d) : 0); const x = num(a); return Math.sign(x) * Math.ceil(Math.abs(x) * f - 1e-9) / f; },
  ROUNDDOWN: ([a, d]) => { const f = 10 ** (d ? num(d) : 0); const x = num(a); return Math.sign(x) * Math.floor(Math.abs(x) * f + 1e-9) / f; },
  INT: ([a]) => Math.floor(num(a)),
  TRUNC: ([a]) => Math.trunc(num(a)),
  CEILING: ([a, s]) => { const st = s ? num(s) : 1; return Math.ceil(num(a) / st) * st; },
  FLOOR: ([a, s]) => { const st = s ? num(s) : 1; return Math.floor(num(a) / st) * st; },
  MOD: ([a, b]) => { const d = num(b); if (!d) throw new FErr(ERR.DIV0); const x = num(a); return x - d * Math.floor(x / d); },
  POWER: ([a, b]) => num(a) ** num(b),
  SQRT: ([a]) => { const x = num(a); if (x < 0) throw new FErr(ERR.NUM); return Math.sqrt(x); },
  EXP: ([a]) => Math.exp(num(a)), LN: ([a]) => Math.log(num(a)), LOG10: ([a]) => Math.log10(num(a)),
  LOG: ([a, b]) => Math.log(num(a)) / Math.log(b ? num(b) : 10),
  PI: () => Math.PI, RAND: () => Math.random(), RANDBETWEEN: ([a, b]) => Math.floor(Math.random() * (num(b) - num(a) + 1)) + num(a),
  SIGN: ([a]) => Math.sign(num(a)),
  SUMPRODUCT: (a) => { const rs = a.map(r => (r instanceof Range ? r.flat() : [r])); const len = rs[0].length; let s = 0; for (let i = 0; i < len; i++) s += rs.reduce((p, r) => p * (typeof r[i] === 'number' ? r[i] : 0), 1); return s; },
  IF: ([c, a, b]) => (bool(c) ? (a === undefined ? true : scalar(a)) : (b === undefined ? false : scalar(b))),
  IFS: (a) => { for (let i = 0; i < a.length; i += 2) if (bool(a[i])) return scalar(a[i + 1]); throw new FErr(ERR.NA); },
  AND: (a) => flatAll(a).every(v => bool(v)), OR: (a) => flatAll(a).some(v => bool(v)), NOT: ([a]) => !bool(a), XOR: (a) => flatAll(a).filter(v => bool(v)).length % 2 === 1,
  IFERROR: null, IFNA: null, ISERROR: null, ISBLANK: ([a]) => { const v = scalar(a); return v === '' || v == null; },
  ISNUMBER: ([a]) => typeof scalar(a) === 'number', ISTEXT: ([a]) => typeof scalar(a) === 'string' && scalar(a) !== '',
  CHOOSE: ([i, ...rest]) => { const k = num(i); if (k < 1 || k > rest.length) throw new FErr(ERR.VALUE); return scalar(rest[k - 1]); },
  SUMIF: ([r, c, s]) => { const rv = r.flat(), sv = (s || r).flat(), t = criteria(scalar(c)); let sum = 0; rv.forEach((v, i) => { if (t(v) && typeof sv[i] === 'number') sum += sv[i]; }); return sum; },
  SUMIFS: ([s, ...p]) => { const sv = s.flat(); let sum = 0; sv.forEach((v, i) => { for (let k = 0; k < p.length; k += 2) if (!criteria(scalar(p[k + 1]))(p[k].flat()[i])) return; if (typeof v === 'number') sum += v; }); return sum; },
  COUNTIF: ([r, c]) => { const t = criteria(scalar(c)); return r.flat().filter(v => t(v)).length; },
  COUNTIFS: (p) => { const len = p[0].flat().length; let n = 0; for (let i = 0; i < len; i++) { let ok = true; for (let k = 0; k < p.length; k += 2) if (!criteria(scalar(p[k + 1]))(p[k].flat()[i])) { ok = false; break; } if (ok) n++; } return n; },
  AVERAGEIF: ([r, c, s]) => { const rv = r.flat(), sv = (s || r).flat(), t = criteria(scalar(c)); const n = []; rv.forEach((v, i) => { if (t(v) && typeof sv[i] === 'number') n.push(sv[i]); }); if (!n.length) throw new FErr(ERR.DIV0); return n.reduce((x, y) => x + y, 0) / n.length; },
  VLOOKUP: ([v, r, ci, approx]) => {
    const key = scalar(v), col = num(ci) - 1, exact = approx !== undefined && !bool(approx);
    const rows = r.rows; if (col < 0 || col >= (rows[0]?.length || 0)) throw new FErr(ERR.REF);
    if (exact) { const k = String(key).toLowerCase(); const row = rows.find(rw => (typeof key === 'number' ? rw[0] === key : String(rw[0]).toLowerCase() === k)); if (!row) throw new FErr(ERR.NA); return row[col]; }
    let found = null; for (const rw of rows) { if (rw[0] === '' || rw[0] == null) continue; if (typeof key === 'number' ? rw[0] <= key : String(rw[0]) <= String(key)) found = rw; else break; }
    if (!found) throw new FErr(ERR.NA); return found[col];
  },
  HLOOKUP: ([v, r, ri, approx]) => { const t = new Range(r.rows[0].map((_, c) => r.rows.map(row => row[c]))); return F.VLOOKUP([v, t, ri, approx ?? false]); },
  INDEX: ([r, ri, ci]) => { const R = num(ri) - 1, C = ci === undefined ? 0 : num(ci) - 1; const rows = r.rows; if (rows.length === 1 && ci === undefined) return rows[0][R]; if (!rows[R] || rows[R][C] === undefined) throw new FErr(ERR.REF); return rows[R][C]; },
  MATCH: ([v, r, t]) => { const key = scalar(v), arr = r.flat(), type = t === undefined ? 1 : num(t); if (type === 0) { const i = arr.findIndex(x => (typeof key === 'string' ? String(x).toLowerCase() === key.toLowerCase() : x === key)); if (i < 0) throw new FErr(ERR.NA); return i + 1; } let idx = -1; arr.forEach((x, i) => { if (type > 0 ? x <= key : x >= key) idx = i; }); if (idx < 0) throw new FErr(ERR.NA); return idx + 1; },
  XLOOKUP: ([v, look, ret, nf]) => { const key = scalar(v); const a = look.flat(); const i = a.findIndex(x => (typeof key === 'string' ? String(x).toLowerCase() === key.toLowerCase() : x === key)); if (i < 0) { if (nf !== undefined) return scalar(nf); throw new FErr(ERR.NA); } return ret.flat()[i]; },
  LEN: ([a]) => str(a).length, UPPER: ([a]) => str(a).toUpperCase(), LOWER: ([a]) => str(a).toLowerCase(), TRIM: ([a]) => str(a).trim().replace(/\s+/g, ' '),
  INWORDS: ([n, st]) => { const v = num(n); if (!Number.isFinite(v)) throw new FErr(ERR.VALUE); const k = st === undefined ? 0 : num(st); return numberToWords(v, { style: k === 1 ? 'plain' : 'inr', system: k === 2 ? 'intl' : 'indian' }); },
  PROPER: ([a]) => str(a).toLowerCase().replace(/\b\w/g, c => c.toUpperCase()),
  LEFT: ([a, n]) => str(a).slice(0, n === undefined ? 1 : num(n)), RIGHT: ([a, n]) => { const s = str(a), k = n === undefined ? 1 : num(n); return k ? s.slice(-k) : ''; },
  MID: ([a, s, n]) => str(a).substr(num(s) - 1, num(n)),
  SPARKLINE: () => '', // drawn in the cell by the sheet (a small line, column or win/loss chart)
  CONCAT: (a) => flatAll(a).map(str).join(''), CONCATENATE: (a) => a.map(str).join(''),
  TEXTJOIN: ([d, ig, ...r]) => flatAll(r).filter(v => !(bool(ig) && (v === '' || v == null))).map(str).join(str(d)),
  FIND: ([f, s, st]) => { const i = str(s).indexOf(str(f), st ? num(st) - 1 : 0); if (i < 0) throw new FErr(ERR.VALUE); return i + 1; },
  SEARCH: ([f, s, st]) => { const i = str(s).toLowerCase().indexOf(str(f).toLowerCase(), st ? num(st) - 1 : 0); if (i < 0) throw new FErr(ERR.VALUE); return i + 1; },
  SUBSTITUTE: ([s, o, n]) => str(s).split(str(o)).join(str(n)), REPLACE: ([s, st, n, nw]) => { const x = str(s); return x.slice(0, num(st) - 1) + str(nw) + x.slice(num(st) - 1 + num(n)); },
  REPT: ([s, n]) => str(s).repeat(Math.max(0, num(n))), EXACT: ([a, b]) => str(a) === str(b),
  VALUE: ([a]) => num(String(str(a)).replace(/[₹$€£,%\s]/g, '')), TEXT: ([v, f]) => formatValue(num(v), textFmt(str(f))),
  TODAY: () => Math.floor(toSerial(new Date())), NOW: () => toSerial(new Date()),
  DATE: ([y, m, d]) => toSerial(new Date(num(y), num(m) - 1, num(d))),
  YEAR: ([a]) => fromSerial(num(a)).getFullYear(), MONTH: ([a]) => fromSerial(num(a)).getMonth() + 1, DAY: ([a]) => fromSerial(num(a)).getDate(),
  WEEKDAY: ([a]) => fromSerial(num(a)).getDay() + 1, DAYS: ([e, s]) => Math.floor(num(e)) - Math.floor(num(s)),
  EDATE: ([s, m]) => { const d = fromSerial(num(s)); d.setMonth(d.getMonth() + num(m)); return Math.floor(toSerial(d)); },
  NETWORKDAYS: ([s, e]) => { let a = Math.floor(num(s)), b = Math.floor(num(e)), n = 0; for (let x = a; x <= b; x++) { const wd = fromSerial(x).getDay(); if (wd && wd !== 6) n++; } return n; },
  PMT: ([r, n, pv, fv, t]) => { const rate = num(r), np = num(n), p = num(pv), f = fv ? num(fv) : 0, ty = t ? num(t) : 0; if (!rate) return -(p + f) / np; const x = (1 + rate) ** np; return -(rate * (p * x + f)) / ((1 + rate * ty) * (x - 1)); },
  FV: ([r, n, pmt, pv]) => { const rate = num(r), np = num(n), pm = num(pmt), p = pv ? num(pv) : 0; if (!rate) return -(p + pm * np); const x = (1 + rate) ** np; return -(p * x + pm * (x - 1) / rate); },
  NA: () => { throw new FErr(ERR.NA); },
};
F.AVG = F.AVERAGE;

/* ---------- arrays (dynamic array functions) ---------- */
const rowsOf = (v) => (v instanceof Range ? v.rows : [[v]]);
const arr = (rows) => (rows.length === 1 && rows[0].length === 1 ? rows[0][0] : new Range(rows));
const truthy = (v) => { if (isErr(v)) throw v; if (typeof v === 'string') return v !== '' && v.toUpperCase() !== 'FALSE'; return !!v; };
const cmpVals = (a, b) => {
  const ea = a === '' || a == null, eb = b === '' || b == null; if (ea || eb) return ea - eb;
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'number') return -1; if (typeof b === 'number') return 1;
  return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' });
};
const keyOf = (row) => row.map(v => (typeof v === 'string' ? 's:' + v.toLowerCase() : typeof v + ':' + v)).join('\u0001');
const transpose = (rows) => (rows[0] || []).map((_, c) => rows.map(r => r[c]));
const ifsCollect = (target, p) => { const tv = target.flat(); const out = []; tv.forEach((v, i) => { for (let k = 0; k < p.length; k += 2) if (!criteria(scalar(p[k + 1]))(p[k].flat()[i])) return; if (typeof v === 'number') out.push(v); }); return out; };
const ymd = (x) => fromSerial(Math.floor(num(x)));
function irr(flows, guess = 0.1) {
  let r = guess;
  for (let i = 0; i < 100; i++) { let f = 0, d = 0; flows.forEach((c, t) => { f += c / (1 + r) ** t; d -= t * c / (1 + r) ** (t + 1); }); if (!d) break; const nr = r - f / d; if (Math.abs(nr - r) < 1e-10) return nr; r = nr; }
  if (!isFinite(r)) throw new FErr(ERR.NUM); return r;
}
const SUBT = { 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 7: 'STDEV', 8: 'STDEVP', 9: 'SUM', 10: 'VAR', 11: 'VARP' };
Object.assign(F, {
  FILTER: ([a, inc, empty]) => {
    const rows = rowsOf(a), m = rowsOf(inc);
    let out;
    if (m.length === rows.length && m[0].length === 1) out = rows.filter((_, i) => truthy(m[i][0]));
    else if (m.length === 1 && m[0].length === (rows[0] || []).length) { const keep = m[0].map(truthy); out = rows.map(r => r.filter((_, j) => keep[j])); if (!out[0].length) out = []; }
    else throw new FErr(ERR.VALUE);
    if (!out.length) { if (empty !== undefined) return scalar(empty); throw new FErr(ERR.CALC); }
    return arr(out);
  },
  SORT: ([a, idx, ord, byCol]) => {
    let rows = rowsOf(a).map(r => r.slice()); const bc = byCol !== undefined && truthy(byCol); if (bc) rows = transpose(rows);
    const i = idx === undefined || idx === '' ? 0 : num(idx) - 1, o = ord === undefined || ord === '' ? 1 : num(ord);
    if (i < 0 || i >= (rows[0] || []).length) throw new FErr(ERR.VALUE);
    rows.sort((x, y) => cmpVals(x[i], y[i]) * (o < 0 ? -1 : 1));
    return arr(bc ? transpose(rows) : rows);
  },
  SORTBY: ([a, ...p]) => {
    const rows = rowsOf(a).map((r, i) => ({ r, i })); const keys = [];
    for (let k = 0; k < p.length; k += 2) keys.push({ v: rowsOf(p[k]).map(x => x[0]), o: p[k + 1] === undefined ? 1 : num(p[k + 1]) });
    rows.sort((x, y) => { for (const k of keys) { const d = cmpVals(k.v[x.i], k.v[y.i]) * (k.o < 0 ? -1 : 1); if (d) return d; } return 0; });
    return arr(rows.map(x => x.r));
  },
  UNIQUE: ([a, byCol, once]) => {
    let rows = rowsOf(a); const bc = byCol !== undefined && truthy(byCol); if (bc) rows = transpose(rows);
    const cnt = new Map(); rows.forEach(r => { const k = keyOf(r); cnt.set(k, (cnt.get(k) || 0) + 1); });
    const seen = new Set(), out = [];
    for (const r of rows) { const k = keyOf(r); if (seen.has(k)) continue; seen.add(k); if (once !== undefined && truthy(once) && cnt.get(k) > 1) continue; out.push(r); }
    if (!out.length) throw new FErr(ERR.CALC);
    return arr(bc ? transpose(out) : out);
  },
  SEQUENCE: ([r, c, st, sp]) => {
    const R = num(r), C = c === undefined || c === '' ? 1 : num(c), a = st === undefined || st === '' ? 1 : num(st), d = sp === undefined || sp === '' ? 1 : num(sp);
    if (R < 1 || C < 1 || R * C > 100000) throw new FErr(ERR.VALUE);
    return arr(Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => a + (i * C + j) * d)));
  },
  RANDARRAY: ([r, c, mn, mx, whole]) => { const R = r === undefined ? 1 : num(r), C = c === undefined ? 1 : num(c), lo = mn === undefined ? 0 : num(mn), hi = mx === undefined ? 1 : num(mx), w = whole !== undefined && truthy(whole); return arr(Array.from({ length: R }, () => Array.from({ length: C }, () => (w ? Math.floor(Math.random() * (hi - lo + 1)) + lo : lo + Math.random() * (hi - lo))))); },
  TRANSPOSE: ([a]) => arr(transpose(rowsOf(a))),
  VSTACK: (a) => { const all = a.flatMap(rowsOf); const w = Math.max(...all.map(r => r.length)); return arr(all.map(r => r.concat(Array(w - r.length).fill(new FErr(ERR.NA))))); },
  HSTACK: (a) => { const parts = a.map(rowsOf); const h = Math.max(...parts.map(p => p.length)); return arr(Array.from({ length: h }, (_, i) => parts.flatMap(p => p[i] || Array(p[0].length).fill(new FErr(ERR.NA))))); },
  TAKE: ([a, r, c]) => { let rows = rowsOf(a); if (r !== undefined && r !== '') { const n = num(r); rows = n >= 0 ? rows.slice(0, n) : rows.slice(n); } if (c !== undefined && c !== '') { const n = num(c); rows = rows.map(x => (n >= 0 ? x.slice(0, n) : x.slice(n))); } if (!rows.length || !rows[0].length) throw new FErr(ERR.CALC); return arr(rows); },
  DROP: ([a, r, c]) => { let rows = rowsOf(a); if (r !== undefined && r !== '') { const n = num(r); rows = n >= 0 ? rows.slice(n) : rows.slice(0, n); } if (c !== undefined && c !== '') { const n = num(c); rows = rows.map(x => (n >= 0 ? x.slice(n) : x.slice(0, n))); } if (!rows.length || !rows[0].length) throw new FErr(ERR.CALC); return arr(rows); },
  CHOOSECOLS: ([a, ...cs]) => { const rows = rowsOf(a); const w = rows[0].length; return arr(rows.map(r => cs.map(c => { let k = num(c); k = k < 0 ? w + k : k - 1; if (k < 0 || k >= w) throw new FErr(ERR.VALUE); return r[k]; }))); },
  CHOOSEROWS: ([a, ...rs]) => { const rows = rowsOf(a); return arr(rs.map(x => { let k = num(x); k = k < 0 ? rows.length + k : k - 1; if (!rows[k]) throw new FErr(ERR.VALUE); return rows[k]; })); },
  TEXTSPLIT: ([t, cd, rd]) => { const s = str(t); const rws = rd !== undefined && rd !== '' ? s.split(str(rd)) : [s]; const rows = rws.map(r => (cd !== undefined && cd !== '' ? r.split(str(cd)) : [r])); const w = Math.max(...rows.map(r => r.length)); return arr(rows.map(r => r.concat(Array(w - r.length).fill(new FErr(ERR.NA))))); },
  XMATCH: ([v, r, mode]) => { const key = scalar(v), a = r.flat(), m = mode === undefined ? 0 : num(mode); if (m === 0) { const i = a.findIndex(x => (typeof key === 'string' ? String(x).toLowerCase() === key.toLowerCase() : x === key)); if (i < 0) throw new FErr(ERR.NA); return i + 1; } let best = -1; a.forEach((x, i) => { if (typeof x !== typeof key) return; if (x === key) { if (best < 0 || a[best] !== key) best = i; return; } if (m < 0 ? x < key && (best < 0 || x > a[best]) : x > key && (best < 0 || x < a[best])) best = best >= 0 && a[best] === key ? best : i; }); if (best < 0) throw new FErr(ERR.NA); return best + 1; },
  // conditional aggregates
  AVERAGEIFS: ([t, ...p]) => { const n = ifsCollect(t, p); if (!n.length) throw new FErr(ERR.DIV0); return n.reduce((a, b) => a + b, 0) / n.length; },
  MAXIFS: ([t, ...p]) => { const n = ifsCollect(t, p); return n.length ? Math.max(...n) : 0; },
  MINIFS: ([t, ...p]) => { const n = ifsCollect(t, p); return n.length ? Math.min(...n) : 0; },
  SUBTOTAL: ([f, ...refs]) => { const k = num(f) % 100; const name = SUBT[k]; if (!name) throw new FErr(ERR.VALUE); return F[name](refs); },
  STDEVP: (a) => { const n = flatNums(a); if (!n.length) throw new FErr(ERR.DIV0); const m = n.reduce((x, y) => x + y, 0) / n.length; return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / n.length); },
  VARP: (a) => F.STDEVP(a) ** 2,
  PERCENTILE: ([r, k]) => { const n = flatNums([r]).sort((x, y) => x - y), p = num(k); if (!n.length || p < 0 || p > 1) throw new FErr(ERR.NUM); const h = (n.length - 1) * p, lo = Math.floor(h); return n[lo] + (h - lo) * ((n[lo + 1] ?? n[lo]) - n[lo]); },
  QUARTILE: ([r, q]) => F.PERCENTILE([r, num(q) / 4]),
  SUMSQ: (a) => flatNums(a).reduce((s, x) => s + x * x, 0),
  // math
  MROUND: ([a, m]) => { const x = num(a), k = num(m); if (!k) return 0; return Math.round(x / k) * k; },
  QUOTIENT: ([a, b]) => { const d = num(b); if (!d) throw new FErr(ERR.DIV0); return Math.trunc(num(a) / d); },
  EVEN: ([a]) => { const x = num(a), v = Math.ceil(Math.abs(x) / 2) * 2; return Math.sign(x) * v; },
  ODD: ([a]) => { const x = num(a); let v = Math.ceil(Math.abs(x)); if (v % 2 === 0) v++; return (x < 0 ? -1 : 1) * v; },
  FACT: ([a]) => { let n = Math.floor(num(a)), f = 1; if (n < 0) throw new FErr(ERR.NUM); while (n > 1) f *= n--; return f; },
  COMBIN: ([n, k]) => { const N = Math.floor(num(n)), K = Math.floor(num(k)); if (K < 0 || K > N) throw new FErr(ERR.NUM); let r = 1; for (let i = 1; i <= K; i++) r = r * (N - K + i) / i; return Math.round(r); },
  GCD: (a) => flatNums(a).map(Math.floor).reduce((x, y) => { while (y) [x, y] = [y, x % y]; return x; }, 0),
  LCM: (a) => flatNums(a).map(Math.floor).reduce((x, y) => { if (!x || !y) return 0; let g = x, h = y; while (h) [g, h] = [h, g % h]; return x * y / g; }, 1),
  SIN: ([a]) => Math.sin(num(a)), COS: ([a]) => Math.cos(num(a)), TAN: ([a]) => Math.tan(num(a)),
  RADIANS: ([a]) => num(a) * Math.PI / 180, DEGREES: ([a]) => num(a) * 180 / Math.PI,
  ISEVEN: ([a]) => Math.floor(num(a)) % 2 === 0, ISODD: ([a]) => Math.abs(Math.floor(num(a)) % 2) === 1,
  ISLOGICAL: ([a]) => typeof scalar(a) === 'boolean', ISNONTEXT: ([a]) => typeof scalar(a) !== 'string' || scalar(a) === '',
  N: ([a]) => { const v = scalar(a); return typeof v === 'number' ? v : typeof v === 'boolean' ? +v : 0; }, T: ([a]) => { const v = scalar(a); return typeof v === 'string' ? v : ''; },
  // text
  CHAR: ([a]) => String.fromCharCode(num(a)), CODE: ([a]) => { const s = str(a); if (!s) throw new FErr(ERR.VALUE); return s.charCodeAt(0); },
  UNICHAR: ([a]) => String.fromCodePoint(num(a)), UNICODE: ([a]) => { const s = str(a); if (!s) throw new FErr(ERR.VALUE); return s.codePointAt(0); },
  CLEAN: ([a]) => str(a).replace(/[\x00-\x1F]/g, ''),
  TEXTBEFORE: ([t, d, n]) => { const s = str(t), dl = str(d), k = n === undefined ? 1 : num(n); const parts = s.split(dl); if (parts.length <= Math.abs(k)) throw new FErr(ERR.NA); return k > 0 ? parts.slice(0, k).join(dl) : parts.slice(0, parts.length + k).join(dl); },
  TEXTAFTER: ([t, d, n]) => { const s = str(t), dl = str(d), k = n === undefined ? 1 : num(n); const parts = s.split(dl); if (parts.length <= Math.abs(k)) throw new FErr(ERR.NA); return k > 0 ? parts.slice(k).join(dl) : parts.slice(parts.length + k).join(dl); },
  // dates & times
  EOMONTH: ([s, m]) => { const d = ymd(s); return Math.floor(toSerial(new Date(d.getFullYear(), d.getMonth() + num(m) + 1, 0))); },
  DATEDIF: ([s, e, u]) => {
    const a = ymd(s), b = ymd(e), unit = str(u).toUpperCase(); if (b < a) throw new FErr(ERR.NUM);
    let months = (b.getFullYear() - a.getFullYear()) * 12 + b.getMonth() - a.getMonth(); if (b.getDate() < a.getDate()) months--;
    switch (unit) {
      case 'Y': return Math.floor(months / 12); case 'M': return months; case 'D': return Math.floor(num(e)) - Math.floor(num(s));
      case 'YM': return months % 12;
      case 'MD': { let d = b.getDate() - a.getDate(); if (d < 0) d += new Date(b.getFullYear(), b.getMonth(), 0).getDate(); return d; }
      case 'YD': { const t = new Date(b.getFullYear(), a.getMonth(), a.getDate()); let d = Math.round((b - t) / 864e5); if (d < 0) d = Math.round((b - new Date(b.getFullYear() - 1, a.getMonth(), a.getDate())) / 864e5); return d; }
    }
    throw new FErr(ERR.NUM);
  },
  HOUR: ([a]) => Math.floor(((num(a) % 1) * 24) + 1e-9), MINUTE: ([a]) => Math.floor(((num(a) * 1440) % 60) + 1e-9), SECOND: ([a]) => Math.round((num(a) * 86400) % 60) % 60,
  TIME: ([h, m, sec]) => ((num(h) * 3600 + num(m) * 60 + num(sec)) / 86400) % 1,
  DATEVALUE: ([a]) => { const s = str(a); let m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(s); if (m) return Math.floor(toSerial(new Date(+m[3], +m[2] - 1, +m[1]))); const d = new Date(s); if (isNaN(d)) throw new FErr(ERR.VALUE); return Math.floor(toSerial(d)); },
  WEEKNUM: ([a]) => { const d = ymd(a); const j = new Date(d.getFullYear(), 0, 1); return Math.floor(((d - j) / 864e5 + j.getDay()) / 7) + 1; },
  WORKDAY: ([s, n]) => { let x = Math.floor(num(s)), k = num(n); const st = Math.sign(k); while (k) { x += st; const wd = fromSerial(x).getDay(); if (wd && wd !== 6) k -= st; } return x; },
  // finance
  NPV: ([r, ...v]) => { const rate = num(r); return flatNums(v).reduce((s, c, i) => s + c / (1 + rate) ** (i + 1), 0); },
  IRR: ([v, g]) => irr(flatNums([v]), g === undefined ? 0.1 : num(g)),
  PV: ([r, n, pmt, fv, t]) => { const rate = num(r), np = num(n), pm = num(pmt), f = fv ? num(fv) : 0, ty = t ? num(t) : 0; if (!rate) return -(f + pm * np); const x = (1 + rate) ** np; return -(f + pm * (1 + rate * ty) * (x - 1) / rate) / x; },
  NPER: ([r, pmt, pv, fv]) => { const rate = num(r), pm = num(pmt), p = num(pv), f = fv ? num(fv) : 0; if (!rate) return -(p + f) / pm; return Math.log((pm - f * rate) / (pm + p * rate)) / Math.log(1 + rate); },
  RATE: ([n, pmt, pv, fv]) => { const np = num(n), pm = num(pmt), p = num(pv), f = fv ? num(fv) : 0; let r = 0.1; for (let i = 0; i < 100; i++) { const x = (1 + r) ** np; const y = p * x + pm * (x - 1) / r + f; const dy = p * np * (1 + r) ** (np - 1) + pm * (np * (1 + r) ** (np - 1) * r - (x - 1)) / (r * r); const nr = r - y / dy; if (Math.abs(nr - r) < 1e-10) return nr; r = nr; } return r; },
  SWITCH: null, LET: null, ROW: null, COLUMN: null, ROWS: null, COLUMNS: null, OFFSET: null, INDIRECT: null,
});

/* ---------- v2.1.0 extended functions ---------- */
const pairNums = (ys, xs) => {
  const Y = flatAll([ys]), X = flatAll([xs]);
  const out = [];
  for (let i = 0; i < Math.min(Y.length, X.length); i++) {
    if (typeof Y[i] === 'number' && typeof X[i] === 'number') out.push([Y[i], X[i]]);
  }
  return out;
};
const linreg = (ys, xs) => {
  const pts = pairNums(ys, xs);
  if (pts.length < 2) throw new FErr(ERR.DIV0);
  const n = pts.length;
  const mx = pts.reduce((a, p) => a + p[1], 0) / n;
  const my = pts.reduce((a, p) => a + p[0], 0) / n;
  let numr = 0, denx = 0, deny = 0;
  for (const [y, x] of pts) { const dx = x - mx, dy = y - my; numr += dx * dy; denx += dx * dx; deny += dy * dy; }
  if (!denx) throw new FErr(ERR.DIV0);
  const slope = numr / denx;
  const intercept = my - slope * mx;
  const r = deny ? numr / Math.sqrt(denx * deny) : 0;
  return { slope, intercept, r, rsq: r * r };
};
Object.assign(F, {
  // Financial (v2.1)
  XNPV: ([r, vals, dates]) => {
    const rate = num(r), vs = flatNums([vals]), ds = flatNums([dates]);
    if (!vs.length || vs.length !== ds.length) throw new FErr(ERR.NUM);
    const d0 = ds[0];
    return vs.reduce((acc, v, i) => acc + v / Math.pow(1 + rate, (ds[i] - d0) / 365), 0);
  },
  XIRR: ([vals, dates, guess]) => {
    const vs = flatNums([vals]), ds = flatNums([dates]);
    if (!vs.length || vs.length !== ds.length) throw new FErr(ERR.NUM);
    const d0 = ds[0];
    let r = guess === undefined ? 0.1 : num(guess);
    for (let i = 0; i < 120; i++) {
      let f = 0, df = 0;
      for (let k = 0; k < vs.length; k++) {
        const t = (ds[k] - d0) / 365;
        const base = Math.pow(1 + r, t);
        f += vs[k] / base;
        df -= t * vs[k] / (base * (1 + r));
      }
      if (!Number.isFinite(f) || !Number.isFinite(df) || Math.abs(df) < 1e-12) break;
      const nr = r - f / df;
      if (Math.abs(nr - r) < 1e-9) return nr;
      r = Math.max(-0.9999, Math.min(100, nr));
    }
    throw new FErr(ERR.NUM);
  },
  MIRR: ([vals, finRate, reinvRate]) => {
    const vs = flatNums([vals]), fr = num(finRate), rr = num(reinvRate), n = vs.length;
    if (n < 2) throw new FErr(ERR.DIV0);
    let pos = 0, neg = 0;
    vs.forEach((v, i) => { if (v > 0) pos += v * Math.pow(1 + rr, n - 1 - i); else if (v < 0) neg += v / Math.pow(1 + fr, i); });
    if (!neg) throw new FErr(ERR.DIV0);
    return Math.pow(-pos / neg, 1 / (n - 1)) - 1;
  },
  SLN: ([cost, salvage, life]) => { const l = num(life); if (!l) throw new FErr(ERR.DIV0); return (num(cost) - num(salvage)) / l; },
  DB: ([cost, salvage, life, period, month]) => {
    const c = num(cost), sv = num(salvage), l = num(life), p = num(period), m = month === undefined ? 12 : num(month);
    if (c <= 0 || l <= 0 || p < 1 || p > l + 1) throw new FErr(ERR.NUM);
    const rate = Math.round((1 - Math.pow(sv / c, 1 / l)) * 1000) / 1000;
    let dep = c * rate * m / 12, acc = dep;
    if (p === 1) return dep;
    for (let k = 2; k <= Math.min(p, l); k++) { dep = (c - acc) * rate; acc += dep; }
    if (p > l) dep = (c - acc) * rate * (12 - m) / 12;
    return dep;
  },
  IPMT: ([r, per, nper, pv, fv, type]) => {
    const rate = num(r), p = num(per), np = num(nper), pv0 = num(pv), fv0 = fv ? num(fv) : 0, ty = type ? num(type) : 0;
    const pmt = F.PMT([rate, np, pv0, fv0, ty]);
    if (p === 1) return ty === 1 ? 0 : -pv0 * rate;
    const bal = pv0 * Math.pow(1 + rate, p - 1) + pmt * (1 + rate * ty) * (Math.pow(1 + rate, p - 1) - 1) / rate;
    return ty === 1 ? -(bal - pmt) * rate : -bal * rate;
  },
  PPMT: ([r, per, nper, pv, fv, type]) => F.PMT([r, nper, pv, fv, type]) - F.IPMT([r, per, nper, pv, fv, type]),
  EFFECT: ([nom, npery]) => { const n = Math.floor(num(npery)), nr = num(nom); if (nr <= 0 || n < 1) throw new FErr(ERR.NUM); return Math.pow(1 + nr / n, n) - 1; },
  NOMINAL: ([eff, npery]) => { const n = Math.floor(num(npery)), er = num(eff); if (er <= 0 || n < 1) throw new FErr(ERR.NUM); return n * (Math.pow(1 + er, 1 / n) - 1); },
  // Statistical (v2.1)
  CORREL: ([a, b]) => linreg(a, b).r,
  PEARSON: ([a, b]) => linreg(a, b).r,
  SLOPE: ([ys, xs]) => linreg(ys, xs).slope,
  INTERCEPT: ([ys, xs]) => linreg(ys, xs).intercept,
  RSQ: ([ys, xs]) => linreg(ys, xs).rsq,
  FORECAST: ([x, ys, xs]) => { const lr = linreg(ys, xs); return lr.intercept + lr.slope * num(x); },
  PERCENTRANK: ([arr, x, sig]) => {
    const a = flatNums([arr]).sort((u, v) => u - v), xv = num(x);
    if (!a.length || xv < a[0] || xv > a[a.length - 1]) throw new FErr(ERR.NA);
    let below = 0; for (const v of a) if (v < xv) below++;
    const r = a.length === 1 ? 1 : below / (a.length - 1);
    const f = Math.pow(10, sig === undefined ? 3 : Math.floor(num(sig)));
    return Math.trunc(r * f) / f;
  },
  GEOMEAN: (...a) => { const ns = flatNums(a); if (!ns.length || ns.some(x => x <= 0)) throw new FErr(ERR.NUM); return Math.exp(ns.reduce((s, x) => s + Math.log(x), 0) / ns.length); },
  HARMEAN: (...a) => { const ns = flatNums(a); if (!ns.length || ns.some(x => x <= 0)) throw new FErr(ERR.NUM); return ns.length / ns.reduce((s, x) => s + 1 / x, 0); },
  AVEDEV: (...a) => { const ns = flatNums(a); if (!ns.length) throw new FErr(ERR.NUM); const m = ns.reduce((s, x) => s + x, 0) / ns.length; return ns.reduce((s, x) => s + Math.abs(x - m), 0) / ns.length; },
  // Text, Regex & Helpers (v2.1)
  NUMBERVALUE: ([t, dec, grp]) => {
    const d = dec === undefined ? '.' : str(dec), g = grp === undefined ? ',' : str(grp);
    let s = str(t).trim().replace(/\s+/g, '');
    if (g) s = s.split(g).join('');
    if (d && d !== '.') s = s.replace(d, '.');
    let pct = 0; while (s.endsWith('%')) { s = s.slice(0, -1); pct++; }
    const n = Number(s); if (!Number.isFinite(n)) throw new FErr(ERR.VALUE);
    return n / Math.pow(100, pct);
  },
  REGEXMATCH: ([t, pat]) => { try { return new RegExp(str(pat)).test(str(t)); } catch { throw new FErr(ERR.VALUE); } },
  REGEXEXTRACT: ([t, pat]) => { try { const m = new RegExp(str(pat)).exec(str(t)); if (!m) throw new FErr(ERR.NA); return m[1] !== undefined ? m[1] : m[0]; } catch (e) { if (e instanceof FErr) throw e; throw new FErr(ERR.VALUE); } },
  REGEXREPLACE: ([t, pat, rep]) => { try { return str(t).replace(new RegExp(str(pat), 'g'), str(rep)); } catch { throw new FErr(ERR.VALUE); } },
  ARRAYTOTEXT: ([a, fmt]) => {
    const arr = flatAll([a]).map(x => typeof x === 'string' && fmt ? `"${x}"` : String(x ?? ''));
    return fmt ? `{${arr.join(',')}}` : arr.join(', ');
  },
  VALUETOTEXT: ([v, fmt]) => (fmt && typeof v === 'string' ? `"${v}"` : str(v)),
  T: ([v]) => (typeof v === 'string' ? v : ''),
  N: ([v]) => (typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : 0),
  TYPE: ([v]) => (isErr(v) ? 16 : v instanceof Range ? 64 : typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 4 : 1),
  HYPERLINK: ([url, label]) => (label !== undefined ? str(label) : str(url)),
  BASE: ([n, rad, minLen]) => { const r = Math.floor(num(rad)); if (r < 2 || r > 36) throw new FErr(ERR.NUM); let out = Math.floor(num(n)).toString(r).toUpperCase(); if (minLen !== undefined) out = out.padStart(Math.floor(num(minLen)), '0'); return out; },
  DECIMAL: ([t, rad]) => { const r = Math.floor(num(rad)); if (r < 2 || r > 36) throw new FErr(ERR.NUM); const v = parseInt(str(t), r); if (Number.isNaN(v)) throw new FErr(ERR.NUM); return v; },
  // v2.12
  TOCOL: ([a, ign, byCol]) => { let rows = rowsOf(a); if (byCol && num(byCol)) rows = rows[0].map((_, c) => rows.map(r => r[c])); let v = rows.flat(); const ig = ign ? num(ign) : 0; if (ig === 1 || ig === 3) v = v.filter(x => x !== '' && x != null); if (ig >= 2) v = v.filter(x => !isErr(x)); if (!v.length) throw new FErr(ERR.CALC); return arr(v.map(x => [x])); },
  TOROW: ([a, ign, byCol]) => { const c = F.TOCOL([a, ign, byCol]); const v = c instanceof Range ? c.rows.map(r => r[0]) : [c]; return arr([v]); },
  WRAPROWS: ([a, n, pad]) => { const v = rowsOf(a).flat(), k = Math.floor(num(n)); if (k < 1) throw new FErr(ERR.NUM); const out = []; for (let i = 0; i < v.length; i += k) { const r = v.slice(i, i + k); while (r.length < k) r.push(pad === undefined ? new FErr(ERR.NA) : pad); out.push(r); } return arr(out); },
  WRAPCOLS: ([a, n, pad]) => { const w = F.WRAPROWS([a, n, pad]); const rows = rowsOf(w); return arr(rows[0].map((_, c) => rows.map(r => r[c]))); },
  FIXED: ([n, d, noCommas]) => { const dp = d === undefined ? 2 : Math.floor(num(d)), v = round(num(n), dp), k = Math.max(0, dp); return (noCommas && num(noCommas)) ? v.toFixed(k) : v.toLocaleString('en-US', { minimumFractionDigits: k, maximumFractionDigits: k }); },
  DOLLAR: ([n, d]) => { const dp = d === undefined ? 2 : Math.floor(num(d)), v = round(num(n), dp), k = Math.max(0, dp); const t = Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: k, maximumFractionDigits: k }); return v < 0 ? `($${t})` : `$${t}`; },
  ROMAN: ([n]) => { let v = Math.floor(num(n)); if (v < 0 || v > 3999) throw new FErr(ERR.VALUE); let out = ''; [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']].forEach(([k, l]) => { while (v >= k) { out += l; v -= k; } }); return out; },
  ARABIC: ([t]) => { const s = str(t).trim().toUpperCase(), M = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 }; if (!s) return 0; if (!/^-?[IVXLCDM]+$/.test(s)) throw new FErr(ERR.VALUE); const neg = s[0] === '-', b = neg ? s.slice(1) : s; let tot = 0; for (let i = 0; i < b.length; i++) { const v = M[b[i]], nx = M[b[i + 1]] || 0; tot += v < nx ? -v : v; } return neg ? -tot : tot; },
  DEC2BIN: ([n, pl]) => F.BASE([n, 2, pl]), DEC2HEX: ([n, pl]) => F.BASE([n, 16, pl]), DEC2OCT: ([n, pl]) => F.BASE([n, 8, pl]),
  BIN2DEC: ([t]) => F.DECIMAL([t, 2]), HEX2DEC: ([t]) => F.DECIMAL([t, 16]), OCT2DEC: ([t]) => F.DECIMAL([t, 8]),
  LOOKUP: ([v, look, res]) => { const key = scalar(v), a = rowsOf(look), vec = a.length === 1 ? a[0] : a.map(r => r[0]); const out = res === undefined ? (a.length === 1 ? a[0] : a.map(r => r[r.length - 1])) : rowsOf(res).flat(); let idx = -1; for (let i = 0; i < vec.length; i++) { const x = vec[i]; if (x === '' || x == null) continue; const le = typeof key === 'number' && typeof x === 'number' ? x <= key : String(x).toLowerCase() <= String(key).toLowerCase(); if (le) idx = i; else break; } if (idx < 0) throw new FErr(ERR.NA); return out[idx]; },
  DDB: ([cost, salvage, life, per, factor]) => { const c = num(cost), s = num(salvage), l = num(life), p = num(per), f = factor === undefined ? 2 : num(factor); if (l <= 0 || p < 1 || p > l) throw new FErr(ERR.NUM); let book = c, dep = 0; for (let i = 1; i <= p; i++) { dep = Math.min(book * f / l, Math.max(0, book - s)); book -= dep; } return dep; },
  CUMIPMT: ([r, n, pv, s, e, t]) => { const a = Math.floor(num(s)), b = Math.floor(num(e)); if (a < 1 || b < a) throw new FErr(ERR.NUM); let tot = 0; for (let p = a; p <= b; p++) tot += F.IPMT([num(r), p, num(n), num(pv), 0, t === undefined ? 0 : num(t)]); return tot; },
  CUMPRINC: ([r, n, pv, s, e, t]) => { const a = Math.floor(num(s)), b = Math.floor(num(e)); if (a < 1 || b < a) throw new FErr(ERR.NUM); let tot = 0; for (let p = a; p <= b; p++) tot += F.PPMT([num(r), p, num(n), num(pv), 0, t === undefined ? 0 : num(t)]); return tot; },
  // Date & Bitwise (v2.1)
  ISOWEEKNUM: ([a]) => {
    const d = new Date(ymd(a).getTime()); d.setHours(0, 0, 0, 0);
    d.setDate(d.getDate() + 3 - ((d.getDay() + 6) % 7));
    const w1 = new Date(d.getFullYear(), 0, 4);
    return 1 + Math.round(((d - w1) / 864e5 - 3 + ((w1.getDay() + 6) % 7)) / 7);
  },
  YEARFRAC: ([a, b]) => Math.abs(num(b) - num(a)) / 365.25,
  TIMEVALUE: ([t]) => { const d = new Date('1970-01-01 ' + str(t)); if (Number.isNaN(d.getTime())) throw new FErr(ERR.VALUE); return (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; },
  DAYS360: ([s, e]) => { const d1 = ymd(s), d2 = ymd(e); return (d2.getFullYear() - d1.getFullYear()) * 360 + (d2.getMonth() - d1.getMonth()) * 30 + (Math.min(30, d2.getDate()) - Math.min(30, d1.getDate())); },
  BITAND: ([a, b]) => (Math.floor(num(a)) & Math.floor(num(b))),
  BITOR: ([a, b]) => (Math.floor(num(a)) | Math.floor(num(b))),
  BITXOR: ([a, b]) => (Math.floor(num(a)) ^ Math.floor(num(b))),
});
F['PERCENTRANK.INC'] = F.PERCENTRANK;
F['FORECAST.LINEAR'] = F.FORECAST;

F['STDEV.S'] = F.STDEV; F['STDEV.P'] = F.STDEVP; F['VAR.S'] = F.VAR; F['VAR.P'] = F.VARP; F['PERCENTILE.INC'] = F.PERCENTILE; F['QUARTILE.INC'] = F.QUARTILE; F['MODE.SNGL'] = F.MODE; F['RANK.EQ'] = F.RANK; F['CEILING.MATH'] = F.CEILING; F['FLOOR.MATH'] = F.FLOOR;
export const FUNCTION_NAMES = Object.keys(F).sort();

function textFmt(f) { if (/%/.test(f)) return 'percent'; if (/[dmy]/i.test(f)) return 'date'; if (/0\.00/.test(f)) return 'num2'; if (/0/.test(f)) return 'int'; return 'general'; }


const isMulti = (v) => v instanceof Range && (v.rows.length > 1 || (v.rows[0] && v.rows[0].length > 1));
const mapRange = (v, fn) => new Range(v.rows.map(r => r.map(x => { try { return fn(x); } catch (e) { if (e instanceof FErr) return e; throw e; } })));
function broadcast(l, r, fn) {
  const L = rowsOf(l), R = rowsOf(r);
  const h = Math.max(L.length, R.length), w = Math.max(L[0].length, R[0].length);
  const at = (M, i, j) => { const row = M.length === 1 ? M[0] : M[i]; if (!row) return new FErr(ERR.NA); const v = row.length === 1 ? row[0] : row[j]; return v === undefined ? new FErr(ERR.NA) : v; };
  return new Range(Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => { try { return fn(at(L, i, j), at(R, i, j)); } catch (e) { if (e instanceof FErr) return e; throw e; } })));
}
function binop(o, L, R) {
  if (isErr(L)) throw L; if (isErr(R)) throw R;
  switch (o) {
    case '+': return num(L) + num(R); case '-': return num(L) - num(R); case '*': return num(L) * num(R);
    case '/': { const d = num(R); if (d === 0) throw new FErr(ERR.DIV0); return num(L) / d; }
    case '^': return num(L) ** num(R); case '&': return str(L) + str(R);
  }
  let a = L, b = R;
  if (typeof a === 'string' && typeof b === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); }
  else if (a === '' || b === '') { if (typeof a === 'number' || typeof b === 'number') { a = a === '' ? 0 : a; b = b === '' ? 0 : b; } }
  switch (o) { case '=': return a === b; case '<>': return a !== b; case '<': return a < b; case '>': return a > b; case '<=': return a <= b; case '>=': return a >= b; }
  throw new FErr(ERR.VALUE);
}
// Functions that need the formula's own references (not their values), or that bind names.
function special(name, ast, ctx) {
  const A = ast.args;
  switch (name) {
    case 'ROW': case 'COLUMN': {
      if (!A.length || A[0].k === 'empty') { if (!ctx.self) throw new FErr(ERR.VALUE); return name === 'ROW' ? ctx.self.r + 1 : ctx.self.c + 1; }
      const t = A[0]; if (t.k === 'ref' || t.k === 'range') return name === 'ROW' ? t.a.r + 1 : t.a.c + 1;
      throw new FErr(ERR.VALUE);
    }
    case 'ROWS': case 'COLUMNS': {
      const t = A[0]; if (!t) throw new FErr(ERR.VALUE);
      if (t.k === 'ref') return 1;
      if (t.k === 'range') return name === 'ROWS' ? (t.whole ? 1048576 : Math.abs(t.b.r - t.a.r) + 1) : Math.abs(t.b.c - t.a.c) + 1;
      const v = rowsOf(evaluate(t, ctx)); return name === 'ROWS' ? v.length : v[0].length;
    }
    case 'OFFSET': {
      const t = A[0]; if (!t || (t.k !== 'ref' && t.k !== 'range')) throw new FErr(ERR.VALUE);
      const v = (i, d) => (A[i] && A[i].k !== 'empty' ? num(scalar(evaluate(A[i], ctx))) : d);
      const r0 = Math.min(t.a.r, (t.b || t.a).r) + v(1, 0), c0 = Math.min(t.a.c, (t.b || t.a).c) + v(2, 0);
      const hh = v(3, t.b ? Math.abs(t.b.r - t.a.r) + 1 : 1), ww = v(4, t.b ? Math.abs(t.b.c - t.a.c) + 1 : 1);
      if (r0 < 0 || c0 < 0 || hh < 1 || ww < 1) throw new FErr(ERR.REF);
      if (hh === 1 && ww === 1) return ctx.cell(t.sheet, r0, c0);
      return new Range(ctx.range(t.sheet, { r: r0, c: c0 }, { r: r0 + hh - 1, c: c0 + ww - 1 }));
    }
    case 'INDIRECT': {
      const txt = str(scalar(evaluate(A[0], ctx))); let t;
      try { t = parse(txt); } catch { throw new FErr(ERR.REF); }
      if (t.k !== 'ref' && t.k !== 'range') throw new FErr(ERR.REF);
      return evaluate(t, ctx);
    }
    case 'LET': {
      if (A.length < 3 || A.length % 2 === 0) throw new FErr(ERR.VALUE);
      const names = { ...(ctx.names || {}) }; const c2 = { ...ctx, names };
      for (let i = 0; i < A.length - 1; i += 2) { if (A[i].k !== 'name') throw new FErr(ERR.NAME); names[A[i].v] = evaluate(A[i + 1], c2); }
      return evaluate(A[A.length - 1], c2);
    }
    case 'SWITCH': {
      const v = scalar(evaluate(A[0], ctx));
      for (let i = 1; i + 1 < A.length; i += 2) { const k = scalar(evaluate(A[i], ctx)); if (k === v || (typeof k === 'string' && typeof v === 'string' && k.toLowerCase() === v.toLowerCase())) return evaluate(A[i + 1], ctx); }
      if (A.length % 2 === 0) return evaluate(A[A.length - 1], ctx);
      throw new FErr(ERR.NA);
    }
  }
}
const SPECIAL = new Set(['ROW', 'COLUMN', 'ROWS', 'COLUMNS', 'OFFSET', 'INDIRECT', 'LET', 'SWITCH']);

/* ---------- Evaluator ---------- */
export function evaluate(ast, ctx) {
  switch (ast.k) {
    case 'num': case 'str': case 'bool': return ast.v;
    case 'empty': return '';
    case 'array': return arr(ast.rows.map(r => r.map(a => scalar(evaluate(a, ctx)))));
    case 'name': if (ctx.names && ast.v in ctx.names) return ctx.names[ast.v]; { const d = ctx.defined?.(ast.v); if (d !== undefined) return d; } throw new FErr(ERR.NAME);
    case 'ref': return ctx.cell(ast.sheet, ast.a.r, ast.a.c);
    case 'range': return new Range(ctx.range(ast.sheet, ast.a, ast.b, ast.whole));
    case 'spill': { if (!ctx.spillRows) throw new FErr(ERR.REF); return arr(ctx.spillRows(ast.sheet, ast.a)); }
    case 'neg': { const v = evaluate(ast.e, ctx); return isMulti(v) ? mapRange(v, x => -num(x)) : -num(v); }
    case 'bin': {
      const l = evaluate(ast.l, ctx), r = evaluate(ast.r, ctx);
      if (isMulti(l) || isMulti(r)) return broadcast(l, r, (a, b) => binop(ast.o, a, b));
      return binop(ast.o, scalar(l), scalar(r));
    }
    case 'call': {
      const name = ast.f.replace(/^_XLFN\.(_XLWS\.)?/, '');
      if (SPECIAL.has(name)) return special(name, ast, ctx);
      if (name === 'IFERROR' || name === 'IFNA' || name === 'ISERROR' || name === 'ISERR' || name === 'ISNA') {
        try { const v = scalar(evaluate(ast.args[0], ctx)); if (isErr(v)) throw v; return name.startsWith('IS') ? false : v; }
        catch (e) { if (!(e instanceof FErr)) throw e; if (name === 'IFNA' && e.code !== ERR.NA) throw e; return name.startsWith('IS') ? true : evaluate(ast.args[1] || { k: 'str', v: '' }, ctx); }
      }
      if (name === 'IF') { const cv = evaluate(ast.args[0], ctx); if (isMulti(cv)) { const a = ast.args[1] ? evaluate(ast.args[1], ctx) : true, b = ast.args[2] ? evaluate(ast.args[2], ctx) : false; return broadcast(broadcast(cv, a, (x, y) => [x, y]), b, ([x, y], z) => (truthy(x) ? y : z)); } const c = bool(scalar(cv)); const br = c ? ast.args[1] : ast.args[2]; return br ? scalar(evaluate(br, ctx)) : c; }
      const fn = F[name]; if (!fn) throw new FErr(ERR.NAME);
      const args = ast.args.map(a => evaluate(a, ctx));
      const v = fn(args);
      if (typeof v === 'number' && !isFinite(v)) throw new FErr(ERR.NUM);
      return v;
    }
  }
  throw new FErr(ERR.VALUE);
}

/* ---------- Reference shifting (copy/fill, insert/delete rows & cols) ---------- */
function mapOutsideStrings(f, fn) { return f.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : fn(p))).join(''); }
const SHEET = "(?:'(?:[^']|'')+'|[\\p{L}_][\\p{L}\\p{M}\\p{N}_.]*)!", BEFORE = "(^|[^\\p{L}\\p{M}\\p{N}_$.'!:\\]])", AFTER = '(?![\\p{L}\\p{N}_([])';
const re = (body) => new RegExp(BEFORE + `(${SHEET})?` + body + AFTER, 'gu');
const REF_RE = new RegExp("(^|[^\\p{L}\\p{M}\\p{N}_$.'!\\]])" + `(${SHEET})?` + '(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+)' + AFTER, 'gu');
const AREA_RE = re('(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+)(?::(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+))?');
const COLS_RE = re('(\\$?)([A-Za-z]{1,3}):(\\$?)([A-Za-z]{1,3})'), ROWS_RE = re('(\\$?)(\\d+):(\\$?)(\\d+)');
export function shiftFormula(f, dr, dc) {
  return mapOutsideStrings(f, (s) => s.replace(REF_RE, (m, pre, sh = '', ac, col, ar, row) => {
    let c = colIndex(col), r = +row - 1;
    if (!ac) c += dc; if (!ar) r += dr;
    if (c < 0 || r < 0) return pre + '#REF!';
    return pre + sh + ac + colName(c) + ar + (r + 1);
  }));
}
/** Where a span lands after inserting (n>0) / deleting (n<0) lines at `at`; null when all of it is deleted. */
export function adjustSpan(lo, hi, at, n) {
  if (n > 0) return lo >= at ? [lo + n, hi + n] : hi >= at ? [lo, hi + n] : [lo, hi];
  const d = -n, end = at + d - 1;
  const nl = lo < at ? lo : lo > end ? lo - d : at, nh = hi > end ? hi - d : hi < at ? hi : at - 1;
  return nh < nl ? null : [nl, nh];
}
const unquote = (sh) => sh.replace(/!$/, '').replace(/^'|'$/g, '').replace(/''/g, "'");
export const quoteSheet = (n) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$|^R\d*C\d*$/i.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
/** Adjust refs after inserting (delta>0) / deleting (delta<0) rows or cols at index `at` on sheet `sheetName`. */
export function adjustRefs(f, axis, at, delta, onSheet = true, sheetName = '') {
  const here = (sh) => (sh ? unquote(sh).toLowerCase() === sheetName.toLowerCase() : onSheet);
  return mapOutsideStrings(f, (s) => {
    s = s.replace(AREA_RE, (m, pre, sh = '', ac, col, ar, row, ac2, col2, ar2, row2) => {
      if (!here(sh)) return m;
      let c = [colIndex(col), colIndex(col2 || col)], r = [row - 1, (row2 || row) - 1];
      if (axis === 'r') r = adjustSpan(Math.min(...r), Math.max(...r), at, delta); else c = adjustSpan(Math.min(...c), Math.max(...c), at, delta);
      if (!r || !c) return pre + '#REF!';
      return pre + sh + ac + colName(c[0]) + ar + (r[0] + 1) + (row2 ? ':' + ac2 + colName(c[1]) + ar2 + (r[1] + 1) : '');
    });
    return axis === 'r'
      ? s.replace(ROWS_RE, (m, pre, sh = '', a, x, b, y) => { if (!here(sh)) return m; const z = adjustSpan(x - 1, y - 1, at, delta); return pre + (z ? `${sh}${a}${z[0] + 1}:${b}${z[1] + 1}` : '#REF!'); })
      : s.replace(COLS_RE, (m, pre, sh = '', a, x, b, y) => { if (!here(sh)) return m; const z = adjustSpan(colIndex(x), colIndex(y), at, delta); return pre + (z ? `${sh}${a}${colName(z[0])}:${b}${colName(z[1])}` : '#REF!'); });
  });
}
const SHEET_RE = new RegExp(BEFORE + `(${SHEET})`, 'gu');
/** Point refs at a sheet's new name. */
export const renameRefs = (f, from, to) => mapOutsideStrings(f, (s) => s.replace(SHEET_RE, (m, pre, sh) => (unquote(sh).toLowerCase() === from.toLowerCase() ? pre + quoteSheet(to) + '!' : m)));

/* ---------- Display formatting ---------- */
export function formatValue(v, fmt = 'general', dec) {
  if (isErr(v)) return v.code;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v !== 'number') return v == null ? '' : String(v);
  const d = dec ?? null;
  switch (fmt) {
    case 'num2': return v.toLocaleString('en-IN', { minimumFractionDigits: d ?? 2, maximumFractionDigits: d ?? 2 });
    case 'int': return v.toLocaleString('en-IN', { maximumFractionDigits: 0 });
    case 'inr': return '₹' + v.toLocaleString('en-IN', { minimumFractionDigits: d ?? 2, maximumFractionDigits: d ?? 2 });
    case 'usd': return (v < 0 ? '-$' : '$') + Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: d ?? 2, maximumFractionDigits: d ?? 2 });
    case 'percent': return (v * 100).toFixed(d ?? 0) + '%';
    case 'date': { const dt = fromSerial(v); return dt.toLocaleDateString('en-GB'); }
    case 'time': { const dt = fromSerial(v); return dt.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }); }
    case 'sci': return v.toExponential(d ?? 2);
    case 'eur': case 'gbp': return (v < 0 ? '-' : '') + (fmt === 'eur' ? '€' : '£') + Math.abs(v).toLocaleString('en-GB', { minimumFractionDigits: d ?? 2, maximumFractionDigits: d ?? 2 });
    case 'acct': return v === 0 ? '₹ -' : '₹ ' + (v < 0 ? '(' : '') + Math.abs(v).toLocaleString('en-IN', { minimumFractionDigits: d ?? 2, maximumFractionDigits: d ?? 2 }) + (v < 0 ? ')' : '');
    case 'frac': {
      const sg = v < 0 ? '-' : '', a = Math.abs(v), w = Math.floor(a), f = a - w; if (f < 1e-9) return sg + w;
      let bn = 1, bd = 1, be = 1; for (let q = 1; q <= (d && d > 1 ? 99 : 9); q++) { const p = Math.round(f * q), e = Math.abs(f - p / q); if (e < be - 1e-12) { be = e; bn = p; bd = q; } }
      if (bn === bd) return sg + (w + 1); if (bn === 0) return sg + w; return sg + (w ? w + ' ' : '') + bn + '/' + bd;
    }
    case 'ldate': return fromSerial(v).toLocaleDateString('en-GB', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
    case 'dtime': { const dt = fromSerial(v); return dt.toLocaleDateString('en-GB') + ' ' + dt.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }); }
    case 'text': return Number.isInteger(v) ? String(v) : String(Math.round(v * 1e9) / 1e9);
    default: {
      if (Number.isInteger(v)) return String(v);
      const s = String(Math.round(v * 1e9) / 1e9);
      return s.length > 12 ? v.toPrecision(10).replace(/\.?0+$/, '') : s;
    }
  }
}
export { isErr, Range };
