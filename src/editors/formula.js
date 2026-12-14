// Spreadsheet formula engine: tokenizer → parser (AST) → evaluator, with ~70 Excel functions.
export const ERR = { DIV0: '#DIV/0!', NAME: '#NAME?', REF: '#REF!', VALUE: '#VALUE!', NA: '#N/A', CIRC: '#CIRC!', NUM: '#NUM!' };
export class FErr { constructor(code) { this.code = code; } toString() { return this.code; } }
const isErr = (v) => v instanceof FErr;

export function colName(i) { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
export function colIndex(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
export const addr = (r, c) => colName(c) + (r + 1);
export function parseAddr(a) { const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(a); return m ? { r: +m[2] - 1, c: colIndex(m[1]) } : null; }

/* ---------- Tokenizer ---------- */
function tokenize(src) {
  const t = []; let i = 0;
  const refRe = /^(?:(?:'([^']+)'|([A-Za-z_][\w.]*))!)?(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?/;
  const colRangeRe = /^(?:(?:'([^']+)'|([A-Za-z_][\w.]*))!)?\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![\w(])/;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') { let j = i + 1, s = ''; while (j < src.length) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j++]; } t.push({ k: 'str', v: s }); i = j + 1; continue; }
    const rest = src.slice(i);
    let m = /^\d+(\.\d+)?([eE][+-]?\d+)?|^\.\d+/.exec(rest);
    if (m) { t.push({ k: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
    m = colRangeRe.exec(rest);
    if (m) { t.push({ k: 'range', sheet: m[1] || m[2], a: { r: 0, c: colIndex(m[3]) }, b: { r: 1048575, c: colIndex(m[4]) }, whole: true }); i += m[0].length; continue; }
    m = refRe.exec(rest);
    if (m && !/^[A-Za-z_][\w.]*\(/.test(rest.slice(0, m[0].length + 1).replace(/!.*/, '')) && !/^[\w.]*\(/.test(rest.slice(m[0].length))) {
      const sheet = m[1] || m[2]; const a = parseAddr(m[3]);
      if (m[4]) t.push({ k: 'range', sheet, a, b: parseAddr(m[4]) }); else t.push({ k: 'ref', sheet, a });
      i += m[0].length; continue;
    }
    m = /^[A-Za-z_][\w.]*/.exec(rest);
    if (m) {
      const w = m[0].toUpperCase(); i += m[0].length;
      if (src[i] === '(') t.push({ k: 'fn', v: w });
      else if (w === 'TRUE' || w === 'FALSE') t.push({ k: 'bool', v: w === 'TRUE' });
      else t.push({ k: 'name', v: w });
      continue;
    }
    m = /^(<=|>=|<>|[-+*/^&=<>%(),:;])/.exec(rest);
    if (m) { t.push({ k: 'op', v: m[0] === ';' ? ',' : m[0] }); i += m[0].length; continue; }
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
    if (tk.k === 'ref' || tk.k === 'range') return tk;
    if (tk.k === 'name') return tk;
    if (tk.k === 'fn') {
      expect('('); const args = [];
      if (!isOp(')')) { do { if (isOp(',') || isOp(')')) args.push({ k: 'empty' }); else args.push(cmp()); } while (isOp(',') && next()); }
      expect(')'); return { k: 'call', f: tk.v, args };
    }
    if (tk.k === 'op' && tk.v === '(') { const e = cmp(); expect(')'); return e; }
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
  PROPER: ([a]) => str(a).toLowerCase().replace(/\b\w/g, c => c.toUpperCase()),
  LEFT: ([a, n]) => str(a).slice(0, n === undefined ? 1 : num(n)), RIGHT: ([a, n]) => { const s = str(a), k = n === undefined ? 1 : num(n); return k ? s.slice(-k) : ''; },
  MID: ([a, s, n]) => str(a).substr(num(s) - 1, num(n)),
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
export const FUNCTION_NAMES = Object.keys(F).sort();

function textFmt(f) { if (/%/.test(f)) return 'percent'; if (/[dmy]/i.test(f)) return 'date'; if (/0\.00/.test(f)) return 'num2'; if (/0/.test(f)) return 'int'; return 'general'; }

/* ---------- Evaluator ---------- */
export function evaluate(ast, ctx) {
  switch (ast.k) {
    case 'num': case 'str': case 'bool': return ast.v;
    case 'empty': return '';
    case 'name': throw new FErr(ERR.NAME);
    case 'ref': return ctx.cell(ast.sheet, ast.a.r, ast.a.c);
    case 'range': return new Range(ctx.range(ast.sheet, ast.a, ast.b, ast.whole));
    case 'neg': return -num(evaluate(ast.e, ctx));
    case 'bin': {
      const l = evaluate(ast.l, ctx), r = evaluate(ast.r, ctx);
      const L = scalar(l), R = scalar(r);
      if (isErr(L)) throw L; if (isErr(R)) throw R;
      switch (ast.o) {
        case '+': return num(L) + num(R); case '-': return num(L) - num(R); case '*': return num(L) * num(R);
        case '/': { const d = num(R); if (d === 0) throw new FErr(ERR.DIV0); return num(L) / d; }
        case '^': return num(L) ** num(R); case '&': return str(L) + str(R);
        default: {
          let a = L, b = R;
          if (typeof a === 'string' && typeof b === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); }
          else if (a === '' || b === '') { if (typeof a === 'number' || typeof b === 'number') { a = a === '' ? 0 : a; b = b === '' ? 0 : b; } }
          switch (ast.o) { case '=': return a === b; case '<>': return a !== b; case '<': return a < b; case '>': return a > b; case '<=': return a <= b; case '>=': return a >= b; }
        }
      }
      break;
    }
    case 'call': {
      const name = ast.f.replace(/^_XLFN\./, '');
      if (name === 'IFERROR' || name === 'IFNA' || name === 'ISERROR' || name === 'ISERR' || name === 'ISNA') {
        try { const v = scalar(evaluate(ast.args[0], ctx)); if (isErr(v)) throw v; return name.startsWith('IS') ? false : v; }
        catch (e) { if (!(e instanceof FErr)) throw e; if (name === 'IFNA' && e.code !== ERR.NA) throw e; return name.startsWith('IS') ? true : evaluate(ast.args[1] || { k: 'str', v: '' }, ctx); }
      }
      if (name === 'IF') { const c = bool(scalar(evaluate(ast.args[0], ctx))); const br = c ? ast.args[1] : ast.args[2]; return br ? scalar(evaluate(br, ctx)) : c; }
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
const REF_RE = /(^|[^A-Za-z0-9_$.'!])((?:'[^']+'|[A-Za-z_][\w.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(])/g;
export function shiftFormula(f, dr, dc) {
  return mapOutsideStrings(f, (s) => s.replace(REF_RE, (m, pre, sh = '', ac, col, ar, row) => {
    let c = colIndex(col), r = +row - 1;
    if (!ac) c += dc; if (!ar) r += dr;
    if (c < 0 || r < 0) return pre + '#REF!';
    return pre + sh + ac + colName(c) + ar + (r + 1);
  }));
}
/** Adjust refs after inserting (delta>0) / deleting (delta<0) rows or cols at index `at` on sheet `sheetName`. */
export function adjustRefs(f, axis, at, delta, onSheet = true, sheetName = '') {
  return mapOutsideStrings(f, (s) => s.replace(REF_RE, (m, pre, sh = '', ac, col, ar, row) => {
    const target = sh ? sh.replace(/!$/, '').replace(/^'|'$/g, '') : null;
    if ((target && target !== sheetName) || (!target && !onSheet)) return m;
    let c = colIndex(col), r = +row - 1;
    if (axis === 'r') { if (delta < 0 && r >= at && r < at - delta) return pre + '#REF!'; if (r >= at) r += delta; }
    else { if (delta < 0 && c >= at && c < at - delta) return pre + '#REF!'; if (c >= at) c += delta; }
    return pre + sh + ac + colName(c) + ar + (r + 1);
  }));
}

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
    default: {
      if (Number.isInteger(v)) return String(v);
      const s = String(Math.round(v * 1e9) / 1e9);
      return s.length > 12 ? v.toPrecision(10).replace(/\.?0+$/, '') : s;
    }
  }
}
export { isErr, Range };
