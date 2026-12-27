// Insert / delete rows and columns in the sheet model. Used by the editor, and again when a save replays
// the same edits on the original file (see xlsx-patch.js).
import { adjustRefs, adjustSpan, renameRefs } from './formula.js';

const isF = (v) => typeof v === 'string' && v[0] === '=';
/** Change every formula of these sheets. `f` is the text as the file had it, `cf` the formula a stored result belongs to. */
function eachFormula(sheets, fn) {
  for (const sh of sheets) for (const k in sh.cells) {
    const cl = sh.cells[k]; if (!isF(cl.v)) continue;
    cl.v = fn(cl.v, sh); if (cl.cf) cl.cf = fn(cl.cf, sh); if (cl.f) cl.f = fn(cl.f, sh);
  }
}

/** n > 0 inserts n lines at `at`, n < 0 deletes them. axis: 'r' | 'c'. */
export function shiftLines(sheets, S, axis, at, n) {
  const lines = (obj) => { const out = {}; for (const k in obj) { const x = adjustSpan(+k, +k, at, n); if (x) out[x[0]] = obj[k]; } return out; };
  const cells = {};
  for (const k in S.cells) {
    const p = k.split(',').map(Number), i = axis === 'r' ? 0 : 1, x = adjustSpan(p[i], p[i], at, n);
    if (x) { p[i] = x[0]; cells[p.join(',')] = S.cells[k]; }
  }
  S.cells = cells;
  eachFormula(sheets, (f, sh) => adjustRefs(f, axis, at, n, sh === S, S.name));

  const [lo, hi] = axis === 'r' ? ['r1', 'r2'] : ['c1', 'c2'];
  const area = (g) => { const x = adjustSpan(g[lo], g[hi], at, n); return x && { ...g, [lo]: x[0], [hi]: x[1] }; };
  const rules = (list) => list.map(rule => { const g = area(rule.g); return g && { ...rule, g }; }).filter(Boolean);
  S.merges = S.merges.map(area).filter(m => m && (m.r2 > m.r1 || m.c2 > m.c1));
  S.cf = rules(S.cf); S.dv = rules(S.dv);
  if (axis === 'r') { S.hidR = lines(S.hidR); S.rowH = lines(S.rowH); } else { S.hidC = lines(S.hidC); S.colW = lines(S.colW); }
  if (S.filter) {
    const f = area({ r1: S.filter.r, r2: S.filter.r2 ?? S.filter.r, c1: S.filter.c1, c2: S.filter.c2 });
    S.filter = f && { r: f.r1, r2: f.r2, c1: f.c1, c2: f.c2, cols: axis === 'c' ? lines(S.filter.cols) : { ...S.filter.cols } };
  }
}

export function renameSheet(sheets, S, name) {
  const from = S.name; S.name = name;
  eachFormula(sheets, (f) => renameRefs(f, from, name));
}
