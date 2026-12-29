// Flash Fill: learn how a column is made from the cells next to it, from one or two examples typed by hand,
// and fill the rest. A program is a list of pieces; each piece is fixed text or a part of a cell
// (whole cell, a word, a number, the part before/after "@", or a first letter), in some letter case.

const WORD = /[\p{L}\p{N}]+/gu, NUM = /\d+(?:[.,]\d+)?/g;
const words = (s) => s.match(WORD) || [], nums = (s) => s.match(NUM) || [];
const pick = (a, i) => (i < 0 ? a[a.length + i] : a[i]) ?? '';
const title = (s) => s.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (m, a, b) => a + b.toUpperCase());

// Every way of taking part of a cell. Order = preference when two programs explain the examples equally well.
const EXTRACT = [
  ['whole', (s) => s.trim()],
  // first and last word before the middle ones: "Patil" in "Ramesh Patil" means the surname, also in "Anil Kumar Joshi"
  ['w0', (s) => pick(words(s), 0)], ['w-1', (s) => pick(words(s), -1)],
  ...[1, 2, 3].map(i => ['w' + i, (s) => pick(words(s), i)]), ['w-2', (s) => pick(words(s), -2)],
  ...[0, 1, 2].map(i => ['i' + i, (s) => pick(words(s), i).slice(0, 1)]),
  ['i-1', (s) => pick(words(s), -1).slice(0, 1)],
  ['n0', (s) => pick(nums(s), 0)], ['n1', (s) => pick(nums(s), 1)], ['n-1', (s) => pick(nums(s), -1)],
  ['digits', (s) => s.replace(/\D/g, '')],
  ['pre@', (s) => (s.includes('@') ? s.split('@')[0].trim() : '')], ['post@', (s) => (s.includes('@') ? s.split('@').slice(1).join('@').trim() : '')],
  ['rest1', (s) => { const w = words(s); if (w.length < 2) return ''; const i = s.indexOf(w[1]); return s.slice(i).trim(); }],
];
const CASES = [['as', (x) => x], ['up', (x) => x.toUpperCase()], ['low', (x) => x.toLowerCase()], ['title', title]];

const atomValue = (a, row) => a.cs(a.ex(row[a.col] ?? ''));

/** All programs (up to a limit) that turn this row into out. */
function programsFor(row, out, cols) {
  const atoms = [];
  for (const col of cols) {
    if (!(row[col] ?? '').trim()) continue;
    EXTRACT.forEach(([en, ex], ei) => CASES.forEach(([cn, cs], ci) => atoms.push({ col, en, ex, cn, cs, rank: ei * 4 + ci })));
  }
  const found = [], LIMIT = 4000;
  const memo = new Map(); // position → atoms that match there
  const at = (i) => {
    if (memo.has(i)) return memo.get(i);
    const rest = out.slice(i), seen = new Set(), list = [];
    for (const a of atoms) { const v = atomValue(a, row); if (!v || !rest.startsWith(v)) continue; const sig = a.col + '|' + a.en + '|' + a.cn; if (!seen.has(sig)) { seen.add(sig); list.push([a, v.length]); } }
    list.sort((x, y) => y[1] - x[1] || x[0].rank - y[0].rank);
    memo.set(i, list); return list;
  };
  const walk = (i, prog, depth) => {
    if (found.length >= LIMIT) return;
    if (i === out.length) { found.push(prog.slice()); return; }
    if (depth > 8) return;
    for (const [a, len] of at(i)) { prog.push({ atom: a }); walk(i + len, prog, depth + 1); prog.pop(); }
    // fixed text: up to the next place where a part of a cell matches
    if (prog.length && prog[prog.length - 1].text != null) return;
    let tries = 0;
    for (let j = i + 1; j <= out.length && tries < 4; j++) {
      if (j < out.length && !at(j).length) continue;
      tries++; prog.push({ text: out.slice(i, j) }); walk(j, prog, depth + 1); prog.pop();
    }
  };
  walk(0, [], 0);
  return found;
}

const run = (prog, row) => {
  let s = '';
  for (const p of prog) { if (p.text != null) { s += p.text; continue; } const v = atomValue(p.atom, row); if (!v) return null; s += v; }
  return s;
};
const NUMERIC = /^(n0|n1|n-1|digits)$/;
const cost = (prog, row) => prog.reduce((n, p) => {
  if (p.text != null) return n + 3 + p.text.length * 0.5;
  const v = atomValue(p.atom, row), numericPiece = /^\d+([.,]\d+)?$/.test(v);
  return n + 1 + p.atom.rank / 200 + (numericPiece && !NUMERIC.test(p.atom.en) ? 0.6 : 0); // a number is taken as a number
}, 0);

/** examples: [{ row: { col: text }, out }], returns a program or null. */
export function learn(examples, cols) {
  if (!examples.length) return null;
  const [first, ...more] = examples;
  let progs = programsFor(first.row, first.out, cols).filter(p => p.some(x => x.atom)); // pure fixed text is not a pattern
  progs = progs.filter(p => more.every(e => run(p, e.row) === e.out));
  if (!progs.length) return null;
  progs.sort((a, b) => cost(a, first.row) - cost(b, first.row));
  return progs[0];
}
export const apply = (prog, row) => run(prog, row);
/** A short description, for the toast. */
export function describe(prog, colName) {
  return prog.map(p => (p.text != null ? JSON.stringify(p.text) : `${colName(p.atom.col)}:${p.atom.en}${p.atom.cn === 'as' ? '' : '/' + p.atom.cn}`)).join(' + ');
}
