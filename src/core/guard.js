/** Runs a spreadsheet parse and undoes prototype pollution by a crafted file (CVE-2023-30533 in SheetJS 0.18). */
export function guardedParse(fn) {
  const P = Object.prototype, before = new Set(Reflect.ownKeys(P));
  let bad = false, out;
  try { out = fn(); } finally {
    for (const k of Reflect.ownKeys(P)) if (!before.has(k)) { delete P[k]; bad = true; }
  }
  if (bad) throw new Error('This spreadsheet is damaged or unsafe');
  return out;
}

/** opts.cfb: only take the streams out of an old Office file (.doc) → { name: bytes }. Otherwise a workbook. */
export function parse(XLSX, data, opts) {
  if (!opts.cfb) return XLSX.read(data, opts);
  const f = XLSX.CFB.read(new Uint8Array(data), { type: 'array' }), out = {};
  f.FileIndex.forEach((e, i) => { if (e.type === 2 && /^Root Entry\/[^/]+$/.test(f.FullPaths[i])) out[e.name] = Uint8Array.from(e.content || []); });
  return out;
}
