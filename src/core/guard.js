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
