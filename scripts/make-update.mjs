// After `vite build`: writes dist/update-manifest.json and copies the build to update/v<version>/,
// then points update/latest.json at it. Commit + push the update/ folder to publish the update.
import { readFileSync, writeFileSync, readdirSync, statSync, mkdirSync, cpSync, rmSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { join, relative } from 'node:path';
const root = new URL('..', import.meta.url).pathname;
const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'));
const dist = join(root, 'dist');
const walk = (d) => readdirSync(d).flatMap(n => { const p = join(d, n); return statSync(p).isDirectory() ? walk(p) : [p]; });
const files = walk(dist).filter(p => !p.endsWith('update-manifest.json')).map(p => ({ p: relative(dist, p).split('\\').join('/'), h: createHash('sha1').update(readFileSync(p)).digest('hex'), s: statSync(p).size }));
writeFileSync(join(dist, 'update-manifest.json'), JSON.stringify({ version: pkg.version, files }, null, 1));
if (process.argv.includes('--manifest-only')) process.exit(0);
const notes = process.argv.slice(2).filter(a => !a.startsWith('--')).join(' ');
const out = join(root, 'update'), dirName = 'v' + pkg.version;
rmSync(join(out, dirName), { recursive: true, force: true });
mkdirSync(out, { recursive: true });
cpSync(dist, join(out, dirName), { recursive: true });
const prev = existsSync(join(out, 'latest.json')) ? JSON.parse(readFileSync(join(out, 'latest.json'), 'utf8')) : {};
writeFileSync(join(out, 'latest.json'), JSON.stringify({ ...prev, version: pkg.version, dir: dirName, notes, date: new Date().toISOString() }, null, 2));
console.log(`update/${dirName} ready (${files.length} files). Notes: ${notes || '-'}`);
