// Editing a presentation made elsewhere must keep everything the app has no screen for.
import { describe, test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { start, stop, phone, fixture, DIR } from './device.mjs';

const FILE = DIR + 'rich.pptx';
before(start); after(stop);

/** Open the fixture, run the edits, save, and hand back a reader for the saved file. */
async function edit(edits, name) {
  const p = await phone({ [FILE]: fixture('rich.pptx') });
  await p.open('rich');
  const item = (t) => p.page.locator('.ppt-main .stage-holder .el', { hasText: t }).first();
  const x = {
    ...p, item, slide: async (i) => { await p.page.locator('.thumb-slide').nth(i).click(); await p.wait(300); },
    /** Tap once to select, again to type. */
    tap: async (l) => { const b = await l.boundingBox(); await p.page.mouse.click(b.x + b.width / 2, b.y + b.height / 2); await p.wait(500); },
    menu: async (i, label) => { if (!(await p.page.locator('.thumb-slide').nth(i).getAttribute('class')).includes('on')) await x.slide(i); await p.page.locator('.thumb-slide').nth(i).click(); await p.wait(400); await p.page.locator('.sheet-item', { hasText: label }).first().click(); await p.wait(400); },
    ribbon: async (tab, label) => { const t = p.page.locator('.ribbon-tabs button', { hasText: new RegExp(`^${tab}$`) }); if (!(await t.getAttribute('class'))?.includes('on')) await t.click(); await p.wait(250); await p.page.locator('.ribbon button', { hasText: new RegExp(`^${label}$`) }).first().evaluate(b => b.click()); await p.wait(400); },
  };
  await edits(x); await p.save();
  assert.equal(await p.dialog(), '', 'no question about lost parts'); assert.deepEqual(p.errors, []); assert.equal(Object.keys(p.disk).length, 1, 'saved in place');
  if (process.env.OM_OUT) fs.writeFileSync(`${process.env.OM_OUT}/${name}.pptx`, p.disk[FILE]);
  const zip = await JSZip.loadAsync(p.disk[FILE]), read = (n) => zip.file(n).async('string'); await p.close();
  // every relationship leads somewhere, every id is used once
  for (const n of Object.keys(zip.files).filter(f => f.endsWith('.rels'))) for (const m of (await read(n)).matchAll(/<Relationship [^>]*>/g)) if (!/TargetMode="External"/.test(m[0])) { const t = /Target="([^"]*)"/.exec(m[0])[1], base = n.replace(/_rels\/[^/]*$/, ''), path = new URL(t, 'http://x/' + base).pathname.slice(1); assert.ok(zip.file(path), `${n} → ${t}`); }
  const pres = await read('ppt/presentation.xml'), rels = await read('ppt/_rels/presentation.xml.rels');
  const slides = await Promise.all([...pres.match(/<p:sldIdLst>.*<\/p:sldIdLst>/s)[0].matchAll(/r:id="([^"]+)"/g)].map(m => { const r = [...rels.matchAll(/<Relationship [^>]*>/g)].map(q => q[0]).find(q => q.includes(`Id="${m[1]}"`)), t = /Target="([^"]*)"/.exec(r)[1]; return read(t[0] === '/' ? t.slice(1) : 'ppt/' + t); }));
  for (const s of slides) { const ids = [...s.matchAll(/cNvPr id="(\d+)"/g)].map(m => m[1]); assert.equal(new Set(ids).size, ids.length, 'shape numbers are unique'); for (const m of s.matchAll(/spid="(\d+)"/g)) assert.ok(ids.includes(m[1]), 'animation has its shape'); }
  return { zip, read, slides, names: Object.keys(zip.files) };
}

describe('PowerPoint', { concurrency: 4 }, () => {
test('typing in a title leaves the rest as it was', async () => {
  const f = await edit(async (p) => { await p.tap(p.item('Yearly')); await p.tap(p.item('Yearly')); await p.page.keyboard.insertText(' २०२७'); }, 'type');
  assert.match(f.slides[0], /Yearly plan २०२७/); assert.match(f.slides[0], /type="title"/);
  for (const s of ['<p:wipe dir="d"/>', '<p:timing', '<p:grpSp>', '<a:custGeom>', '<a:gradFill', 'FF0000']) assert.ok(f.slides[0].includes(s), s);
  assert.ok(f.names.some(n => /charts\/chart/.test(n))); assert.match(f.slides[1], /<a:tbl>/); assert.match(f.slides[1], /<a:srcRect l="25000"/); assert.match(await f.read('ppt/notesSlides/notesSlide1.xml'), /MYNOTES/);
});
test('moving a shape in a group, deleting an animated shape', async () => {
  const f = await edit(async (p) => {
    const b = await p.item('G1').boundingBox(), m = p.page.mouse; await m.move(b.x + 6, b.y + 6); await m.down(); await m.move(b.x - 14, b.y + 6, { steps: 4 }); await m.up(); await p.wait(200);
    await p.tap(p.page.locator('.stage-holder .el svg path[d]').first()); await p.ribbon('Arrange', 'Delete');
  }, 'move');
  assert.match(f.slides[0], /<p:grpSp>/); assert.doesNotMatch(f.slides[0], /custGeom/); assert.equal((f.slides[0].match(/<p:spTgt/g) || []).length, 1); assert.match(f.slides[0], /G1/);
});
test('a table cell and chart data', async () => {
  const f = await edit(async (p) => {
    await p.slide(1); const cell = p.page.locator('.stage-holder .om-tbl td', { hasText: 't11' }); await p.tap(cell); await p.tap(cell);
    await p.page.evaluate(() => { const td = [...document.querySelectorAll('.stage-holder .om-tbl td')].find(x => x.textContent === 't11'), r = document.createRange(); r.selectNodeContents(td); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }); await p.page.keyboard.insertText('बदल');
    const c = p.page.locator('.stage-holder .el:has(svg.chart)'); await p.tap(c); await p.tap(c); await p.page.locator('.dialog textarea').fill(', 2025, 2026\nQ1, 99, 16\nQ2, 19, 22\nQ3, 15, 20'); await p.page.locator('.dialog-actions button', { hasText: 'Update' }).click(); await p.wait(400);
  }, 'table');
  assert.match(f.slides[1], /<a:tbl>.*बदल.*<\/a:tbl>/s); assert.match(f.slides[1], /tableStyleId/); assert.match(f.slides[1], /t22/);
  const charts = f.names.filter(n => /ppt\/charts\/[^/]+\.xml$/.test(n)); assert.equal(charts.length, 1, 'the old chart is gone'); assert.match(await f.read(charts[0]), /<c:v>99<\/c:v>/); assert.equal(f.names.filter(n => /embeddings\/.*xlsx/.test(n)).length, 1);
});
test('new, copied, moved and deleted slides', async () => {
  const f = await edit(async (p) => {
    await p.menu(1, 'Duplicate'); await p.menu(3, 'Delete'); await p.menu(0, 'Move right'); await p.ribbon('Home', 'New slide'); await p.page.locator('.sheet-item', { hasText: 'Title and content' }).click(); await p.wait(400);
    await p.ribbon('Insert', 'Table'); await p.page.locator('.dialog-actions button', { hasText: 'Insert' }).click(); await p.wait(400);
  }, 'slides');
  assert.equal(f.slides.length, 4); assert.match(f.slides[0], /Numbers/); assert.match(f.slides[1], /Yearly/); assert.match(f.slides[2], /<a:tbl>/); assert.match(f.slides[3], /Numbers/);
  assert.equal(f.names.filter(n => /ppt\/charts\/[^/]+\.xml$/.test(n)).length, 2, 'the copy has its own chart'); assert.ok(!f.slides.some(s => /Last slide/.test(s)));
});
test('a presentation made in the app', async () => {
  const p = await phone({});
  await p.page.evaluate(() => window.__om.openEditor('ppt', { template: { theme: 'ocean', slides: [{ layout: 'title', title: 'माझे सादरीकरण' }, { layout: 'content', title: 'यादी', body: 'एक\nदोन' }] }, name: 'mine.pptx' })); await p.page.waitForSelector('.editor'); await p.wait(800);
  const tool = async (tab, label) => { await p.page.locator('.ribbon-tabs button', { hasText: new RegExp(`^${tab}$`) }).click(); await p.wait(250); await p.page.locator('.ribbon button', { hasText: new RegExp(`^${label}$`) }).first().evaluate(b => b.click()); await p.wait(400); await p.page.locator('.dialog-actions button', { hasText: 'Insert' }).click(); await p.wait(400); };
  await tool('Insert', 'Chart'); await p.page.locator('.thumb-slide').nth(1).click(); await p.wait(300); await tool('Insert', 'Table');
  const see = () => p.page.evaluate(() => [...document.querySelectorAll('.thumbs .thumb-slide .stage')].map(s => [s.innerText.replace(/\s+/g, ' ').trim(), s.querySelectorAll('svg.chart').length, s.querySelectorAll('table td').length, getComputedStyle(s).backgroundColor].join('|')));
  await p.wait(500); const was = await see(); await p.save(); await p.back(); await p.wait(500);
  for (let i = 0; i < 2; i++) { await p.openRecent(); assert.deepEqual(await see(), was); await p.rename('mine' + i); await p.save(); await p.back(); await p.wait(400); }
  assert.deepEqual(p.errors, []); await p.close();
});
test('settings of the app come back, on top of the original', async () => {
  const f = await edit(async (p) => { await p.tap(p.item('Yearly')); await p.ribbon('Animations', 'Zoom'); await p.ribbon('Transitions', 'Push'); await p.back(); await p.wait(600); await p.openRecent(); assert.equal(await p.page.locator('.stage-holder .anim-badge').count(), 1); await p.tap(p.item('Yearly')); await p.tap(p.item('Yearly')); await p.page.keyboard.insertText('!'); }, 'meta');
  assert.match(f.slides[0], /<p:push/); assert.doesNotMatch(f.slides[0], /<p:wipe/); assert.match(f.slides[0], /Yearly plan!/); assert.match(f.slides[0], /<p:timing/);
});
});
