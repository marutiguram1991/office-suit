// Long documents: only what is near the screen is in the page, and nothing gets lost because of it.
import { describe, test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { PDFDocument } from 'pdf-lib';
import { start, stop, phone, DIR } from './device.mjs';

before(start); after(stop);
const scrollTo = async (p, sel, y) => { await p.page.evaluate(([s, y]) => { document.querySelector(s).scrollTop = y; }, [sel, y]); await p.wait(400); };

describe('Long documents', { concurrency: 2 }, () => {
test('a 3,000 row sheet: every row is reachable, editable and saved', async () => {
  const FILE = DIR + 'long.csv', rows = Array.from({ length: 3000 }, (_, i) => `${i + 1},Item ${i + 1},${i % 7}`);
  const p = await phone({ [FILE]: Buffer.from(rows.join('\n')) }); await p.open('long');
  const cell = (r, c) => p.page.locator(`td[data-r="${r}"][data-c="${c}"]`), inPage = () => p.page.locator('table.grid tr:not(.gap)').count();
  assert.ok(await inPage() < 120, 'few rows in the page');
  const seen = async (r) => { const b = await cell(r, 1).boundingBox(), g = await p.page.locator('.grid-wrap').boundingBox(); return !!b && b.y >= g.y && b.y < g.y + g.height; };
  for (const r of [1500, 2990, 40, 2200]) {
    await scrollTo(p, '.grid-wrap', r * 28 - 200);
    assert.ok(await seen(r), `row ${r + 1} is where it belongs`); assert.equal(await cell(r, 1).textContent(), `Item ${r + 1}`); assert.ok(await inPage() < 120);
  }
  await cell(2200, 1).click(); const i = p.page.locator('.fx-bar input'); await i.click(); await i.fill('changed');
  await scrollTo(p, '.grid-wrap', 0); await p.page.keyboard.press('Enter'); await p.wait(300);
  await scrollTo(p, '.grid-wrap', 2200 * 28 - 200); assert.equal(await cell(2200, 1).textContent(), 'changed');
  assert.deepEqual(p.errors, []); await p.close();
});

test('a 30 page PDF: far pages are let go, come back, and zoom keeps the place', async () => {
  const doc = await PDFDocument.create(); for (let i = 0; i < 30; i++) doc.addPage([420, 595]).drawText(`Page ${i + 1}`, { x: 40, y: 500 });
  const p = await phone({ [DIR + 'pages.pdf']: Buffer.from(await doc.save()) }); await p.open('pages');
  const drawn = () => p.page.evaluate(() => [...document.querySelectorAll('.pdf-page')].filter(e => e.querySelector('canvas.base')).map(e => +e.dataset.i));
  const settle = async (i) => { await p.page.waitForFunction((i) => document.querySelector(`.pdf-page[data-i="${i}"] canvas.base`), i, { timeout: 8000 }); await p.wait(500); };
  await settle(0);
  const step = await p.page.evaluate(() => { const [a, b] = document.querySelectorAll('.pdf-page'); return b.offsetTop - a.offsetTop; });
  await scrollTo(p, '.pdf-scroll', step * 20); await settle(20); assert.ok(!(await drawn()).includes(0), 'page 1 is let go'); assert.ok((await drawn()).length < 14);
  assert.equal(await p.page.locator('.pdf-pagebadge').textContent(), '21 / 30');
  await p.page.click('[data-z="+"]'); await p.wait(900); assert.equal(await p.page.locator('.zl').textContent(), '125%'); assert.equal(await p.page.locator('.pdf-pagebadge').textContent(), '21 / 30');
  await p.page.click('[data-z=fit]'); await p.wait(600); await scrollTo(p, '.pdf-scroll', 0); await settle(0);
  assert.deepEqual(p.errors, []); await p.close();
});

test('a phone with 900 documents: the list opens at once, grows on scrolling and keeps its place', async () => {
  const disk = {}; for (let i = 0; i < 900; i++) disk[`${DIR}Report ${String(i).padStart(3, '0')}.csv`] = Buffer.from(`a,${i}`);
  const p = await phone(disk), rows = () => p.page.locator('.file-row').count(), SCREEN = '#app > .screen:not(.screen-ghost)';
  await p.page.getByText('On phone', { exact: true }).first().click(); await p.wait(150);
  assert.ok(await rows() < 60, 'a first screenful'); await p.wait(700);
  const n0 = await rows(); assert.ok(n0 > 14, 'more rows follow');
  await scrollTo(p, SCREEN, 1e6); await p.wait(500); assert.ok(await rows() > n0, 'and more on scrolling');
  const top = await p.page.evaluate(s => document.querySelector(s).scrollTop, SCREEN);
  await p.page.evaluate(() => [...document.querySelectorAll('.file-row')].find(r => { const b = r.getBoundingClientRect(); return b.top > 200 && b.top < 500; }).click());
  await p.page.waitForSelector('.editor .grid-wrap'); await p.wait(1000); await p.back();
  assert.ok(Math.abs(await p.page.evaluate(s => document.querySelector(s).scrollTop, SCREEN) - top) < 5, 'back where it was');
  await p.page.locator('#q').fill('Report 777'); await p.wait(300); assert.equal(await rows(), 1);
  assert.deepEqual(p.errors, []); await p.close();
});
});
