// Editing a workbook made elsewhere must keep everything the app has no screen for.
import { describe, test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { start, stop, phone, fixture, DIR } from './device.mjs';

const FILE = DIR + 'rich.xlsx', SHEET = 'xl/worksheets/sheet1.xml', T = 'xl/worksheets/sheet2.xml';
before(start); after(stop);

/** Open the fixture, run the edits, save, and hand back a reader for the saved file. */
async function edit(edits) {
  const p = await phone({ [FILE]: fixture('rich.xlsx') });
  await p.open('rich');
  const cell = async (a, v) => {
    const [, c, r] = /([A-Z])(\d+)/.exec(a); await p.page.locator(`td[data-r="${r - 1}"][data-c="${c.charCodeAt(0) - 65}"]`).click(); await p.wait(150);
    if (v == null) return;
    const i = p.page.locator('.fx-bar input'); await i.click(); await i.fill(v); await p.page.keyboard.press('Enter'); await p.wait(250);
  };
  const tab = async (i, menu) => { const t = p.page.locator('button.tab').nth(i); if (!(await t.getAttribute('class')).includes('on')) { await t.click(); await p.wait(300); } if (menu) { await t.click(); await p.wait(400); await p.page.locator('.sheet-item', { hasText: menu }).click(); await p.wait(350); } };
  await edits({ ...p, cell, tab });
  await p.save();
  assert.equal(await p.dialog(), '', 'no question about lost parts'); assert.deepEqual(p.errors, []);
  assert.equal(Object.keys(p.disk).length, 1, 'saved in place');
  const zip = await JSZip.loadAsync(p.disk[FILE]), before = await JSZip.loadAsync(fixture('rich.xlsx'));
  for (const n of Object.keys(before.files)) if (!/calcChain/.test(n) && !/sheet3/.test(n)) assert.ok(zip.file(n), n + ' is still there');
  await p.close();
  const read = (n) => zip.file(n).async('string');
  return { read, value: async (a, s = SHEET) => { const x = await read(s), m = new RegExp(`<c r="${a}"[^>]*?(?:/>|>(.*?)</c>)`).exec(x)?.[1] || ''; return /<(?:v|t)[^>]*>([^<]*)<\/(?:v|t)>/.exec(m)?.[1]; }, formula: async (a, s = SHEET) => new RegExp(`<c r="${a}"[^>]*?><f[^>]*>(.*?)</f>`).exec(await read(s))?.[1] };
}

describe('Excel', { concurrency: 4 }, () => {
test('typing a value updates totals and keeps the rest', async () => {
  const f = await edit(async (p) => { await p.cell('B3', '50'); await p.cell('G5', 'नवीन'); });
  assert.equal(await f.value('B3'), '50'); assert.equal(await f.value('G5'), 'नवीन');
  assert.equal(await f.value('D3'), '1500'); assert.equal(await f.value('D10'), '3440');
  assert.equal(await f.value('G1'), '82', 'named range'); assert.equal(await f.value('E1', T), '3522', 'other sheet');
  const x = await f.read(SHEET);
  for (const s of ['conditionalFormatting sqref="B2:B8"', 'dataValidation ', 'ySplit="1"', 'orientation="landscape"', 'HEADER', '<drawing', 'legacyDrawing']) assert.ok(x.includes(s), s);
  assert.match(await f.read('xl/styles.xml'), /theme="4"/); assert.match(await f.read('xl/workbook.xml'), /state="hidden"/);
});

test('inserted lines move charts, rules, names and notes along', async () => {
  const f = await edit(async (p) => { await p.cell('B4'); await p.tool('Insert', 'Row above'); await p.cell('B4', '9'); await p.cell('C2'); await p.tool('Insert', 'Column left'); });
  const x = await f.read(SHEET);
  for (const s of ['conditionalFormatting sqref="B2:B9"', 'sqref="F2:F9"', 'mergeCell ref="A13:D13"']) assert.ok(x.includes(s), s);
  assert.match(x, /<hyperlink [^>]*ref="A5"/);
  assert.equal(await f.formula('E11'), 'SUM(E2:E9)'); assert.equal(await f.formula('E5'), 'B5*D5', 'shared formula');
  assert.match(await f.read('xl/workbook.xml'), /\$B\$2:\$B\$9/);
  assert.match(await f.read('xl/charts/chart1.xml'), /\$B\$2:\$B\$9/); assert.match(await f.read('xl/charts/chart2.xml'), /\$E\$2:\$E\$9/);
  assert.match(await f.read('xl/drawings/drawing1.xml'), /col>8</);
});

test('deleting the last row of a range shortens the range', async () => {
  const f = await edit(async (p) => { await p.cell('B8'); await p.tool('Insert', 'Delete row'); });
  assert.equal(await f.formula('D9'), 'SUM(D2:D7)'); assert.equal(await f.value('D9'), '1390');
});

test('renaming, moving, copying and deleting sheets', async () => {
  const f = await edit(async (p) => {
    await p.tab(0, 'Rename'); await p.page.locator('.dialog input').fill("My 'x'"); await p.page.keyboard.press('Enter'); await p.wait(400);
    await p.tab(0, 'Move right'); await p.tab(1, 'Duplicate'); await p.tab(3, 'Delete'); await p.button('Delete'); await p.wait(300);
  });
  const names = [...(await f.read('xl/workbook.xml')).matchAll(/<sheet [^>]*name="([^"]*)"/g)].map(m => m[1].replace(/&apos;/g, "'"));
  assert.deepEqual(names, ['T', "My 'x'", "My 'x' (2)"]);
  assert.match(await f.read('xl/charts/chart1.xml'), /'My ''x'''!\$B\$2/); assert.match(await f.formula('E1', T), /'My ''x'''!D10/);
});

test('table headers stay in step with the cells', async () => {
  const f = await edit(async (p) => { await p.tab(1); await p.cell('B1', 'Amount'); await p.cell('C2'); await p.tool('Insert', 'Column left'); });
  const t = await f.read('xl/tables/table1.xml');
  assert.deepEqual([...t.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map(m => m[1]), ['Item', 'Amount', 'Column1', 'X']); assert.match(t, /ref="A1:D5"/);
  assert.equal(await f.value('C1', T), 'Column1'); assert.equal(await f.formula('F2', T), 'SUM(Tab1[Amount])');
  assert.equal(await f.value('D2'), '40', 'results on the other sheet are right');
});
test('a crafted file cannot freeze the app (CVE-2024-22363)', async () => {
  const z = await JSZip.loadAsync(fixture('rich.xlsx')); z.file('xl/styles.xml', '<!--'.repeat(400000));
  const p = await phone({ [FILE]: await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }) });
  await p.page.evaluate(() => { window.__om.renderShell(); window.beats = 0; setInterval(() => window.beats++, 100); });
  await p.page.getByText('On phone', { exact: true }).first().click(); await p.wait(500);
  await p.page.locator('.file-row', { hasText: 'rich' }).first().click(); await p.wait(1500);
  const a = await p.page.evaluate(() => window.beats); await p.wait(3000);
  assert.ok(await p.page.evaluate(() => window.beats) - a > 15, 'the screen stays alive'); assert.equal(await p.page.locator('.fx-bar').count(), 0, 'still reading');
  await p.close();
});
});
