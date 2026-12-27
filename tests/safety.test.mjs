// The person's files are never damaged behind their back, and a document cannot run code.
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { start, stop, phone, fixture, DIR } from './device.mjs';
before(start); after(stop);

/** rich.xlsx in the "strict" variant, which the app reads but cannot edit in place. */
async function strict() {
  const zip = await JSZip.loadAsync(fixture('rich.xlsx'));
  for (const n of Object.keys(zip.files)) if (/^xl\/(workbook|styles|sharedStrings|worksheets\/sheet\d+)\.xml$/.test(n)) zip.file(n, (await zip.file(n).async('string')).replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main'));
  return zip.generateAsync({ type: 'nodebuffer' });
}
const book = await strict(), at = DIR + 'strict.xlsx';
const edited = async () => { const p = await phone({ [at]: book }); await p.open('strict'); await p.rename('Q'); return p; };

test('a file the app cannot keep whole: autosave leaves it alone, "Save a copy" makes a second file', async () => {
  const p = await edited(); await p.wait(5000); assert.ok(p.disk[at].equals(book), 'autosave did not touch it');
  await p.back(); assert.match(await p.dialog(), /parts OfficeMate cannot save/); await p.button('Save a copy'); await p.wait(1500);
  assert.ok(p.disk[at].equals(book)); assert.equal(Object.keys(p.disk).length, 2); await p.close();
});
test('"Replace" overwrites, and the original can be brought back', async () => {
  const p = await edited(); await p.page.click('[data-a=save]'); await p.button('Replace'); await p.wait(1500); assert.ok(!p.disk[at].equals(book));
  await p.back(); await p.openRecent(); await p.page.click('[data-a=more]'); await p.wait(400); await p.page.locator('.sheet-item', { hasText: 'Restore original' }).click(); await p.button('Restore'); await p.wait(2000);
  assert.ok(p.disk[at].equals(book)); await p.close();
});
test('looking at a CSV writes nothing; editing it does not replace a workbook of the same name', async () => {
  const csv = Buffer.from('a,b\n1,2\n'), other = fixture('rich.xlsx'), p = await phone({ [DIR + 'plain.csv']: csv, [DIR + 'plain.xlsx']: other });
  await p.open('plain.csv'); await p.wait(4500); await p.back(); assert.equal(Object.keys(p.disk).length, 2);
  await p.open('plain.csv'); await p.rename('plain'); await p.wait(5000); assert.ok(p.disk[DIR + 'plain.xlsx'].equals(other)); await p.close();
});
for (const name of ['evil.html', 'evil.pptx', 'evil.xlsx']) test(`${name} runs no code`, async () => {
  const p = await phone();
  p.page.evaluate(([n, b]) => window.__om.openFile(new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], n)), [name, fixture(name).toString('base64')]).catch(() => {});
  await p.wait(4000); if (name === 'evil.html') for (const s of ['#aa', '#bb']) await p.page.click(s, { force: true, timeout: 1000 }).catch(() => {}); await p.wait(500);
  const r = await p.page.evaluate(() => ({ ran: window.__pwn, added: Object.keys(Object.prototype), handlers: document.querySelectorAll('td[onclick]').length }));
  assert.deepEqual(r, { ran: undefined, added: [], handlers: 0 }); await p.close();
});
