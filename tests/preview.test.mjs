// The pictures on Home must never show, or leave behind, what belongs in the Private folder.
import { describe, test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { start, stop, phone, fixture, DIR } from './device.mjs';

before(start); after(stop);
const keys = (p) => p.page.evaluate(() => new Promise(r => { const q = indexedDB.open('officemate'); q.onsuccess = () => { const k = q.result.transaction('files').objectStore('files').getAllKeys(); k.onsuccess = () => r(k.result.filter(x => /^th_/.test(x))); }; }));
const cards = (p) => p.page.locator('.cont-card').count();

describe('Pictures of recent files', { concurrency: 2 }, () => {
test('an opened file gets a card that opens it again; deleting the file deletes the picture', async () => {
  const p = await phone({ [DIR + 'rich.xlsx']: fixture('rich.xlsx') }); await p.open('rich'); await p.wait(2500); await p.back();
  await p.page.getByText('Recent', { exact: true }).first().click(); await p.wait(700);
  assert.equal(await cards(p), 1); assert.equal(await p.page.evaluate(() => document.querySelector('.cont-pic img').naturalWidth), 280);
  await p.page.locator('.cont-card').click(); await p.page.waitForSelector('.editor .grid-wrap'); await p.wait(1000); await p.back();
  await p.page.evaluate(() => window.__om && localStorage.setItem('om_trash_v1', JSON.stringify(JSON.parse(localStorage.om_recent_v1).map(f => ({ ...f, deletedAt: 1 })))));
  await p.page.evaluate(() => localStorage.setItem('om_recent_v1', '[]')); await p.page.reload(); await p.wait(4500); // older than 30 days: cleared on start
  assert.deepEqual(await keys(p), []); assert.deepEqual(p.errors, []); await p.close();
});

test('moving a file to the Private folder removes its picture, and opening it there makes none', async () => {
  const p = await phone({ [DIR + 'rich.docx']: fixture('rich.docx') }); await p.open('rich'); await p.wait(2500); await p.back();
  await p.page.getByText('Recent', { exact: true }).first().click(); await p.wait(600); assert.equal((await keys(p)).length, 1);
  await p.page.locator('.file-row .more').first().click(); await p.wait(500); await p.page.locator('.sheet-item', { hasText: 'Private folder' }).click(); await p.wait(700);
  const pin = async () => { for (const c of '1234') await p.page.locator(`.lock-screen:not(.out) [data-n="${c}"]`).click(); await p.page.locator('.lk-ok').click(); await p.wait(500); };
  await pin(); await pin(); await p.page.locator('.dialog-actions button', { hasText: 'Move' }).click({ timeout: 5000 }); await p.wait(2500);
  assert.deepEqual(await keys(p), []); assert.equal(await cards(p), 0);
  await p.page.evaluate(() => document.querySelector('.bottom-nav [data-t=files]').click()); await p.wait(900); await p.page.locator('#privBtn').click(); await p.wait(900);
  await p.page.locator('.file-row').first().click(); await p.page.waitForSelector('.editor .doc-page'); await p.wait(3500); await p.back();
  assert.deepEqual(await keys(p), []); assert.deepEqual(p.errors, []); await p.close();
});
});
