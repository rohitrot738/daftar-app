// Files that another app opens with ours, as WhatsApp and Gmail do.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, dialog, fixture, isHome, newPhoneForEachTest, page, phone, ready, says, startNew, write } from '../support/app.mjs';

newPhoneForEachTest();

const PASSED = { writable: false, passing: true };
const pass = async (name, bytes = fixture('sample.docx')) => {
  const id = await phone.addFile(name, bytes, PASSED);
  await page.evaluate((id) => window.daftarPass(id), id);
};
const isOpen = async (name) => {
  await page.locator('#name', { hasText: name }).waitFor();
  await ready();
};

test('the app starts with the file, and it is not among the recent ones, for it cannot be opened from there', async () => {
  const id = await phone.addFile('चिट्ठी.docx', fixture('sample.docx'), PASSED);
  await page.evaluate((id) => { sessionStorage.received = id; }, id);
  await page.reload();
  await isOpen('चिट्ठी');
  await back();
  await isHome();
  await page.locator('main[aria-busy=false]').waitFor();
  await phone.wait(500);
  assert.equal(await page.locator('#no-recents').isVisible(), true);
  assert.ok(!page.url().includes('editor')); // it comes once
});

test('it opens while the first page is there, and is saved as a copy', async () => {
  await pass('हिसाब.xlsx', fixture('sample.xlsx'));
  await isOpen('हिसाब');
  await write('cell', '5');
  await button('सेव').tap();
  await button('कॉपी सेव करें').tap();
  await says('सेव है');
  await back();
  await isHome();
  await page.getByText('हिसाब (कॉपी).xlsx').waitFor();
});

test('unsaved work is asked about before the new file takes its place', async () => {
  await startNew('word');
  await write('word', 'मेरा काम');
  await pass('चिट्ठी.docx');
  await button('सेव करें').tap();
  await isOpen('चिट्ठी');
  assert.ok('नया दस्तावेज़.docx' in await phone.files());
});

test('whoever goes on with the work keeps it, and the file does not come up later', async () => {
  await startNew('word');
  await write('word', 'मेरा काम');
  await pass('चिट्ठी.docx');
  await button('काम जारी रखें').tap();
  await dialog().waitFor({ state: 'detached' });
  await button('सेव').tap();
  await says('सेव है');
  await back();
  await isHome();
  await page.locator('main[aria-busy=false]').waitFor();
  await phone.wait(500);
  assert.ok(!page.url().includes('editor'));
});

test('something that is no Office file gets a message', async () => {
  await pass('फ़ोटो', Buffer.from('not an office file'));
  await dialog().waitFor();
  assert.match(await dialog().innerText(), /"फ़ोटो"/);
});
