// A chart that came with the file, with a workbook of its own in it.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { at, dialog, fixture, inMenu, newPhoneForEachTest, openFile, openMenu, page, phone, ready, saveFile, use } from '../support/app.mjs';
import { unzip } from '../support/office.mjs';

newPhoneForEachTest();

const NAME = 'चार्ट.docx', bookOf = (bytes) => { const zip = unzip(bytes); return zip.bytes(zip.names.find((name) => /^word\/embeddings\//.test(name))); };
const now = async () => (await phone.files())[NAME];
async function open() {
  await openFile('word', await phone.addFile(NAME, fixture('chart.docx')));
  await ready();
}

test('its workbook keeps its formulas and other sheets while its numbers are not touched', async () => {
  await open();
  await phone.tap(...await at(0, 60));
  await phone.type('नया');
  await saveFile();
  const book = unzip(bookOf(await now()));
  assert.match(book.xml('xl/worksheets/sheet1.xml'), /<f>B4-7<\/f>/);
  assert.match(book.names.filter((name) => /sheet2|sharedStrings/.test(name)).map((name) => book.xml(name)).join(''), /मेरा हिसाब/);
});

test('the table of its numbers says that the workbook will be another one, and then it is', async () => {
  await open();
  await phone.tap(...await at(0, 160));
  await openMenu('chart');
  await use('chartData');
  assert.match(await page.locator('#menu .note').innerText(), /उसके फ़ॉर्मूले और दूसरी शीटें नहीं रहेंगी/);
  const cell = page.locator('#menu [data-cell="3:2"]');
  assert.equal(await cell.inputValue(), '1');
  await cell.tap();
  await cell.fill('6');
  await page.keyboard.press('Enter');
  await phone.wait(300);
  assert.equal(await page.locator('#menu .note').count(), 0);
  await saveFile();
  assert.equal(await dialog().count(), 0);
  const book = unzip(bookOf(await now()));
  assert.equal(book.names.filter((name) => /worksheets\/sheet/.test(name)).length, 1);
  assert.match(book.xml('xl/worksheets/sheet1.xml'), /<c r="C4"[^>]*>\s*<v>6<\/v>/);
  assert.match(unzip(await now()).xml('word/charts/chart1.xml'), /ख़र्च/);
  assert.equal(await inMenu('rowAdd').isVisible(), true);
});
