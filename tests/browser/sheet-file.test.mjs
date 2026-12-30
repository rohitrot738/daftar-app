// The menus of a sheet: the button for them, and the menu "file".
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, dialog, fill, fixture, message, newestFile, newPhoneForEachTest, openFile, openMenu, page, phone, ready, says, startNew, status, tap, untested, use, valueOf } from '../support/app.mjs';
import { choose, chosen, fillIn, isOff } from '../support/menu-cell.mjs';
import { cells, unzip } from '../support/office.mjs';
import { formatOf } from '../../web/js/converter/foreign.js';

newPhoneForEachTest();

const NAME = 'हिसाब.xlsx', FILE = 'sample.xlsx';
async function openBill(menu = 'file', name = NAME) {
  await openFile('cell', await phone.addFile(name, fixture(FILE)));
  await ready();
  if (menu) await openMenu(menu);
}
const back = () => page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
const isOpen = () => page.locator('#menu').isVisible();
async function got(what) {
  await page.waitForFunction((what) => window[what], what);
  const { name, mime, bytes } = await page.evaluate((what) => ({ ...window[what], bytes: window[what].bytes.toBase64() }), what);
  await page.evaluate((what) => { delete window[what]; }, what);
  await dialog().waitFor({ state: 'detached' });
  return { name, mime, bytes: Buffer.from(bytes, 'base64') };
}

test('the menu opens beside the cells, and what is chosen stays chosen', async () => {
  await startNew('cell');
  await fillIn({ B2: 'राम' });
  await choose('B2:C3');
  await openMenu('home');
  assert.equal(await chosen(), 'B2:C3');
  const holder = await page.locator('#holder').boundingBox();
  assert.ok(holder.height > 150, `the sheet is ${holder.height} high`);
  assert.deepEqual(await phone.tooTight(), []);
});

test('an open cell is finished before the menu comes, and a formula with a mistake stays open', async () => {
  await startNew('cell');
  await page.evaluate(() => window.Daftar.showKeyboard());
  await phone.type('राम');
  await tap('menu');
  assert.equal(await isOpen(), true);
  assert.equal(await page.locator('#formula').inputValue(), 'राम');
  await tap('menu');
  await choose('A2');
  await page.evaluate(() => window.Daftar.showKeyboard());
  await phone.type('=1+*2');
  await tap('menu');
  assert.equal(await isOpen(), false);
  assert.equal(await page.locator('#formula').inputValue(), '=1+*2');
});

test('a tap on the sheet closes the menu, and the cell under the finger is chosen', async () => {
  await startNew('cell');
  await openMenu('home');
  const { x, y } = await page.locator('#holder').boundingBox();
  await phone.tap(x + 120, y + 70);
  await phone.wait(300);
  assert.equal(await isOpen(), false);
  assert.notEqual(await chosen(), 'A1');
});

test('the file is saved, and a copy beside it', async () => {
  await openBill(null);
  await fillIn({ A1: 'नया' });
  await openMenu('file');
  await use('fileSave');
  await message('सेव हो गई');
  assert.equal(await isOpen(), false);
  assert.equal(cells((await phone.files())[NAME]).A1, 'नया');
  await openMenu('file');
  await use('fileCopy');
  await page.locator('#name', { hasText: 'कॉपी' }).waitFor();
  assert.deepEqual(Object.keys(await phone.files()).sort(), [NAME, 'हिसाब (कॉपी).xlsx'].sort());
});

for (const ext of ['ods', 'xltx']) test(`the workbook as ${ext} is a new file, and the open one stays as it is`, async () => {
  await openBill(null);
  await fillIn({ A1: 'नया' });
  await openMenu('file');
  await use('fileAs', `as-${ext}`);
  await message(`"हिसाब.${ext}" सेव हो गई`);
  assert.equal(await status(), 'सेव नहीं हुई');
  const made = (await phone.files())[`हिसाब.${ext}`];
  assert.deepEqual(formatOf('x', made), { ext, type: 'cell' });
  await openFile('cell', await phone.addFile(`x.${ext}`, made));
  await ready();
  await choose('A1');
  assert.equal(await page.locator('#formula').inputValue(), 'नया');
  await openMenu('file');
  await use('fileSend');
  assert.deepEqual((await got('daftarSent')).bytes, Buffer.from(made));
});

test('text that stands in the cells themselves is in the ods as well', async () => {
  await openFile('cell', await phone.addFile('सूची.xlsx', fixture('lists.xlsx')));
  await ready();
  await openMenu('file');
  await use('fileAs', 'as-ods');
  await message('"सूची.ods" सेव हो गई');
  const words = [1, 2].flatMap((sheet) => Object.values(cells(fixture('lists.xlsx'), sheet))).filter((value) => typeof value === 'string' && value && !value.startsWith('='));
  assert.ok(words.length > 3);
  const text = unzip((await phone.files())['सूची.ods']).xml('content.xml').replace(/<[^>]+>/g, '\n').split('\n');
  assert.deepEqual(words.filter((word) => !text.includes(word)), []);
});

test('the open sheet as csv: what is seen, with quotes where they are needed', async () => {
  await startNew('cell');
  await fillIn({ A1: 'नाम\tराशि\tतारीख\tखाता', A2: 'राम, श्याम\t1234567\t05/04/2026\t123456789012345', A3: 'कहा "हाँ"\t=B2*2\t\t12.5', A5: 'नीचे' });
  await choose('B2:B3');
  await tap('format', 'money');
  await openMenu('file');
  await use('fileAs', 'as-csv');
  await message('सेव हो गई');
  const text = Buffer.from(await newestFile()).toString('utf8');
  assert.deepEqual(text.split('\r\n'), [
    '\ufeffनाम,राशि,तारीख,खाता', '"राम, श्याम","₹ 12,34,567.00",05-04-2026,123456789012345', '"कहा ""हाँ""","₹ 24,69,134.00",,12.5', ',,,', 'नीचे,,,', '',
  ]);
});

test('a PDF, and what goes out', async () => {
  await openBill();
  await use('fileAs', 'as-pdf');
  await message('PDF सेव हो गई');
  assert.equal(Buffer.from((await phone.files())['हिसाब.pdf']).subarray(0, 5).toString(), '%PDF-');
  await openMenu('file');
  await use('fileSend');
  assert.deepEqual((await got('daftarSent')).bytes, fixture(FILE));
  await openMenu('file');
  await use('fileSendPdf');
  assert.equal((await got('daftarSent')).name, 'हिसाब.pdf');
  await openMenu('file');
  await use('filePrint');
  assert.equal((await got('daftarPrinted')).name, 'हिसाब');
});

const said = (xml, tag) => xml.match(new RegExp(`<${tag}(?: [^>]*)?>([^<]*)</${tag}>`))?.[1];

for (const isNew of [true, false]) test(`what ${isNew ? 'a new' : 'an old'} file says of itself is written and saved`, async () => {
  if (isNew) {
    await startNew('cell');
    await openMenu('file');
  } else await openBill();
  await use('fileAbout');
  const TEXTS = { aboutTitle: ['dc:title', 'मार्च का हिसाब'], aboutSubject: ['dc:subject', 'दुकान'], aboutAuthor: ['dc:creator', 'राम'], aboutKeywords: ['cp:keywords', 'बिल, दुकान'], aboutCategory: ['cp:category', 'हिसाब'], aboutStatus: ['cp:contentStatus', 'पक्का'], aboutWords: ['dc:description', 'पहली पंक्ति'] };
  for (const [id, [, text]] of Object.entries(TEXTS)) await fill(id, text);
  await back();
  await says(isNew ? 'सेव नहीं हुई' : 'सेव नहीं हुई');
  await use('fileSave');
  await message('सेव हो गई');
  const xml = unzip(await newestFile()).xml('docProps/core.xml');
  for (const [id, [tag, text]] of Object.entries(TEXTS)) assert.equal(said(xml, tag), text, id);
  await openMenu('file');
  await use('fileAbout');
  assert.equal(await valueOf('aboutTitle'), 'मार्च का हिसाब');
});

test('before it goes out: the names in it', async () => {
  await openBill();
  await use('fileAbout');
  await fill('aboutAuthor', 'राम');
  await back();
  await use('fileInspect');
  assert.match(await valueOf('inspectNames'), /राम/);
  await use('inspectNames');
  await back();
  await use('fileSave');
  await message('सेव हो गई');
  const xml = unzip((await phone.files())[NAME]).xml('docProps/core.xml');
  assert.deepEqual([said(xml, 'dc:creator') ?? '', said(xml, 'cp:lastModifiedBy') ?? ''], ['', '']);
});

test('before it goes out: the comments in it', async () => {
  await openBill();
  await use('fileInspect');
  assert.deepEqual([await valueOf('inspectComments'), await isOff('inspectComments')], ['0', true]);
  await page.evaluate(() => window.Daftar.addComment(window.Asc.editor, 'किसने लिखा?', 'राम'));
  await back();
  await use('fileInspect');
  assert.equal(await valueOf('inspectComments'), '1');
  await use('inspectComments');
  assert.equal(await valueOf('inspectComments'), '0');
  await back();
  await use('fileSave');
  await message('सेव हो गई');
  assert.deepEqual(unzip((await phone.files())[NAME]).names.filter((name) => /comment/i.test(name)), []);
});

test('a password, other files, and the way out', async () => {
  await openBill();
  await use('filePassword');
  await dialog().getByRole('textbox').fill('1234');
  await button('यह पासवर्ड लगाएँ').tap();
  await message('पासवर्ड');
  await openMenu('file');
  assert.equal(await valueOf('filePassword'), 'लगा है');
  await use('fileSave');
  await message('सेव हो गई');
  assert.equal(formatOf(NAME, (await phone.files())[NAME]).ext, 'locked');
  for (const type of ['word', 'cell', 'slide']) {
    await openBill('file', 'और.xlsx');
    await use('fileNew', `new-${type}`);
    await page.waitForURL(new RegExp(`type=${type}.*new=1`));
    await ready();
  }
  await openBill('file', 'और.xlsx');
  await use('fileRecent');
  await page.locator('#menu [data-tool^="recent-"]', { hasText: 'हिसाब' }).tap();
  await dialog().getByRole('textbox').fill('1234');
  await dialog().getByRole('button', { name: 'खोलें' }).tap();
  await page.locator('#name', { hasText: 'हिसाब' }).waitFor();
  await ready();
  await openMenu('file');
  const chooser = page.waitForEvent('filechooser');
  await use('fileOpen');
  await (await chooser).setFiles({ name: 'बिल.docx', mimeType: 'application/octet-stream', buffer: fixture('sample.docx') });
  await page.waitForURL(/type=word/);
  await ready();
  await openBill('file', 'आख़िरी.xlsx');
  await use('fileClose');
  await page.waitForURL((url) => url.pathname === '/index.html');
});

test('every part of the menu has a test', async () => {
  await openBill('file', 'और.xlsx');
  assert.deepEqual(await untested('#menu'), []);
  for (const page of ['fileAs', 'fileNew', 'fileAbout', 'fileInspect']) {
    await use(page);
    assert.deepEqual(await untested('#menu'), [], page);
    await back();
  }
});
