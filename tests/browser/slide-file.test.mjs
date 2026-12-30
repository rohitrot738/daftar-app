// The menus of a presentation: the button for them, and the menu "file".
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, dialog, fill, fixture, message, newestFile, newPhoneForEachTest, openFile, openMenu, page, phone, ready, says, startNew, status, tap, untested, use, valueOf, write } from '../support/app.mjs';
import { isOff, slidesOf, undo } from '../support/menu-slide.mjs';
import { slideText, unzip } from '../support/office.mjs';
import { formatOf } from '../../web/js/converter/foreign.js';

newPhoneForEachTest();

const NAME = 'बिक्री.pptx', FILE = 'sample.pptx';
async function openTalk(menu = 'file', name = NAME, file = FILE) {
  await openFile('slide', await phone.addFile(name, fixture(file)));
  await ready();
  if (menu) await openMenu(menu);
}
/** With something new in it that is not saved. */
async function changeTalk() {
  await openTalk(null);
  await write('slide', 'नया ');
  await openMenu('file');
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
const words = (bytes) => slideText(bytes).flat().join('\n');

test('the menu opens below the slide, and the slide can still be seen', async () => {
  await startNew('slide');
  await write('slide', 'राम');
  await openMenu('file');
  const [slide, menu] = await Promise.all(['#id_main_view', '#menu'].map((id) => page.locator(id).boundingBox()));
  assert.ok(slide.height > 120, `the slide has ${slide.height} px`);
  assert.ok(slide.y + slide.height <= menu.y + 1, 'nothing of it is under the menu');
  assert.deepEqual(await phone.tooTight(), []);
  await tap('menu');
  assert.equal(await isOpen(), false);
});

test('a tap on the slide closes the menu', async () => {
  await startNew('slide');
  await openMenu('file');
  const { x, y, width } = await page.locator('#id_main_view').boundingBox();
  await phone.tap(x + width / 2, y + 40);
  await phone.wait(300);
  assert.equal(await isOpen(), false);
});

test('the file is saved, and a copy beside it', async () => {
  await changeTalk();
  await use('fileSave');
  await message('सेव हो गई');
  assert.equal(await isOpen(), false);
  assert.match(words((await phone.files())[NAME]), /नया/);
  await openMenu('file');
  await use('fileCopy');
  await page.locator('#name', { hasText: 'कॉपी' }).waitFor();
  assert.deepEqual(Object.keys(await phone.files()).sort(), [NAME, 'बिक्री (कॉपी).pptx'].sort());
});

for (const ext of ['odp', 'ppsx', 'potx']) test(`the presentation as ${ext} is a new file, and the open one stays as it is`, async () => {
  await changeTalk();
  await use('fileAs', `as-${ext}`);
  await message(`"बिक्री.${ext}" सेव हो गई`);
  assert.equal(await status(), 'सेव नहीं हुई');
  const files = await phone.files(), made = files[`बिक्री.${ext}`];
  assert.deepEqual(files[NAME], new Uint8Array(fixture(FILE)));
  assert.deepEqual(formatOf('x', made), { ext, type: 'slide' });
  await openFile('slide', await phone.addFile(`x.${ext}`, made));
  await ready();
  assert.equal(await page.evaluate(() => window.Asc.editor.getCountPages()), slideText(fixture(FILE)).length);
  await openMenu('file');
  await use('fileSend'); // nothing has changed in it, so it goes out as it came
  assert.deepEqual((await got('daftarSent')).bytes, Buffer.from(made));
});

test('charts go to an odp as clear pictures, and stay charts here', async () => {
  await startNew('slide');
  await page.evaluate(() => window.Asc.editor.asc_addChartDrawingObject(0));
  await phone.wait(500);
  await openMenu('file');
  await use('fileAs', 'as-odp');
  await message('सेव हो गई');
  const file = unzip(await newestFile()), pictures = file.names.filter((name) => name.startsWith('Pictures/')).map((name) => file.bytes(name));
  assert.equal(pictures.length, 1);
  assert.ok(pictures[0].length > 10000, 'something is drawn');
  await openMenu('file');
  await use('fileSave');
  await says('सेव है');
  assert.match(slidesOf((await phone.files())[Object.keys(await phone.files()).find((name) => name.endsWith('.pptx'))])[0].xml, /<c:chart /);
});

test('a PDF, and what goes out', async () => {
  await openTalk();
  await use('fileAs', 'as-pdf');
  await message('PDF सेव हो गई');
  assert.equal(Buffer.from((await phone.files())['बिक्री.pdf']).subarray(0, 5).toString(), '%PDF-');
  await openMenu('file');
  await use('fileSend');
  assert.deepEqual((await got('daftarSent')).bytes, fixture(FILE));
  await openMenu('file');
  await use('fileSendPdf');
  assert.equal((await got('daftarSent')).name, 'बिक्री.pdf');
  await openMenu('file');
  await use('filePrint');
  assert.equal((await got('daftarPrinted')).name, 'बिक्री');
});

const said = (xml, tag) => xml.match(new RegExp(`<${tag}(?: [^>]*)?>([^<]*)</${tag}>`))?.[1];

for (const isNew of [true, false]) test(`what ${isNew ? 'a new' : 'an old'} file says of itself is written and saved`, async () => {
  if (isNew) {
    await startNew('slide');
    await openMenu('file');
  } else await openTalk();
  await use('fileAbout');
  const TEXTS = { aboutTitle: ['dc:title', 'मार्च की बिक्री'], aboutSubject: ['dc:subject', 'दुकान'], aboutAuthor: ['dc:creator', 'राम'], aboutKeywords: ['cp:keywords', 'बिल, दुकान'], aboutCategory: ['cp:category', 'काम'], aboutStatus: ['cp:contentStatus', 'पक्का'], aboutWords: ['dc:description', 'पहली पंक्ति'] };
  for (const [id, [, text]] of Object.entries(TEXTS)) await fill(id, text);
  await back();
  await says('सेव नहीं हुई');
  await use('fileSave');
  await message('सेव हो गई');
  const xml = unzip(await newestFile()).xml('docProps/core.xml');
  for (const [id, [tag, text]] of Object.entries(TEXTS)) assert.equal(said(xml, tag), text, id);
  await openMenu('file');
  await use('fileAbout');
  assert.equal(await valueOf('aboutTitle'), 'मार्च की बिक्री');
});

test('before it goes out: the names, the comments and the notes in it', async () => {
  await openTalk('file', NAME, 'talk.pptx');
  await use('fileAbout');
  await fill('aboutAuthor', 'राम');
  await back();
  await use('fileInspect');
  assert.match(await valueOf('inspectNames'), /राम/);
  const before = slidesOf(fixture('talk.pptx')), textOf = (xml) => [...(xml ?? '').matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(([, text]) => text).join('');
  assert.deepEqual([await valueOf('inspectNotes'), await valueOf('inspectComments')], ['2', '3']);
  for (const id of ['inspectNames', 'inspectComments', 'inspectNotes']) {
    await use(id);
    assert.equal(await isOff(id), true, id);
  }
  await undo();
  assert.equal(await valueOf('inspectNotes'), '2'); // all at once is one step
  await use('inspectNotes');
  await back();
  await use('fileSave');
  await message('सेव हो गई');
  const bytes = (await phone.files())[NAME], { names, xml } = unzip(bytes), core = xml('docProps/core.xml');
  assert.deepEqual([said(core, 'dc:creator') ?? '', said(core, 'cp:lastModifiedBy') ?? ''], ['', '']);
  assert.deepEqual(names.filter((name) => /comments\/|commentAuthors/i.test(name)), []);
  assert.doesNotMatch(slidesOf(bytes).map(({ notes }) => notes?.match(/<p:sp>(?:(?!<\/p:sp>)[^])*type="body"[^]*?<\/p:sp>/)?.[0] ?? '').join(''), /<a:t>[^<]/);
  assert.deepEqual(slidesOf(bytes).map(({ xml }) => textOf(xml)), before.map(({ xml }) => textOf(xml)));
});

test('a password, other files, and the way out', async () => {
  await openTalk();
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
    await openTalk('file', 'और.pptx');
    await use('fileNew', `new-${type}`);
    await page.waitForURL(new RegExp(`type=${type}.*new=1`));
    await ready();
  }
  await openTalk('file', 'और.pptx');
  await use('fileRecent');
  await page.locator('#menu [data-tool^="recent-"]', { hasText: 'बिक्री' }).tap();
  await dialog().getByRole('textbox').fill('1234');
  await dialog().getByRole('button', { name: 'खोलें' }).tap();
  await page.locator('#name', { hasText: 'बिक्री' }).waitFor();
  await ready();
  await openMenu('file');
  const chooser = page.waitForEvent('filechooser');
  await use('fileOpen');
  await (await chooser).setFiles({ name: 'बिल.docx', mimeType: 'application/octet-stream', buffer: fixture('sample.docx') });
  await page.waitForURL(/type=word/);
  await ready();
  await openTalk('file', 'आख़िरी.pptx');
  await use('fileClose');
  await page.waitForURL((url) => url.pathname === '/index.html');
});

test('every part of the menu has a test', async () => {
  await openTalk('file', 'और.pptx');
  assert.deepEqual(await untested('#menu'), []);
  for (const page of ['fileAs', 'fileNew', 'fileAbout', 'fileInspect']) {
    await use(page);
    assert.deepEqual(await untested('#menu'), [], page);
    await back();
  }
});
