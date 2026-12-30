// The menu "file": saving, other formats, what goes out, other files, and what the file says of itself.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, dialog, fill, fixture, inMenu, isHome, message, newestFile, newPhoneForEachTest, openFile, openMenu, page, phone, ready, says, startNew, status, untested, use, valueOf, write } from '../support/app.mjs';
import { isOff, undo } from '../support/menu-word.mjs';
import { formatOf } from '../../web/js/converter/foreign.js';
import { unzip, wordText } from '../support/office.mjs';
import { body, open, paragraph } from '../support/opened-word.mjs';
import { sizeOf } from '../support/picture.mjs';

newPhoneForEachTest();

const NAME = 'बिल.docx', FILE = 'sample.docx';
async function openBill(menu = 'file', name = NAME) {
  await openFile('word', await phone.addFile(name, fixture(FILE)));
  await ready();
  if (menu) await openMenu(menu);
}
/** With something new in it that is not saved. */
async function changeBill() {
  await openBill(null);
  await write('word', 'नया ');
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

test('the file is saved, and a copy beside it', async () => {
  await changeBill();
  await use('fileSave');
  await message('सेव हो गई');
  assert.equal(await isOpen(), false);
  assert.match(wordText((await phone.files())[NAME]).join('\n'), /नया/);
  await openMenu('file');
  await use('fileCopy');
  await page.locator('#name', { hasText: 'कॉपी' }).waitFor();
  assert.deepEqual(Object.keys(await phone.files()).sort(), [NAME, 'बिल (कॉपी).docx'].sort());
});

test('charts go to other formats as clear pictures, and stay charts here', async () => {
  await openFile('word', await phone.addFile('बिल.docx', fixture('chart.docx')));
  await ready();
  for (const [ext, picturesIn] of [
    ['odt', (bytes) => { const file = unzip(bytes); return file.names.filter((name) => name.startsWith('Pictures/')).map((name) => file.bytes(name)); }],
    ['rtf', (bytes) => [...Buffer.from(bytes).toString('latin1').matchAll(/\\pngblip ([0-9a-f]+)/g)].map(([, hex]) => Buffer.from(hex, 'hex'))],
  ]) {
    await openMenu('file');
    await use('fileAs');
    await use(`as-${ext}`);
    await message(`"बिल.${ext}" सेव हो गई`);
    const [picture, ...others] = picturesIn((await phone.files())[`बिल.${ext}`]);
    assert.deepEqual(others, []);
    const [width, height] = await sizeOf(page, picture);
    assert.ok(Math.abs(width - 127 * 12) < 20 && Math.abs(height - 76.2 * 12) < 20, `${width} × ${height}`); // 12 dots in a mm, as in good print
    assert.ok(picture.length > 10000, 'something is drawn');
  }
  assert.equal(await status(), 'सेव है');
  await openMenu('file');
  await use('fileSave');
  await message('सेव हो गई');
  assert.match(unzip((await phone.files())['बिल.docx']).xml('word/document.xml'), /<wp:docPr id="1" name="Picture 1"[^]*<c:chart /);
});

/** Makes a file in another format, and opens it. */
async function goesAs(ext) {
  await changeBill();
  await use('fileAs', `as-${ext}`);
  await message(`"बिल.${ext}" सेव हो गई`);
  assert.equal(await status(), 'सेव नहीं हुई');
  const files = await phone.files();
  assert.deepEqual(files[NAME], new Uint8Array(fixture(FILE)));
  assert.deepEqual(formatOf('x', files[`बिल.${ext}`]), { ext, type: 'word' });
  await openFile('word', await phone.addFile(`x.${ext}`, files[`बिल.${ext}`]));
  await ready();
  await openMenu('file');
  await use('fileSend'); // nothing has changed in it, so it goes out as it came
  assert.deepEqual((await got('daftarSent')).bytes, Buffer.from(files[`बिल.${ext}`]));
}
test('the document for OpenOffice is a new file, and the open one stays as it is', () => goesAs('odt'));
test('the document as rich text is a new file', () => goesAs('rtf'));
test('a template for more such documents is a new file', () => goesAs('dotx'));

test('a PDF among the other formats', async () => {
  await openBill();
  await use('fileAs', 'as-pdf');
  await message('PDF सेव हो गई');
  assert.equal(Buffer.from((await phone.files())['बिल.pdf']).subarray(0, 5).toString(), '%PDF-');
});

test('only the text: lists have their numbers, and between two cells is a tab', async () => {
  const number = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
  const run = (text, more = '') => `<w:r>${more}<w:t xml:space="preserve">${text}</w:t></w:r>`;
  const cell = (...lines) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${lines.map((line) => paragraph(line)).join('')}</w:tc>`;
  await open(FILE, 'file', {
    ...body(
      paragraph('शीर्षक 😀', 'Heading1'), paragraph('एक', '', number), paragraph('दो', '', number),
      `<w:p>${run('ऊपर')}<w:r><w:br/></w:r>${run('नीचे')}<w:r><w:tab/></w:r>${run('आगे')}<w:del w:id="9" w:author="राम"><w:r><w:delText>हटाया</w:delText></w:r></w:del></w:p>`,
      `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('नाम')}${cell('शहर')}</w:tr><w:tr>${cell('राम', 'श्याम')}${cell('दिल्ली')}</w:tr></w:tbl>`,
      '<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></w:p>',
      `<w:sdt><w:sdtContent>${paragraph('खाने में')}</w:sdtContent></w:sdt>`, paragraph('आख़िर'),
    ),
    'word/numbering.xml': (xml) => xml.replace(/<w:abstractNum .*<\/w:num>/s, '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'),
  });
  await use('fileAs', 'as-txt');
  await message('सेव हो गई');
  const text = Buffer.from(await newestFile()).toString('utf8');
  assert.deepEqual(text.split('\r\n'), ['\ufeffशीर्षक 😀', '1.\tएक', '2.\tदो', 'ऊपर', 'नीचे\tआगे', 'नाम\tशहर', 'राम', 'श्याम\tदिल्ली', 'x^2', 'खाने में', 'आख़िर', '']);
});

test('the file and its PDF go out, and are printed', async () => {
  await openBill();
  await use('fileSend');
  assert.deepEqual((await got('daftarSent')).bytes, fixture(FILE));
  await openMenu('file');
  await use('fileSendPdf');
  assert.equal((await got('daftarSent')).name, 'बिल.pdf');
  await openMenu('file');
  await use('filePrint');
  assert.equal((await got('daftarPrinted')).name, 'बिल');
});

test('a new file of each kind, after the question about what is not saved', async () => {
  await changeBill();
  await use('fileNew', 'new-cell');
  await dialog().waitFor();
  await button('सेव न करें').tap();
  await page.waitForURL(/type=cell/);
  await ready();
  assert.equal(await page.locator('#name').innerText(), 'नई शीट');
  for (const [type, name] of [['word', 'नया दस्तावेज़'], ['slide', 'नया प्रेज़ेंटेशन']]) {
    await openBill();
    await use('fileNew', `new-${type}`);
    await page.waitForURL(new RegExp(`type=${type}.*new=1`));
    await ready();
    assert.equal(await page.locator('#name').innerText(), name);
  }
});

test('another file from the phone opens in its own editor, and one that is none says why', async () => {
  await openBill();
  const give = async (name, buffer) => {
    const chooser = page.waitForEvent('filechooser');
    await use('fileOpen');
    await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer });
  };
  await give('कुछ.docx', Buffer.from([1, 2, 3, 0, 0]));
  await dialog().waitFor();
  assert.match(await dialog().innerText(), /कुछ\.docx/);
  await button('ठीक है').tap();
  assert.equal(await page.locator('#name').innerText(), 'बिल');
  await openMenu('file');
  await give('हिसाब.xlsx', fixture('sample.xlsx'));
  await page.waitForURL(/type=cell/);
  await ready();
  assert.equal(await page.locator('#name').innerText(), 'हिसाब');
});

test('the files of the last time, without the open one', async () => {
  await openBill();
  assert.equal(await isOff('fileRecent'), true, 'there is no other one');
  await openBill('file', 'चिट्ठी.docx');
  await use('fileRecent');
  const lines = page.locator('#menu [data-tool^="recent-"]');
  assert.deepEqual(await lines.allInnerTexts(), [NAME]);
  await lines.first().tap();
  await page.locator('#name', { hasText: 'बिल' }).waitFor();
  await ready();
  await openMenu('file');
  await use('fileRecent');
  assert.deepEqual(await lines.allInnerTexts(), ['चिट्ठी.docx']);
  await page.evaluate(() => new Promise((done) => {
    indexedDB.open('pretend-phone').onsuccess = ({ target: { result: database } }) => {
      const files = database.transaction('files', 'readwrite').objectStore('files');
      files.getAll().onsuccess = ({ target }) => { files.delete(target.result.find(({ name }) => name === 'चिट्ठी.docx').id).onsuccess = done; };
    };
  }));
  await lines.first().tap();
  await message('नहीं मिली');
  assert.equal(await page.locator('#name').innerText(), 'बिल');
});

test('the file is closed', async () => {
  await openBill();
  await use('fileClose');
  await isHome();
});

const core = async () => { await use('fileSave'); await message('सेव हो गई'); return unzip((await phone.files())[NAME]).xml('docProps/core.xml'); };
const said = (xml, tag) => xml.match(new RegExp(`<${tag}(?: [^>]*)?>([^<]*)</${tag}>`))?.[1];

test('what the file says of itself is written and saved, and taken back', async () => {
  await openBill();
  await use('fileAbout');
  const TEXTS = { aboutTitle: ['dc:title', 'मार्च का बिल'], aboutSubject: ['dc:subject', 'दुकान'], aboutAuthor: ['dc:creator', 'राम'], aboutKeywords: ['cp:keywords', 'बिल, दुकान'], aboutCategory: ['cp:category', 'हिसाब'], aboutStatus: ['cp:contentStatus', 'पक्का'], aboutWords: ['dc:description', 'पहली पंक्ति'] };
  for (const [id, [, text]] of Object.entries(TEXTS)) await fill(id, text);
  await back();
  const xml = await core();
  for (const [id, [tag, text]] of Object.entries(TEXTS)) assert.equal(said(xml, tag), text, id);
  await openMenu('file');
  await use('fileAbout');
  assert.equal(await valueOf('aboutTitle'), 'मार्च का बिल');
  assert.match(await page.locator('#menu .facts').innerText(), /बनी[\s\S]*2013[\s\S]*बदली/);
  await button('मेनू बंद करें').tap();
  await undo(); // the last one
  await openMenu('file');
  await use('fileAbout');
  assert.deepEqual([await valueOf('aboutWords'), await valueOf('aboutStatus')], ['generated by python-docx', 'पक्का']);
});

test('a new file can say something of itself, too', async () => {
  await startNew('word');
  await openMenu('file');
  await use('fileAbout');
  await fill('aboutTitle', 'योजना');
  await back();
  await use('fileSave');
  await message('सेव हो गई');
  assert.equal(said(unzip(await newestFile()).xml('docProps/core.xml'), 'dc:title'), 'योजना');
});

test('a password from the menu', async () => {
  await openBill();
  await use('filePassword');
  await dialog().getByRole('textbox').fill('1234');
  await button('यह पासवर्ड लगाएँ').tap();
  await message('पासवर्ड');
  await says('सेव नहीं हुई');
  await openMenu('file');
  assert.equal(await valueOf('filePassword'), 'लगा है');
  await use('fileSave');
  await message('सेव हो गई');
  assert.equal(formatOf(NAME, (await phone.files())[NAME]).ext, 'locked');
  await openMenu('file');
  await use('fileAs');
  assert.match(await page.locator('#menu').innerText(), /पासवर्ड नहीं/);
});

test('before it goes out: names, comments and changes that the other person need not see', async () => {
  await openFile('word', await phone.addFile(NAME, fixture('reviewed.docx')));
  await ready();
  await openMenu('file');
  await use('fileInspect');
  assert.notEqual(await valueOf('inspectComments'), '0');
  assert.notEqual(await valueOf('inspectChanges'), '0');
  await use('inspectComments', 'inspectChanges', 'inspectNames');
  for (const id of ['inspectComments', 'inspectChanges', 'inspectNames']) assert.equal(await isOff(id), true, id);
  await back();
  const xml = await core(), text = unzip((await phone.files())[NAME]).xml('word/document.xml');
  assert.deepEqual([said(xml, 'dc:creator') ?? '', said(xml, 'cp:lastModifiedBy') ?? ''], ['', '']);
  assert.doesNotMatch(text, /<w:(ins|del|commentReference)\b/);
});

test('a file that is only for reading goes out and says of itself what it did', async () => {
  await openBill('view');
  await use('reading');
  await openMenu('file');
  await use('fileAbout');
  assert.equal(await inMenu('aboutTitle').locator('input').isDisabled(), true);
  await back();
  for (const id of ['fileAs', 'fileSend', 'fileSendPdf', 'filePrint', 'fileNew', 'fileOpen', 'fileClose', 'fileAbout']) assert.equal(await isOff(id), false, id);
});

test('every part of the menu has a test', async () => {
  await openBill('file', 'चिट्ठी.docx');
  assert.deepEqual(await untested('#menu'), []);
  for (const page of ['fileAs', 'fileNew', 'fileAbout', 'fileInspect']) {
    await use(page);
    assert.deepEqual(await untested('#menu'), [], page);
    await back();
  }
});
