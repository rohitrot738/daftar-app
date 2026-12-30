// The pages of a PDF: turned, moved, taken out, added, and some of them as a PDF of their own. tests/fixtures/pages.pdf has six
// pages, the third one lies across, and the last one has no words.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { back, button, dialog, endApp, fixture, isHome, message, newestFile, newPhoneForEachTest, openFile, page, phone, ready, says, tool } from '../support/app.mjs';

newPhoneForEachTest();
const NAME = 'रिपोर्ट.pdf', FIRST = ['Start', 'Birds of the river', 'A page across', 'Nothing about birds.', 'The end', ''];

async function openPdf(bytes = fixture('pages.pdf'), name = NAME) {
  const id = await phone.addFile(name, bytes);
  await openFile('pdf', id);
  await ready();
  return id;
}
/** What another program finds: the first line of each page, and each page as [width, height] the way one sees it. */
function inFile(bytes, ...options) {
  const folder = mkdtempSync(join(tmpdir(), 'daftar-')), file = join(folder, 'a.pdf');
  try {
    writeFileSync(file, bytes);
    const words = execFileSync('pdftotext', [...options, file, '-'], { encoding: 'utf8' }).split('\f').slice(0, -1).map((words) => words.trim().split('\n')[0]);
    const about = execFileSync('pdfinfo', [...options, '-f', '1', '-l', String(words.length), file], { encoding: 'utf8' });
    const turns = [...about.matchAll(/^Page +\d+ rot: +(\d+)$/gm)].map(([, turn]) => Number(turn));
    const sizes = [...about.matchAll(/^Page +\d+ size: +([\d.]+) x ([\d.]+)/gm)].map(([, wide, high], i) => (turns[i] % 180 ? [high, wide] : [wide, high]).map((side) => Math.round(Number(side))));
    return { words, sizes };
  } finally {
    rmSync(folder, { recursive: true });
  }
}
const tile = (number) => page.locator(`.sheets .slide[data-page="${number - 1}"]`);
const picture = (number) => tile(number).locator('canvas');
const does = (id) => page.locator(`.sheets ~ .tools [data-tool="${id}"]`);
const title = () => page.locator('.sorter-head h2').innerText();
const isTitle = (text) => page.waitForFunction((text) => document.querySelector('.sorter-head h2')?.textContent === text, text);
const count = (number) => page.waitForFunction((number) => document.querySelectorAll('.sheets .slide').length === number, number);
const chosen = () => page.locator('.sheets .slide[aria-pressed=true] .number').allInnerTexts().then((all) => all.map(Number));
/** Not before the sheet has come to rest: it comes from below. */
const atRest = () => page.waitForFunction(() => document.querySelector('.sheets').closest('dialog').getAnimations().length === 0);
async function openSheet() {
  await tool('arrange').tap();
  await picture(1).waitFor();
  await atRest();
}
async function closeSheet() {
  await back();
  await page.locator('.sheets').waitFor({ state: 'detached' });
}
async function choose(...numbers) {
  for (const number of numbers) await tile(number).tap();
  await isTitle(`${(await chosen()).length} चुने`);
}
async function save() {
  await button('सेव').tap();
  await message('सेव हो गई');
  await says('सेव है');
  return newestFile();
}
const ways = async () => (await page.evaluate(() => window.Daftar.pdfPages(window.Asc.editor))).map(({ turn }) => turn);
/** How dark a picture is, from 0 to 1. A page whose words are not painted is white. */
const ink = (number) => picture(number).evaluate((canvas) => {
  const { data } = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height);
  let dark = 0;
  for (let i = 0; i < data.length; i += 4) if (data[i] < 200) dark++;
  return dark / (data.length / 4);
});
async function chooseFile(name, buffer) {
  const chooser = page.waitForEvent('filechooser');
  await does('add').tap();
  await (await chooser).setFiles({ name, mimeType: 'application/pdf', buffer });
}
async function got(what) {
  await page.waitForFunction((what) => window[what], what);
  const { name, mime, bytes } = await page.evaluate((what) => ({ ...window[what], bytes: window[what].bytes.toBase64() }), what);
  return { name, mime, bytes: Buffer.from(bytes, 'base64') };
}

test('all pages are seen small, as they lie, and a tap chooses them', async () => {
  await openPdf();
  await openSheet();
  assert.equal(await page.locator('.sheets .slide').count(), 6);
  assert.equal(await title(), 'पन्ने');
  assert.deepEqual(await phone.tooTight(), []);
  for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, name);
  await picture(3).waitFor();
  assert.ok(await ink(1) > 0.001, 'the words are there');
  assert.deepEqual(await Promise.all([1, 3].map((number) => picture(number).evaluate(({ width, height }) => width > height))), [false, true]);
  assert.equal(await does('remove').getAttribute('aria-disabled'), 'true');
  await does('remove').tap();
  await message('पहले वे पन्ने छूकर चुनें');
  await choose(2, 4);
  assert.deepEqual(await chosen(), [2, 4]);
  assert.deepEqual(await phone.tooTight(), []);
  await tile(2).tap();
  await isTitle('1 चुने');
  await does('all').tap();
  await isTitle('6 चुने');
  await does('all').tap();
  await isTitle('पन्ने');
  await closeSheet();
  await says('सेव है'); // nothing has changed
});

test('pages are turned and taken out, and what they said is no longer in the file', async () => {
  const id = await openPdf(), before = fixture('pages.pdf').toString('latin1');
  await openSheet();
  await choose(1, 3);
  await does('right').tap();
  await page.waitForFunction(() => { const canvas = document.querySelector('.sheets [data-page="0"] canvas'); return canvas && canvas.width > canvas.height; });
  assert.deepEqual(await ways(), [90, 0, 90, 0, 0, 0]);
  await does('left').tap();
  await does('left').tap();
  assert.deepEqual(await ways(), [270, 0, 270, 0, 0, 0]);
  await choose(1, 3, 2); // the first two are chosen no more
  assert.deepEqual(await chosen(), [2]);
  await does('remove').tap();
  await message('1 पन्ने हटाए। "पीछे" वाला तीर इन्हें वापस लाता है।');
  await count(5);
  assert.equal(await title(), 'पन्ने');
  assert.deepEqual(await page.locator('.sheets .number').allInnerTexts(), ['1', '2', '3', '4', '5']);
  await closeSheet();
  assert.equal(await tool('page').innerText(), '1/5');
  await says('सेव नहीं हुई');

  const bytes = Buffer.from(await save()), { words, sizes } = inFile(bytes);
  assert.equal(await dialog().count(), 0);
  assert.deepEqual(words, FIRST.toSpliced(1, 1));
  assert.deepEqual(sizes, [[842, 595], [595, 842], [595, 842], [595, 842], [595, 842]]);
  const parts = [...before.matchAll(/[^d]stream\r?\n([\s\S]*?)endstream/g)].map(([, part]) => part), after = bytes.toString('latin1');
  assert.deepEqual(parts.map((part) => after.includes(part)), [true, false, true, true, true, true]);
  await openFile('pdf', id);
  await ready();
  assert.equal(await tool('page').innerText(), '1/5');
  assert.deepEqual(await ways(), [270, 270, 0, 0, 0]);
});

test('one step back brings the pages back, and the last one cannot go', async () => {
  await openPdf();
  await openSheet();
  assert.equal(await does('undo').getAttribute('aria-disabled'), 'true');
  await choose(1, 2, 3, 4);
  await does('remove').tap();
  await count(2);
  await does('undo').tap();
  await count(6);
  await does('redo').tap();
  await count(2);
  await does('all').tap();
  await does('remove').tap();
  await message('कम से कम एक पन्ना रहना चाहिए।');
  assert.equal(await page.locator('.sheets .slide').count(), 2);
  await does('undo').tap();
  await count(6);
  await closeSheet();
  assert.deepEqual(inFile(await save()).words, FIRST);
});

test('a finger carries all chosen pages together, or another one alone', async () => {
  await openPdf();
  await openSheet();
  const middleOf = async (number) => {
    const { x, y, width, height } = await tile(number).boundingBox();
    return [x + width / 2, y + height / 2, width];
  };
  const carry = async (from, to) => {
    const [x, y] = await middleOf(from), [toX, toY, width] = await middleOf(to);
    await phone.drag([[x, y]], () => page.locator('.sheets .lifted').waitFor(), [[(x + toX) / 2, (y + toY) / 2]], [[toX + width / 4, toY]], 200);
    await phone.wait();
  };
  await choose(1, 3);
  await carry(1, 4);
  assert.deepEqual(await chosen(), [3, 4]);
  await carry(1, 2); // this one is not chosen: it goes alone
  assert.deepEqual(await chosen(), [3, 4]);
  await tile(3).tap(); // and the next tap is one again
  assert.deepEqual(await chosen(), [4]);
  await closeSheet();
  await tool('contents').tap();
  assert.deepEqual((await dialog().getByRole('button').allInnerTexts()).map((text) => text.replace(/\s+/g, ' ')), ['Start 3', 'Birds of the river 2', 'A page across 4', 'The end 5']);
  await dialog().getByRole('button', { name: 'A page across' }).tap();
  await page.waitForFunction(() => document.querySelector('#toolbar [data-tool=page]').textContent === '4/6');
  assert.deepEqual(inFile(await save()).words, ['Nothing about birds.', 'Birds of the river', 'Start', 'A page across', 'The end', '']);
});

test('a blank page and those of another PDF come behind the chosen one', async () => {
  await openPdf();
  await openSheet();
  await choose(3);
  await does('blank').tap();
  await count(7);
  assert.deepEqual(await chosen(), [4]); // the new one, for what comes next
  await chooseFile('ताला.pdf', fixture('locked.pdf'));
  await dialog().getByText('"ताला.pdf" पर पासवर्ड लगा है').waitFor();
  await dialog().getByRole('textbox').fill('0000');
  await button('खोलें').tap();
  await dialog().getByText('यह "ताला.pdf" का पासवर्ड नहीं है').waitFor();
  await dialog().getByRole('textbox').fill('1234');
  await button('खोलें').tap();
  await message('6 पन्ने जुड़ गए। उस PDF की विषय सूची साथ नहीं आई।');
  await count(13);
  assert.deepEqual(await chosen(), [5, 6, 7, 8, 9, 10]);
  await picture(5).waitFor();
  assert.ok(await ink(5) > 0.001, 'the words of the other file are there');
  await chooseFile('ख़राब.pdf', Buffer.from('%PDF-1.4 nothing'));
  await dialog().getByText('"ख़राब.pdf" नहीं जुड़ी').waitFor();
  await button('ठीक है').tap();
  await count(13);
  await closeSheet();
  const { words, sizes } = inFile(await save());
  assert.deepEqual(words, [...FIRST.slice(0, 3), '', ...FIRST, ...FIRST.slice(3)]);
  assert.deepEqual(sizes[3], [842, 595]); // like the page in front of it
});

test('chosen pages become a PDF of their own, which has nothing of the others, and go to another app', async () => {
  await openPdf();
  await openSheet();
  await choose(2, 3, 5);
  await does('apart').tap();
  await message('"रिपोर्ट (2-3, 5).pdf" सेव हो गई');
  const bytes = Buffer.from(await newestFile());
  assert.deepEqual(inFile(bytes).words, [FIRST[1], FIRST[2], FIRST[4]]);
  assert.ok(bytes.length < fixture('pages.pdf').length + 2000);
  await tile(2).tap();
  await does('right').tap(); // also what is not saved yet
  await does('sendApart').tap();
  const { name, mime, bytes: sent } = await got('daftarSent');
  assert.deepEqual([name, mime], ['रिपोर्ट (3, 5).pdf', 'application/pdf']);
  assert.deepEqual(inFile(sent), { words: [FIRST[2], FIRST[4]], sizes: [[595, 842], [842, 595]] });
  await closeSheet();
  await says('सेव नहीं हुई');
});

test('the person hears that such a PDF has no password', async () => {
  const id = await phone.addFile('ताला.pdf', fixture('locked.pdf'));
  await openFile('pdf', id);
  await dialog().getByRole('textbox').fill('1234');
  await button('खोलें').tap();
  await ready();
  await openSheet();
  await choose(1);
  await does('apart').tap();
  await dialog().getByText('नई PDF पर पासवर्ड नहीं होगा').waitFor();
  await button('अभी नहीं').tap();
  await does('apart').tap();
  await button('फिर भी बनाएँ').tap();
  await message('"ताला (1).pdf" सेव हो गई');
  assert.deepEqual(inFile(await newestFile()).words, [FIRST[0]]);
  await does('remove').tap();
  await count(5);
  await closeSheet();
  await save();
  assert.deepEqual(inFile((await phone.files())['ताला.pdf'], '-upw', '1234').words, FIRST.slice(1));
});

test('when the phone closes the app the pages lie as they were, and afterwards nothing is left of those that are gone', async () => {
  await openPdf();
  await openSheet();
  await choose(2);
  await does('remove').tap();
  await count(5);
  await choose(1);
  await does('right').tap();
  await does('blank').tap();
  await count(6);
  await closeSheet();
  await phone.wait(500);
  await endApp();
  await page.locator('#drafts').getByRole('link', { name: 'रिपोर्ट' }).tap();
  await ready();
  assert.deepEqual((await ways()).slice(0, 3), [90, 90, 0]);
  const bytes = Buffer.from(await save());
  assert.deepEqual(inFile(bytes).words, ['Start', '', ...FIRST.slice(2)]);
  assert.equal(bytes.toString('latin1').split('%%EOF').length, 2, 'the file was written anew');
});

test('when what was taken out cannot be wiped from the file, the person hears it and is asked before it is sent', async () => {
  const bytes = Buffer.from(fixture('pages.pdf'));
  bytes.write('endstreaX', bytes.lastIndexOf('endstream'), 'latin1'); // other programs do not mind
  await openPdf(bytes);
  await openSheet();
  await choose(2);
  await does('remove').tap();
  await count(5);
  await closeSheet();
  await button('सेव').tap();
  await dialog().getByText('हटाई हुई चीज़ें फ़ाइल के अंदर बची हैं').waitFor();
  await button('ठीक है').tap();
  await says('सेव है');
  await tool('send').tap();
  await dialog().getByText('हटाई हुई चीज़ें फ़ाइल के अंदर बची हैं').waitFor();
  await button('अभी नहीं').tap();
  await phone.wait(500);
  assert.equal(await page.evaluate(() => window.daftarSent ?? null), null);
  await tool('send').tap();
  await dialog().getByRole('button', { name: 'फ़ाइल भेजें' }).tap();
  assert.deepEqual(inFile((await got('daftarSent')).bytes).words, FIRST.toSpliced(1, 1));
});
