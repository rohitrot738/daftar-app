// Marks, notes and drawings on the page of a PDF, and what becomes of them: saving, undoing, closing the app.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, dialog, endApp, fixture, isHome, isOn, message, newestFile, newPhoneForEachTest, openFile, page, phone, ready, says, status, tool } from '../support/app.mjs';
import { lookInto } from '../support/pdf.mjs';

newPhoneForEachTest();
const NAME = 'रिपोर्ट.pdf', HEIGHT = 841.89; // A4 in points

async function openPdf(bytes = fixture('pages.pdf'), state) {
  const id = await phone.addFile(NAME, bytes, state);
  await openFile('pdf', id);
  await ready();
  return id;
}
/** Where a place of a page is in the window. x and y in points from the upper left corner. */
const spot = (x, y, number = 1) => page.evaluate(([number, x, y]) => {
  const { x: left, y: top } = document.getElementById('holder').getBoundingClientRect();
  const matrix = window.inside.Asc.editor.DocumentRenderer.getPDFDoc().pagesTransform[number - 1].invert;
  return [left + matrix.TransformPointX(x, y), top + matrix.TransformPointY(x, y)];
}, [number, x, y]);
const marks = () => page.evaluate(() => window.Daftar.marksInPdf(window.Asc.editor));
const inShort = async () => (await marks()).map(({ kind, color, by, said }) => [kind, color, by, ...said.map((one) => `${one.by}: ${one.text}`)]);
const popup = (id) => page.locator(`.popup [data-tool="${id}"]`);
const write = (text) => dialog().locator('textarea').fill(text);
const answer = (name) => dialog().getByRole('button', { name, exact: true }).tap();
/** What another opening of the file finds in it. */
async function save() {
  await button('सेव').tap();
  await message('सेव हो गई');
  await says('सेव है');
}
async function draw(from, to) {
  const [a, b] = [await spot(...from), await spot(...to)];
  await phone.drag([a], [[(a[0] + b[0]) / 2, (a[1] + b[1]) / 2]], [b], 50);
}
const WORD = [100, 92 - 5]; // "Start", the heading of the first page

test('chosen text is marked, gets another colour and a comment, and all of it is in the saved file', async () => {
  const id = await openPdf();
  assert.equal(await status(), 'सेव है');
  await phone.hold(...await spot(...WORD));
  await popup('highlight').waitFor();
  for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, name);
  assert.deepEqual(await phone.tooTight(), []);
  await popup('highlight').tap();
  await says('सेव नहीं हुई');
  await popup('colour-43A047').tap(); // the mark's own menu
  assert.equal(await popup('colour-43A047').getAttribute('aria-pressed'), 'true');
  assert.deepEqual(await phone.tooTight(), []);
  await popup('talk').tap();
  await dialog().getByRole('textbox', { name: 'आपका नाम' }).fill('मीरा');
  assert.deepEqual(await phone.tooTight(), []);
  await write('यहाँ से पढ़ना');
  await answer('टिप्पणी लगाएँ');
  assert.equal(await dialog().count(), 0);
  assert.deepEqual(await inShort(), [['highlight', '43A047', 'लेखक', 'मीरा: यहाँ से पढ़ना']]);
  await save();
  const bytes = await newestFile();
  assert.ok(Buffer.from(bytes).subarray(0, fixture('pages.pdf').length).equals(fixture('pages.pdf')), 'the old part of the file is as it was');
  await back(); // the popup
  await back();
  await isHome();
  await openFile('pdf', id);
  await ready();
  assert.deepEqual(await inShort(), [['highlight', '43A047', 'लेखक', 'मीरा: यहाँ से पढ़ना']]);
  assert.equal(await status(), 'सेव है');
  await phone.hold(...await spot(100, 137, 1)); // This report has six pages.
  await popup('highlight').tap();
  await popup('talk').waitFor();
  assert.deepEqual((await inShort()).map(([kind, color, by]) => [kind, color, by]), [['highlight', '43A047', 'लेखक'], ['highlight', '43A047', 'मीरा']]); // it knows the colour and the name
});

test('a line goes below the text or through it, and a comment can come at once', async () => {
  await openPdf();
  await phone.hold(...await spot(...WORD));
  await popup('underline').tap();
  await popup('remove').waitFor();
  await phone.wait(600);
  await phone.hold(...await spot(...WORD));
  await popup('strikeout').tap();
  await popup('remove').waitFor();
  await phone.wait(600);
  await phone.tap(...await spot(300, 700)); // else the menu of the mark lies over the next line
  await popup('remove').waitFor({ state: 'hidden' });
  await phone.wait(600);
  await phone.hold(...await spot(100, 137));
  await popup('comment').tap();
  assert.equal(await button('टिप्पणी लगाएँ').isDisabled(), true);
  await write('सही है?');
  await answer('टिप्पणी लगाएँ');
  assert.deepEqual(await inShort(), [['underline', 'E53935', 'लेखक'], ['strikeout', 'E53935', 'लेखक'], ['highlight', 'FFE600', 'लेखक', 'लेखक: सही है?']]);
});

test('a tap finds a mark, which can go, and come back', async () => {
  await openPdf(fixture('marked.pdf'));
  const before = await inShort();
  assert.equal(await page.locator('#undo').getAttribute('aria-disabled'), 'true');
  await phone.tap(...await spot(200, 135)); // the yellow one
  await popup('remove').waitFor();
  assert.equal(await popup('highlight').count(), 0);
  await popup('remove').tap();
  await popup('remove').waitFor({ state: 'hidden' });
  assert.equal((await marks()).length, before.length - 1);
  await page.locator('#undo').tap();
  await says('सेव है');
  assert.deepEqual(await inShort(), before);
  await page.locator('#redo').tap();
  await says('सेव नहीं हुई');
  assert.equal((await marks()).length, before.length - 1);
  await phone.wait(600);
  await phone.tap(...await spot(300, 700)); // nothing is there
  await phone.wait(600);
  assert.equal(await page.locator('.popup:visible').count(), 0);
});

test('an answer to somebody else leaves their words alone', async () => {
  await openPdf(fixture('marked.pdf'));
  await phone.tap(...await spot(507, 88)); // a note opens at once
  await dialog().getByText('Check the river.').waitFor();
  assert.equal(await button('अपना लिखा बदलें').count(), 0);
  await write('देख लिया');
  await answer('जवाब दें');
  await phone.wait(600);
  await phone.tap(...await spot(507, 88));
  await dialog().getByText('देख लिया').waitFor();
  assert.deepEqual(await phone.tooTight(), []);
  await answer('अपना लिखा बदलें');
  assert.equal(await dialog().locator('textarea').inputValue(), 'देख लिया');
  await write('कल देखूँगी');
  await answer('बदलाव लगाएँ');
  await dialog().getByText('कल देखूँगी').waitFor();
  assert.deepEqual((await inShort())[0], ['note', '0080FF', 'Ravi', 'Ravi: Check the river.', 'लेखक: कल देखूँगी']);
  await answer('जवाब हटाएँ');
  await dialog().getByText('कल देखूँगी').waitFor({ state: 'detached' });
  assert.deepEqual((await inShort())[0], ['note', '0080FF', 'Ravi', 'Ravi: Check the river.']);
});

test('a finger draws with a pen and a highlighter, and the eraser takes a line away', async () => {
  const id = await openPdf();
  await tool('draw').tap();
  await message('अब उँगली लिखेगी');
  assert.deepEqual(await phone.tooTight(), []);
  await tool('colour-E53935').tap();
  await tool('width-2').tap();
  await draw([100, 500], [300, 500]);
  await tool('marker').tap();
  await tool('colour-43A047').tap();
  await draw([100, 600], [300, 600]);
  assert.deepEqual((await marks()).map(({ kind, color, width, opacity }) => [kind, color, width, Math.round(opacity * 10)]), [['ink', 'E53935', 4, 10], ['ink', '43A047', 14, 4]]);
  const [first] = await page.evaluate(() => window.Daftar.marksInPdf(window.Asc.editor).map((mark) => window.Daftar.markSeenInPdf(window.Asc.editor, mark.id)));
  const [left, y] = await spot(100, 500), { y: top } = await page.locator('#holder').boundingBox();
  assert.ok(Math.abs(first.left - left) < 6 && Math.abs((first.top + first.bottom) / 2 + top - y) < 6, JSON.stringify([first, left, y]));

  await tool('eraser').tap();
  await tool('width-2').waitFor({ state: 'detached' });
  await draw([200, 460], [200, 540]);
  assert.deepEqual((await marks()).map(({ color }) => color), ['43A047']);
  await page.locator('#undo').tap();
  assert.equal((await marks()).length, 2);

  assert.equal(await place(), 0);
  await back(); // no more drawing
  await tool('draw').waitFor();
  await save();
  assert.deepEqual(await lookInto(await newestFile()), { pages: 6, marks: 4, texts: {} }); // two of them links
  await openFile('pdf', id);
  await ready();
  assert.equal((await marks()).length, 2);
  await tool('draw').tap();
  assert.equal(await isOn('eraser'), true); // it is as it was left
  await tool('pen').tap();
  assert.ok(await isOn('colour-E53935') && await isOn('width-2'));
});
const place = () => page.evaluate(() => window.Asc.editor.getCurrentPage());

test('two fingers move the page while a finger draws, and leave nothing', async () => {
  await openPdf();
  await tool('draw').tap();
  const top = async () => (await spot(0, 0))[1], before = await top();
  await phone.drag([[150, 600], [250, 600]], [[150, 500], [250, 500]], [[150, 400], [250, 400]], [[150, 300], [250, 300]], 100);
  await phone.wait();
  assert.deepEqual(await marks(), []);
  assert.ok(await top() < before - 100, `${before} → ${await top()}`);
  const now = await top();
  await phone.drag([[150, 400]], [[200, 300]], [[250, 400]], 50);
  assert.equal((await marks()).length, 1);
  assert.equal(await top(), now);
  await tool('done').tap();
  assert.equal(await page.locator('#ink').count(), 0);
  for (let i = 0; i < 2; i++) await phone.drag([[200, 550]], [[200, 400]], [[200, 250]], 100);
  assert.equal((await marks()).length, 1);
  assert.ok(await top() < now - 100);
});

test('a note goes where the finger is, and without words there is none', async () => {
  await openPdf();
  await tool('note').tap();
  await message('पन्ने पर वहाँ टैप करें');
  assert.equal(await isOn('note'), true);
  const [x, y] = await spot(400, 400);
  await phone.tap(x, y);
  await dialog().locator('textarea').waitFor();
  assert.deepEqual(await phone.tooTight(), []);
  await back();
  assert.deepEqual(await marks(), []);
  assert.equal(await isOn('note'), false);
  assert.equal(await status(), 'सेव है');

  await tool('note').tap();
  await phone.wait(600);
  await phone.tap(x, y);
  await write('यहाँ नक़्शा जोड़ना');
  await answer('नोट रखें');
  const [note] = await marks();
  assert.deepEqual([note.kind, note.page, note.said.map(({ text }) => text)], ['note', 0, ['यहाँ नक़्शा जोड़ना']]);
  await phone.wait(600);
  await phone.tap(x, y);
  await dialog().getByText('यहाँ नक़्शा जोड़ना').waitFor();
  await answer('नोट हटाएँ');
  assert.deepEqual(await marks(), []);
});

test('the list of marks leads to one on another page', async () => {
  await openPdf();
  await tool('marks').tap();
  await message('अभी कोई निशान या नोट नहीं');
  await openPdf(fixture('marked.pdf'));
  await tool('marks').tap();
  const rows = (await dialog().getByRole('button').allInnerTexts()).map((text) => text.replace(/\s+/g, ' ').trim());
  assert.deepEqual(rows, ['Check the river. 1', 'कौन सी चिड़िया? 1', 'Why? 1', 'हाथ से बना 1', 'नीचे लाइन 2']);
  assert.deepEqual(await phone.tooTight(), []);
  await dialog().getByRole('button', { name: 'नीचे लाइन' }).tap();
  await page.waitForFunction(() => window.Asc.editor.getCurrentPage() === 1);
  await popup('remove').waitFor();
});

test('what is not saved comes back after the app was closed, also twice', async () => {
  const id = await openPdf();
  await phone.hold(...await spot(...WORD));
  await popup('highlight').tap();
  await popup('talk').waitFor();
  await endApp();
  await page.locator('#drafts').getByRole('link', { name: 'रिपोर्ट' }).tap();
  await ready();
  assert.equal(await status(), 'सेव नहीं हुई');
  assert.deepEqual((await inShort()).map(([kind]) => kind), ['highlight']);
  await phone.hold(...await spot(100, 137));
  await popup('underline').tap();
  await popup('talk').waitFor();
  await endApp();
  await page.locator('#drafts').getByRole('link', { name: 'रिपोर्ट' }).tap();
  await ready();
  assert.deepEqual((await inShort()).map(([kind]) => kind), ['highlight', 'underline']);
  await save();
  assert.deepEqual(await lookInto(await newestFile()), { pages: 6, marks: 4, texts: {} });
  assert.equal(Object.keys(await phone.files()).length, 1);
  await back();
  await isHome();
  assert.equal(await page.locator('#drafts').getByRole('link').count(), 0);
  await openFile('pdf', id);
  await ready();
  assert.equal((await marks()).length, 2);
});

test('who leaves with unsaved marks is asked', async () => {
  await openPdf();
  const before = Buffer.from(await newestFile());
  for (const [name, isKept] of [['सेव न करें', false], ['सेव करें', true]]) {
    await phone.hold(...await spot(...WORD));
    await popup('highlight').tap();
    await popup('talk').waitFor();
    await page.locator('#back').tap();
    await dialog().getByText('बदलाव सेव करें?').waitFor();
    await answer(name);
    await isHome();
    assert.equal(Buffer.from(await newestFile()).equals(before), !isKept);
    if (isKept) break;
    await page.getByRole('link', { name: 'रिपोर्ट' }).tap();
    await ready();
    assert.deepEqual(await marks(), []);
  }
});

test('a signed file stays as it is, and the marks go into a copy', async () => {
  const signed = Buffer.concat([fixture('pages.pdf'), Buffer.from('\n% /ByteRange\n')]);
  await openPdf(signed);
  await phone.hold(...await spot(...WORD));
  await popup('highlight').tap();
  await button('सेव').tap();
  await dialog().getByText('इस PDF पर डिजिटल दस्तख़त हैं').waitFor();
  assert.deepEqual(await phone.tooTight(), []);
  await answer('कॉपी सेव करें');
  await message('सेव हो गई');
  const files = await phone.files();
  assert.equal(Object.keys(files).length, 2);
  assert.ok(Buffer.from(files[NAME]).equals(signed));
  assert.deepEqual(await lookInto(await newestFile()), { pages: 6, marks: 3, texts: {} });
});

test('a file that nobody may write to gets a copy', async () => {
  await openPdf(fixture('pages.pdf'), { writable: false });
  await phone.hold(...await spot(...WORD));
  await popup('highlight').tap();
  await button('सेव').tap();
  await dialog().getByText('इस फ़ाइल में सेव नहीं हो सकता').waitFor();
  await answer('कॉपी सेव करें');
  await message('सेव हो गई');
  assert.equal(Object.keys(await phone.files()).length, 2);
});

test('the file that is shown still works after saving', async () => {
  await openPdf();
  await phone.hold(...await spot(...WORD));
  await popup('highlight').tap();
  await save();
  const amount = await page.evaluate(() => { // the engine in the page draws and reads by itself what nobody has drawn or read before
    const { file } = window.inside.Asc.editor.DocumentRenderer;
    return [file.getPage(4, 100, 140).width, file.getText(4).length];
  });
  assert.equal(amount[0], 100);
  assert.ok(amount[1] > 0);
});

test('a file with a password is saved with it, also after the app was closed', async () => {
  await openFile('pdf', await phone.addFile(NAME, fixture('locked.pdf')));
  await dialog().locator('input').fill('1234');
  await answer('खोलें');
  await ready();
  await phone.hold(...await spot(...WORD));
  await popup('highlight').tap();
  await popup('talk').waitFor();
  await endApp();
  await page.locator('#drafts').getByRole('link', { name: 'रिपोर्ट' }).tap();
  await ready();
  assert.equal((await marks()).length, 1);
  await save();
  const bytes = await newestFile();
  assert.equal(await lookInto(bytes), null);
  assert.deepEqual(await lookInto(bytes, '1234'), { pages: 6, marks: 3, texts: {} });
});

test('a file that asks not to be changed opens, and nothing is lost in it', async (t) => {
  await openPdf(fixture('guarded.pdf'));
  assert.equal(await page.evaluate(() => window.Asc.editor.getCountPages()), 6);
  await phone.hold(...await spot(...WORD));
  await popup('highlight').tap();
  await button('सेव').tap();
  const said = await Promise.race([message('सेव हो गई').then(() => 'saved'), dialog().waitFor().then(() => dialog().innerText())]);
  const found = await lookInto(await newestFile());
  t.diagnostic(JSON.stringify({ said, found }));
  assert.deepEqual(found, { pages: 6, marks: 3, texts: {} });
});

test('a marked file is sent with its marks, saved or not', async () => {
  await openPdf();
  await phone.hold(...await spot(...WORD));
  await popup('highlight').tap();
  await popup('talk').waitFor();
  await back();
  await tool('send').tap();
  await page.waitForFunction(() => window.daftarSent);
  const sent = Buffer.from(await page.evaluate(() => window.daftarSent.bytes.toBase64()), 'base64');
  assert.deepEqual(await lookInto(sent), { pages: 6, marks: 3, texts: {} });
  assert.equal(await status(), 'सेव नहीं हुई');
});
