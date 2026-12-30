// A document beside another file: what differs becomes recorded changes, or the changes of both come together.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, dialog, fixture, message, newPhoneForEachTest, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { isOn, undo } from '../support/menu-word.mjs';
import { linesOf, open, saved } from '../support/opened-word.mjs';

newPhoneForEachTest();

const FIRST = 'first.docx', LINES = ['योजना', 'पहली पंक्ति में एक बात है', 'आख़िर'];
/** The paragraphs of the saved file. */
const linesIn = ({ xml }) => xml('word/document.xml').replace(/<\/w:p>/g, '|').replace(/<[^>]*>/g, '').split('|').map((line) => line.trim()).filter(Boolean);

/** Chooses a file for a button. */
async function give(id, name) {
  const chooser = page.waitForEvent('filechooser');
  await use(id);
  await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer: fixture(name) });
}
const texts = async () => (await linesOf('change-')).map(([, text]) => text);
const back = () => page.locator('#menu').getByRole('button', { name: 'वापस' }).tap();

test('what is different in the other file is recorded in this one, in the name of who has written it', async () => {
  await open(FIRST, 'review');
  await use('compare');
  await give('compareFile', 'second.docx');
  await message('बदलाव मिले');
  await use('changes');
  const all = await linesOf('change-');
  assert.deepEqual(all.map(([, text]) => text), ['हटाया: एक', 'जोड़ा: दूसरी', 'अक्षर: मोटा', 'जोड़ा: नई पंक्ति', 'जोड़ा: [तस्वीर]']);
  for (const [by] of all) assert.match(by, /^मोहन, 3 फ़र.* 2026, 1:30 pm/); // the file says 8:00 in UTC
  await back();
  await use('changesAccept');
  const parts = await saved();
  assert.deepEqual(linesIn(parts), ['योजना', 'पहली पंक्ति में दूसरी बात है', 'नई पंक्ति', 'आख़िर']);
  assert.equal(parts.names.filter((name) => name.startsWith('word/media/')).length, 1);
  assert.match(parts.xml('word/document.xml'), /<a:blip r:embed="[^"]+"/);
});

test('one step takes all of it back', async () => {
  await open(FIRST, 'review');
  await use('compare');
  await give('compareFile', 'second.docx');
  await message('बदलाव मिले');
  assert.equal(await valueOf('changes'), '5');
  await undo();
  assert.equal(await valueOf('changes'), '0');
  assert.deepEqual(await page.evaluate(() => { const { editor } = window.Asc; editor.asc_EditSelectAll(); return editor.asc_GetSelectedText().trim().split(/[\r\n]+/); }), LINES);
});

test('what does not matter is left out', async () => {
  await open(FIRST, 'review');
  await use('compare', 'compareWhat');
  assert.equal(await isOn('compare-formatting'), true);
  await use('compare-formatting');
  assert.equal(await isOn('compare-formatting'), false);
  for (const one of ['caseChanges', 'whiteSpace', 'tables', 'headersAndFooters', 'footNotes', 'textBoxes', 'comments']) {
    await use(`compare-${one}`, `compare-${one}`);
    assert.equal(await isOn(`compare-${one}`), true, one);
  }
  await use('compareLetters', 'compareLetters');
  await back();
  await give('compareFile', 'second.docx');
  await message('बदलाव मिले');
  await use('changes');
  assert.deepEqual(await texts(), ['हटाया: एक', 'जोड़ा: दूसरी', 'जोड़ा: नई पंक्ति', 'जोड़ा: [तस्वीर]']);
});

test('the same text has no difference', async () => {
  await open(FIRST, 'review');
  await use('compare');
  await give('compareFile', FIRST);
  await message('कोई फ़र्क़ नहीं');
  assert.equal(await valueOf('changes'), '0');
});

test('recorded changes are accepted before, when the person agrees', async () => {
  await open(FIRST, 'review');
  for (const answer of ['रहने दें', 'मानकर तुलना करें']) {
    await use('compare');
    await give('compareFile', 'reviewed.docx');
    await dialog().filter({ hasText: 'दर्ज' }).waitFor();
    await button(answer).tap();
    if (answer === 'रहने दें') {
      await phone.wait(300);
      assert.equal(await valueOf('changes'), '0');
    }
  }
  await message('बदलाव मिले');
  const text = linesIn(await saved()).join('|');
  assert.match(text, /हज़ार/);
  assert.doesNotMatch(text, /सौ/);
});

test('the changes of two people come together', async () => {
  await open(FIRST, 'review');
  await use('tracking');
  await page.evaluate(() => { const { Daftar, Asc: { editor } } = window; Daftar.find(editor, 'आख़िर', { matchCase: false, whole: false, replace: false }, 1, () => {}); editor.asc_endFindText(); editor.asc_Remove(); });
  await use('combine');
  await give('combineFile', 'second.docx');
  await message('बदलाव मिले');
  await use('changes');
  const all = await texts();
  for (const one of ['हटाया: एक', 'जोड़ा: दूसरी', 'हटाया: आख़िर']) assert.ok(all.includes(one), `${one} is not in ${all}`);
});

test('a file that is no document is refused, and an old one is taken', async () => {
  await open(FIRST, 'review');
  await use('compare');
  await give('compareFile', 'sample.xlsx');
  await dialog().filter({ hasText: 'नहीं' }).waitFor();
  await button('ठीक है').tap();
  await use('compare');
  await give('compareFile', 'old.doc');
  await message('बदलाव मिले');
});

test('every part has a test', async () => {
  await open(FIRST, 'review');
  await use('compare');
  assert.deepEqual(await untested('#menu'), []);
  await use('compareWhat');
  assert.deepEqual(await untested('#menu'), []);
  await back();
  await back();
  await use('combine');
  assert.deepEqual(await untested('#menu'), []);
});
