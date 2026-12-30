// Every kind of file that the app saves, opened by another program: a test that reads it with the app's own code would
// share its mistakes. Not in every run of GitHub: npm run test:witness, or the input "witness" of build-apk.yml
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { at, button, dialog, fixture, newestFile, newPhoneForEachTest, openFile, page, phone, ready, save, says, start, startNew, tap, write } from '../support/app.mjs';
import { difference, explain, IN_CHART, look } from '../support/libreoffice.mjs';

newPhoneForEachTest();

const TYPED = 'नया';

const FILES = {
  docx: ['word', 'sample', 'simpler', 'settings', 'details', 'drawings', 'custom-data', 'web-page', 'strange-picture', 'missing-pictures'],
  xlsx: ['cell', 'sample', 'simpler', 'settings', 'details', 'drawings', 'custom-data', 'new-charts', 'missing-pictures'],
  pptx: ['slide', 'sample', 'simpler', 'settings', 'details', 'drawings', 'custom-data', 'missing-pictures'],
};

/** Where a finger finds text if not at the usual place: px below the top of a page, or below the middle of a slide. */
const TEXT = { 'details.docx': 330, 'simpler.pptx': -110, 'details.pptx': -110, 'drawings.pptx': -110, 'missing-pictures.pptx': -110 };

/** A file that is not the same on purpose. */
const CHANGED = {
  'new-charts.xlsx': 'beside its new kinds of charts stands a frame for programs that do not know them, as Excel writes it',
};

/** Opens a file, types a word into its first text, saves it. → the file then, and what the app said it cannot keep */
async function change(type, name) {
  await openFile(type, await phone.addFile(name, fixture(name)));
  await ready();
  if (!TEXT[name]) await start[type]();
  else if (type === 'word') await phone.tap(...await at(0, TEXT[name]));
  else {
    const { x, y, width, height } = await page.locator('#id_main_view').boundingBox();
    await phone.doubleTap(x + width / 2, y + height / 2 + TEXT[name]);
  }
  await phone.wait();
  await page.keyboard.press('End');
  await phone.insert(TYPED);
  await phone.wait();
  await button('सेव').tap();
  const copy = button('कॉपी सेव करें');
  await copy.or(page.locator('#status', { hasText: 'सेव है' })).first().waitFor();
  const isCopy = await copy.isVisible(), lost = isCopy ? await dialog().innerText() : null;
  if (isCopy) { await copy.tap(); await says('सेव है'); }
  return { bytes: await newestFile(), lost };
}

/** The words outside of charts, without their look and without [addresses] and {marks}. */
const wordsOf = (lines) => lines.filter((line) => !line.includes(IN_CHART))
  .flatMap((line) => [...line.matchAll(/"((?:[^"\\]|\\.)*)"/g)].flatMap(([, text]) => text.replace(/\[[^\]]*\]|\{[^}]*\}/g, ' ').split(/\s+/)).filter(Boolean));

for (const [kind, [type, ...names]] of Object.entries(FILES)) {
  const saved = {};
  for (const name of names) test(`${name}.${kind} is changed and saved`, async () => { saved[name] = await change(type, `${name}.${kind}`); });
  test(`LibreOffice finds the typed word in each ${kind}, and nothing else is new or missing`, async (t) => {
    const done = names.filter((name) => saved[name]), found = await look([...done.map((name) => fixture(`${name}.${kind}`)), ...done.map((name) => saved[name].bytes)], kind);
    for (const [i, name] of done.entries()) await t.test(name, () => {
      const { gone, added } = difference(found[i], found[i + done.length]);
      const reason = saved[name].lost ?? CHANGED[`${name}.${kind}`];
      if (reason) { // all of its text must be there nevertheless
        t.diagnostic(`${name}.${kind} is not the same: ${reason.replace(/\s+/g, ' ')}`);
        assert.ok(added.some((line) => line.includes(TYPED)));
        assert.deepEqual(difference(wordsOf(found[i]), wordsOf(found[i + done.length]).map((word) => word.replace(TYPED, ''))).gone, []);
        return;
      }
      if (added.some((line) => !line.includes(TYPED))) t.diagnostic(`${name}.${kind} is different: ${explain(gone, added).join('\n')}`);
      assert.deepEqual(added.filter((line) => !line.includes(TYPED)), []);
      const before = added.map((line) => line.replace(TYPED, '').replace(/ "" \([^)]*\)/, ''));
      assert.deepEqual(gone, before.filter((line) => gone.includes(line)));
    });
  });
}

/** What LibreOffice finds in the file that was saved last. */
const seen = async (kind) => (await look([await newestFile()], kind))[0];

test('a new document says to LibreOffice what was written, with its look', async () => {
  await startNew('word');
  await write('word', 'छुट्टी का आवेदन');
  await tap('style', 'heading1');
  await page.keyboard.press('Enter');
  await phone.type('सेवा में ');
  await tap('bold');
  await phone.type('प्रधानाचार्य');
  await save('word');
  const [heading, text, ...others] = (await seen('docx')).filter((line) => /^\s*text:[ph] /.test(line));
  assert.match(heading, /text:h outline-level=1 .*"छुट्टी का आवेदन" \(/);
  assert.match(text, /text:p .*"सेवा में " \((?![^)]*font-weight)[^)]*\) "प्रधानाचार्य" \([^)]*font-weight-complex=bold/);
  assert.deepEqual(others, []);
});

test('a new sheet says to LibreOffice what was written, and it counts in the same way', async () => {
  await startNew('cell');
  for (const [row, value] of ['10', '20.5'].entries()) {
    await phone.doubleTap(...await at(-150, 28 + 19 * row));
    await phone.wait();
    await phone.type(value);
    await button('ठीक है').tap();
  }
  await phone.tap(...await at(-150, 28 + 19 * 2));
  await tap('sum');
  await button('ठीक है').tap();
  await save('cell');
  const cells = (await seen('xlsx')).filter((line) => /^\s*[A-Z]+ \d+ /.test(line)).map((line) => line.trim().replace(/ <.*/, ''));
  assert.deepEqual(cells, ['A 1 value-type=float value=10', 'A 2 value-type=float value=20.5', 'A 3 formula=of:=SUM([.A1:.A2]) value-type=float value=30.5']);
});

test('a new presentation says to LibreOffice what was written', async () => {
  await startNew('slide');
  await write('slide', 'पहली');
  await tap('addSlide');
  await phone.type('दूसरी');
  await save('slide');
  const lines = await seen('pptx');
  assert.equal(lines.filter((line) => /^\s*draw:page /.test(line)).length, 2);
  assert.deepEqual(lines.flatMap((line) => line.match(/"(पहली|दूसरी)"/)?.[1] ?? []), ['पहली', 'दूसरी']);
});
