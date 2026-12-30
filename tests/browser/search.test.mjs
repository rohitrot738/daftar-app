// Finding and replacing, in documents, sheets and presentations.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { at, back, button, dialog, fixture, isOn, message, newPhoneForEachTest, openFile, page, phone, ready, save, saveFile, start, startNew, tool, write } from '../support/app.mjs';
import { cells, slideText, unzip, wordText } from '../support/office.mjs';

newPhoneForEachTest();

const bar = () => page.getByRole('search');
const field = () => bar().getByLabel('खोजें', { exact: true });
const other = () => bar().getByLabel('इसकी जगह', { exact: true });
const tells = (text) => bar().locator('output', { hasText: new RegExp(`^${text}$`) }).waitFor();
/** All the text in the saved file, in one line. */
const textOf = { word: (bytes) => wordText(bytes).join(' '), cell: (bytes) => Object.values(cells(bytes)).join(' '), slide: (bytes) => slideText(bytes).flat().join(' ') };
async function savedText(type) {
  await save(type);
  return textOf[type](Object.values(await phone.files())[0]).trim();
}
/** A new file with these words: a sheet has each in a cell of its own, one below the other. */
async function startWith(type, ...words) {
  await startNew(type);
  await write(type, type === 'cell' ? words[0] : words.join(' '));
  if (type === 'cell') for (const word of words.slice(1)) {
    await page.keyboard.press('Enter');
    await phone.type(word);
  }
  if (type === 'cell') await page.keyboard.press('Enter');
}
async function openBar() {
  await tool('search').tap();
  await bar().waitFor();
}

for (const type of ['word', 'cell', 'slide']) {
  test(`${type}: goes from one found place to the next, and round at the ends`, async () => {
    await startWith(type, 'kal', 'aaj', 'kal', 'Kal', 'parson');
    await openBar();
    assert.ok(await field().evaluate((field) => field === document.activeElement), 'one can write at once');
    for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, `${name}: ${width} × ${height}`);
    assert.deepEqual(await phone.tooTight(), []);
    await field().pressSequentially('kal', { delay: 30 });
    await tells('1/3');
    for (const place of ['2/3', '3/3', '1/3']) {
      await button('अगला').tap();
      await tells(place);
    }
    await button('पिछला').tap();
    await tells('3/3');
    await field().press('Enter'); // the key with the glass on the phone's keyboard
    await tells('1/3');
    await field().fill('narson');
    await tells('नहीं मिला');
    await field().fill('kal');
    await tells('./3');
    await button('खोजने का तरीक़ा').tap();
    await button('A और a अलग').tap();
    await tells('./2');
    assert.equal(await field().inputValue(), 'kal');
    assert.ok(await field().evaluate((field) => field === document.activeElement), 'the keyboard stays');
    assert.ok(await back());
    await bar().waitFor({ state: 'hidden' });
    assert.ok(await tool('search').isVisible());
  });

  test(`${type}: replaces one, then all others, and undo brings them back`, async () => {
    await startWith(type, 'kal', 'aaj', 'kal', 'Kal', 'parson');
    await openBar();
    await field().fill('kal');
    await tells('1/3');
    await other().fill('subah');
    await button('बदलें').tap();
    await tells('1/2');
    await button('सब बदलें').tap();
    await message('2 जगह बदला');
    await tells('नहीं मिला');
    await back();
    assert.equal(await savedText(type), 'subah aaj subah subah parson');
    await button('पहले जैसा करें').tap();
    await phone.wait();
    assert.equal(await savedText(type), 'subah aaj kal Kal parson');
  });

  test(`${type}: a letter with a dot below is found however it was written, and signs mean themselves`, async () => {
    await startWith(type, '\u0958लम', 'x', '\u0915\u093cलम', 'x', 'a^t*b?');
    await openBar();
    for (const word of ['\u0958लम', '\u0915\u093cलम']) {
      await field().fill(word);
      await tells('1/2');
    }
    await field().fill('^t*b?');
    await tells('1/1');
    await field().fill('?');
    await tells('1/1');
    await other().fill('^p');
    await button('सब बदलें').tap();
    await message('1 जगह बदला');
    await field().fill('\u0915\u093cलम');
    await other().fill('किताब');
    await button('सब बदलें').tap();
    await message('2 जगह बदला');
    await back();
    assert.equal(await savedText(type), 'किताब x किताब x a^t*b^p');
  });
}

for (const type of ['word', 'slide']) {
  test(`${type}: finds whole words only when that is wanted, in Hindi too`, async () => {
    await startWith(type, 'कल', 'कला', 'सकल', '"कल"', 'कल।');
    await openBar();
    await field().fill('कल');
    await tells('1/5');
    await button('खोजने का तरीक़ा').tap();
    await button('सिर्फ़ पूरा शब्द').tap();
    await tells('./3');
  });
}

test('cell: finds whole cells only when that is wanted', async () => {
  await startWith('cell', 'कल', 'कला', 'कल और');
  await openBar();
  await field().fill('कल');
  await tells('1/3');
  await button('खोजने का तरीक़ा').tap();
  await button('पूरे सेल में यही').tap();
  await tells('1/1');
});

test('while one writes, the place stays the same as long as it fits', async () => {
  await startWith('word', 'ka', 'kal', 'kab', 'kal');
  await openBar();
  await field().pressSequentially('kal', { delay: 200 });
  await tells('1/2');
  await field().press('Backspace');
  await tells('2/4'); // the same place
});

test('word: a found place of which only the lower half can be seen moves into view', async () => {
  await startNew('word');
  await write('word', 'kal');
  for (let i = 0; i < 30; i++) await page.keyboard.press('Enter');
  const top = () => page.evaluate(() => window.Daftar.selection(window.Asc.editor).box[1]);
  await openBar();
  await field().fill('kal');
  await tells('1/1');
  await phone.wait(300);
  const y = await top();
  assert.ok(y >= 0, `at ${y}`);
  await phone.drag([[200, 600]], [[200, 400]], [[200, 580 - y]], 200);
  await phone.wait(500);
  assert.ok(await top() < 0, `the test begins at ${await top()}`);
  await button('अगला').tap();
  await phone.wait(300);
  assert.ok(await top() >= 0, `at ${await top()}`);
});

test('a place in a header is shown on the printed page, for the phone view has no headers', async () => {
  await openFile('word', await phone.addFile('रिपोर्ट.docx', fixture('sample.docx')));
  await ready();
  await openBar();
  await field().fill('पंक्ति');
  await tells('1/1');
  await phone.setKeyboard(true);
  await phone.wait(500);
  assert.equal(await dialog().count(), 0);
  await other().fill('लाइन');
  await button('बदलें').tap();
  await tells('नहीं मिला');
  await back();
  assert.equal(await isOn('page'), true);
  await saveFile();
  const file = unzip((await phone.files())['रिपोर्ट.docx']);
  assert.match(file.xml(file.names.find((name) => /header\d*\.xml$/.test(name))).replace(/<[^>]+>/g, ''), /ऊपर की लाइन/);
});

for (const type of ['word', 'cell', 'slide']) {
  test(`${type}: whatever is written while the bar is open is found as well`, async () => {
    await startWith(type, 'kal', 'aaj');
    await openBar();
    await field().fill('kal');
    await tells('1/1');
    if (type === 'cell') await phone.doubleTap(...await at(-90, 28)); // B1
    else await start[type]();
    await phone.wait();
    await phone.type(' kal');
    await button('अगला').tap();
    await tells('./2');
  });
}

test('a sum is found by its result, and changed in its formula', async () => {
  await startWith('cell', '12', '=A1+30', '42');
  await openBar();
  await field().fill('42');
  await tells('1/2');
  await field().fill('30');
  await tells('नहीं मिला');
  await other().fill('31');
  await button('सब बदलें').tap();
  await message('1 जगह बदला');
  await back();
  await save('cell');
  assert.deepEqual(Object.values(cells(Object.values(await phone.files())[0])), [12, '=A1+31', 42]);
});

test('a formula with a mistake has to be put right before the search goes on', async () => {
  await startWith('cell', 'kal');
  await openBar();
  await field().fill('kal');
  await tells('1/1');
  await phone.doubleTap(...await at(-90, 28)); // B1
  await phone.wait();
  await phone.type('=kal+(');
  await button('अगला').tap();
  await phone.wait(500);
  await page.locator('.toast.shown, dialog[open]').first().waitFor();
});

test('in a sheet it finds what is on the other sheets', async () => {
  await startWith('cell', 'kal');
  await page.locator('#tabs .icon-button').tap(); // one more sheet
  await phone.wait();
  await openBar();
  await field().fill('kal');
  await tells('1/1');
  assert.equal(await page.locator('#tabs [aria-selected=true]').innerText(), await page.locator('#tabs [role=tab]').first().innerText());
});
