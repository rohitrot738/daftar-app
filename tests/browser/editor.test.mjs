// Files, questions and failures on the editor page: the real pages, the real engine and the real converter.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { replaceEntries } from '../../web/js/converter/zip.js';
import { at, back, button, dialog, fixture, isHome, middle, newPhoneForEachTest, openFile, page, phone, ready, save, saved, says, shown, startNew, status, tool, write } from '../support/app.mjs';
import { unzip, wordText } from '../support/office.mjs';

newPhoneForEachTest();

test('a file of the phone is changed in its own place, and the rest of it stays', async () => {
  const id = await phone.addFile('रिपोर्ट.docx', fixture('sample.docx'));
  const before = wordText(fixture('sample.docx'));
  await openFile('word', id);
  await ready();
  assert.equal(await status(), 'सेव है');
  await write('word', 'नया ');
  await button('सेव').tap();
  await says('सेव है');
  const files = await phone.files();
  assert.deepEqual(Object.keys(files), ['रिपोर्ट.docx']);
  const after = wordText(files['रिपोर्ट.docx']);
  assert.equal(after.join('').replace('नया ', ''), before.join(''));
  assert.equal(unzip(files['रिपोर्ट.docx']).names.filter((part) => part.includes('/media/')).length, 1);
});

for (const [name, type, reason] of [['sample.pptx', 'cell', /इनमें से नहीं है/], ['old.xls', 'word', /इनमें से नहीं है/]])
  test(`${name} opened as ${type} says what is wrong and leads home`, async () => {
    const id = await phone.addFile('बंद.docx', fixture(name));
    await openFile(type, id);
    await dialog().waitFor();
    assert.match(await dialog().innerText(), /"बंद\.docx" नहीं खुली/);
    assert.match(await dialog().innerText(), reason);
    await button('होम पर जाएँ').tap();
    await isHome();
    assert.equal(await page.locator('[data-name]').count(), 0);
    assert.deepEqual(new Uint8Array((await phone.files())['बंद.docx']), new Uint8Array(fixture(name)));
  });

test('a file that is heavy for a phone is opened only after asking', async () => {
  const settings = 'word/webSettings.xml', spaces = Buffer.alloc(11e6, ' '); // much text, but not for the engine
  const bytes = replaceEntries(fixture('sample.docx'), { [settings]: Buffer.concat([unzip(fixture('sample.docx')).bytes(settings), spaces]) });
  const id = await phone.addFile('सूची.docx', bytes);
  for (const no of [() => button('अभी नहीं').tap(), back]) {
    await openFile('word', id);
    await dialog().waitFor();
    assert.match(await dialog().innerText(), /"सूची\.docx"/);
    await no();
    await isHome();
    assert.equal(await page.locator('[data-name]').count(), 0);
  }
  await openFile('word', id);
  await button('खोलें').tap();
  await ready();
  assert.equal(await status(), 'सेव है');
});

test('back leads home while a file still opens', async () => {
  const id = await phone.addFile('रिपोर्ट.docx', fixture('sample.docx'));
  await page.route('**/x2t.wasm', () => {}); // it never comes
  await openFile('word', id);
  await page.getByText('रिपोर्ट.docx').waitFor();
  await back();
  await isHome();
});

test('a file that is gone, or a backup that is gone, leads home too', async () => {
  for (const query of ['type=word&file=browser:gone', 'type=word&draft=gone']) {
    await page.goto(`/ui/editor/page/main/index.html?${query}`);
    await dialog().waitFor();
    assert.equal(await back(), true);
    await isHome();
  }
});

test('a read-only file is saved as a copy, after asking', async () => {
  const id = await phone.addFile('नोटिस.docx', fixture('sample.docx'), { writable: false });
  await openFile('word', id);
  await ready();
  await write('word', 'मेरा ');
  await button('सेव').tap();
  await dialog().waitFor();
  await button('अभी नहीं').tap();
  await says('सेव नहीं हुई');
  await button('सेव').tap();
  await button('कॉपी सेव करें').tap();
  await says('सेव है');
  assert.equal(await page.locator('#name').innerText(), 'नोटिस (कॉपी)');
  assert.deepEqual(Object.keys(await phone.files()).sort(), ['नोटिस (कॉपी).docx', 'नोटिस.docx']);
});

test('a save that does not work says why, and the work stays', async () => {
  const id = await phone.addFile('भरा.docx', fixture('sample.docx'), { full: true });
  await openFile('word', id);
  await ready();
  await write('word', 'मेरा ');
  await button('सेव').tap();
  await dialog().waitFor();
  assert.match(await dialog().innerText(), /जगह नहीं/);
  await button('ठीक है').tap();
  assert.equal(await status(), 'सेव नहीं हुई');
  assert.match(await shown('word'), /मेरा/);
});

test('a file that was deleted meanwhile can be saved elsewhere at once', async () => {
  const id = await phone.addFile('गायब.docx', fixture('sample.docx'));
  await openFile('word', id);
  await ready();
  await write('word', 'मेरा ');
  await page.evaluate((id) => new Promise((resolve) => {
    indexedDB.open('pretend-phone').onsuccess = ({ target: { result: database } }) => {
      const change = database.transaction('files', 'readwrite');
      change.objectStore('files').delete(id);
      change.oncomplete = () => { database.close(); resolve(); };
    };
  }), id);
  await button('सेव').tap();
  await button('कॉपी सेव करें').tap();
  await says('सेव है');
  assert.deepEqual(Object.keys(await phone.files()), ['गायब (कॉपी).docx']);
});

test('the message that the file is saved lies above the document', async () => {
  await startNew('word');
  await write('word', 'एक');
  await button('सेव').tap();
  const message = page.locator('.toast.shown');
  await message.waitFor();
  assert.equal(await message.innerText(), 'सेव हो गई');
  await phone.wait();
  assert.equal(await message.evaluate((toast) => {
    toast.style.pointerEvents = 'auto'; // or the point below would look through it
    const { left, top, width, height } = toast.getBoundingClientRect();
    return document.elementFromPoint(left + width / 2, top + height / 2) === toast;
  }), true);
});

test('the name opens a sheet that saves a copy elsewhere', async () => {
  await startNew('word');
  await write('word', 'एक');
  await button('सेव').tap();
  await says('सेव है');
  await page.locator('#file').tap();
  await button('कॉपी सेव करें').tap();
  await page.locator('#name', { hasText: 'नया दस्तावेज़ (कॉपी)' }).waitFor();
  assert.deepEqual(Object.keys(await phone.files()).sort(), ['नया दस्तावेज़ (कॉपी).docx', 'नया दस्तावेज़.docx']);
});

test('back closes the open sheet first, then asks about unsaved work, then goes home', async () => {
  await startNew('word');
  await write('word', 'एक');
  await page.locator('#file').tap();
  await dialog().waitFor();
  assert.equal(await back(), true);
  assert.equal(await dialog().count(), 0);

  assert.equal(await back(), true);
  await dialog().waitFor();
  assert.match(await dialog().innerText(), /"नया दस्तावेज़"/);
  assert.equal(await back(), true); // the same as "keep working"
  assert.equal(await dialog().count(), 0);
  assert.equal(await shown('word'), 'एक');

  await button('वापस').tap();
  await button('सेव न करें').tap();
  await isHome();
  assert.equal(await page.locator('[data-name]').count(), 0);
  assert.deepEqual(await phone.files(), {});
});

test('leaving with "save" saves and goes home', async () => {
  await startNew('word');
  await write('word', 'एक');
  await button('वापस').tap();
  await button('सेव करें').tap();
  await isHome();
  assert.equal(await saved('word'), 'एक');
});

test('going back right after a tap on "save" does not lose the file', async () => {
  await startNew('word');
  await write('word', 'एक');
  await button('सेव').tap();
  await back();
  await isHome();
  assert.equal(await saved('word'), 'एक');
  assert.equal(await page.locator('#recents [data-name]').innerText(), 'नया दस्तावेज़.docx');
});

test('a save that fails after two quick taps says so once', async () => {
  const id = await phone.addFile('भरा.docx', fixture('sample.docx'), { full: true });
  await openFile('word', id);
  await ready();
  await write('word', 'मेरा ');
  await phone.doubleTap(...await middle(button('सेव')));
  await dialog().waitFor();
  await button('ठीक है').tap();
  await phone.wait(1500);
  assert.equal(await dialog().count(), 0);
});

test('a file or backup that is gone is not called by an empty name', async () => {
  await openFile('word', 'browser:gone');
  await dialog().waitFor();
  assert.match(await dialog().innerText(), /^फ़ाइल नहीं खुली/);
  await button('होम पर जाएँ').tap();
  await isHome();
});

test('buttons leave the keyboard with the document, also a button that is off', async () => {
  const typing = () => page.evaluate(() => document.activeElement.id);
  await startNew('word');
  await phone.tap(...await at(0, 160));
  await phone.wait();
  const area = await typing();
  assert.match(area, /area_id/);
  for (const name of ['पहले जैसा करें', 'फिर से करें', 'सेव']) {
    await phone.tap(...await middle(button(name)));
    await phone.wait(100);
    assert.equal(await typing(), area, name);
  }
});

test('the chosen language counts in the editor too', async () => {
  await button('English').tap();
  await page.getByRole('link', { name: 'New document' }).tap();
  await ready();
  assert.equal(await page.locator('#name').innerText(), 'New document');
  assert.equal(await status(), 'New file');
  const texts = await page.evaluate(() => [...document.querySelectorAll('body *')].flatMap((element) => [
    ...[...element.childNodes].filter((node) => node.nodeType === Node.TEXT_NODE).map((node) => node.data), element.ariaLabel ?? '']));
  assert.deepEqual(texts.filter((text) => /[\u0900-\u097f]/.test(text)), []);
});

test('whatever can be tapped has a name and is big enough for a finger', async () => {
  await startNew('cell');
  await page.locator('#file').tap();
  await dialog().waitFor();
  const controls = await phone.controls();
  assert.ok(controls.length >= 5);
  assert.deepEqual(controls.filter(({ name, width, height }) => !name || width < 48 || height < 48), []);
});

for (const [type, where] of [['word', 'a document'], ['cell', 'an open cell'], ['slide', 'a slide']])
  test(`after a fault in the engine what was typed in ${where} is kept, and the file opens again`, async () => {
    await startNew(type);
    await write(type, 'मेरा काम');
    await page.evaluate(() => { setTimeout(() => { throw new Error('a fault'); }); });
    await dialog().getByRole('button', { name: 'दोबारा खोलें' }).tap();
    await page.waitForURL(/draft=/);
    await ready();
    assert.ok(phone.problems.splice(0).some((problem) => problem.includes('a fault')));
    assert.equal(await save(type), 'मेरा काम');
    await write(type, 'और ');
    assert.match(await save(type), /और/);
  });

test('whoever leaves the printed page while a word of its header is chosen goes on in the text', async () => {
  await openFile('word', await phone.addFile('रिपोर्ट.docx', fixture('sample.docx')));
  await ready();
  await tool('page').tap();
  await phone.wait(500);
  const holder = await page.locator('#holder').boundingBox(), word = [holder.x + 85, holder.y + 52];
  const chosen = () => page.evaluate(() => window.editor.asc_GetSelectedText());
  for (let i = 0; i < 2; i++) { // the first time only the header opens
    await phone.doubleTap(...word);
    await phone.wait(500);
  }
  assert.equal(await chosen(), 'पंक्ति');
  await tool('page').tap();
  await phone.setKeyboard(true);
  await phone.wait(500);
  assert.equal(await dialog().count(), 0);
  assert.equal(await chosen(), '');
  await phone.type('नई ');
  await button('सेव').tap();
  await says('सेव है');
  assert.equal(await saved('word', 'रिपोर्ट.docx'), 'नई मासिक रिपोर्ट');
});
