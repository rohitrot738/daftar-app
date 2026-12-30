import assert from 'node:assert/strict';
import { after, before, test } from 'node:test';
import { BARE, openPhone } from '../support/phone.mjs';
import '../support/platform-contract.js';

let phone;

before(async () => {
  phone = await openPhone('/', { html: BARE });
  await prepare();
});
after(() => phone?.close());

async function prepare() {
  await phone.page.addScriptTag({ path: 'tests/support/platform-contract.js' });
  await phone.page.evaluate(async () => {
    const { getPlatform } = await import('/js/platform.js');
    const { addFile } = await import('/js/platform-browser.js');
    const put = async (name, state) => (await addFile({ name, bytes: Uint8Array.of(1, 2, 3), ...state })).id;
    window.platform = await getPlatform();
    window.contract = window.platformContract(window.platform, {
      readonly: () => put('सिर्फ़ पढ़ने के लिए.docx', { writable: false }),
      gone: async () => 'browser:gone',
      full: () => put('भरा फ़ोन.docx', { full: true }),
    });
  });
}

globalThis.platformContract().forEach(({ name }, index) =>
  test(`browser platform: ${name}`, () => phone.page.evaluate((i) => window.contract[i].run(), index)));

test('a chosen file arrives with its name, size and content', async () => {
  const chooser = phone.page.waitForEvent('filechooser');
  const picked = phone.page.evaluate(async () => {
    const file = await window.platform.pickFile('document');
    return { ...file, id: undefined, bytes: [...await window.platform.readFile(file.id)] };
  });
  await (await chooser).setFiles({ name: 'बिल #1 100%.docx', mimeType: 'application/octet-stream', buffer: Buffer.from([7, 8, 9]) });
  assert.deepEqual(await picked, { name: 'बिल #1 100%.docx', size: 3, writable: true, id: undefined, bytes: [7, 8, 9] });
});

test('several files can be chosen at once, and going back gives none', async () => {
  const choose = async (act) => {
    const chooser = phone.page.waitForEvent('filechooser');
    const picked = phone.page.evaluate(async () => (await window.platform.pickFiles('image')).map(({ name, size }) => [name, size]));
    await act(await chooser);
    return picked;
  };
  const file = (name, length) => ({ name, mimeType: 'image/png', buffer: Buffer.alloc(length) });
  assert.deepEqual(await choose((chooser) => chooser.setFiles([file('क.png', 1), file('ख.png', 2)])), [['क.png', 1], ['ख.png', 2]]);
  assert.deepEqual(await choose((chooser) => chooser.element().evaluate((input) => input.dispatchEvent(new Event('cancel')))), []);
});

test('a second file with the same name gets a number, as on a phone', async () => {
  assert.deepEqual(await phone.page.evaluate(async () => {
    const names = [];
    for (let i = 0; i < 3; i++) names.push((await window.platform.createFile('नया.x.docx', '')).name);
    return names;
  }), ['नया.x.docx', 'नया.x (1).docx', 'नया.x (2).docx']);
});

test('files and the store are still there on the next page', async () => {
  const id = await phone.page.evaluate(async () => {
    const file = await window.platform.createFile('कल.docx', '');
    await window.platform.writeFile(file.id, Uint8Array.of(4));
    await window.platform.writeStore('next/page', Uint8Array.of(5));
    return file.id;
  });
  await phone.page.reload();
  await prepare();
  assert.deepEqual(await phone.page.evaluate(async (file) => [
    (await window.platform.describeFile(file)).name, ...await window.platform.readFile(file), ...await window.platform.readStore('next/page'),
  ], id), ['कल.docx', 4, 5]);
});

test('the back key and leaving the app reach the page', async () => {
  assert.deepEqual(await phone.page.evaluate(() => {
    const seen = [], before = window.daftarBack();
    window.platform.onBack(() => (seen.push('back'), true));
    window.platform.onPause(() => seen.push('pause'));
    const handled = window.daftarBack();
    window.daftarPause();
    return [before, handled, seen];
  }), [false, true, ['back', 'pause']]);
});

test('nothing went wrong on the page', () => assert.deepEqual(phone.problems, []));
