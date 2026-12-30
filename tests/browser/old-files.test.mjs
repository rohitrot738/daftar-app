// Files of older and other programs: they open, and changes to them go into a new file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, dialog, fixture, newPhoneForEachTest, openFile, page, phone, ready, says, status, write } from '../support/app.mjs';
import { cells, slideText, wordText } from '../support/office.mjs';

newPhoneForEachTest();

const TYPES = { word: 'docx', cell: 'xlsx', slide: 'pptx' };
const words = { word: (bytes) => wordText(bytes).join('\n'), cell: (bytes) => JSON.stringify(cells(bytes)), slide: (bytes) => slideText(bytes).flat().join('\n') };
const inside = { word: /यह एक परीक्षण दस्तावेज़ है/, cell: /फ़रवरी/, slide: /नमस्ते भारत/ };

for (const [name, type] of [['old.doc', 'word'], ['old.odt', 'word'], ['old.rtf', 'word'], ['old.xls', 'cell'], ['old.ods', 'cell'], ['old.ppt', 'slide'], ['old.odp', 'slide']])
  test(`${name} opens, and a change to it is saved as ${TYPES[type]}`, async () => {
    await openFile(type, await phone.addFile(name, fixture(name)));
    await ready();
    assert.equal(await page.locator('#name').innerText(), 'old');
    assert.equal(await status(), 'सेव है');
    if (type === 'slide') await button('स्लाइड जोड़ें').tap();
    else await write(type, type === 'word' ? 'Nayaa ' : '7');
    await button('सेव').tap();
    assert.match(await dialog().innerText(), new RegExp(`बदलाव नई कॉपी में[\\s\\S]+नई ${TYPES[type]} कॉपी`));
    await button('कॉपी सेव करें').tap();
    await says('सेव है');
    const files = await phone.files();
    assert.deepEqual(Object.keys(files).sort(), [name, `old.${TYPES[type]}`].sort());
    assert.deepEqual(Buffer.from(files[name]), fixture(name));
    assert.match(words[type](files[`old.${TYPES[type]}`]), inside[type]);
  });

test('the account of a bank as csv keeps its numbers and dates', async () => {
  const lines = ['दिनांक;विवरण;खाता;राशि', '05/03/2026;"UPI; राम";00012345678901;"1,500.50"', '25/12/2026;चाय;00012345678901;-20'];
  await openFile('cell', await phone.addFile('खाता.csv', Buffer.from(lines.join('\r\n'))));
  await ready();
  await page.locator('#file').tap();
  await button('कॉपी सेव करें').tap();
  await says('सेव है');
  const { 'खाता.xlsx': saved } = await phone.files();
  assert.deepEqual(cells(saved), {
    A1: 'दिनांक', B1: 'विवरण', C1: 'खाता', D1: 'राशि', A2: 46086, B2: 'UPI; राम', C2: '00012345678901', D2: 1500.5, A3: 46381, B3: 'चाय', C3: '00012345678901', D3: -20,
  });
});

test('a text goes out as the text that it is', async () => {
  await openFile('word', await phone.addFile('सूची.txt', Buffer.from('चीनी\nचाय')));
  await ready();
  await page.locator('#file').tap();
  await button('फ़ाइल भेजें').tap();
  await page.waitForFunction(() => window.daftarSent);
  const [name, mime, text] = await page.evaluate(() => [window.daftarSent.name, window.daftarSent.mime, new TextDecoder().decode(window.daftarSent.bytes)]);
  assert.deepEqual([name, mime, text], ['सूची.txt', 'text/plain', 'चीनी\nचाय']);
});
