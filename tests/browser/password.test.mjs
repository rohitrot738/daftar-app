// Files with a password: opened, changed, saved and backed up with it. And the password is put on, changed and taken away.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toModern } from '../../web/js/converter/core.js';
import { back, button, dialog, endApp, fixture, isHome, message, newPhoneForEachTest, openFile, page, phone, ready, restart, says, startNew, status, write } from '../support/app.mjs';
import { wordText } from '../support/office.mjs';

newPhoneForEachTest();

const field = () => dialog().getByLabel('पासवर्ड', { exact: true });
/** What the password gives. Fails with the code of the converter when it is not the right one. */
const inside = async (bytes, password) => wordText(toModern(await loadX2t(), new Uint8Array(bytes), { ext: 'locked', type: 'word' }, password)).join('\n');
const isLocked = (bytes) => Buffer.from(bytes).subarray(0, 4).toString('hex') === 'd0cf11e0';

async function enter(password, yes = 'खोलें') {
  await field().fill(password);
  await button(yes).tap();
}
async function openLocked(name = 'वेतन.docx') {
  const file = await phone.addFile(name, fixture('password.docx'));
  await openFile('word', file);
  await field().waitFor();
}
async function inSheet(name) {
  await page.locator('#file').tap();
  await button(name).tap();
}

test('the page asks for the password until it is the right one, and the file opens', async () => {
  await openLocked();
  assert.match(await dialog().innerText(), /"वेतन.docx" पर पासवर्ड लगा है/);
  assert.equal(await field().getAttribute('type'), 'password');
  assert.ok(await button('खोलें').isDisabled());
  assert.ok(await field().evaluate((field) => field === document.activeElement));
  for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, name);
  assert.deepEqual(await phone.tooTight(), []);

  for (const wrong of ['12345', 'क']) {
    await enter(wrong);
    await dialog().getByText('यह "वेतन.docx" का पासवर्ड नहीं है').waitFor();
    assert.equal(await field().inputValue(), '');
  }
  await field().fill('1234');
  await button('पासवर्ड दिखाएँ').tap();
  assert.equal(await field().getAttribute('type'), 'text');
  assert.ok(await field().evaluate((field) => field === document.activeElement), 'the keyboard stays');
  await field().press('Enter'); // the key "done" of the phone's keyboard
  await ready();
  assert.equal(await status(), 'सेव है');
});

test('a password with an emoji is not taken: the converter would forget it', async () => {
  await openLocked();
  await field().fill('1234😀');
  await dialog().getByText('इमोजी वाला पासवर्ड यह ऐप अभी नहीं पढ़ पाता').waitFor();
  assert.ok(await button('खोलें').isDisabled());
  assert.deepEqual(await phone.tooTight(), []);
  await enter('1234');
  await ready();
});

test('whoever does not know the password goes back to the first page', async () => {
  await openLocked();
  await button('अभी नहीं').tap();
  await isHome();
  assert.equal(await dialog().count(), 0);
  await openLocked('वेतन 2.docx');
  await back(); // the phone's back key does the same
  await isHome();
});

test('a change is saved into the file with the same password', async () => {
  await openLocked();
  await enter('1234');
  await ready();
  await write('word', 'Nayaa ');
  await button('सेव').tap();
  await says('सेव है');
  const { 'वेतन.docx': saved } = await phone.files();
  assert.ok(isLocked(saved));
  assert.notDeepEqual(Buffer.from(saved), fixture('password.docx'));
  assert.match(await inside(saved, '1234'), /Nayaa/);
  await assert.rejects(inside(saved, '4321'), { code: 'wrongPassword' });
});

test('work that is not saved when the app ends still has its password', async () => {
  await openLocked();
  await enter('1234');
  await ready();
  await write('word', 'Adhuraa ');
  await endApp();
  await restart();
  await page.locator('#drafts a').tap();
  await ready();
  await button('सेव').tap();
  await says('सेव है');
  const { 'वेतन.docx': saved } = await phone.files();
  assert.match(await inside(saved, '1234'), /Adhuraa/);
});

test('a new file gets a password, then another, then none', async () => {
  await startNew('word');
  await write('word', 'Raaz ');
  await inSheet('पासवर्ड लगाएँ');
  assert.match(await dialog().innerText(), /कोई नहीं खोल पाएगा, यह ऐप भी नहीं/);
  assert.equal(await field().getAttribute('type'), 'text');
  for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, name);
  assert.deepEqual(await phone.tooTight(), []);
  await enter('मेरा राज़ 1', 'यह पासवर्ड लगाएँ');
  await message('सेव करने पर पासवर्ड लग जाएगा');
  await button('सेव').tap();
  await says('सेव है');
  const saved = async () => (await phone.files())['नया दस्तावेज़.docx'];
  assert.match(await inside(await saved(), 'मेरा राज़ 1'), /Raaz/);

  await inSheet('पासवर्ड बदलें या हटाएँ');
  await enter('दूसरा', 'यह पासवर्ड लगाएँ');
  await says('सेव नहीं हुई');
  await button('सेव').tap();
  await says('सेव है');
  assert.match(await inside(await saved(), 'दूसरा'), /Raaz/);
  await assert.rejects(inside(await saved(), 'मेरा राज़ 1'), { code: 'wrongPassword' });

  await inSheet('पासवर्ड बदलें या हटाएँ');
  assert.ok(await button('यह पासवर्ड लगाएँ').isDisabled());
  await button('पासवर्ड हटाएँ').tap();
  await message('सेव करने पर पासवर्ड हट जाएगा');
  await button('सेव').tap();
  await says('सेव है');
  assert.ok(!isLocked(await saved()));
  assert.match(wordText(await saved()).join('\n'), /Raaz/);
});

test('a file with a password is sent with it, also when it has changed', async () => {
  await openLocked();
  await enter('1234');
  await ready();
  const sent = async () => {
    await page.waitForFunction(() => window.daftarSent);
    return Buffer.from(await page.evaluate(() => {
      const { bytes } = window.daftarSent;
      window.daftarSent = null;
      return bytes.toBase64();
    }), 'base64');
  };
  await page.locator('#file').tap();
  assert.match(await dialog().innerText(), /PDF और प्रिंट पर पासवर्ड नहीं होगा/);
  await button('फ़ाइल भेजें').tap();
  assert.deepEqual(await sent(), fixture('password.docx'));
  await write('word', 'Nayaa ');
  await inSheet('फ़ाइल भेजें');
  assert.match(await inside(await sent(), '1234'), /Nayaa/);
});
