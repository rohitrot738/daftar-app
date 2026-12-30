import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { after, before, test } from 'node:test';
import { pictures, slideText, wordText } from '../support/office.mjs';
import { BARE, openPhone } from '../support/phone.mjs';

let phone;
before(async () => { phone = await openPhone('/', { html: BARE }); });
after(() => phone?.close());

const fixture = (name) => readFileSync(`tests/fixtures/${name}`).toString('base64');

/** Opens the file and saves it again, all in the browser. */
async function openAndSave(name, type) {
  const saved = await phone.page.evaluate(async ([base64, kind]) => {
    const { createConverter } = await import('/js/converter/client.js');
    window.converter ??= createConverter();
    const { bin, media, parts } = await window.converter.toEditor(Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)), kind);
    if (!parts.length) throw new Error('no parts');
    const bytes = await window.converter.fromEditor(bin, media, kind);
    let text = '';
    for (const byte of bytes) text += String.fromCharCode(byte);
    return btoa(text);
  }, [fixture(name), type]);
  return new Uint8Array(Buffer.from(saved, 'base64'));
}

test('files are converted in a worker, also two at a time', async () => {
  const [document, slides] = await Promise.all([openAndSave('sample.docx', 'word'), openAndSave('sample.pptx', 'slide')]);
  assert.equal(wordText(document)[0], 'मासिक रिपोर्ट');
  assert.deepEqual(slideText(slides)[0], ['नमस्ते भारत', 'दूसरी पंक्ति']);
});

test('a picture that nobody here can read does not keep the rest from being saved', async () => {
  const saved = await openAndSave('strange-picture.docx', 'word');
  assert.equal(wordText(saved)[0], 'मासिक रिपोर्ट');
  assert.equal(pictures(saved).length, 1);
});

test('an error keeps its code, and the next file works again', async () => {
  const code = await phone.page.evaluate(async (base64) => {
    const { ConvertError } = await import('/js/converter/error.js');
    return window.converter.toEditor(Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)), 'word')
      .then(() => 'no error', (error) => error instanceof ConvertError && error.code);
  }, fixture('password.docx'));
  assert.equal(code, 'password');
  assert.equal(wordText(await openAndSave('sample.docx', 'word'))[0], 'मासिक रिपोर्ट');
});

test('nothing went wrong on the page', () => assert.deepEqual(phone.problems, []));
