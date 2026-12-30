import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createClip } from '../../web/js/editor/clip.js';
import { createFakePlatform } from '../support/fake-platform.mjs';

const TEXT = { text: 'नमस्ते', html: '<p class="docData;1">नमस्ते</p>', page: '<p>नमस्ते</p>', pictures: {} };
const PHOTO = {
  text: 'घर', html: '<p class="docData;2">घर <img src="data:1"></p>', page: '<p>घर <img src="data:1"></p>',
  pictures: { 'blob:a': new Blob(['ab'], { type: 'image/png' }), 'blob:b': new Blob(['cde'], { type: 'image/jpeg' }) },
};
const LONG = { ...TEXT, html: `<p class="docData;3">${'क'.repeat(300_000)}</p>`, page: `<p>${'क'.repeat(300_000)}</p>`, text: 'एक <दो>\r\nतीन & चार' };

const plain = async ({ text, html, pictures }) => ({
  text, html, pictures: await Promise.all(Object.entries(pictures).map(async ([address, it]) => [address, it.type, await it.text()])),
});

test('text goes to the clipboard as it is, and nothing is kept', async () => {
  const { platform } = createFakePlatform();
  await createClip(platform).copy(TEXT);
  assert.deepEqual(await platform.paste(), { text: TEXT.text, html: TEXT.html });
  assert.deepEqual(await createClip(platform).paste(), { text: TEXT.text, html: TEXT.html, pictures: {} });
  assert.deepEqual(await platform.listStore('clip'), []);
});

test('pictures come back with the whole page, also when the app was closed meanwhile', async () => {
  const { platform } = createFakePlatform();
  await createClip(platform).copy(PHOTO);
  assert.deepEqual(await plain(await createClip(platform).paste()), {
    text: PHOTO.text, html: PHOTO.html, pictures: [['blob:a', 'image/png', 'ab'], ['blob:b', 'image/jpeg', 'cde']],
  });
});

test('other apps then get the page without the part that only this app understands', async () => {
  const { platform } = createFakePlatform();
  await createClip(platform).copy(PHOTO);
  const { text, html } = await platform.paste();
  assert.equal(text, PHOTO.text);
  assert.ok(html.includes(PHOTO.page), html);
  assert.ok(!html.includes('docData'), html);
});

test('a page that is too long for the clipboard comes back whole, and other apps get its text', async () => {
  const { platform } = createFakePlatform();
  await createClip(platform).copy(LONG);
  const { html } = await platform.paste();
  assert.ok(html.length < 1000, `${html.length} letters`);
  assert.ok(html.includes('<p>एक &lt;दो></p><p>तीन &amp; चार</p>'), html);
  assert.equal((await createClip(platform).paste()).html, LONG.html);
});

test('text that is too long for the clipboard is refused', async () => {
  const { platform } = createFakePlatform();
  await platform.copy('पुराना', '');
  await assert.rejects(createClip(platform).copy({ ...TEXT, text: 'क'.repeat(300_000) }));
  assert.equal((await platform.paste()).text, 'पुराना');
});

test('what another app copied later is pasted', async () => {
  const { platform } = createFakePlatform();
  await createClip(platform).copy(PHOTO);
  await platform.copy('दूसरा', '<b>दूसरा</b>');
  assert.deepEqual(await createClip(platform).paste(), { text: 'दूसरा', html: '<b>दूसरा</b>', pictures: {} });
});

test('the next copy takes the last one out of the store', async () => {
  const { platform } = createFakePlatform();
  await createClip(platform).copy(PHOTO);
  await createClip(platform).copy(LONG);
  assert.equal((await platform.listStore('clip')).length, 1);
  await createClip(platform).copy(TEXT);
  assert.deepEqual(await platform.listStore('clip'), []);
});

test('when the kept one is gone, the page for the other apps is pasted', async () => {
  const { platform } = createFakePlatform();
  await createClip(platform).copy(PHOTO);
  await platform.removeStore('clip');
  const { text, html, pictures } = await createClip(platform).paste();
  assert.equal(text, PHOTO.text);
  assert.ok(html.includes(PHOTO.page));
  assert.deepEqual(pictures, {});
});

test('when the phone cannot keep the pictures, nothing is copied', async () => {
  const { platform, control } = createFakePlatform();
  await platform.copy('पुराना', '');
  control.failWhen = (path) => path.startsWith('clip/');
  await assert.rejects(createClip(platform).copy(PHOTO));
  assert.equal((await platform.paste()).text, 'पुराना');
});

test('it says when the phone itself has told that something was copied', async () => {
  const { platform } = createFakePlatform();
  assert.ok(!await createClip(platform).copy(PHOTO));
  platform.copy = async () => true;
  assert.equal(await createClip(platform).copy(TEXT), true);
  assert.equal(await createClip(platform).copy(PHOTO), true);
});
