import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, page, phone, save, startNew, write } from '../support/app.mjs';
import { everyEditor } from '../support/every-editor.mjs';

everyEditor('cell');

test('saving finishes the cell and puts the keyboard away, or the next letter would replace what is in it', async () => {
  await startNew('cell');
  await write('cell', 'एक ');
  await phone.compose('बा');
  assert.equal(await save('cell'), 'एक बा');
  assert.equal(await page.evaluate(() => document.activeElement.matches('textarea, input, [contenteditable]')), false);
});

test('undo in the middle of a word, and typing goes on from there', async () => {
  const text = () => page.locator('#formula').inputValue();
  await startNew('cell');
  await write('cell', 'एक ');
  await phone.compose('बा');
  await button('पहले जैसा करें').tap();
  await phone.wait();
  const left = await text();
  assert.doesNotMatch(left, /बा/);
  await phone.type('दो');
  assert.equal(await text(), `${left}दो`);
});
