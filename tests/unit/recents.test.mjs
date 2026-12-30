import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createRecents } from '../../web/js/recents.js';
import { createFakePlatform } from '../support/fake-platform.mjs';

const file = (number) => ({ id: `content://x/${number}`, name: `बिल #${number}.docx`, size: 1, writable: true });
const names = async (recents) => (await recents.list()).map(({ name }) => name);

test('opened files are remembered with name and type, newest first', async (context) => {
  context.mock.timers.enable({ apis: ['Date'], now: 5000 });
  const { platform } = createFakePlatform();
  const recents = createRecents(platform);
  await recents.add(file(1), 'word');
  await recents.add({ ...file(2), name: 'हिसाब.xlsx' }, 'cell');
  assert.deepEqual(await createRecents(platform).list(), [
    { id: 'content://x/2', name: 'हिसाब.xlsx', type: 'cell', openedAt: 5000 },
    { id: 'content://x/1', name: 'बिल #1.docx', type: 'word', openedAt: 5000 },
  ]);
});

test('opening a file again moves it to the top and does not list it twice', async () => {
  const recents = createRecents(createFakePlatform().platform);
  for (const number of [1, 2, 1]) await recents.add(file(number), 'word');
  assert.deepEqual(await names(recents), ['बिल #1.docx', 'बिल #2.docx']);
});

test('only the last 20 files are kept', async () => {
  const recents = createRecents(createFakePlatform().platform);
  for (let number = 1; number <= 21; number++) await recents.add(file(number), 'word');
  const listed = await names(recents);
  assert.deepEqual([listed.length, listed[0], listed[19]], [20, 'बिल #21.docx', 'बिल #2.docx']);
});

test('a file can be taken off the list', async () => {
  const recents = createRecents(createFakePlatform().platform);
  await recents.add(file(1), 'word');
  await recents.add(file(2), 'word');
  await recents.remove('content://x/2');
  assert.deepEqual(await names(recents), ['बिल #1.docx']);
});

test('a damaged list starts empty instead of stopping the app', async () => {
  const { platform } = createFakePlatform();
  await platform.writeStore('recents.json', new TextEncoder().encode('[{"id":'));
  assert.deepEqual(await createRecents(platform).list(), []);
});
