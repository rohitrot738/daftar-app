import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createDrafts } from '../../web/js/drafts.js';
import { createFakePlatform } from '../support/fake-platform.mjs';

const bytes = (...values) => Uint8Array.from(values);
const FILE = { id: 'content://x/1', name: 'बिल #1.docx', size: 10, writable: true };
const ORIGINAL = { digest: '00ff', parts: ['word/document.xml'] };
const FIRST = { id: 'a', type: 'word', name: 'बिल #1.docx', file: FILE, original: ORIGINAL, kept: { designs: { a: '<x/>' } }, password: 'राज़', bin: bytes(1, 1), media: { 'image1.png': bytes(9) } };
const SECOND = { ...FIRST, bin: bytes(2, 2), media: { 'added1.jpg': bytes(8) } };

test('a draft comes back with its text, pictures, name, file and what that file was and has', async () => {
  const { platform } = createFakePlatform();
  await createDrafts(platform).write(FIRST);
  const { id, ...content } = FIRST;
  assert.deepEqual(await createDrafts(platform).read('a'), content);
});

test('a draft that does not exist is null', async () => {
  assert.equal(await createDrafts(createFakePlatform().platform).read('a'), null);
});

test('drafts are listed with type, name and time, newest first', async (context) => {
  context.mock.timers.enable({ apis: ['Date'], now: 1000 });
  const drafts = createDrafts(createFakePlatform().platform);
  await drafts.write(FIRST);
  context.mock.timers.setTime(2000);
  await drafts.write({ id: 'b', type: 'cell', name: 'नई शीट', file: null, bin: bytes(3), media: {} });
  assert.deepEqual(await drafts.list(), [
    { id: 'b', type: 'cell', name: 'नई शीट', savedAt: 2000 },
    { id: 'a', type: 'word', name: 'बिल #1.docx', savedAt: 1000 },
  ]);
});

test('a first backup that was cut off is not listed, and its rest is removed', async () => {
  const { platform, control } = createFakePlatform();
  control.failWhen = (path) => path.endsWith('meta.json');
  await assert.rejects(createDrafts(platform).write(FIRST));
  control.failWhen = null;
  assert.deepEqual(await createDrafts(platform).list(), []);
  assert.deepEqual(await platform.listStore('drafts'), []);
});

test('wherever a newer backup is cut off, one complete version stays', async () => {
  for (let cut = 0, done = false; !done; cut++) {
    const { platform, control } = createFakePlatform();
    const drafts = createDrafts(platform);
    await drafts.write(FIRST);
    let steps = 0;
    control.failWhen = () => steps++ === cut;
    done = await drafts.write(SECOND).then(() => true, () => false);
    control.failWhen = null;
    const { bin, media } = await createDrafts(platform).read('a');
    const expected = bin[0] === 1 ? FIRST : SECOND;
    if (done) assert.equal(expected, SECOND);
    assert.deepEqual(bin, expected.bin);
    for (const name in expected.media) assert.deepEqual(media[name], expected.media[name], `cut at step ${cut}`);
  }
});

test('a newer backup replaces the older one, with its unused pictures', async () => {
  const { platform } = createFakePlatform();
  const drafts = createDrafts(platform);
  await drafts.write(FIRST);
  await drafts.write(SECOND);
  const { bin, media } = await drafts.read('a');
  assert.deepEqual([bin, media], [SECOND.bin, SECOND.media]);
  assert.equal((await drafts.list()).length, 1);
});

test('a picture is stored once, not with every backup', async () => {
  const { platform, control } = createFakePlatform();
  const drafts = createDrafts(platform);
  await drafts.write(FIRST);
  control.log.length = 0;
  await drafts.write({ ...FIRST, bin: bytes(5) });
  assert.deepEqual(control.log.filter((entry) => entry.includes('image1.png')), []);
});

test('a removed draft is gone, others stay', async () => {
  const drafts = createDrafts(createFakePlatform().platform);
  await drafts.write(FIRST);
  await drafts.write({ ...FIRST, id: 'ab' });
  await drafts.remove('a');
  assert.deepEqual((await drafts.list()).map(({ id }) => id), ['ab']);
});
