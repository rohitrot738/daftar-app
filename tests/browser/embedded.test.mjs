// Files inside a file, like a sheet of Excel on a slide: whatever is done with the picture that shows one, the file stays as it was.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { openEditor } from '../support/editor.mjs';
import { EXPECTED, filesIn, withFiles } from '../support/embedded.mjs';

/** Opens the file, runs change() in the page with what it needs, and saves. → the saved bytes, and what change() gives */
async function use(type, file, change = () => {}, given) {
  const editor = await openEditor(type, file);
  try {
    const answer = await editor.page.evaluate(change, given);
    return { bytes: await editor.save(), answer };
  } finally {
    assert.deepEqual(editor.problems, []);
    await editor.close();
  }
}
const opened = async (type) => toEditor(await loadX2t(), withFiles(type), type);

for (const type of ['word', 'cell', 'slide']) test(`${type}: a saved file has each of them as it was`, async () => {
  assert.deepEqual(filesIn((await use(type, await opened(type))).bytes), EXPECTED);
});

test('copied into another file, they come along', async () => {
  const { answer } = await use('word', await opened('word'), async () => {
    window.engine.api.asc_EditSelectAll();
    const { text, html, pictures } = window.engine.copy(false), all = [];
    for (const [address, blob] of Object.entries(pictures)) all.push([address, blob.type, new Uint8Array(await blob.arrayBuffer()).toBase64()]);
    return { text, html, pictures: all };
  });
  const { bytes } = await use('word', undefined, async ({ text, html, pictures }) => {
    await window.engine.paste(text, html, Object.fromEntries(pictures.map(([address, type, data]) => [address, new Blob([Uint8Array.fromBase64(data)], { type })])));
    await new Promise((resolve) => setTimeout(resolve, 500));
  }, answer);
  const plain = EXPECTED.map((one) => (one[0] === 'Word.Document.8' ? [one[0], 'bin', 'oleObject', EXPECTED.find(([, ext]) => ext === 'bin')[3], one[0]] : one));
  assert.deepEqual(filesIn(bytes), plain);
});

for (const type of ['word', 'cell', 'slide']) test(`${type}: with another picture, and after that was taken back, the file is the same`, async () => {
  const { bytes, answer } = await use(type, await opened(type), async () => {
    const wait = () => new Promise((resolve) => setTimeout(resolve, 300)), { engine, Asc } = window, objects = engine.drawings().slice(-4);
    const paper = new OffscreenCanvas(40, 20);
    paper.getContext('2d').fillRect(0, 0, 40, 20);
    const change = async ({ id }) => {
      const props = new Asc.asc_CImgProperty();
      props.put_ImageUrl(await engine.pictureAddress(await paper.convertToBlob()));
      engine.chooseDrawings([id]);
      engine.changeDrawings(props);
      await wait();
    };
    for (const object of objects.slice(0, 3)) await change(object);
    engine.api.Undo();
    await wait();
    return objects.map(({ kind }) => kind);
  });
  assert.deepEqual(filesIn(bytes), EXPECTED, answer.join());
});
