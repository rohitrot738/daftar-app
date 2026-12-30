// Drawings that somebody has switched off in the list of all drawings of a page. The engine threw them away when it opened
// a file, and so they were missing in the saved one. They stay in the file, are not seen, and nothing makes room for them.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { openEditor } from '../support/editor.mjs';
import { unzip } from '../support/office.mjs';
import { findPicture } from '../support/picture.mjs';

const PARTS = { word: 'word/document.xml', cell: 'xl/drawings/drawing1.xml', slide: 'ppt/slides/slide1.xml' }, FILES = { word: 'hidden.docx', cell: 'hidden.xlsx', slide: 'hidden.pptx' };
const SEEN = [0x1e, 0x96, 0x3c], UNSEEN = [0xc8, 0x1e, 0x1e];
const read = (type) => new Uint8Array(readFileSync(new URL(`../fixtures/${FILES[type]}`, import.meta.url)));
const open = async (type) => {
  const editor = await openEditor(type, toEditor(await loadX2t(), read(type), type));
  await editor.wait(300);
  return editor;
};
/** All drawings that have a name: 'name' or 'name: hidden', in the order of the file. */
const drawings = (file, type, part = PARTS[type]) => [...unzip(file).xml(part).matchAll(/<(?:\w+:cNvPr|wp:docPr)\s[^>]*>/g)]
  .map(([tag]) => tag.match(/\sname="([^"]*)"/)[1] + (/\shidden="(1|true)"/.test(tag) ? ': hidden' : '')).filter((name) => name && !/^\w/.test(name));
/** The converter forgets the names of a group in a group of a document. There everything in it is hidden instead. */
const saved = (names) => names.filter((name) => name !== 'समूह में छिपा समूह: hidden').map((name) => (name === 'छिपे समूह में' ? `${name}: hidden` : name));

for (const [type, count, hidden] of [['word', 8, 4], ['cell', 8, 4], ['slide', 10, 6]]) {
  test(`${FILES[type]}: all of them are there after saving, and are not seen`, async () => {
    const before = drawings(read(type), type);
    assert.equal(before.length, count);
    assert.equal(before.filter((name) => name.endsWith(': hidden')).length, hidden);
    const editor = await open(type);
    assert.ok(await findPicture(editor.page, SEEN));
    assert.equal(await findPicture(editor.page, UNSEEN), null);
    assert.deepEqual(drawings(await editor.save(), type), type === 'word' ? saved(before) : before);
    assert.deepEqual(editor.problems, []);
    await editor.close();
  });
}

for (const type of ['word', 'cell', 'slide']) {
  test(`${FILES[type]}: they are shown one after the other, and hidden again`, async () => {
    const editor = await open(type), { page } = editor, before = drawings(await editor.save(), type);
    const list = () => page.evaluate(() => window.engine.drawings().map(({ id, name, isHidden }) => ({ id, name, isHidden })));
    const hidden = (await list()).filter(({ isHidden }) => isHidden);
    assert.ok(hidden.length > 1);
    for (const { id, name } of hidden) {
      await page.evaluate((one) => { window.engine.chooseDrawings([one]); window.engine.showDrawings(true); }, id);
      await editor.wait(200);
      assert.equal((await list()).find((one) => one.id === id).isHidden, false, name);
      if (name !== 'दूर छिपा') assert.ok(await findPicture(page, UNSEEN), name); // that one lies far below
      assert.ok(drawings(await editor.save(), type).includes(name), name);
      await page.evaluate(() => window.engine.undo());
      await editor.wait(200);
      assert.equal(await findPicture(page, UNSEEN), null, name);
    }
    assert.deepEqual(drawings(await editor.save(), type), before);
    assert.deepEqual(editor.problems, []);
    await editor.close();
  });
}

test('words are where they would be without the hidden drawings', async () => {
  const editor = await open('word');
  // The first drawing stands three inches below the first line, and the page is as wide as six inches and two borders.
  const box = await findPicture(editor.page, SEEN), inch = (box.right - box.left) / 2;
  const [, , , bottom] = await editor.page.evaluate(() => {
    const { api } = window.engine;
    api.asc_EditSelectAll();
    return window.engine.selection().box;
  });
  assert.ok(box.top - bottom > 2.4 * inch, `${box.top} - ${bottom} at ${inch}`);
  await editor.close();
});

test('a finger does not find them, and "choose all" leaves them out', async () => {
  const editor = await open('slide'), { page } = editor;
  const box = await findPicture(page, SEEN), inch = (box.right - box.left) / 2; // from 0.5 to 2.5 inches
  const chosen = () => page.evaluate(() => inside.Asc.editor.WordControl.m_oLogicDocument.GetCurrentController().getSelectedArray().map((drawing) => drawing.getCNvProps().name));
  const tap = async (left, top) => { await editor.tap(box.left + (left - 0.5) * inch, box.top + (top - 0.5) * inch); await editor.wait(300); };
  await tap(1.5, 1.2);
  assert.deepEqual(await chosen(), ['दिखता डिब्बा']);
  for (const place of [[5, 1.2], [8, 1.2], [2, 3.5], [6.5, 3.5], [7, 5.7]]) { // a shape, a picture, a table, a line, a group
    await tap(...place);
    assert.deepEqual(await chosen(), [], String(place));
  }
  await page.evaluate(() => window.engine.api.asc_EditSelectAll());
  assert.deepEqual((await chosen()).sort(), ['दिखता डिब्बा', 'समूह']);
  await editor.close();
});

test('a copied slide has them too', async () => {
  const editor = await open('slide');
  await editor.page.evaluate(() => window.engine.api.DublicateSlide());
  assert.deepEqual(drawings(await editor.save(), 'slide', 'ppt/slides/slide2.xml'), drawings(read('slide'), 'slide'));
  await editor.close();
});

test('they stay hidden when all is copied and pasted in the place of itself', async () => {
  const editor = await open('word');
  await editor.page.evaluate(() => {
    window.engine.api.asc_EditSelectAll();
    const { text, html } = window.engine.copy(false);
    return window.engine.paste(text, html);
  });
  await editor.wait(500);
  assert.equal(await findPicture(editor.page, UNSEEN), null);
  assert.deepEqual(drawings(await editor.save(), 'word'), saved(drawings(read('word'), 'word')));
  await editor.close();
});

test('a sheet gets no more pages for them', async () => {
  const editor = await open('cell');
  assert.equal(await editor.page.evaluate(() => inside.Asc.editor.wb.getWorksheet().objectRender.getMaxColRow().row < 20), true);
  await editor.close();
});
