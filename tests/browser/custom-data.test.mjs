import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { openEditor } from '../support/editor.mjs';
import { customData, unzip } from '../support/office.mjs';

const fixture = (name) => new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));
const open = async (type, file) => openEditor(type, toEditor(await loadX2t(), file, type));

for (const [type, name] of [['word', 'custom-data.docx'], ['cell', 'custom-data.xlsx'], ['slide', 'custom-data.pptx']])
  test(`data of other programs inside a file stays byte by byte as it is: ${name}`, async () => {
    const before = customData(fixture(name));
    const editor = await open(type, fixture(name));
    const { 11: first, 12: second, 13: third } = customData(await editor.save());
    assert.deepEqual({ first, second, third }, { first: before[11], second: before[12], third: before[13] });
    assert.deepEqual(editor.problems, []);
    await editor.close();
  });

// Word shows in such a field what stands in the data, whatever has been written into the field.
test('a field that is tied to such data stays tied until its text is changed, and stays one for plain text', async () => {
  const editor = await open('word', fixture('custom-data.docx'));
  const field = async () => {
    const [xml] = unzip(await editor.save()).xml('word/document.xml').match(/<w:sdt>.*<\/w:sdt>/s);
    return { text: xml.replace(/<[^>]+>/g, ''), isTied: xml.includes('<w:dataBinding'), isPlain: /<w:text\s*\/>/.test(xml) };
  };
  assert.deepEqual(await field(), { text: 'राम &amp; श्याम', isTied: true, isPlain: true });
  await editor.tap(150, 200);
  await editor.page.keyboard.press('Control+End');
  await editor.page.keyboard.press('ArrowLeft');
  await editor.type('ला');
  assert.deepEqual(await field(), { text: 'राम &amp; श्यामला', isTied: false, isPlain: true });
  await editor.page.evaluate(() => window.engine.undo());
  assert.deepEqual(await field(), { text: 'राम &amp; श्याम', isTied: true, isPlain: true });
  // Word ties only fields for plain text to data, and does not expect more than one look in them.
  await editor.page.keyboard.press('Shift+ArrowLeft');
  await editor.page.keyboard.press('Control+b');
  assert.deepEqual(await field(), { text: 'राम &amp; श्याम', isTied: true, isPlain: false });
  assert.deepEqual(editor.problems, []);
  await editor.close();
});
