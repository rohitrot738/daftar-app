// What a saved file has lost is told, and nothing else is.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { inspect, lostFeatures } from '../../web/js/converter/parts.js';
import { missing } from '../support/office.mjs';
import { openEditor } from '../support/editor.mjs';
import { DRAWINGS, findPicture } from '../support/picture.mjs';

const TYPES = { docx: 'word', xlsx: 'cell', pptx: 'slide' };

for (const [name, features] of [
  // One picture is a PDF, as programs on a Mac write it, one is kept on another computer, and one is missing.
  ['missing-pictures.docx', ['pictures']],
  ['missing-pictures.xlsx', ['pictures']],
  ['missing-pictures.pptx', ['pictures']],
  ['simpler.docx', ['commentExtras', 'underlines']],
  ['simpler.xlsx', ['background', 'charts']],
  ['simpler.pptx', ['charts', 'underlines']],
  ['rare.docx', ['readings']],
  ['rare.xlsx', []],
  ['rare.pptx', []],
  ['new-charts.xlsx', []],
  ['sample.docx', []],
  ['sample.xlsx', []],
  ['sample.pptx', []],
]) test(`${name} loses ${features.join(' and ') || 'nothing'}`, async () => {
  const type = TYPES[name.split('.')[1]];
  const file = toEditor(await loadX2t(), new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url))), type);
  const editor = await openEditor(type, file);
  await editor.wait();
  if (features[0] === 'pictures') assert.ok(await findPicture(editor.page, DRAWINGS[3]), 'the good picture can be seen');
  const saved = await editor.save();
  assert.deepEqual(lostFeatures(file.parts, inspect(saved).parts), features);
  assert.deepEqual(missing(saved), []);
  assert.deepEqual(editor.problems, []);
  await editor.close();
});
