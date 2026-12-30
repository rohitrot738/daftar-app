// Files inside a file stay as they are when it goes through the converter.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { fromEditor, toEditor } from '../../web/js/converter/core.js';
import { nameFiles, setAside } from '../../web/js/converter/embedded.js';
import { EXPECTED, FILES, filesIn, withFiles } from '../support/embedded.mjs';

const TYPES = ['word', 'cell', 'slide'];

test('the files for these tests are as they should be', () => {
  for (const type of TYPES) assert.deepEqual(filesIn(withFiles(type)), EXPECTED, type);
});

for (const type of TYPES) test(`${type}: each file comes back as it was, although all have the same picture`, async () => {
  const { bin, media, kept } = toEditor(await loadX2t(), withFiles(type), type);
  assert.deepEqual(filesIn(fromEditor(await loadX2t(), bin, media, type, JSON.parse(JSON.stringify(kept)))), EXPECTED);
});

test('a file that came with something pasted is known by what is in it', async () => {
  const { bin, media } = toEditor(await loadX2t(), withFiles('slide'), 'slide');
  const known = EXPECTED.map((one) => (one[0] === 'Word.Document.8' ? ['Word.Document.8', 'bin', 'oleObject', EXPECTED.find(([, ext]) => ext === 'bin')[3], 'Word.Document.8'] : one));
  assert.deepEqual(filesIn(fromEditor(await loadX2t(), bin, media, 'slide')), known);
});

test('equations of an old Office and files that are not there go the usual way, and a file with nothing in it is not touched', () => {
  const equation = withFiles('word', [['Equation.3', 'oleObject1.bin', 'oleObject', EXPECTED[0][3], FILES[1][4]]]);
  assert.equal(setAside(equation).bytes, equation);
  const plain = withFiles('word', []);
  assert.equal(setAside(plain).bytes, plain);
  assert.equal(nameFiles(plain), plain);
});
