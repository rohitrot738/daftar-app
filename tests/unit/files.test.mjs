import assert from 'node:assert/strict';
import { test } from 'node:test';
import { baseName, safeName, typeOfName } from '../../web/js/files.js';

test('the type comes from the extension, in any case', () => {
  assert.equal(typeOfName('बिल.DOCX'), 'word');
  assert.equal(typeOfName('a.b.xlsx'), 'cell');
  assert.equal(typeOfName('मेरी slides.pptx'), 'slide');
  assert.equal(typeOfName('x.PDF'), 'pdf');
  assert.equal(typeOfName('x.txt'), null);
  assert.equal(typeOfName('docx'), null);
});

test('a title is the name without its extension', () => {
  assert.equal(baseName('बिल 1.5 मार्च.docx'), 'बिल 1.5 मार्च');
  assert.equal(baseName('बिल 1.5'), 'बिल 1.5');
});

test('a name keeps Hindi and emoji but not characters a phone cannot store', () =>
  assert.equal(safeName('बिल: मार्च/2026 😀?', 'cell'), 'बिल मार्च 2026 😀.xlsx'));

test('a name gets its extension once', () => assert.equal(safeName('बिल.xlsx', 'cell'), 'बिल.xlsx'));
