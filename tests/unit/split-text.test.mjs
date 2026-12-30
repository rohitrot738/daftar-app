import assert from 'node:assert/strict';
import { test } from 'node:test';
import { cellFrom, guessSigns, placesIn, splitAt, splitByWidth } from '../../web/js/editor/split-text.js';

test('what divides a column is seen from its texts', () => {
  assert.deepEqual(guessSigns(['राम,पटना,800001', 'गीता,"गया, बिहार",5/1/2026']), ['comma']);
  assert.deepEqual(guessSigns(['a;b,c', 'd;e', '']), ['semicolon']);
  assert.deepEqual(guessSigns(['a\tb c', 'd\te']), ['tab']);
  assert.deepEqual(guessSigns(['राम कुमार', 'गीता देवी']), ['space']);
  assert.deepEqual(guessSigns(['एक', '']), ['comma'], 'something has to be proposed');
  assert.deepEqual(guessSigns([]), ['comma']);
});

test('a text is divided at one sign or at several', () => {
  assert.deepEqual(splitAt('राम,पटना,800001', [',']), ['राम', 'पटना', '800001']);
  assert.deepEqual(splitAt('a;b,c', [',', ';']), ['a', 'b', 'c']);
  assert.deepEqual(splitAt('a, b ,c', [',']), ['a', 'b', 'c'], 'blanks beside the sign are not meant');
  assert.deepEqual(splitAt('a,,b', [',']), ['a', '', 'b']);
  assert.deepEqual(splitAt('a,,b', [','], { isJoined: true }), ['a', 'b']);
  assert.deepEqual(splitAt('क  ख|ग', [' ', '|'], { isJoined: true }), ['क', 'ख', 'ग']);
  assert.deepEqual(splitAt('', [',']), ['']);
  assert.deepEqual(splitAt('a,b', []), ['a,b']);
  assert.deepEqual(splitAt('a--b', ['--']), ['a', 'b'], 'a sign can be more than one letter');
});

test('what stands between quotes stays together', () => {
  assert.deepEqual(splitAt('गीता,"गया, बिहार",3', [',']), ['गीता', 'गया, बिहार', '3']);
  assert.deepEqual(splitAt('"he said ""yes"", twice",b', [',']), ['he said "yes", twice', 'b']);
  assert.deepEqual(splitAt('5" pipe,b', [',']), ['5" pipe', 'b'], 'a quote in the middle is a letter');
  assert.deepEqual(splitAt('"open,b', [',']), ['"open', 'b'], 'and so is one that is never closed');
});

test('a text is divided at the same places in each line', () => {
  assert.deepEqual(placesIn('2, 4'), [2, 4]);
  assert.deepEqual(placesIn('10 3 3 0 x -1'), [1, 3, 10]);
  assert.deepEqual(splitByWidth('AB1234', [2, 4]), ['AB', '12', '34']);
  assert.deepEqual(splitByWidth('AB', [2, 4]), ['AB', '', '']);
  assert.deepEqual(splitByWidth('किताब10', [3]), ['किताब', '10'], 'a vowel sign belongs to its letter');
  assert.deepEqual(splitByWidth('AB 12', [3]), ['AB', '12']);
});

test('what a piece becomes in its cell', () => {
  assert.equal(cellFrom('007', 'auto'), '007');
  assert.deepEqual(cellFrom('007', 'text'), { text: '007', code: '@' });
  assert.deepEqual(cellFrom('5/1/2026', 'dayFirst'), { day: '2026-01-05' });
  assert.deepEqual(cellFrom('5/1/2026', 'monthFirst'), { day: '2026-05-01' });
  assert.deepEqual(cellFrom('2026-01-05', 'monthFirst'), { day: '2026-01-05' });
  assert.equal(cellFrom('कल', 'dayFirst'), 'कल', 'what is no date stays as it is');
  assert.equal(cellFrom('', 'text'), '');
});
