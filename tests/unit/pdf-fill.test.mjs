import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fromDay } from '../../web/js/pdf/dates.js';
import { nextSize } from '../../web/js/pdf/looks.js';
import { signFrom } from '../../web/js/pdf/signs.js';

for (const [pattern, written] of [
  ['dd/mm/yyyy', '05/01/2027'], ['d-mmm-yy', '5-Jan-27'], ['mmmm d, yyyy', 'January 5, 2027'], ['mm/dd/yy', '01/05/27'],
  ['dd/mm/yyyy HH:MM', ''], ['', ''], // no day alone
]) test(`the 5th of January 2027 as "${pattern}"`, () => assert.equal(fromDay(new Date(2027, 0, 5), pattern), written));

test('a signature is kept without the empty paper around it, as wide and as high as 1', () => {
  assert.deepEqual(signFrom([[[20, 30], [120, 80]], [[70, 55]]], '000000'), { strokes: [[0, 0, 1, 1], [0.5, 0.5]], ratio: 2, line: 0.025, color: '000000' });
});

test('a signature that is only a line has a height all the same', () => {
  const { strokes, ratio } = signFrom([[[10, 50], [60, 50]]], '000000');
  assert.deepEqual(strokes, [[0, 0, 1, 0]]);
  assert.equal(ratio, 20);
});

test('letters get larger and smaller step by step, also from a size between the steps', () => {
  assert.deepEqual([nextSize(12, 1), nextSize(12, -1), nextSize(13.5, 1), nextSize(13.5, -1), nextSize(64, 1), nextSize(6, -1)], [14, 11, 14, 12, 64, 6]);
});
