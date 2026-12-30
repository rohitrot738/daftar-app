// In which order the rows of a table and the lines of a text come.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { kindOf, newOrder, valueOf } from '../../web/js/editor/sorting.js';

/** The rows in their new order. keys: [column, kind, isDown] */
const sorted = (rows, ...keys) => newOrder(rows, keys.map(([column, kind, isDown = false]) => ({ column, kind, isDown }))).map((i) => rows[i]);
const lines = (texts, kind, isDown) => sorted(texts.map((text) => [text]), [0, kind, isDown]).flat();

test('words, as a Hindi and an English dictionary has them', () => {
  assert.deepEqual(lines(['चाय', 'आम', 'कमल', 'अनार'], 'text'), ['अनार', 'आम', 'कमल', 'चाय']);
  assert.deepEqual(lines(['banana', 'Apple', 'cherry'], 'text'), ['Apple', 'banana', 'cherry']);
  assert.deepEqual(lines(['आम', 'कमल', 'अनार'], 'text', true), ['कमल', 'आम', 'अनार']);
});

test('numbers, as people write them', () => {
  assert.equal(valueOf('₹ 1,25,000.50', 'number'), 125000.5);
  assert.equal(valueOf('१२३', 'number'), 123);
  assert.equal(valueOf('-40%', 'number'), -40);
  assert.equal(valueOf('(500)', 'number'), -500);
  assert.equal(valueOf('Rs. 90/-', 'number'), 90);
  assert.equal(valueOf('12 किलो', 'number'), 12);
  assert.equal(valueOf('चाय', 'number'), null);
  assert.deepEqual(lines(['100', '9', '1,000', '-5'], 'number'), ['-5', '9', '100', '1,000']);
});

test('dates, with the day first', () => {
  const day = (text) => { const time = valueOf(text, 'date'); return time === null ? null : new Date(time).toISOString().slice(0, 10); };
  assert.equal(day('05/03/2026'), '2026-03-05');
  assert.equal(day('5-3-26'), '2026-03-05');
  assert.equal(day('५.३.२०२६'), '2026-03-05');
  assert.equal(day('2026-03-05'), '2026-03-05');
  assert.equal(day('5 मार्च 2026'), '2026-03-05');
  assert.equal(day('सोमवार, 5 मार्च 2026'), '2026-03-05');
  assert.equal(day('March 5, 2026'), '2026-03-05');
  assert.equal(day('5th Mar 2026'), '2026-03-05');
  assert.equal(day('31/02/2026'), null);
  assert.equal(day('चाय'), null);
  assert.deepEqual(lines(['01/02/2026', '15/01/2026', '31/12/2025'], 'date'), ['31/12/2025', '15/01/2026', '01/02/2026']);
});

test('what does not fit comes last, in both directions, and in the order that it had', () => {
  assert.deepEqual(lines(['नहीं', '10', '', '2'], 'number'), ['2', '10', 'नहीं', '']);
  assert.deepEqual(lines(['नहीं', '10', '', '2'], 'number', true), ['10', '2', 'नहीं', '']);
  assert.deepEqual(lines(['', 'ख', 'क'], 'text'), ['क', 'ख', '']);
});

test('rows with the same value: the next column decides, and then the order that they had', () => {
  const rows = [['दिल्ली', '9'], ['आगरा', '10'], ['दिल्ली', '10'], ['आगरा', '9'], ['दिल्ली', '9']];
  assert.deepEqual(newOrder(rows, [{ column: 0, kind: 'text' }]), [1, 3, 0, 2, 4]);
  assert.deepEqual(newOrder(rows, [{ column: 0, kind: 'text' }, { column: 1, kind: 'number' }]), [3, 1, 0, 4, 2]);
  assert.deepEqual(newOrder(rows, [{ column: 0, kind: 'text' }, { column: 1, kind: 'number', isDown: true }]), [1, 3, 2, 0, 4]);
});

test('a row that ends before the column comes last', () => {
  assert.deepEqual(newOrder([['अ'], ['ब', '2'], ['स', '1']], [{ column: 1, kind: 'number' }]), [2, 1, 0]);
});

test('what the texts are', () => {
  assert.equal(kindOf(['1,200', '₹ 90', '']), 'number');
  assert.equal(kindOf(['01/02/2026', '15 जनवरी 2026']), 'date');
  assert.equal(kindOf(['चाय', '12']), 'text');
  assert.equal(kindOf(['12 किलो', '3 किलो']), 'number');
  assert.equal(kindOf(['', '']), 'text');
  assert.equal(kindOf(['कमरा 12', 'कमरा 9']), 'text');
});
