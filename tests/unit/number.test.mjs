import assert from 'node:assert/strict';
import { test } from 'node:test';
import { numberOf } from '../../web/js/editor/parts.js';

test('numbers as people type them', () => {
  const typed = { '12': 12, ' 1.5 ': 1.5, '1,5': 1.5, '0,125': 0.125, '-3': -3, '.5': 0.5, '\u0967\u0968': 12, '1,000': 1000, '1,50,000': 150000, '12,34,567.25': 1234567.25, '-1,200.5': -1200.5, '\u0967,\u0966\u0966\u0966': 1000 };
  for (const [text, number] of Object.entries(typed)) assert.equal(numberOf(text), number, text);
  for (const text of ['', 'abc', '1,2,3', '1.2.3', 'B2', '1,00,0', '=5']) assert.equal(numberOf(text), null, text);
});
