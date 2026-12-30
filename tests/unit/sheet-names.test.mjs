import assert from 'node:assert/strict';
import { test } from 'node:test';
import { copyName, newName, whatIsWrong } from '../../web/js/editor/sheet-names.js';

test('only names that Excel opens', () => {
  for (const name of ['खर्च', 'जनवरी 2026', "राम's", 'a'.repeat(31), '₹ & %']) assert.equal(whatIsWrong(name, ['आय']), null, name);
  assert.equal(whatIsWrong('  ', []), 'empty');
  assert.equal(whatIsWrong('a'.repeat(32), []), 'long');
  for (const name of [...':\\/?*[]'].map((sign) => `आय${sign}1`).concat("'आय", "आय'")) assert.equal(whatIsWrong(name, []), 'signs', name);
  assert.equal(whatIsWrong('SHEET1', ['Sheet1']), 'taken');
  assert.equal(whatIsWrong('History', []), 'taken'); // Excel keeps it for itself
});

test('a new sheet gets a name that is still free', () => {
  assert.equal(newName(['Sheet1']), 'Sheet2');
  assert.equal(newName(['खर्च', 'sheet3', 'Sheet4']), 'Sheet5');
});

test('a copy has the name of its sheet and a number, and never more than 31 signs', () => {
  assert.equal(copyName('खर्च', ['खर्च']), 'खर्च (2)');
  assert.equal(copyName('खर्च (2)', ['खर्च', 'खर्च (2)', 'खर्च (3)']), 'खर्च (4)');
  assert.equal(copyName('a'.repeat(31), []), `${'a'.repeat(27)} (2)`);
  const long = copyName('बिक्री का पूरा हिसाब 2026-2027 की', []); // whole letters, with their vowel signs
  assert.ok(long.length <= 31 && 'बिक्री का पूरा हिसाब 2026-2027 की'.startsWith(long.replace(' (2)', '')), long);
  assert.equal(whatIsWrong(copyName("यह शीट राम की है और बहुत लंबी 'है", []), []), null);
});
