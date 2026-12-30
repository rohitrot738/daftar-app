import assert from 'node:assert/strict';
import { test } from 'node:test';
import { belowZero, toCode, withThousands } from '../../web/js/editor/number-code.js';

test('letters that mean nothing in a code get their quotes', () => {
  for (const [typed, code] of [
    ['0', '0'], ['#,##0.00', '#,##0.00'], ['0 किलो', '0" किलो"'], ['0 kg', '0" kg"'], ['0.0 "मी"', '0.0 "मी"'], ['dd-mmm-yyyy', 'dd-mmm-yyyy'], ['ddmmyyyy', 'ddmmyyyy'], ['h:mm AM/PM', 'h:mm AM/PM'],
    ['0.00E+00', '0.00E+00'], ['[Red]0;[Blue]-0', '[Red]0;[Blue]-0'], ['[h]:mm:ss', '[h]:mm:ss'], ['mm:ss.0', 'mm:ss.0'], ['General" नग"', 'General" नग"'], ['general', 'General'], ['@ जी', '@" जी"'],
    ['0 mm', '0" mm"'], ['# ?/?', '# ?/?'], ['_(* #,##0_)', '_(* #,##0_)'], ['\\k0', '\\k0'], ['dd mmmm को', 'dd mmmm" को"'], ['[$₹-4009] #,##0', '[$₹-4009] #,##0'], ['₹0', '"₹"0'], ['$0', '$0'], ['  0 ', '0'],
  ]) assert.equal(toCode(typed), code, typed);
});

test('a code that is not whole is none: Excel would call the file damaged', () => {
  for (const typed of ['', ' ', '0"किलो', '[Red0', '0;0;0;@;0', '0\\', '0_', '0*', 'Red]0']) assert.equal(toCode(typed), null, typed);
});

test('thousands apart, and together again', () => {
  for (const [code, apart] of [['0', '#,##0'], ['0.00', '#,##0.00'], ['0.00;[Red]-0.00', '#,##0.00;[Red]-#,##0.00'], ['0%', '#,##0%'], ['[$₹-4009] 0.00', '[$₹-4009] #,##0.00']]) {
    assert.equal(withThousands(code, true), apart);
    assert.equal(withThousands(apart, false), code);
  }
  for (const code of ['General', '@', 'dd-mm-yyyy', '# ?/?', '0.00E+00']) assert.equal(withThousands(code, true), '#,##0.00');
});

test('numbers below zero', () => {
  const at = (code) => belowZero(code).map(({ id, code }) => [id, code]);
  assert.deepEqual(at('General'), [['minus', '#,##0.00'], ['red', '#,##0.00;[Red]-#,##0.00'], ['brackets', '#,##0.00_);(#,##0.00)'], ['redBrackets', '#,##0.00_);[Red](#,##0.00)']]);
  assert.deepEqual(at('#,##0.0_);[Red](#,##0.0)')[1], ['red', '#,##0.0;[Red]-#,##0.0']);
  assert.deepEqual(at('[$₹-4009] #,##0;-[$₹-4009] #,##0')[2], ['brackets', '[$₹-4009] #,##0_);([$₹-4009] #,##0)']);
});
