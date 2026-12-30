import assert from 'node:assert/strict';
import { test } from 'node:test';
import { withoutDollars } from '../../web/js/editor/cell-names.js';

test('names of cells are shown without the signs that keep them in place', () => {
  assert.equal(withoutDollars('Sheet1!$A$1:$C$4'), 'Sheet1!A1:C4');
  assert.equal(withoutDollars("'a $5 ''b'' $'!$A$1,Sheet2!$B:$B"), "'a $5 ''b'' $'!A1,Sheet2!B:B");
  assert.equal(withoutDollars(''), '');
});
