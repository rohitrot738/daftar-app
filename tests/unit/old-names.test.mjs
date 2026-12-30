import assert from 'node:assert/strict';
import test from 'node:test';
import { underOldNames } from '../support/names.mjs';

class Sheet {
  constructor(rows) { this.a = rows; }
  b(n) { return this.a[n]; }
  c(fn) { return this.a.map((row) => fn(row, this)); }
  d(other) { return other === this; }
}
const names = { rows: 'a', getRow: 'b', eachRow: 'c', isSame: 'd', text: 'e' };
const engine = (it) => underOldNames(it, names);

test('things are found under their old names, however deep', () => {
  const { rows: [first] } = engine(new Sheet([{ e: 'one' }]));
  assert.equal(first.text, 'one');
  assert.equal(engine(new Sheet([{ e: 'one' }])).getRow(0).text, 'one');
});

test('a name that was kept stays', () => assert.equal(engine({ text: 'kept', e: 'other' }).text, 'kept'));

test('the engine gets the things themselves, and functions get them under the old names', () => {
  const sheet = engine(new Sheet([{ e: 'one' }, { e: 'two' }]));
  assert.equal(sheet.isSame(sheet), true);
  assert.deepEqual([...sheet.eachRow((row, itsSheet) => row.text + itsSheet.rows.length)], ['one2', 'two2']);
});

test('things are made and changed under their old names', () => {
  const real = { Sheet }, sheet = new (engine(real).Sheet)([1]);
  assert.equal(sheet.getRow(0), 1);
  sheet.rows = [2];
  assert.equal(sheet.getRow(0), 2);
});
