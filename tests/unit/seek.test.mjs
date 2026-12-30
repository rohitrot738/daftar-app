import assert from 'node:assert/strict';
import { test } from 'node:test';
import { seek } from '../../web/js/editor/seek.js';

const find = (f, goal, start = 0) => {
  let count = 0;
  const found = seek((x) => { count++; return f(x); }, goal, start);
  assert.ok(count < 600, `${count} tries`);
  return found;
};

test('a straight line gives a plain number', () => {
  assert.deepEqual(find((x) => x * 12, 600), { x: 50, value: 600, isFound: true });
  assert.deepEqual(find((x) => 100 - x / 3, 90, 5), { x: 30, value: 90, isFound: true });
  assert.equal(find((x) => x * 3, 10).x.toFixed(12), '3.333333333333');
  assert.equal(find((x) => x * 3, 10).value, 10);
  assert.equal(find((x) => x * 1.18, 1000).x.toFixed(6), '847.457627');
});

test('the start may be the answer already', () => {
  assert.deepEqual(find((x) => x * 2, 14, 7), { x: 7, value: 14, isFound: true });
});

test('curves, also flat or steep ones, and answers below zero', () => {
  assert.equal(find((x) => x ** 2, 49, 1).x, 7);
  assert.equal(find((x) => x ** 2, 49, -1).x, -7);
  assert.equal(find((x) => x ** 3, -27).x, -3);
  assert.ok(Math.abs(find((x) => Math.exp(x), 20).x - Math.log(20)) < 1e-9);
  assert.ok(Math.abs(find((x) => Math.exp(-x / 1000), 0.5).x - 1000 * Math.log(2)) < 1e-5);
  assert.ok(Math.abs(find((x) => 1 / x, 0.004, 1).x - 250) < 1e-7);
});

test('the rate of a loan, whose formula has no value at zero', () => {
  const pay = (rate) => (500000 * rate) / 12 / (1 - (1 + rate / 12) ** -240), { x, isFound } = find(pay, 4500, 0.2);
  assert.equal(isFound, true);
  assert.ok(Math.abs(pay(x) - 4500) < 1e-6);
  assert.ok(Math.abs(pay(find(pay, 4500, 0).x) - 4500) < 1e-6, 'also from an empty cell');
});

test('large and small sizes', () => {
  assert.equal(find((x) => x * 1e-9, 5).x, 5e9);
  assert.equal(find((x) => x * 1e9, 5).x, 5e-9);
  assert.equal(find((x) => x + 1e12, 1e12 + 7).x, 7);
});

test('an answer behind a step, and one that is rounded', () => {
  assert.equal(find((x) => (x > 100 ? x * 0.9 : x), 180).x, 200);
  const { x, isFound } = find((x) => Math.round(x * 18) / 100, 12.5);
  assert.equal(isFound, true);
  assert.equal(Math.round(x * 18) / 100, 12.5);
  assert.equal(x, Number(x.toFixed(2)), 'a plain one of all that round to it');
});

test('no answer: the nearest one, and it says so', () => {
  const none = find((x) => x ** 2 + 5, 1, 3);
  assert.equal(none.isFound, false);
  assert.ok(Math.abs(none.value - 5) < 1e-3 && Math.abs(none.x) < 0.05, JSON.stringify(none));
  assert.deepEqual(find(() => 8, 9, 4), { x: 4, value: 8, isFound: false }, 'the cell does not count at all');
  assert.deepEqual(find(() => NaN, 9, 4), { x: 4, value: NaN, isFound: false });
  assert.equal(find((x) => 1 / x, 0, 1).isFound, false, 'it comes nearer for ever');
  assert.equal(find((x) => (x < 3 ? -1 : 1), 0, 1).isFound, false, 'a jump over it is not it');
});

test('it stops when the time is over', () => {
  let count = 0;
  const { x, isFound } = seek((x) => { count++; return x ** 2 + 5; }, 1, 3, () => count >= 10);
  assert.equal(isFound, false);
  assert.ok(count <= 11 && Math.abs(x) < 3, `${x} after ${count}`);
});
