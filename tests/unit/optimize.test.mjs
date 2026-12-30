import assert from 'node:assert/strict';
import { test } from 'node:test';
import { optimize } from '../../web/js/editor/optimize.js';

/** @param limits  [kind, x => how much the left side is above the right one] */
function solve(value, limits, { count, start = Array(count).fill(0), goal = 'max', ...more }) {
  const steps = optimize({ evaluate: (x) => ({ value: value(x), gaps: limits.map(([, gap]) => gap(x)) }), kinds: limits.map(([kind]) => kind), start, goal, isSigned: false, whole: [], different: [], ...more });
  let step;
  do step = steps.next(); while (!step.done);
  return step.value;
}
const near = (found, wanted, by = 1e-5) => assert.ok(found.length === wanted.length && found.every((one, i) => Math.abs(one - wanted[i]) <= by), `${found} is not ${wanted}`);

test('what to make: straight sums with limits', () => {
  const found = solve(([a, b]) => 3 * a + 5 * b, [['atMost', ([a]) => a - 4], ['atMost', ([, b]) => 2 * b - 12], ['atMost', ([a, b]) => 3 * a + 2 * b - 18]], { count: 2 });
  assert.deepEqual(found, { status: 'best', x: [2, 6], value: 36 });
});

test('the cheapest mixture: at least, and exactly', () => {
  const found = solve(([a, b, c]) => 20 * a + 30 * b + 25 * c, [['equal', ([a, b, c]) => a + b + c - 100], ['atLeast', ([a, b, c]) => 0.1 * a + 0.4 * b + 0.2 * c - 25], ['atMost', ([a]) => a - 40]], { count: 3, goal: 'min' });
  assert.equal(found.status, 'best');
  near(found.x, [40, 45, 15], 1e-9);
  near([found.value], [2525], 1e-6);
});

test('whole numbers only, and yes or no', () => {
  const weights = [5, 7, 4, 3], worth = [8, 11, 6, 4], sum = (of) => (x) => x.reduce((all, one, i) => all + one * of[i], 0);
  const bag = solve(sum(worth), [['atMost', (x) => sum(weights)(x) - 14], ['atMost', (x) => x[0] - 1], ['atMost', (x) => x[1] - 1], ['atMost', (x) => x[2] - 1], ['atMost', (x) => x[3] - 1]], { count: 4, whole: [0, 1, 2, 3] });
  assert.deepEqual(bag, { status: 'best', x: [0, 1, 1, 1], value: 21 });
  const parts = solve(([a, b]) => 5 * a + 4 * b, [['atMost', ([a, b]) => 6 * a + 4 * b - 24], ['atMost', ([a, b]) => a + 2 * b - 6]], { count: 2, whole: [0, 1] });
  assert.deepEqual(parts, { status: 'best', x: [4, 0], value: 20 });
});

test('numbers below zero, when they may be', () => {
  const limits = [['atLeast', ([a]) => a + 7], ['atMost', ([a]) => a - 7]];
  assert.deepEqual(solve(([a]) => 2 * a, limits, { count: 1, goal: 'min', isSigned: true }).x, [-7]);
  assert.deepEqual(solve(([a]) => 2 * a, limits, { count: 1, goal: 'min' }).x, [0]);
});

test('exactly a value', () => {
  const found = solve(([a, b]) => 2 * a + 3 * b, [['atMost', ([a, b]) => a + b - 10], ['equal', ([a, b]) => a - b]], { count: 2, goal: 20 });
  assert.equal(found.status, 'best');
  near(found.x, [4, 4], 1e-9);
  assert.equal(solve(([a]) => 2 * a, [['atMost', ([a]) => a - 3]], { count: 1, goal: 20 }).status, 'none');
});

test('no answer, and one without an end', () => {
  assert.equal(solve(([a]) => a, [['atMost', ([a]) => a - 3], ['atLeast', ([a]) => a - 5]], { count: 1 }).status, 'none');
  assert.equal(solve(([a, b]) => a + b, [['atMost', ([a, b]) => a - b - 5]], { count: 2 }).status, 'endless');
  assert.equal(solve(([a]) => a / 0 - a / 0, [], { count: 1 }).status, 'broken');
});

test('curves', () => {
  const box = solve(([a, b]) => a * b, [['equal', ([a, b]) => 2 * a + 2 * b - 40]], { count: 2, start: [1, 1] });
  assert.equal(box.status, 'found');
  near(box.x, [10, 10], 1e-3);
  assert.deepEqual(box.x, [10, 10], 'and plain numbers where they are as good');
  const price = solve(([p]) => (p - 12) * (1000 - 8 * p), [['atLeast', ([p]) => p - 12]], { count: 1, start: [20] });
  near(price.x, [68.5], 1e-3);
  const low = solve(([a, b]) => (a - 3) ** 2 + (b + 1) ** 2 + 4, [], { count: 2, goal: 'min', isSigned: true });
  near([...low.x, low.value], [3, -1, 4], 1e-3);
  const round = solve(([a, b]) => a + b, [['atMost', ([a, b]) => a ** 2 + b ** 2 - 50]], { count: 2, start: [1, 2] });
  near(round.x, [5, 5], 1e-2);
  assert.ok(round.x[0] ** 2 + round.x[1] ** 2 <= 50 + 1e-6);
});

test('curves with whole numbers', () => {
  const found = solve(([a, b]) => 40 * a - a ** 2 + 30 * b - 2 * b ** 2, [['atMost', ([a, b]) => a + b - 15.5]], { count: 2, start: [1, 1], whole: [0, 1] });
  assert.equal(found.status, 'found');
  assert.ok(found.x.every(Number.isInteger));
  let best = -Infinity;
  for (let a = 0; a <= 15; a++) for (let b = 0; a + b <= 15; b++) best = Math.max(best, 40 * a - a ** 2 + 30 * b - 2 * b ** 2);
  assert.equal(found.value, best);
});

test('an order: every number once', () => {
  const far = [[0, 2, 9, 10, 7], [2, 0, 6, 4, 3], [9, 6, 0, 8, 5], [10, 4, 8, 0, 6], [7, 3, 5, 6, 0]];
  const way = (x) => x.reduce((all, one, i) => all + (far[Math.round(one) - 1]?.[Math.round(x[(i + 1) % x.length]) - 1] ?? NaN), 0);
  const found = solve(way, [], { count: 5, goal: 'min', start: [0, 0, 0, 0, 0], different: [[0, 1, 2, 3, 4]] });
  assert.deepEqual([...found.x].sort(), [1, 2, 3, 4, 5]);
  assert.equal(found.value, 26);
});

test('many at once: a hundred ways to send things', () => {
  const from = Array.from({ length: 10 }, (_, i) => 50 + i * 5), to = Array.from({ length: 10 }, (_, i) => 40 + i * 4), cost = (i, j) => ((i * 7 + j * 13) % 17) + 3;
  const limits = [...from.map((most, i) => ['atMost', (x) => to.reduce((all, _, j) => all + x[i * 10 + j], 0) - most]), ...to.map((least, j) => ['atLeast', (x) => from.reduce((all, _, i) => all + x[i * 10 + j], 0) - least])];
  const began = performance.now(), found = solve((x) => x.reduce((all, one, k) => all + one * cost(Math.floor(k / 10), k % 10), 0), limits, { count: 100, goal: 'min' });
  assert.equal(found.status, 'best');
  assert.ok(limits.every(([kind, gap]) => (kind === 'atMost' ? gap(found.x) <= 1e-9 : gap(found.x) >= -1e-9)));
  assert.ok(performance.now() - began < 3000);
});

test('it stops when the time is over, and gives what it has', () => {
  let calls = 0;
  const found = solve((x) => { calls++; return x.reduce((all, one, i) => all + Math.sin(one * (i + 1)) * 5 - (one - i) ** 2 / 9, 0); }, [], { count: 12, isSigned: true, isLate: () => calls > 400 });
  assert.equal(found.status, 'late');
  assert.equal(found.x.length, 12);
  assert.ok(calls < 700, String(calls));
});
