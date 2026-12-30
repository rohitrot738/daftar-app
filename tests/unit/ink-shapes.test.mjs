// What a stroke of the pen was meant to be: a hand draws no straight lines and closes no circle.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { shapeOf } from '../../web/js/editor/ink-shapes.js';

/** The same trembling hand in every run. */
function hand(seed = 1) {
  let state = seed;
  return () => { state = (state * 16807) % 2147483647; return state / 2147483647 - 0.5; };
}
/** A stroke along these corners, with `shake` of trembling to both sides. */
function stroke(corners, { shake = 1, step = 2, seed } = {}) {
  const tremble = hand(seed), points = [];
  corners.slice(1).forEach((to, i) => {
    const from = corners[i], count = Math.max(2, Math.round(Math.hypot(to[0] - from[0], to[1] - from[1]) / step));
    for (let j = 0; j < count; j++) points.push([0, 1].map((k) => from[k] + (to[k] - from[k]) * j / count + tremble() * shake));
  });
  return [...points, corners.at(-1)];
}
const round = (cx, cy, a, b, from = 0, turns = 1) => Array.from({ length: 60 }, (_, i) => { const angle = from + i / 59 * turns * 2 * Math.PI; return [cx + a * Math.cos(angle), cy + b * Math.sin(angle)]; });
const near = (a, b, most) => assert.ok(Math.abs(a - b) <= most, `${a} is not near ${b}`);
const nearBox = (found, box, most = 3) => found.forEach((value, i) => near(value, box[i], most));

test('a line that trembles is straight, and lies flat when it nearly does', () => {
  const tilted = shapeOf(stroke([[10, 10], [60, 40]]));
  assert.equal(tilted.kind, 'line');
  nearBox(tilted.points.flat(), [10, 10, 60, 40], 1);
  const flat = shapeOf(stroke([[10, 10], [80, 12]]));
  assert.equal(flat.points[0][1], flat.points[1][1]);
  const upright = shapeOf(stroke([[10, 10], [11, 60]]));
  assert.equal(upright.points[0][0], upright.points[1][0]);
});

test('something round is an ellipse, and a circle when it is nearly one', () => {
  const ellipse = shapeOf(stroke(round(50, 40, 40, 20, 1), { shake: 2 }));
  assert.equal(ellipse.kind, 'ellipse');
  nearBox(ellipse.box, [10, 20, 80, 40]);
  const [, , width, height] = shapeOf(stroke(round(50, 40, 21, 19, 2), { shake: 1 })).box;
  assert.equal(width, height);
  assert.equal(shapeOf(stroke(round(50, 40, 30, 30, 0, 0.93))).kind, 'ellipse', 'its ends do not meet');
  assert.equal(shapeOf(stroke(round(50, 40, 30, 30, 0, 1.1))).kind, 'ellipse', 'it goes on beyond its beginning');
});

test('four corners are a rectangle, a square or a diamond', () => {
  const rect = shapeOf(stroke([[10, 10], [70, 12], [71, 50], [9, 48], [11, 13]]));
  assert.equal(rect.kind, 'rect');
  nearBox(rect.box, [10, 11, 60, 38]);
  const [, , width, height] = shapeOf(stroke([[10, 10], [50, 10], [50, 48], [10, 49], [10, 10]])).box;
  assert.equal(width, height);
  const diamond = shapeOf(stroke([[40, 10], [70, 40], [41, 71], [10, 40], [40, 12]]));
  assert.equal(diamond.kind, 'diamond');
  nearBox(diamond.box, [10, 10, 60, 60]);
});

test('three corners are a triangle, where its corners are', () => {
  const even = shapeOf(stroke([[40, 10], [70, 60], [10, 61], [40, 12]]));
  assert.equal(even.kind, 'triangle');
  nearBox(even.box, [10, 10, 60, 50]);
  const other = shapeOf(stroke([[10, 10], [70, 30], [20, 60], [11, 12]]));
  assert.equal(other.kind, 'polygon');
  assert.equal(other.points.length, 3);
});

test('other forms with corners get straight sides', () => {
  const five = shapeOf(stroke([[40, 10], [70, 32], [58, 68], [22, 68], [10, 32], [40, 11]]));
  assert.equal(five.kind, 'polygon');
  assert.equal(five.points.length, 5);
  const leaning = shapeOf(stroke([[30, 10], [90, 10], [70, 50], [10, 50], [30, 11]]));
  assert.equal(leaning.kind, 'polygon');
  assert.equal(leaning.points.length, 4);
});

test('it does not matter where the hand begins, which way it goes and how large it writes', () => {
  const corners = [[10, 10], [70, 10], [70, 50], [10, 50]];
  for (let from = 0; from < 4; from++) for (const isBack of [false, true]) for (const size of [0.3, 1, 2.5]) {
    const way = [...corners.slice(from), ...corners.slice(0, from + 1)].map((point) => point.map((value) => value * size));
    assert.equal(shapeOf(stroke(isBack ? way.reverse() : way, { shake: size, step: 2 * size, seed: from + 5 })).kind, 'rect', `${from} ${isBack} ${size}`);
  }
  const middle = stroke([[40, 10], [70, 10], [70, 50], [10, 50], [10, 10], [38, 10]]);
  assert.equal(shapeOf(middle).kind, 'rect', 'from the middle of a side');
});

test('letters, waves and dots stay as they were written', () => {
  assert.equal(shapeOf(stroke([[10, 10], [20, 40], [30, 10], [40, 40], [50, 10]])), null);
  assert.equal(shapeOf(Array.from({ length: 60 }, (_, i) => [i * 2, 20 + 10 * Math.sin(i / 5)])), null);
  assert.equal(shapeOf([[10, 10], [10.4, 10.2]]), null);
  assert.equal(shapeOf(round(50, 40, 30, 30, 0, 0.5)), null, 'half a circle');
  assert.equal(shapeOf(stroke([[10, 10], [60, 60], [60, 10], [10, 60], [10, 12]])), null, 'it crosses itself');
});
