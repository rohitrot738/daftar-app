// What a stroke of the pen was meant to be: a line, a circle, a rectangle…

const FLAT = 0.09; // so far a line may lean and still be a level or an upright one: its rise by its length
const EVEN = 0.12; // so much longer one side may be than the other in a circle or a square

const distance = ([ax, ay], [bx, by]) => Math.hypot(ax - bx, ay - by);
const boxOf = (points) => {
  const [xs, ys] = [0, 1].map((k) => points.map((point) => point[k])), [x, y] = [Math.min(...xs), Math.min(...ys)];
  return [x, y, Math.max(...xs) - x, Math.max(...ys) - y];
};
/** How far a point is from the line between two others. */
function away([x, y], [ax, ay], [bx, by]) {
  const length = Math.hypot(bx - ax, by - ay), along = length ? Math.min(1, Math.max(0, ((x - ax) * (bx - ax) + (y - ay) * (by - ay)) / length ** 2)) : 0;
  return Math.hypot(x - ax - along * (bx - ax), y - ay - along * (by - ay));
}

/** The points at which a line really turns. Between them it is nowhere further away than `most`. */
export function turnsOf(points, most) {
  const [first, last] = [points[0], points.at(-1)];
  let far = 0, at = 0;
  points.forEach((point, i) => { const off = away(point, first, last); if (off > far) [far, at] = [off, i]; });
  return far <= most ? [first, last] : [...turnsOf(points.slice(0, at + 1), most).slice(0, -1), ...turnsOf(points.slice(at), most)];
}

/** How much the way turns at a point, from 0 to 180 degrees. */
function bend(before, at, after) {
  const angle = Math.abs(Math.atan2(after[1] - at[1], after[0] - at[0]) - Math.atan2(at[1] - before[1], at[0] - before[0])) * 180 / Math.PI;
  return Math.min(angle, 360 - angle);
}

/** The corners of a closed stroke. */
function cornersOf(points, size) {
  // It is looked at from a real corner on, as the hand may have begun in the middle of a side: the one that is the furthest from the middle.
  const [x, y, width, height] = boxOf(points), middle = [x + width / 2, y + height / 2];
  const from = points.reduce((best, point, i) => (distance(point, middle) > distance(points[best], middle) ? i : best), 0);
  const around = [...points.slice(from), ...points.slice(0, from + 1)];
  const corners = turnsOf(around, size * 0.06).slice(0, -1);
  for (;;) { // where the ends meet and at round corners there are more of them than were meant
    const count = corners.length, neighbours = (i) => [corners[(i + count - 1) % count], corners[i], corners[(i + 1) % count]];
    const needless = corners.findIndex((_, i) => count > 3 && (bend(...neighbours(i)) < 25 || distance(corners[i], corners[(i + 1) % count]) < size * 0.12));
    if (needless < 0) return corners;
    if (bend(...neighbours(needless)) >= 25 && bend(...neighbours((needless + 1) % count)) < bend(...neighbours(needless))) corners.splice((needless + 1) % count, 1);
    else corners.splice(needless, 1);
  }
}

const area = (points) => Math.abs(points.reduce((sum, [x, y], i) => { const [nextX, nextY] = points[(i + 1) % points.length]; return sum + x * nextY - nextX * y; }, 0) / 2);
/** Do all corners turn the same way? A form that crosses itself or has a dent does not. */
function isRound(points) {
  const ways = points.map(([x, y], i) => { const [bx, by] = points[(i + 1) % points.length], [cx, cy] = points[(i + 2) % points.length]; return Math.sign((bx - x) * (cy - by) - (by - y) * (cx - bx)); });
  return ways.every((way) => way === ways[0]);
}

/** The box of something that is as high as wide when it nearly was. */
function evened([x, y, width, height]) {
  if (Math.abs(width - height) > EVEN * Math.max(width, height)) return [x, y, width, height];
  const side = (width + height) / 2;
  return [x + (width - side) / 2, y + (height - side) / 2, side, side];
}

/**
 * @param {number[][]} points  [x, y] of a stroke, in the order in which it was made
 * @returns {{kind: 'line'|'polygon', points: number[][]}|{kind: 'ellipse'|'rect'|'diamond'|'triangle', box: number[]}|null}
 *   box: [x, y, width, height]. null: it is what it is, like a letter
 */
export function shapeOf(points) {
  const [first, last] = [points[0], points.at(-1)], box = boxOf(points), size = Math.hypot(box[2], box[3]);
  const length = points.slice(1).reduce((sum, point, i) => sum + distance(points[i], point), 0);
  if (points.length < 3 || size < 1.5) return null; // mm: a dot

  if (points.every((point) => away(point, first, last) <= distance(first, last) * 0.06)) {
    const [dx, dy] = [last[0] - first[0], last[1] - first[1]].map(Math.abs), [middleX, middleY] = [(first[0] + last[0]) / 2, (first[1] + last[1]) / 2];
    if (dy <= dx * FLAT) return { kind: 'line', points: [[first[0], middleY], [last[0], middleY]] };
    if (dx <= dy * FLAT) return { kind: 'line', points: [[middleX, first[1]], [middleX, last[1]]] };
    return { kind: 'line', points: [first, last] };
  }

  // Its end comes back to its beginning, or goes on beyond it.
  const back = points.findLastIndex((point) => distance(point, first) < size * 0.18);
  const closed = points.slice(0, back + 1);
  if (back < points.length * 0.8 || length < size * 1.8) return null;

  const [x, y, width, height] = boxOf(closed), [middleX, middleY] = [x + width / 2, y + height / 2];
  if (Math.min(width, height) < size * 0.1) return null;
  const offs = closed.map(([px, py]) => Math.abs(Math.hypot((px - middleX) / (width / 2), (py - middleY) / (height / 2)) - 1));
  const corners = cornersOf(closed, size), form = [x, y, width, height];
  if (offs.reduce((sum, off) => sum + off, 0) / offs.length < 0.07 && Math.max(...offs) < 0.2 && corners.length > 3) return { kind: 'ellipse', box: evened(form) };

  // The sides between the corners have to be the stroke itself.
  if (corners.length > 8 || !isRound(corners) || Math.abs(area(corners) - area(closed)) > area(corners) * 0.15) return null;
  if (closed.some((point) => Math.min(...corners.map((corner, i) => away(point, corner, corners[(i + 1) % corners.length]))) > size * 0.09)) return null;
  const isAt = (places, most = 0.16) => places.every(([px, py]) => corners.some(([cx, cy]) => Math.abs(cx - px) < width * most && Math.abs(cy - py) < height * most));
  if (corners.length === 4 && isAt([[x, y], [x + width, y], [x + width, y + height], [x, y + height]])) return { kind: 'rect', box: evened(form) };
  if (corners.length === 4 && isAt([[middleX, y], [x + width, middleY], [middleX, y + height], [x, middleY]])) return { kind: 'diamond', box: evened(form) };
  if (corners.length === 3 && isAt([[middleX, y], [x + width, y + height], [x, y + height]])) return { kind: 'triangle', box: form };
  return { kind: 'polygon', points: corners };
}
