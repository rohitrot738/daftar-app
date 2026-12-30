/**
 * The number at which a formula gives the wanted result.
 */
const FARTHEST = 1e15;

/** The shortest decimal number that is as good as equal to x. */
export function plainest(x, near = 1e-9) {
  for (let digits = 1; digits < 15; digits++) {
    const short = Number(x.toPrecision(digits));
    if (Math.abs(short - x) <= Math.abs(x) * near) return short;
  }
  return x;
}

/**
 * @param {(x: number) => number} f  what the formula gives when x stands in the cell
 * @param {number} goal
 * @param {number} start  what stands in the cell now
 * @param {() => boolean} [isLate]  true: the nearest until now is enough
 * @returns {{x: number, value: number, isFound: boolean}}  the nearest that there is, if the goal itself can't be reached
 */
export function seek(f, goal, start, isLate = () => false) {
  const points = []; // every try that gave a number: x, and how far too high the result is
  let best = null;
  const at = (x) => {
    if (isLate()) return null;
    const point = { x, off: f(x) - goal };
    if (!Number.isFinite(point.off)) return null;
    points.push(point);
    if (!best || Math.abs(point.off) < Math.abs(best.off)) best = point;
    return point;
  };
  const answer = (isFound) => ({ x: best?.x ?? start, value: f(best?.x ?? start), isFound });
  const crosses = (a, b) => a && b && (a.off < 0) !== (b.off < 0);
  const first = at(start), step = Math.abs(start) / 100 || 0.01;
  if (first?.off === 0) return answer(true);

  let least; // a result as near to the goal as this is the goal: more is not in the numbers
  const isSame = (point) => Math.abs(point.off) <= least;
  const finish = () => {
    const found = best, tried = new Set([found.x]);
    for (let near = 0.01; near > 1e-10; near /= 10) {
      const x = plainest(found.x, near), short = !tried.has(x) && tried.add(x) && at(x);
      if (!short || Math.abs(short.off) > Math.max(Math.abs(found.off), Math.abs(goal) * Number.EPSILON)) continue;
      best = short;
      break;
    }
    return answer(true);
  };

  /** Between two tries, one too high and one too low (after Brent). False: there is a jump or a gap instead. */
  const solve = (a, b) => {
    let c = a, wide = b.x - a.x, last = wide;
    for (let i = 0; i < 120; i++) {
      if (!crosses(b, c)) { c = a; wide = last = b.x - a.x; }
      if (Math.abs(c.off) < Math.abs(b.off)) { a = b; b = c; c = a; }
      const fine = Number.EPSILON * Math.abs(b.x), half = (c.x - b.x) / 2;
      if (b.off === 0 || Math.abs(half) <= fine) break;
      let go = half;
      if (Math.abs(last) >= fine && Math.abs(a.off) > Math.abs(b.off)) {
        const s = b.off / a.off;
        let p, q;
        if (a === c) { p = 2 * half * s; q = 1 - s; } else {
          const t = a.off / c.off, r = b.off / c.off;
          p = s * (2 * half * t * (t - r) - (b.x - a.x) * (r - 1));
          q = (t - 1) * (r - 1) * (s - 1);
        }
        if (p > 0) q = -q; else p = -p;
        if (2 * p < Math.min(3 * half * q - Math.abs(fine * q), Math.abs(last * q))) { go = p / q; last = wide; } else last = half;
      } else last = half;
      wide = go;
      a = b;
      const next = Math.abs(go) > fine ? b.x + go : b.x + Math.sign(half) * (fine || Number.MIN_VALUE);
      b = at(next) ?? at(next + (c.x - next) / 3);
      if (!b) return false;
    }
    return isSame(b) && isSame(best);
  };

  const near = [at(start + step), at(start - step)], known = first ?? near[0] ?? near[1];
  least = Math.abs(goal) * 1e-13 + Math.abs(known?.off ?? 0) * 1e-9;

  // Most formulas are nearly straight: follow the slope as long as that brings much
  if (first && near[0]) for (let i = 0, a = near[0], b = first; i < 8 && a.off !== b.off; i++) {
    const next = at(b.x - b.off * ((b.x - a.x) / (b.off - a.off)));
    if (!next || Math.abs(next.off) > Math.abs(b.off) / 4) break;
    [a, b] = [b, next];
  }
  if (best && isSame(best)) return finish();

  // Then away from the start on both sides, first to where it gets better, until the result passes the goal
  const isBetterUp = !near[1] || (near[0] && Math.abs(near[0].off) <= Math.abs(near[1].off));
  const sides = (isBetterUp ? [1, -1] : [-1, 1]).map((way) => ({ way, last: first ?? near[way > 0 ? 0 : 1] ?? null }));
  for (let far = step, tries = 0; far < FARTHEST && tries < 4; far *= 2) for (const side of sides) {
    const next = at(start + side.way * far);
    if (crosses(next, side.last)) {
      tries++;
      if (solve(side.last, next)) return finish();
    }
    side.last = next ?? side.last;
  }

  // It never passes the goal: perhaps between two of the tries, or it only comes near
  points.sort((a, b) => a.x - b.x);
  const place = points.indexOf(best);
  let low = points[place - 1], high = points[place + 1], middle = best;
  if (low && high && Math.max(Math.abs(low.off), Math.abs(high.off)) > Math.abs(best.off)) for (let i = 0; i < 80 && high.x - low.x > 1e-9 * (Math.abs(middle.x) + step); i++) {
    const isRight = high.x - middle.x > middle.x - low.x;
    const next = at(middle.x + 0.381966 * ((isRight ? high.x : low.x) - middle.x));
    if (!next) break;
    if (crosses(next, middle)) return solve(middle, next) ? finish() : answer(false);
    if (Math.abs(next.off) < Math.abs(middle.off)) { if (isRight) low = middle; else high = middle; middle = next; } else if (isRight) high = next; else low = next;
  }
  return answer(false);
}
