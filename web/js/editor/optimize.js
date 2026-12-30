/**
 * The best numbers for some cells within limits, like the solver of Excel. First it finds out whether everything
 * grows in straight lines; then the simplex method gives the very best answer, with whole numbers by branches.
 * Otherwise it follows the slopes of the formulas (an augmented Lagrangian with BFGS) and tries out steps.
 * All of it is a generator: whoever asks can do other things between two steps.
 */
import { plainest } from './seek.js';

const LATE = Symbol('late'), TINY = 1e-9, ALLOWED = 1e-6; // ALLOWED: limits may be missed by this part, as in Excel
const sum = (list, of) => list.reduce((all, one, i) => all + of(one, i), 0);
const dot = (a, b) => sum(a, (one, i) => one * b[i]);

/** Random numbers that are the same every time, so that the same sheet has the same answer. */
function dice(seed = 7) {
  return () => {
    seed = (seed + 0x6D2B79F5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/**
 * The simplex method: the least dot(costs, x) with x ≥ 0.
 * @param {{of: number[], kind: 'atMost'|'equal'|'atLeast', to: number}[]} rows
 * @returns {{status: 'best'|'none'|'endless', x?: number[], cost?: number}}
 */
function* simplex(costs, rows) {
  const count = costs.length, spare = rows.filter((row) => row.kind !== 'equal').length, helps = [];
  const wide = count + spare;
  let extra = count;
  const table = rows.map((row) => {
    const size = Math.max(...row.of.map(Math.abs)) || 1, sign = row.to < 0 ? -1 : 1, line = new Float64Array(wide + rows.length + 1);
    row.of.forEach((one, i) => { line[i] = (sign * one) / size; });
    line[line.length - 1] = (sign * row.to) / size;
    if (row.kind !== 'equal') line[extra++] = (row.kind === 'atMost' ? 1 : -1) * sign;
    return line;
  });
  const end = wide + rows.length;
  // A row starts with its own spare column, or with a help that has to go away first
  let next = count;
  const inside = table.map((line, i) => {
    const own = rows[i].kind === 'equal' ? -1 : next++;
    if (own >= 0 && line[own] > 0) return own;
    helps.push(wide + i);
    line[wide + i] = 1;
    return wide + i;
  });

  const turn = (row, column, top) => {
    const line = table[row], by = line[column];
    for (let k = 0; k <= end; k++) line[k] /= by;
    for (const other of [...table, top]) {
      const times = other[column];
      if (other === line || times === 0) continue;
      for (let k = 0; k <= end; k++) other[k] -= times * line[k];
      other[column] = 0;
    }
    inside[row] = column;
  };
  function* run(top, last) {
    for (let still = 0; ;) {
      yield;
      let column = -1, most = -TINY;
      for (let k = 0; k < last; k++) if (top[k] < most) {
        column = k;
        if (still > 40) break; // the first one, not the steepest: so it never goes round in circles
        most = top[k];
      }
      if (column < 0) return true;
      let row = -1, least = Infinity;
      for (let i = 0; i < table.length; i++) if (table[i][column] > TINY) {
        const far = table[i][end] / table[i][column];
        if (far < least - 1e-12 || (far <= least + 1e-12 && row >= 0 && inside[i] < inside[row])) { least = Math.min(far, least); row = i; }
      }
      if (row < 0) return false;
      still = least > 1e-12 ? 0 : still + 1;
      turn(row, column, top);
    }
  }

  if (helps.length) {
    const top = new Float64Array(end + 1);
    for (const help of helps) for (let k = 0, line = table[help - wide]; k <= end; k++) if (k !== help) top[k] -= line[k];
    yield* run(top, wide);
    if (-top[end] > 1e-7 * Math.max(1, ...table.map((line) => Math.abs(line[end])))) return { status: 'none' };
    inside.forEach((column, row) => {
      if (column < wide) return;
      const other = table[row].findIndex((one, k) => k < wide && Math.abs(one) > 1e-7);
      if (other >= 0) turn(row, other, top);
    });
  }
  const top = new Float64Array(end + 1), size = Math.max(...costs.map(Math.abs)) || 1;
  costs.forEach((one, i) => { top[i] = one / size; });
  inside.forEach((column, row) => {
    const times = top[column];
    if (times) for (let k = 0; k <= end; k++) top[k] -= times * table[row][k];
  });
  if (!(yield* run(top, wide))) return { status: 'endless' };
  const x = Array(count).fill(0);
  inside.forEach((column, row) => { if (column < count) x[column] = table[row][end]; });
  return { status: 'best', x, cost: dot(costs, x) };
}

/** The simplex method with whole numbers: where one is broken, it goes on below and above it. */
function* branches(costs, rows, whole, keep) {
  const waiting = [[]], isEven = costs.every((one, i) => Number.isInteger(one) && (one === 0 || whole.includes(i)));
  let best = null;
  while (waiting.length) {
    const more = waiting.pop(), found = yield* simplex(costs, [...rows, ...more]);
    if (found.status === 'endless') return found;
    if (found.status === 'none' || (best && found.cost > best.cost - (isEven ? 1 - ALLOWED : TINY * Math.abs(best.cost)))) continue;
    const broken = whole.map((i) => ({ i, by: Math.abs(found.x[i] - Math.round(found.x[i])) })).filter(({ by }) => by > ALLOWED).sort((a, b) => b.by - a.by)[0];
    if (!broken) {
      for (const i of whole) found.x[i] = Math.round(found.x[i]);
      best = found;
      keep(found.x);
      continue;
    }
    const at = found.x[broken.i], of = costs.map((_, i) => Number(i === broken.i));
    const below = [...more, { of, kind: 'atMost', to: Math.floor(at) }], above = [...more, { of, kind: 'atLeast', to: Math.ceil(at) }];
    waiting.push(...(at - Math.floor(at) > 0.5 ? [below, above] : [above, below])); // the nearer one is tried first
  }
  return best ?? { status: 'none' };
}

/**
 * @param {object} task
 * @param {(x: number[]) => {value: number, gaps: number[]}} task.evaluate  gaps: how much the left side of each limit is above its right side
 * @param {('atMost'|'equal'|'atLeast')[]} task.kinds  of the limits
 * @param {number[]} task.start
 * @param {'max'|'min'|number} task.goal  a number: exactly this one
 * @param {boolean} task.isSigned  whether numbers below zero are allowed
 * @param {number[]} task.whole  which of the numbers must be whole ones
 * @param {number[][]} task.different  groups in which every number from 1 to their count stands once
 * @param {() => boolean} [task.isLate]
 * @returns {Generator<undefined, {status: string, x: number[], value: number}>}  best: there is no better one. found: no better
 *   one was found. late: the best until now. none, lost (too late to know): no answer. endless: it always gets better. broken: the formulas give no numbers
 */
export function* optimize({ evaluate, kinds, start, goal, isSigned, whole, different, isLate = () => false }) {
  const count = start.length, all = start.map((_, i) => i), isExact = typeof goal === 'number', sign = goal === 'max' ? -1 : 1;
  const mixed = [...new Set(different.flat())], roll = dice();
  const sizes = start.map((one) => Math.max(1, Math.abs(one)));
  let weights = kinds.map(() => 1), exactWeight = 1; // how large the limits are, so that a miss means the same everywhere

  /** What an answer is worth: first how far it misses the limits, then its cost. */
  const look = (x) => {
    const { value, gaps } = evaluate(x), isNumber = Number.isFinite(value) && gaps.every(Number.isFinite);
    const misses = gaps.map((gap, i) => (kinds[i] === 'equal' ? Math.abs(gap) : Math.max(0, kinds[i] === 'atMost' ? gap : -gap)) / weights[i]);
    if (isExact) misses.push(Math.abs(value - goal) / exactWeight);
    if (!isSigned) misses.push(...x.map((one, i) => Math.max(0, -one) / sizes[i]));
    const miss = isNumber ? Math.max(0, ...misses) : Infinity;
    return { x, value, gaps, isNumber, miss: miss <= TINY ? 0 : miss, cost: isExact ? 0 : sign * value };
  };
  const isBetter = (a, b) => !b || (a.miss <= ALLOWED && b.miss <= ALLOWED ? a.cost < b.cost - TINY * TINY : a.miss < b.miss);
  let best = null;
  const keep = (x) => {
    const one = look(x);
    if (one.isNumber && isBetter(one, best)) best = one;
    return one;
  };
  const answer = (status) => {
    if (!best || best.miss > ALLOWED) return { status: status === 'late' ? 'lost' : status === 'broken' ? status : 'none', x: (best?.x ?? start).map((one) => one + 0), value: best?.value ?? NaN };
    tidy();
    return { status, x: best.x.map((one) => one + 0), value: best.value };
  };
  /** 9.9999998 becomes 10 where that is as good. */
  const tidy = () => {
    const asGood = (x) => {
      const one = look(x);
      const spare = one.miss === 0 ? TINY + 10 * best.miss : TINY; // a limit that was missed by a hair may have made it look better
      if (!one.isNumber || one.miss > best.miss || one.cost > best.cost + spare * Math.abs(best.cost)) return false;
      best = one;
      return true;
    };
    for (const near of [1e-3, 1e-4, 1e-5, 1e-7, 1e-9]) if (asGood(best.x.map((one, i) => (Math.abs(one) < near * near * sizes[i] ? 0 : plainest(one, near))))) return;
    for (const i of all) for (const near of [1e-3, 1e-5, 1e-7, 1e-9]) if (asGood(best.x.map((one, k) => (k === i ? plainest(one, near) : one)))) break;
  };
  function* pause() {
    yield;
    if (isLate()) throw LATE;
  }
  function* timed(steps) { // a method of its own, with its pauses
    let step = steps.next();
    for (let i = 1; !step.done; i++) {
      if (i % 10 === 0) yield* pause();
      step = steps.next();
    }
    return step.value;
  }

  // ---- straight lines ----

  /** How the result and every limit grow with each number; null when they do not grow in straight lines. */
  function* straight() {
    const zero = evaluate(all.map(() => 0)), list = ({ value, gaps }) => [value, ...gaps];
    const base = list(zero), slopes = base.map(() => Array(count).fill(0));
    if (!base.every(Number.isFinite)) return null;
    for (const i of all) {
      const step = list(evaluate(all.map((k) => Number(k === i))));
      if (!step.every(Number.isFinite)) return null;
      step.forEach((one, row) => { slopes[row][i] = plainest(one - base[row], 1e-12); });
      if (i % 10 === 9) yield* pause();
    }
    const isRight = (x) => list(evaluate(x)).every((one, row) => {
      const size = Math.abs(base[row]) + sum(x, (at, i) => Math.abs(at * slopes[row][i]));
      return Math.abs(one - base[row] - dot(slopes[row], x)) <= TINY * size + 1e-12;
    });
    for (const size of [1, 40, 3000]) {
      if (!isRight(all.map(() => size * (roll() * 2 - Number(isSigned))))) return null;
      yield* pause();
    }
    return { base, slopes, isRight };
  }

  function* line({ base, slopes, isRight }) {
    // A number that may be below zero is the difference of two that may not
    const both = (of) => (isSigned ? [...of, ...of.map((one) => -one)] : of), back = (x) => (isSigned ? all.map((i) => x[i] - x[count + i]) : x);
    const rows = kinds.map((kind, i) => ({ kind, of: both(slopes[i + 1]), to: -base[i + 1] }));
    if (isExact) rows.push({ kind: 'equal', of: both(slopes[0]), to: goal - base[0] });
    const costs = both(isExact ? all.map(() => 0) : slopes[0].map((one) => sign * one));
    if (isSigned && whole.length) for (const i of whole) rows.push({ kind: 'atMost', of: both(all.map((k) => Number(k === i))), to: 1e9 }); // both halves would grow for ever
    const found = yield* timed(whole.length ? branches(costs, rows, isSigned ? [...whole, ...whole.map((i) => i + count)] : whole, (x) => keep(back(x))) : simplex(costs, rows));
    if (found.status !== 'best') return { status: found.status, x: start, value: NaN };
    const x = back(found.x), end = keep(x);
    if (!isRight(x) || end.miss > ALLOWED) return null; // it was straight only near zero
    return answer('best');
  }

  // ---- curves ----

  /** The slopes of the cost and of all limits at x, one line for each. */
  function* slopesAt(x, hold) {
    const list = ({ value, gaps }) => [value, ...gaps], slopes = Array.from({ length: kinds.length + 1 }, () => Array(count).fill(0));
    for (const i of all) {
      if (hold.has(i)) continue;
      const step = 1e-5 * Math.max(sizes[i], Math.abs(x[i])), moved = (by) => list(evaluate(x.map((one, k) => (k === i ? one + by : one))));
      let up = moved(step), down = moved(-step), far = 2 * step;
      if (!down.every(Number.isFinite)) { down = moved(0); far = step; } else if (!up.every(Number.isFinite)) { up = moved(0); far = step; }
      up.forEach((one, row) => { slopes[row][i] = Number.isFinite(one - down[row]) ? (one - down[row]) / far : 0; });
      yield* pause();
    }
    return slopes;
  }

  /** Follows the slopes from x; the numbers in hold stay. @returns the end, also kept if it is the best */
  function* slide(from, hold = new Set()) {
    let x = [...from], slopes = yield* slopesAt(x, hold);
    const long = (of) => Math.sqrt(sum(of, (one, i) => (one * sizes[i]) ** 2));
    const costSize = isExact ? 1 : long(slopes[0]) || 1;
    // Every limit as a line "at most 0" or "equal 0"
    const limits = kinds.map((kind, i) => ({ isEqual: kind === 'equal', way: kind === 'atLeast' ? -1 : 1, row: i + 1, size: long(slopes[i + 1]) || 1 }));
    if (isExact) limits.push({ isEqual: true, way: 1, row: 0, less: goal, size: long(slopes[0]) || 1 });
    const held = isSigned ? [] : all.filter((i) => !hold.has(i));
    let force = 10, before = Infinity;
    const push = limits.map(() => 0), pushUp = held.map(() => 0);
    const missOf = (limit, list) => (limit.way * (list[limit.row] - (limit.less ?? 0))) / limit.size;
    const measure = (x) => {
      const { value, gaps } = evaluate(x), list = [value, ...gaps];
      if (!list.every(Number.isFinite)) return { total: Infinity, list };
      let total = isExact ? 0 : (sign * value) / costSize;
      limits.forEach((limit, i) => {
        const miss = missOf(limit, list);
        total += limit.isEqual ? push[i] * miss + (force / 2) * miss * miss : (Math.max(0, push[i] + force * miss) ** 2 - push[i] ** 2) / (2 * force);
      });
      held.forEach((i, k) => { total += (Math.max(0, pushUp[k] - (force * x[i]) / sizes[i]) ** 2 - pushUp[k] ** 2) / (2 * force); });
      return { total, list };
    };
    const downhill = (x, list, slopes) => {
      const to = isExact ? all.map(() => 0) : slopes[0].map((one) => (sign * one) / costSize);
      limits.forEach((limit, i) => {
        const miss = missOf(limit, list), much = limit.isEqual ? push[i] + force * miss : Math.max(0, push[i] + force * miss);
        if (much) slopes[limit.row].forEach((one, k) => { to[k] += (much * limit.way * one) / limit.size; });
      });
      held.forEach((i, k) => { to[i] -= Math.max(0, pushUp[k] - (force * x[i]) / sizes[i]) / sizes[i]; });
      return to.map((one, i) => (hold.has(i) ? 0 : one * sizes[i])); // in steps of the size of each number
    };

    for (let round = 0; round < 14; round++) {
      let now = measure(x), grade = downhill(x, now.list, slopes), turn = all.map((i) => all.map((k) => Number(i === k)));
      let isMoving = false;
      for (let i = 0; i < 20 + 4 * count; i++) {
        let way = turn.map((line) => -dot(line, grade)), slope = dot(way, grade);
        if (!(slope < 0)) { way = grade.map((one) => -one); slope = -dot(grade, grade); turn = all.map((a) => all.map((b) => Number(a === b))); }
        if (-slope < 1e-18) break;
        let far = 1, next, to;
        for (; far > 1e-12; far /= 3) {
          to = x.map((one, k) => one + far * way[k] * sizes[k]);
          next = measure(to);
          if (next.total <= now.total + 1e-4 * far * slope) break;
        }
        yield* pause();
        if (far <= 1e-12) break;
        if (!isExact && Math.max(...to.map((one, k) => Math.abs(one) / sizes[k])) > 1e12) return 'endless';
        slopes = yield* slopesAt(to, hold);
        const after = downhill(to, next.list, slopes), moved = way.map((one) => far * one), turned = after.map((one, k) => one - grade[k]), much = dot(moved, turned);
        if (much > 1e-14) {
          const pulled = turn.map((line) => dot(line, turned)), part = (1 + dot(turned, pulled) / much) / much;
          turn = turn.map((line, a) => line.map((one, b) => one + part * moved[a] * moved[b] - (pulled[a] * moved[b] + moved[a] * pulled[b]) / much));
        }
        const isSmall = Math.max(...moved.map(Math.abs)) < 1e-10;
        isMoving ||= !isSmall;
        [x, now, grade] = [to, next, after];
        if (isSmall) break;
      }
      const misses = limits.map((limit, i) => { const miss = missOf(limit, now.list); return limit.isEqual ? miss : Math.max(miss, -push[i] / force); });
      const low = held.map((i, k) => Math.max(-x[i] / sizes[i], -pushUp[k] / force)), miss = Math.max(0, ...misses.map(Math.abs), ...low.map(Math.abs));
      misses.forEach((one, i) => { push[i] += force * one; });
      low.forEach((one, k) => { pushUp[k] += force * one; });
      if (miss < 1e-10 || (!isMoving && round > 2)) break;
      if (miss > before / 4) force *= 5;
      before = miss;
    }
    keep(x);
    if (!isSigned) keep(x.map((one) => Math.max(0, one)));
    return x;
  }

  /** Tries out single steps and swaps from the best answer, as long as one of them helps. */
  function* step(sizesOfSteps, most) {
    const isWhole = new Set(whole), free = all.filter((i) => !mixed.includes(i));
    let tries = 0;
    const attempt = (change) => {
      const x = [...best.x];
      for (const [i, by] of change) x[i] += by;
      if (!isSigned && x.some((one, i) => one < 0 && best.x[i] >= 0)) return false;
      tries++;
      const one = look(x);
      if (!one.isNumber || !isBetter(one, best)) return false;
      best = one;
      return true;
    };
    for (const size of sizesOfSteps) for (let isGood = true; isGood && tries < most;) {
      isGood = false;
      const steps = free.map((i) => [i, isWhole.has(i) ? Math.max(1, Math.round(size * sizes[i])) : size * sizes[i]]);
      for (const [i, by] of steps) {
        for (const way of [by, -by]) while (tries < most && attempt([[i, way]])) isGood = true;
        yield* pause();
      }
      if (steps.length <= 40) for (let a = 0; a < steps.length; a++) for (let b = a + 1; b < steps.length; b++) {
        for (const [one, two] of [[1, -1], [-1, 1], [1, 1], [-1, -1]]) while (tries < most && attempt([[steps[a][0], one * steps[a][1]], [steps[b][0], two * steps[b][1]]])) isGood = true;
        yield* pause();
      }
      for (const group of different) for (let a = 0; a < group.length; a++) for (let b = a + 1; b < group.length; b++) {
        const by = best.x[group[b]] - best.x[group[a]];
        if (attempt([[group[a], by], [group[b], -by]])) isGood = true;
        if (b - a > 1 && tries < most) { // the whole stretch the other way round: that untangles a way
          const turned = [];
          for (let k = 0; k <= b - a; k++) turned.push([group[a + k], best.x[group[b - k]] - best.x[group[a + k]]]);
          if (attempt(turned)) isGood = true;
        }
        yield* pause();
      }
    }
  }

  const shuffled = (size) => {
    const list = Array.from({ length: size }, (_, i) => i + 1);
    for (let i = size - 1; i > 0; i--) { const other = Math.floor(roll() * (i + 1)); [list[i], list[other]] = [list[other], list[i]]; }
    return list;
  };
  /** The start with an order in every group, and whole numbers where they must be. */
  const ordered = (x, order) => {
    const made = [...x];
    for (const i of whole) made[i] = Math.round(made[i]);
    for (const group of different) { const list = order(group.length); group.forEach((i, k) => { made[i] = list[k]; }); }
    return made;
  };

  function* curve(from) {
    const first = look(from);
    if (first.isNumber) {
      const slopes = yield* slopesAt(from, new Set(mixed)), long = (of) => Math.sqrt(sum(of, (one, i) => (one * sizes[i]) ** 2));
      weights = kinds.map((_, i) => Math.max(1, long(slopes[i + 1])));
      exactWeight = Math.max(1, Math.abs(goal) || 0);
    }
    const hold = new Set(mixed), isFree = count > mixed.length;
    const inOrder = ordered(from, (size) => Array.from({ length: size }, (_, i) => i + 1));
    keep(mixed.length ? inOrder : from);
    if (isFree) {
      const starts = [mixed.length ? inOrder : from, ...[1, 5, 1, 30].map((wide) => all.map((i) => (hold.has(i) ? inOrder[i] : from[i] + sizes[i] * wide * (roll() * 2 - Number(isSigned || from[i] > 0)))))];
      let isSame = 0;
      for (const x of starts) {
        const before = best;
        if (!look(x).isNumber) continue;
        const end = yield* slide(isSigned ? x : x.map((one, i) => (hold.has(i) ? one : Math.max(0, one))), hold);
        if (end === 'endless' && whole.length === 0) { if (look(best?.x ?? x).miss <= ALLOWED) return { status: 'endless', x: start, value: NaN }; continue; }
        if (before && before.miss <= ALLOWED && best && best.cost > before.cost - 1e-6 * Math.abs(before.cost || 1) && ++isSame === 2) break; // twice nothing better: enough
      }
    }
    if (!best) return { status: 'broken', x: start, value: NaN };
    if (whole.length || mixed.length) {
      const relaxed = best.x, options = [relaxed.map((one, i) => (whole.includes(i) ? Math.round(one) : one)), relaxed.map((one, i) => (whole.includes(i) ? Math.floor(one) : one))];
      best = null;
      for (const x of options) keep(mixed.length ? ordered(x, (size) => Array.from({ length: size }, (_, i) => i + 1)) : x);
      if (!best) best = look(options[0]);
      const small = [0.3, 0.1, 0.03, 0.01, 1e-3, 1e-4], rounds = mixed.length || whole.length > 1 ? 12 : 1;
      let top = null;
      for (let round = 0; round < rounds; round++) {
        yield* step(small, 4000 + 200 * count);
        const rest = all.filter((i) => !whole.includes(i) && !hold.has(i));
        if (rest.length) yield* slide(best.x, new Set([...whole, ...mixed]));
        if (isBetter(best, top)) top = best;
        // Away from here, and again: another order, or some other whole numbers
        const away = ordered(top.x, shuffled);
        for (const i of whole) if (roll() < 0.5) away[i] = Math.max(isSigned ? -Infinity : 0, away[i] + Math.round((roll() * 2 - 1) * Math.max(3, sizes[i] / 5)));
        best = look(away);
        if (!best.isNumber) best = top;
        try { yield* pause(); } catch (late) { best = isBetter(best, top) ? best : top; throw late; }
      }
      best = isBetter(best, top) ? best : top;
    } else yield* step([0.1, 0.01, 1e-3, 1e-4, 1e-6], 60 * count + 200); // steps also cross the edges that slopes don't see
    return answer('found');
  }

  try {
    const lines = mixed.length ? null : yield* straight(), found = lines && (yield* line(lines));
    if (found) return found;
    const from = best && best.miss < Infinity ? best.x : look(start).isNumber || mixed.length ? start : all.map(() => 1);
    if (!mixed.length && !look(from).isNumber) return { status: 'broken', x: start, value: NaN };
    return yield* curve(from);
  } catch (late) {
    if (late !== LATE) throw late;
    return answer('late');
  }
}
