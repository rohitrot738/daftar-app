// Looks for the numbers that a person wants, by trying them in the sheet itself: its formulas calculate, seek.js and optimize.js choose.
import { numberOf } from './parts.js';
import { optimize } from './optimize.js';
import { seek } from './seek.js';

export const MOST = 200; // so many cells can change at once, as in Excel
const MANY = 1000, SLICE = 40, SEEKS = 10000; // cells in limits; ms between two looks at the screen; ms for one number
export const COMPARED = { atMost: 'atMost', atLeast: 'atLeast', equal: 'equal' };

/** What is wrong with cells for this use, as {problem, cells}, or their list. */
function cellsFor(engine, text, most, isBad = () => null) {
  const { problem, cells } = engine.cellsFor(text, most);
  if (problem) return { problem, cells: text };
  const wrong = cells.find((cell) => isBad(cell));
  return wrong ? { problem: isBad(wrong), cells: wrong.name } : { list: cells };
}
const changes = (cell) => (cell.isFormula ? 'formula' : cell.isLocked ? 'locked' : cell.number === null ? 'words' : null);
/** The one cell with the result. */
function resultCell(engine, text) {
  if (engine.calculation().isWaiting) engine.calculate(false); // else the old result would be an answer to other numbers
  const found = cellsFor(engine, text, MANY);
  if (found.problem) return found;
  if (found.list.length !== 1) return { problem: 'one', cells: text };
  return found.list[0].isFormula ? found : { problem: 'noFormula', cells: found.list[0].name };
}

/**
 * One number for one result.
 * @param {{of: string, to: number, by: string}} question
 * @returns {{problem: string, cells: string}|{x: number, value: number, isFound: boolean, of: object, by: object}}  of, by: the cells as they were
 */
export function findNumber(engine, { of, to, by }) {
  const result = resultCell(engine, of), changed = result.problem ? result : cellsFor(engine, by, MANY, changes);
  if (changed.problem) return changed;
  if (changed.list.length !== 1) return { problem: 'one', cells: by };
  const trial = engine.trial(by, [of]), until = performance.now() + SEEKS;
  trial.begin();
  try {
    const found = seek((x) => trial.evaluate([x])[0], to, changed.list[0].number, () => performance.now() > until);
    if (!Number.isFinite(found.value)) return { problem: 'noNumber', cells: result.list[0].name };
    return { ...found, of: result.list[0], by: changed.list[0] };
  } finally {
    trial.end();
  }
}

/** What the solver has to keep to: for each limit how the results are read, or which of the changing numbers it means. */
function limitsOf(engine, limits, changed) {
  const seen = [], rows = [], whole = new Set(), different = [];
  let place = 1; // the first number that is read is the result
  for (const { cells, kind, to } of limits) {
    const left = cellsFor(engine, cells, MANY);
    if (left.problem) return left;
    if (!COMPARED[kind]) {
      const which = left.list.map(({ name }) => changed.findIndex((one) => one.name === name));
      if (which.includes(-1)) return { problem: 'outside', cells };
      if (kind === 'different') different.push(which);
      for (const i of which) {
        whole.add(i);
        if (kind === 'binary') rows.push({ kind: 'atMost', gap: (read, x) => x[i] - 1 }, { kind: 'atLeast', gap: (read, x) => x[i] });
      }
      continue;
    }
    const number = numberOf(to), right = number === null && to ? cellsFor(engine, to, MANY) : { list: [] };
    if (number === null && !to) return { problem: 'noLimit', cells };
    if (right.problem) return right;
    if (number === null && right.list.length !== 1 && right.list.length !== left.list.length) return { problem: 'uneven', cells, to };
    seen.push(cells, ...(number === null ? [to] : []));
    const from = place, start = from + left.list.length;
    left.list.forEach((_, i) => rows.push({ kind, gap: (read) => read[from + i] - (number ?? read[start + (right.list.length === 1 ? 0 : i)]) }));
    place = start + right.list.length;
  }
  return rows.length > MANY ? { problem: 'many', cells: limits.map(({ cells }) => cells).join(', ') } : { seen, rows, whole: [...whole], different };
}

/**
 * The best numbers within limits.
 * @param {{of: string, goal: 'max'|'min'|'exact', exactly: number, by: string, isPositive: boolean, seconds: number, limits: {cells: string, kind: string, to: string}[]}} task
 * @param {() => boolean} isStopped  is asked now and then, while the person can do something
 * @returns {Promise<{problem: string, cells: string}|{status: string, x: number[], value: number, how: string, of: object, by: object[]}>}  status: see optimize.js. how: see sheet-what-if.js of the engine
 */
export async function findBest(engine, task, isStopped) {
  const result = resultCell(engine, task.of), changed = result.problem ? result : cellsFor(engine, task.by, MOST, changes);
  if (changed.problem) return changed;
  const limits = limitsOf(engine, task.limits, changed.list);
  if (limits.problem) return limits;
  const trial = engine.trial(task.by, [task.of, ...limits.seen]), until = performance.now() + task.seconds * 1000;
  const steps = optimize({
    evaluate(x) {
      const read = trial.evaluate(x);
      return { value: read[0], gaps: limits.rows.map(({ gap }) => gap(read, x)) };
    },
    kinds: limits.rows.map(({ kind }) => kind), start: changed.list.map(({ number }) => number), goal: task.goal === 'exact' ? task.exactly : task.goal, isSigned: !task.isPositive,
    whole: limits.whole.filter((i) => !limits.different.flat().includes(i)), different: limits.different, isLate: () => isStopped() || performance.now() > until,
  });
  for (let step; !step?.done;) {
    if (step) await new Promise((resolve) => { setTimeout(resolve); }); // the screen, and a finger on it
    const pause = performance.now() + SLICE;
    trial.begin();
    try {
      do step = steps.next(); while (!step.done && performance.now() < pause);
    } finally {
      trial.end(); // whoever looks at the sheet meanwhile, or keeps a copy of it, finds it as it was
    }
    if (step.done) {
      const { status } = step.value;
      if (status === 'broken') return { problem: 'noNumber', cells: result.list[0].name };
      return { ...step.value, how: limits.different.length ? 'order' : status === 'best' ? 'line' : 'curve', of: result.list[0], by: changed.list };
    }
  }
}
