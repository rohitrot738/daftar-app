// Which numbers give the wanted result: one number for one formula (goal seek), and the best numbers within limits (solver).
import { t } from '../../strings.js';
import { showWaiting, toast } from '../../ui.js';
import { plainCells } from '../cell-names.js';
import { numberOf } from '../parts.js';
import { COMPARED, findBest, findNumber } from '../what-if.js';
import { openSheet } from './sheet-page.js';
import { oneOf } from './small-parts.js';

const GOALS = ['max', 'min', 'exact'], LIMITS = ['atMost', 'atLeast', 'equal', 'whole', 'binary', 'different'];
const SECONDS = 30, QUIET = 400, SHOWN = 20; // how long the solver may take; ms until it says that it takes long; so many cells on the page of the answer
const same = (ids) => Object.fromEntries(ids.map((id) => [id, id]));
const tell = ({ problem, ...about }) => toast(t(`whatIf.${problem}`, about));

export function whatIfParts(engine, cells) {
  const plain = (text) => plainCells(engine, text, openSheet(engine));
  /** A number that was typed, or what stands there. */
  const tidy = (text) => { const number = numberOf(text); return number === null ? plain(text) : String(number); };
  const cellsField = (id, value, set) => ({ id, field: 'text', late: true, picks: true, max: 8000, value, set: (text) => set(plain(text)) });
  const numberField = (id, value, set) => ({ id, field: 'text', late: true, value, set: (text) => set(tidy(text)) });
  /** The chosen cell, if the result of a formula stands in it. */
  const formulaHere = () => { const chosen = engine.chosenCells(); return /^[A-Z]+\d+$/.test(chosen) && engine.formulaHere().startsWith('=') ? chosen : ''; };
  const textOf = (name) => engine.cellsFor(name, 1).cells[0].text;
  /** What has become of cells: [name, old → new] */
  const changesOf = (before) => before.map(({ name, text }) => [name, `${text || '0'} → ${textOf(name)}`]);
  const undo = (id) => ({
    id, icon: 'arrow-back-up', returns: true,
    run() {
      engine.undo();
      if (engine.calculation().isWaiting) engine.calculate(false); // the old result belongs to the old numbers
    },
  });

  let wanted = { of: '', to: '', by: '' };
  function seek() {
    const { of, by } = wanted, to = numberOf(wanted.to), found = findNumber(engine, { of, to, by });
    if (found.problem) return tell(found);
    const put = () => engine.putNumbers(by, [found.x]);
    if (found.isFound) {
      put();
      const facts = changesOf([found.by, found.of]);
      return Promise.resolve({ id: 'seekDone', page: () => [{ note: t('seek.found') }, { facts }, undo('seekBack')] });
    }
    const short = (number) => String(Number(number.toPrecision(6)));
    return Promise.resolve({
      id: 'seekDone',
      page: () => [
        { note: t('seek.nearest', { wanted: wanted.to }) }, { facts: [[found.by.name, short(found.x)], [found.of.name, short(found.value)]] },
        { id: 'seekNearest', icon: 'check', returns: true, run: cells(put) },
      ],
    });
  }
  const seekPart = {
    id: 'goalSeek', opens() { wanted = { ...wanted, of: formulaHere() || wanted.of }; },
    page: () => [
      { note: t('seek.about') },
      cellsField('seekOf', () => wanted.of, (of) => { wanted.of = of; }),
      numberField('seekTo', () => wanted.to, (to) => { wanted.to = to; }),
      cellsField('seekBy', () => wanted.by, (by) => { wanted.by = by; }),
      { id: 'seekRun', icon: 'target-arrow', isOff: () => !wanted.of || !wanted.by || numberOf(wanted.to) === null, hint: 'hint.seekEmpty', run: cells(seek) },
    ],
  };

  const tasks = new Map(); // what somebody is writing, for each sheet; the file gets it when it is used
  const nothing = () => ({ of: '', goal: 'max', exactly: '0', by: '', isPositive: true, seconds: SECONDS, limits: [] });
  let task = nothing();
  function readTask() {
    const sheet = openSheet(engine), kept = tasks.has(sheet) ? null : engine.solverTask();
    if (kept) tasks.set(sheet, { ...kept, of: plain(kept.of), by: plain(kept.by), seconds: kept.seconds ?? SECONDS, limits: kept.limits.map((limit) => ({ ...limit, cells: plain(limit.cells), to: tidy(limit.to) })) });
    if (!tasks.has(sheet)) tasks.set(sheet, { ...nothing(), of: formulaHere() });
    task = tasks.get(sheet);
  }
  const limitName = ({ cells, kind, to }) => t(`limitIs.${kind}`, { cells, to });
  const limitPart = (limit, id, name) => ({
    id, name, title: t('tool.limit'), follows: () => limit.kind,
    page: () => [
      cellsField('limitCells', () => limit.cells, (cells) => {
        limit.cells = cells;
        if (cells && !task.limits.includes(limit)) task.limits.push(limit);
      }),
      { id: 'limitKind', value: () => t(`limitKind.${limit.kind}`), list: () => oneOf('limitKind', same(LIMITS), (kind) => t(`limitKind.${kind}`), () => limit.kind, (kind) => { limit.kind = kind; }) },
      ...(COMPARED[limit.kind] ? [{ ...cellsField('limitTo', () => limit.to, () => {}), set: (to) => { limit.to = tidy(to); } }] : [{ note: t(`limitAbout.${limit.kind}`) }]),
      { id: 'limitRemove', icon: 'trash', returns: true, run: () => { task.limits = task.limits.filter((one) => one !== limit); } },
    ],
  });

  async function solve() {
    let isStopped = false, waiting;
    const timer = setTimeout(async () => {
      waiting = showWaiting({ title: t('solving'), text: t('solving.text'), buttons: [{ id: 'stop', label: t('button.stop') }] });
      isStopped = await waiting.answered === 'stop';
    }, QUIET);
    const found = await findBest(engine, { ...task, exactly: numberOf(task.exactly) ?? 0 }, () => isStopped).finally(() => {
      clearTimeout(timer);
      waiting?.close();
    });
    if (found.problem) {
      tell(found);
      return { id: '', page: null };
    }
    engine.keepSolverTask({ ...task, seconds: task.seconds === SECONDS ? null : task.seconds, how: found.how });
    if (!['best', 'found', 'late'].includes(found.status)) {
      const isLow = found.status === 'endless' && task.goal === 'min';
      return { id: 'solverDone', page: () => [{ note: isLow ? t('solved.endlessLow') : t(`solved.${found.status}`) }] };
    }
    engine.putNumbers(task.by, found.x);
    const facts = changesOf([...found.by.slice(0, SHOWN), found.of]);
    return {
      id: 'solverDone',
      page: () => [{ note: t(`solved.${found.status}`) }, { facts }, ...(found.by.length > SHOWN ? [{ note: t('solved.more', { count: found.by.length - SHOWN }) }] : []), undo('solverBack')],
    };
  }
  const solverPart = {
    id: 'solver', opens: readTask, follows: () => JSON.stringify([task.goal, task.limits]),
    page: () => [
      { note: t('solver.about') },
      cellsField('solverOf', () => task.of, (of) => { task.of = of; }),
      { id: 'solverGoal', value: () => t(`solverGoal.${task.goal}`), list: () => oneOf('solverGoal', same(GOALS), (goal) => t(`solverGoal.${goal}`), () => task.goal, (goal) => { task.goal = goal; }) },
      ...(task.goal === 'exact' ? [numberField('solverValue', () => task.exactly, (exactly) => { task.exactly = exactly; })] : []),
      cellsField('solverBy', () => task.by, (by) => { task.by = by; }),
      { heading: t('solver.limits') },
      ...task.limits.map((limit, i) => limitPart(limit, `limit-${i}`, limitName(limit))),
      { ...limitPart({ cells: '', kind: 'atMost', to: '' }, 'limitNew', t('tool.limitNew')) },
      { id: 'solverPositive', isOn: () => task.isPositive, run: () => { task.isPositive = !task.isPositive; } },
      { heading: t('solver.search') },
      { id: 'solverTime', step: 10, min: 10, max: 600, unit: t('unit.seconds'), value: () => task.seconds, set: (seconds) => { task.seconds = seconds; } },
      { id: 'solverRun', icon: 'target-arrow', isOff: () => !task.of || !task.by, hint: 'hint.solverEmpty', run: cells(solve) },
      { id: 'solverClear', icon: 'trash', run: () => { task = nothing(); tasks.set(openSheet(engine), task); engine.keepSolverTask(null); } },
    ],
  };
  return [seekPart, solverPart];
}
