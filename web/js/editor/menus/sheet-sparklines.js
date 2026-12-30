// Little charts that stand in one cell each: the page that makes them, and the menu "sparklines" that is there while one of their cells is chosen.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { withoutDollars } from '../cell-names.js';
import { colours } from '../tools-text.js';
import { moreColours } from './more-colours.js';
import { oneOf } from './small-parts.js';

const TYPES = [{ type: 'line', icon: 'chart-line' }, { type: 'column', icon: 'chart-bar' }, { type: 'winLoss', icon: 'plus-minus' }];
const POINTS = ['high', 'low', 'first', 'last', 'negative', 'markers'];
const LIMITS = { each: 'each', same: 'same', own: 'own' }, GAPS = { gap: 'gap', line: 'line', zero: 'zero' };

const typeRow = (now, put) => ({ id: 'sparkType', row: TYPES.map(({ type, icon }) => ({ id: `sparkType-${type}`, icon, name: t(`sparkType.${type}`), text: t(`sparkType.${type}`), isOn: () => now() === type, run: () => put(type) })) });
/** Says why the engine would not take these cells. @returns {boolean} */
function isRefused(problem) {
  if (problem) toast(t(`sparkProblem.${problem}`));
  return Boolean(problem);
}
/** A line for the names of cells, which can also be chosen with the finger. */
const cellsPart = (id, value, set, more) => ({ id, field: 'text', late: true, picks: true, value, set: (text) => { if (text !== value()) set(withoutDollars(text)); }, ...more });

export function newSparklinePart(engine) {
  let type = 'line', numbers = '', place = '';
  const problem = () => engine.sparklineProblem(numbers, place);
  return {
    id: 'sparkline',
    opens() { ({ numbers, place } = engine.sparklinesFor()); },
    page: () => [
      typeRow(() => type, (chosen) => { type = chosen; }),
      cellsPart('sparkData', () => numbers, (cells) => { numbers = cells; }),
      cellsPart('sparkPlace', () => place, (cells) => { place = cells; }),
      { note: t('sparkPlace.note') },
      { id: 'sparkMake', icon: 'check', closes: () => !problem(), isOff: () => !numbers || !place, hint: 'hint.sparkCells', run: () => { if (!isRefused(problem())) engine.addSparklines(type, numbers, place); } },
    ],
  };
}

export function sparklineMenu(engine, cells) {
  const now = () => engine.sparklines();
  let last = null; // what is known of them while the finger chooses other cells
  const known = () => { last = now() ?? last; return last; };
  const change = cells((wanted) => engine.changeSparklines(wanted));
  const isLine = ({ sparklines }) => sparklines?.type === 'line';
  const forLine = { isOff: (now) => !isLine(now), hint: 'hint.sparkLine' };
  const move = (numbers, places) => { isRefused(engine.moveSparklines(numbers, places)); };
  const colourPage = (id, colour, put) => [{ id, row: colours(id, put, colour) }, moreColours(id, colour, put)];

  const point = (key) => {
    const id = `spark${key[0].toUpperCase()}${key.slice(1)}`, colour = () => known().colours[key], more = key === 'markers' ? forLine : {};
    return [
      { id, name: t(`sparkPoint.${key}`), isOn: ({ sparklines }) => sparklines?.points[key], run: ({ sparklines }) => change({ points: { [key]: !sparklines.points[key] } }), ...more },
      { id: `${id}Colour`, name: t('sparkPointColour', { point: t(`sparkPoint.${key}`) }), value: () => `#${colour()}`, page: () => colourPage('sparkPointColour', colour, (hex) => change({ colours: { [key]: hex } })), ...more },
    ];
  };
  const limit = (id, key) => {
    const number = () => known()[key];
    return [
      { id, value: () => t(`sparkLimit.${number().kind}`), list: () => oneOf(id, LIMITS, (kind) => t(`sparkLimit.${kind}`), () => number().kind, (kind) => change({ [key]: { kind, number: kind === 'own' ? number().number ?? 0 : null } })) },
      ...(number().kind === 'own' ? [{ id: `${id}Number`, field: 'number', late: true, value: () => String(number().number), set: (text) => { if (text) change({ [key]: { kind: 'own', number: Number(text) } }); } }] : []),
    ];
  };

  return {
    id: 'sparklines', isShown: (now) => Boolean(now.sparklines),
    groups: [
      {
        id: 'sparkCells',
        parts: [
          cellsPart('sparkNumbers', () => known().numbers, (text) => move(text, known().places), { isOff: () => known().isApart, hint: 'hint.sparkApart' }),
          cellsPart('sparkCells', () => known().places, (text) => move(known().numbers, text), { isOff: () => known().isApart || known().numbers.includes(','), hint: 'hint.sparkApart' }),
          cellsPart('sparkHere', () => known().here, (text) => { isRefused(engine.moveSparkline(text)); }),
          { id: 'sparkTogether', icon: 'link', isOff: ({ sparklines }) => !sparklines?.canJoin, hint: 'hint.sparkSeveral', run: cells(() => engine.joinSparklines()) },
          { id: 'sparkApart', icon: 'unlink', isOff: ({ sparklines }) => !sparklines?.canSplit, hint: 'hint.sparkAlone', run: cells(() => engine.splitSparklines()) },
        ],
      },
      {
        id: 'sparkLook',
        parts: [
          typeRow(() => known().type, (type) => change({ type })),
          { id: 'sparkDesign', follows: () => known().type, page: () => [{ id: 'sparkDesigns', wraps: true, row: engine.sparklineDesigns().map((image, i) => ({ id: `sparkDesign-${i}`, name: t('sparkDesign.name', { number: i + 1 }), image, isOn: ({ sparklines }) => sparklines?.design === i, run: () => change({ design: i }) })) }] },
          { id: 'sparkColour', value: () => `#${known().colour}`, page: () => colourPage('sparkColour', () => known().colour, (colour) => change({ colour })) },
          { id: 'sparkWeight', step: 0.25, min: 0.25, max: 6, unit: t('unit.point'), value: () => known().weight, set: (weight) => change({ weight }), ...forLine },
          { id: 'sparkPoints', value: () => POINTS.filter((key) => known().points[key]).map((key) => t(`sparkPoint.${key}`)).join(', '), page: () => POINTS.flatMap(point) },
          {
            id: 'sparkAxis', follows: () => `${known().smallest.kind} ${known().largest.kind}`,
            page: () => [
              { id: 'sparkAxisShown', isOn: ({ sparklines }) => sparklines?.hasAxis, run: ({ sparklines }) => change({ hasAxis: !sparklines.hasAxis }) },
              { id: 'sparkFromRight', isOn: ({ sparklines }) => sparklines?.isFromRight, run: ({ sparklines }) => change({ isFromRight: !sparklines.isFromRight }) },
              ...limit('sparkLeast', 'smallest'), ...limit('sparkMost', 'largest'),
              { id: 'sparkGaps', value: () => t(`gaps.${known().gaps}`), list: () => oneOf('sparkGaps', GAPS, (kind) => t(`gaps.${kind}`), () => known().gaps, (gaps) => change({ gaps })) },
              { id: 'sparkHidden', isOn: ({ sparklines }) => sparklines?.hasHidden, run: ({ sparklines }) => change({ hasHidden: !sparklines.hasHidden }) },
            ],
          },
        ],
      },
      {
        id: 'sparkRemoving',
        parts: [
          { id: 'sparkRemove', icon: 'trash', run: cells(() => engine.removeSparklines(false)) },
          { id: 'sparkRemoveAll', icon: 'trash-x', run: cells(() => engine.removeSparklines(true)) },
        ],
      },
    ],
  };
}
