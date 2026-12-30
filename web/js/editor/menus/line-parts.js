// What a line looks like: its kind, its width and its colour. For the border of a page, those of a table, and the outline of a shape.
import { t } from '../../strings.js';
import { colours } from '../tools-text.js';
import { moreColours } from './more-colours.js';
import { oneOf, percent } from './small-parts.js';

export const LINES = { single: 1, double: 3, dotted: 4, dashed: 5 }; // the engine's numbers
export const DASHES = { solid: 6, roundDots: 10, squareDots: 7, dash: 0, dashDot: 1, longDash: 3, longDashDot: 4, longDashDotDot: 5 }; // those for a shape

export const lineName = (kind, kinds = LINES) => { const id = Object.keys(kinds).find((id) => kinds[id] === kind); return id ? t(`line.${id}`) : t('part.own'); };

/**
 * @param {() => {kind: number, size: number, colour: string}|null} now  the size is in points, the colour is like 'FF0000'. null: there is no line
 * @param {(part: object) => void} change  gets what is new, like {size: 2}
 * @param {{kinds: Record<string, number>, most: number}} [choice]  most: how wide it can be
 */
export const lineParts = (now, change, { kinds = LINES, most = 6 } = {}) => [
  {
    id: 'lineKind', value: () => (now() ? lineName(now().kind, kinds) : ''),
    list: () => Object.entries(kinds).map(([id, kind]) => ({ id: `line-${id}`, name: t(`line.${id}`), isOn: () => now()?.kind === kind, run: () => change({ kind }) })),
  },
  { id: 'lineSize', step: 0.25, min: 0.25, max: most, unit: t('unit.point'), isOff: () => !now(), value: () => now()?.size, set: (size) => change({ size }) },
  { id: 'lineColour', row: colours('lineColour', (colour) => change({ colour }), () => now()?.colour ?? null) },
  moreColours('lineColour', () => now()?.colour ?? null, (colour) => change({ colour })),
];

const NEW_LINE = { kind: DASHES.solid, size: 1, colour: '000000', faint: 0 };
const ENDS = { none: 0, triangle: 5, arrow: 1, stealth: 4, diamond: 2, oval: 3 };
const END_SIZES = { small: 0, middle: 4, large: 8 };
const JOINS = { round: 1, bevel: 2, miter: 3 };

/**
 * A page for the outline of a shape, of letters or of a part of a chart.
 * @param {() => object|null} now  see readLine() in looks.js
 * @param {(line: object|null) => void} put
 */
export const linePart = (id, now, put, { hasArrows = () => false } = {}) => {
  const edit = (part) => put({ ...NEW_LINE, ...now(), ...part });
  const end = (id, key) => ({ id, value: () => t(`lineEnd.${Object.keys(ENDS).find((one) => ENDS[one] === (now()?.[key] ?? 0))}`), list: () => oneOf(id, ENDS, (one) => t(`lineEnd.${one}`), () => now()?.[key] ?? 0, (value) => edit({ [key]: value })) });
  const endSize = (id, key) => ({ id, row: Object.entries(END_SIZES).map(([size, number]) => ({ id: `${id}-${size}`, text: t(`size.${size}`), name: t(`size.${size}`), isOn: () => now()?.[key] === number, run: () => edit({ [key]: number }) })) });
  return {
    id, value: () => (now() ? lineName(now().kind, DASHES) : t('part.none')),
    page: () => [
      { id: 'lineShown', isOn: () => Boolean(now()), run: () => put(now() ? null : NEW_LINE) },
      ...lineParts(now, edit, { kinds: DASHES, most: 20 }),
      percent('lineFaint', () => now()?.faint ?? 0, (faint) => edit({ faint }), { isOff: () => !now() }),
      { id: 'lineJoin', row: Object.entries(JOINS).map(([join, number]) => ({ id: `lineJoin-${join}`, text: t(`lineJoin.${join}`), name: t(`lineJoin.${join}`), isOn: () => now()?.join === number, run: () => edit({ join: number }) })) },
      ...(hasArrows() ? [end('lineStart', 'start'), endSize('lineStartSize', 'startSize'), end('lineEnd', 'end'), endSize('lineEndSize', 'endSize')] : []),
    ],
  };
};
