// The page for the lines around the chosen cells.
import { t } from '../../strings.js';
import { colours, toColour } from '../tools-text.js';
import { moreColours } from './more-colours.js';

const DASH = [5, 3], DOT = [1.5, 3], LONG = [9, 4];
// What a line looks like beside its name: how thick it is, and its parts
const SAMPLES = {
  hair: [1, 1, 1], dotted: [1.5, ...DOT], dashed: [1.5, ...DASH], dashDot: [1.5, ...LONG, ...DOT], dashDotDot: [1.5, ...LONG, ...DOT, ...DOT], thin: [1.5],
  mediumDashed: [2.5, ...LONG], mediumDashDot: [2.5, ...LONG, 3, 4], mediumDashDotDot: [2.5, ...LONG, 3, 4, 3, 4], slantDashDot: [2.5, 11, 2, 5, 2],
  medium: [2.5], thick: [4], double: [1.5],
};
const OUTER = ['top', 'bottom', 'left', 'right'], ACROSS = ['down', 'up'];

/** @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells */
export function bordersPart(engine, cells) {
  const { api, Asc } = engine, { c_oAscBorderStyles: STYLES, c_oAscBorderOptions: SIDES } = Asc;
  const KINDS = {
    hair: STYLES.Hair, dotted: STYLES.Dotted, dashed: STYLES.Dashed, dashDot: STYLES.DashDot, dashDotDot: STYLES.DashDotDot, thin: STYLES.Thin,
    mediumDashed: STYLES.MediumDashed, mediumDashDot: STYLES.MediumDashDot, mediumDashDotDot: STYLES.MediumDashDotDot, slantDashDot: STYLES.SlantDashDot,
    medium: STYLES.Medium, thick: STYLES.Thick, double: STYLES.Double,
  };
  const PLACES = { top: SIDES.Top, bottom: SIDES.Bottom, left: SIDES.Left, right: SIDES.Right, rows: SIDES.InnerH, columns: SIDES.InnerV, down: SIDES.DiagD, up: SIDES.DiagU };
  let pen = { kind: KINDS.thin, colour: '000000' }, seen = null;

  /** The lines that are there. All parts of the page ask at the same time. */
  function lines() {
    if (!seen) {
      seen = engine.linesHere();
      queueMicrotask(() => { seen = null; });
    }
    return seen;
  }
  const usable = () => Object.keys(PLACES).filter((side) => !ACROSS.includes(side) && lines()[side] !== undefined);
  const inner = () => usable().filter((side) => !OUTER.includes(side));
  const drawn = () => Object.keys(PLACES).filter((side) => lines()[side]);
  const areDrawn = (sides) => sides.length > 0 && sides.every((side) => lines()[side]);
  const draw = cells((sides) => {
    const all = [];
    for (const side of sides) all[PLACES[side]] = new Asc.asc_CBorder(pen.kind, toColour(engine, pen.colour));
    api.asc_setCellBorders(all);
    seen = null;
  });
  const erase = cells((sides) => { engine.eraseLines(sides); seen = null; });
  /** The lines that are there get the new look at once. */
  function change(part) {
    pen = { ...pen, ...part };
    if (drawn().length) draw(drawn());
  }
  const kindName = (kind) => { const id = Object.keys(KINDS).find((id) => KINDS[id] === kind); return id ? t(`cellLine.${id}`) : ''; };
  const side = (id, icon) => ({
    id: `cellBorder-${id}`, ...icon, name: t(`side.${id}`), isOff: () => lines()[id] === undefined, isOn: () => areDrawn([id]), run: () => (areDrawn([id]) ? erase([id]) : draw([id])),
  });
  const sides = (id, icon, of) => ({
    id: `cellBorder-${id}`, ...icon, name: t(`side.${id}`), isOff: () => !of().length, run: () => draw(of()),
    isOn: () => areDrawn(of()) && drawn().filter((side) => !ACROSS.includes(side)).length === of().length,
  });
  return {
    id: 'cellBorders',
    value: () => { const [first] = drawn(); return first ? kindName(lines()[first].kind) : t('part.none'); },
    opens() { const [first] = drawn(); if (first) pen = lines()[first]; },
    page: () => [
      {
        id: 'cellBorderSides', wraps: true,
        row: [
          { id: 'cellBorder-none', icon: 'border-none', name: t('part.none'), isOn: () => !drawn().length, run: cells(() => { api.asc_setCellBorders([]); seen = null; }) },
          sides('all', { icon: 'border-all' }, usable), sides('outer', { icon: 'border-outer' }, () => OUTER), sides('inner', { icon: 'border-inner' }, inner),
          side('top', { icon: 'border-top' }), side('bottom', { icon: 'border-bottom' }), side('left', { icon: 'border-left' }), side('right', { icon: 'border-right' }),
          side('rows', { icon: 'border-horizontal' }), side('columns', { icon: 'border-vertical' }), side('down', { icon: 'backslash' }), side('up', { icon: 'slash' }),
        ],
      },
      {
        id: 'cellLine', value: () => kindName(pen.kind),
        list: () => Object.entries(KINDS).map(([id, kind]) => ({ id: `cellLine-${id}`, name: t(`cellLine.${id}`), line: { parts: SAMPLES[id], isDouble: id === 'double' }, isOn: () => pen.kind === kind, run: () => change({ kind }) })),
      },
      { id: 'cellLineColour', row: colours('cellLineColour', (colour) => change({ colour }), () => pen.colour) },
      moreColours('cellLineColour', () => pen.colour, (colour) => change({ colour })),
    ],
  };
}
