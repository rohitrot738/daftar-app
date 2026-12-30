// What the menu "table" of a document and that of a presentation have in common. What it says and does is about the
// chosen cells, or about the one at the caret.
import { t } from '../../strings.js';
import { colours } from '../tools-text.js';
import { LINES, lineName, lineParts } from './line-parts.js';
import { moreColours } from './more-colours.js';
import { length } from './small-parts.js';

export const SIDES = ['top', 'bottom', 'left', 'right'];
const plain = (colour) => colour?.slice(1).toUpperCase() ?? null;

/**
 * Keeps `inTable` up to date in `state`.
 * @returns {(() => object|null) & {change(values: object): void}}
 *   all about the table at the caret, see table-menu.js and slide-table.js of the engine. change() takes the same names, all of them are one step to undo
 */
export function followTable({ on, table, changeTable, Asc }, state) {
  let known;
  const forget = () => { known = undefined; };
  on('asc_onFocusObject', (objects) => {
    forget();
    state.set({ inTable: objects.some((object) => object.get_ObjectType() === Asc.c_oAscTypeSelectElement.Table) });
  });
  return Object.assign(() => (known === undefined ? known = table() : known), {
    change(values) {
      changeTable(values);
      forget();
    },
  });
}

/**
 * @param {(() => object|null) & {change: Function}} table  what followTable() gives
 * @param {object} text  the tools of pageText()
 * @param {object} looks
 * @param {Record<string, string[]>} looks.groups  the families of designs that stand together, by the name of their group
 * @param {(name: string) => {family: string|undefined, name: string}} looks.styleOf  what a design is called here, by its name in the file
 * @param {Record<string, number>} [looks.kinds]  the kinds of lines: see line-parts.js
 */
export function tableParts(engine, table, text, { groups, styleOf, kinds = LINES }) {
  const { api, Asc } = engine;
  const { change } = table;
  const is = (key, value) => ({ isOn: () => table()[key] === value, run: () => change({ [key]: value }) });
  const word = (id, run, more) => ({ id, text: t(`short.${id}`), run, ...more });

  // ---- rows, columns, cells ----

  const counts = { columns: 2, rows: 1 };
  const count = (id, key, max) => ({ id, step: 1, min: 1, max, digits: 0, value: () => counts[key], set: (number) => { counts[key] = number; } });
  const choose = { id: 'choose', row: [word('chooseCell', () => api.selectCell()), word('chooseRow', () => api.selectRow()), word('chooseColumn', () => api.selectColumn()), word('chooseTable', () => api.selectTable())] };
  const add = {
    id: 'addCells',
    row: [
      { id: 'rowAbove', icon: 'row-insert-top', run: () => api.addRowAbove(1) }, { id: 'rowBelow', icon: 'row-insert-bottom', run: () => api.addRowBelow(1) },
      { id: 'columnLeft', icon: 'column-insert-left', run: () => api.addColumnLeft(1) }, { id: 'columnRight', icon: 'column-insert-right', run: () => api.addColumnRight(1) },
    ],
  };
  /** @param {object[]} [some]  tools for cells alone */
  const remove = (some = []) => ({
    id: 'removeCells',
    row: [{ id: 'deleteRow', icon: 'row-remove', run: () => api.remRow() }, { id: 'deleteColumn', icon: 'column-remove', run: () => api.remColumn() }, ...some, { id: 'deleteTable', icon: 'table-off', run: () => api.remTable() }],
  });
  const merge = { id: 'mergeCells', icon: 'arrows-join-2', run: () => api.MergeCells(), isOff: () => !table().canMerge, hint: 'hint.severalCells' };
  const split = {
    id: 'splitCells', isOff: () => !table().canSplit, hint: 'hint.oneCell',
    page: () => [count('splitColumns', 'columns', 20), count('splitRows', 'rows', 20), { id: 'splitMake', icon: 'check', run: () => api.SplitCell(counts.columns, counts.rows), returns: true }],
  };

  // ---- how it looks ----

  const look = (id, key) => ({ id, isOn: () => table().look[key], run: () => { const { look } = table(); change({ look: { ...look, [key]: !look[key] } }); } });
  const looks = [look('lookHeader', 'header'), look('lookTotal', 'total'), look('lookRows', 'rows'), look('lookFirst', 'first'), look('lookLast', 'last'), look('lookColumns', 'columns')];
  const style = {
    id: 'tableStyle',
    value: () => { const now = engine.tableStyles().find(({ id }) => id === table().style); return now ? styleOf(now.name).name : ''; },
    page() {
      const styles = engine.tableStyles().map((style) => ({ ...style, ...styleOf(style.name) }));
      return Object.entries(groups).map(([group, families]) => ({
        id: `tableStyles.${group}`, wraps: true,
        row: families.flatMap((family) => styles.filter((style) => style.family === family)).map(({ id, name }) => ({
          id: `tableStyle-${id}`, name, image: () => engine.tableStylePicture(id), isOn: () => table().style === id, run: () => change({ style: id }),
        })),
      })).filter(({ row }) => row.length);
    },
  };
  const shadeNow = () => plain(table().shade), putShade = (hex) => change({ shade: hex && `#${hex}` });
  const shade = [
    {
      id: 'cellShade',
      row: [{ id: 'cellShade-none', icon: 'circle-off', name: t('part.none'), isOn: () => table().shade === null, run: () => putShade(null) }, ...colours('cellShade', putShade, shadeNow)],
    },
    moreColours('cellShade', shadeNow, putShade),
  ];

  let pen = { kind: Object.values(kinds)[0], size: 0.5, colour: '#000000' };
  const usable = () => { const { hasRows, hasColumns } = table(); return [...SIDES, ...(hasRows ? ['rows'] : []), ...(hasColumns ? ['columns'] : [])]; };
  const inner = () => usable().filter((side) => !SIDES.includes(side));
  const drawn = () => usable().filter((side) => table().borders[side]);
  const putLines = (sides, line = pen) => change({ borders: Object.fromEntries(sides.map((side) => [side, line])) });
  const areDrawn = (sides) => sides.length > 0 && sides.every((side) => table().borders[side]);
  /** The lines that are there get the new look at once. */
  const changePen = ({ colour, ...others }) => {
    pen = { ...pen, ...others, ...(colour && { colour: `#${colour}` }) };
    if (drawn().length) putLines(drawn());
  };
  const side = (id, icon) => ({
    id: `cellBorder-${id}`, ...icon, name: t(`side.${id}`), isOff: () => !usable().includes(id), isOn: () => areDrawn([id]), run: () => putLines([id], areDrawn([id]) ? null : pen),
  });
  const sides = (id, icon, of) => ({
    id: `cellBorder-${id}`, ...icon, name: t(`side.${id}`), isOff: () => !of().length, isOn: () => areDrawn(of()) && drawn().length === of().length, run: () => putLines(of()),
  });
  const borders = {
    id: 'cellBorders',
    value: () => { const [first] = drawn(); return first ? lineName(table().borders[first].kind, kinds) : t('part.none'); },
    opens() { const [first] = drawn(); if (first) pen = table().borders[first]; },
    page: () => [
      {
        id: 'cellBorderSides', wraps: true,
        row: [
          { id: 'cellBorder-none', icon: 'border-none', name: t('part.none'), isOn: () => !drawn().length, run: () => putLines(usable(), null) },
          sides('all', { icon: 'border-all' }, usable), sides('outer', { icon: 'border-outer' }, () => SIDES), sides('inner', { icon: 'border-inner' }, inner),
          side('top', { icon: 'border-top' }), side('bottom', { icon: 'border-bottom' }), side('left', { icon: 'border-left' }), side('right', { icon: 'border-right' }), side('rows', { icon: 'border-horizontal' }), side('columns', { icon: 'border-vertical' }),
        ],
      },
      ...lineParts(() => ({ ...pen, colour: plain(pen.colour) }), changePen, { kinds }),
    ],
  };

  // ---- its size ----

  const columnWidth = length('columnWidth', () => table().columnWidth, (mm) => change({ columnWidth: mm }), { min: 0.3 });
  const rowHeight = length('rowHeight', () => table().rowHeight || undefined, (mm) => change({ rowHeight: mm }), { start: 1 });
  const even = [
    { id: 'evenColumns', icon: 'columns', run: () => api.asc_DistributeTableCells(true) },
    { id: 'evenRows', icon: 'table-row', run: () => engine.onPage(() => api.asc_DistributeTableCells(false)) }, // how high they are now differs in the phone view
  ];

  // ---- the text in the cells ----

  const { LRTB, TBRL, BTLR } = Asc.c_oAscCellTextDirection;
  const placeOfText = [
    { id: 'align', row: text.align.choices },
    { id: 'cellVertical', row: [{ id: 'cellTop', icon: 'layout-align-top', ...is('vertical', 0) }, { id: 'cellMiddle', icon: 'layout-align-middle', ...is('vertical', 1) }, { id: 'cellBottom', icon: 'layout-align-bottom', ...is('vertical', 2) }] },
    { id: 'cellDirection', row: [{ id: 'cellAcross', icon: 'arrow-right', ...is('direction', LRTB) }, { id: 'cellDown', icon: 'arrow-down', ...is('direction', TBRL) }, { id: 'cellUp', icon: 'arrow-up', ...is('direction', BTLR) }] },
  ];
  const margin = (side) => length(`cellMargin-${side}`, () => table().margins[side], (mm) => change({ margins: { [side]: mm } }), { name: t(`side.${side}`), step: 0.1, max: 10 });
  /** @param {object[]} [more]  what else this page has */
  const margins = (more = []) => ({ id: 'cellMargins', page: () => [...SIDES.map(margin), ...more] });

  return { choose, add, remove, merge, split, looks, style, shade, borders, columnWidth, rowHeight, even, placeOfText, margins };
}
