// A list in a sheet made tidy: rows that are there twice, one column that becomes several, and rows from another file.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { withoutDollars, withoutSheet } from '../cell-names.js';
import { cellFrom, guessSigns, placesIn, SIGNS, splitAt, splitByWidth } from '../split-text.js';
import { openSheet } from './sheet-page.js';
import { oneOf } from './small-parts.js';
import { columnName, listParts, withoutList } from './sheet-sorting.js';

const SEEN = 5, WIDE = 6, LONG = 24; // so many rows and columns of a table are seen before it is made, and so many letters of a text
const KINDS = ['auto', 'text', 'dayFirst', 'monthFirst', 'out'];
const same = (ids) => Object.fromEntries(ids.map((id) => [id, id]));
/** A look at the first rows. */
const preview = (rows) => ({ facts: rows.slice(0, SEEN).map((row) => row.slice(0, WIDE).map((text) => (text.length > LONG ? `${text.slice(0, LONG)}…` : text || ' '))) });

function doublesPart(engine, cells) {
  let list, wanted;
  function read(isWide) {
    list = engine.listPlan(isWide);
    wanted = { isWide, hasHead: list.hasHead, columns: list.columns?.map((_, i) => i) };
  }
  const has = (i) => wanted.columns.includes(i), areAll = () => wanted.columns.length === list.columns.length;
  const put = (columns) => { wanted.columns = columns.sort((a, b) => a - b); };
  return {
    id: 'duplicates', opens: () => read(true), follows: () => JSON.stringify([list, wanted.hasHead]),
    page: () => (list.problem ? withoutList(list) : [
      ...listParts(() => ({ list, wanted }), read),
      { heading: t('doubles.columns') },
      { id: 'columnsAll', isOn: areAll, run: () => put(areAll() ? [] : list.columns.map((_, i) => i)) },
      ...list.columns.map((_, i) => ({ id: `column-${i}`, name: columnName({ list, wanted }, i), isOn: () => has(i), run: () => put(has(i) ? wanted.columns.filter((one) => one !== i) : [...wanted.columns, i]) })),
      {
        id: 'duplicatesMake', icon: 'check', isOff: () => !wanted.columns.length, hint: 'hint.noColumn', returns: true,
        run: cells(() => {
          const done = engine.removeDoubles(wanted);
          if (done) toast(!done.gone ? t('doubles.none') : done.gone === 1 ? t('doubles.one', done) : t('doubles.many', done));
        }),
      },
    ]),
  };
}

/**
 * Puts rows into the sheet, when nothing is in the way, or the person says that it may go.
 * @param {string|null} own  the cells that they are made of
 * @returns {Promise<boolean>}
 */
async function putRows(engine, mayReplace, cell, rows, own) {
  const problem = engine.inTheWay(cell, rows.length, Math.max(...rows.map(({ length }) => length)), own);
  if (problem && problem !== 'full') {
    toast(t(`inTheWay.${problem}`));
    return false;
  }
  if (problem && !await mayReplace()) return false;
  engine.putRows(cell, rows);
  return true;
}

function splitPart(engine, cells, mayReplace) {
  let source, signs, how, own, isJoined, widths, kinds, to, isMade;
  const piecesOf = (text) => (how === 'signs' ? splitAt(text, [...signs.map((id) => SIGNS[id]), own], { isJoined }) : splitByWidth(text, placesIn(widths)));
  const seen = () => source.texts.slice(0, SEEN).map(piecesOf);
  const kindOf = (i) => kinds[i] ?? 'auto';
  const toggle = (id) => { signs = signs.includes(id) ? signs.filter((one) => one !== id) : [...signs, id]; };
  const isOneColumn = (chosen) => /^([A-Z]+)\d*(:\1\d*)?$/.test(chosen);
  return {
    id: 'splitText', isOff: () => !isOneColumn(engine.chosenCells()), hint: 'hint.oneColumn', follows: () => how,
    opens() {
      source = engine.columnTexts();
      signs = guessSigns(source.texts.slice(0, 200));
      [how, own, widths, kinds, to, isMade] = ['signs', '', '', {}, source.cell, false];
      isJoined = signs.includes('space');
    },
    page: () => [
      { id: 'splitHow', value: () => t(`splitHow.${how}`), list: () => oneOf('splitHow', same(['signs', 'width']), (id) => t(`splitHow.${id}`), () => how, (id) => { how = id; }) },
      ...(how === 'signs' ? [
        ...Object.keys(SIGNS).map((id) => ({ id: `splitAt-${id}`, name: t(`splitAt.${id}`), isOn: () => signs.includes(id), run: () => toggle(id) })),
        { id: 'splitOwn', field: 'text', max: 10, value: () => own, set: (text) => { own = text; } },
        { id: 'splitJoined', isOn: () => isJoined, run: () => { isJoined = !isJoined; } },
      ] : [{ id: 'splitWidths', field: 'text', note: t('split.widths'), value: () => widths, set: (text) => { widths = text; } }]),
      { heading: t('split.preview') },
      {
        follows: () => JSON.stringify([signs, own, isJoined, widths]),
        piece() {
          const rows = seen();
          return [
            preview(rows),
            ...Array.from({ length: Math.min(20, Math.max(...rows.map(({ length }) => length))) }, (_, i) => ({
              id: `splitKind-${i}`, name: t('split.column', { number: i + 1 }), value: () => t(`splitKind.${kindOf(i)}`),
              list: () => oneOf(`splitKind-${i}`, same(KINDS), (kind) => t(`splitKind.${kind}`), () => kindOf(i), (kind) => { kinds[i] = kind; }),
            })),
          ];
        },
      },
      { id: 'splitTo', field: 'text', late: true, picks: true, value: () => to, set: (text) => { to = withoutSheet(withoutDollars(text.trim()), openSheet(engine)); } },
      {
        id: 'splitMake', icon: 'check', returns: () => isMade,
        run: cells(async () => {
          const rows = source.texts.map((text) => piecesOf(text).flatMap((piece, i) => (kindOf(i) === 'out' ? [] : [cellFrom(piece, kindOf(i))])));
          isMade = await putRows(engine, mayReplace, to, rows, source.cell);
        }),
      },
    ],
  };
}

function filePart(engine, cells, { mayReplace, readList }) {
  let list, sheet, to, isMade;
  const page = {
    title: () => list.name, follows: () => sheet,
    page() {
      const { rows } = list.sheets[sheet] ?? { rows: [] }, isEmpty = !rows.some(({ length }) => length);
      return [
        ...(list.sheets.length > 1 ? [{ id: 'fileInSheet', value: () => list.sheets[sheet].name, list: () => list.sheets.map(({ name }, i) => ({ id: `fileInSheet-${i}`, name, isOn: () => sheet === i, run: () => { sheet = i; } })) }] : []),
        ...(isEmpty ? [{ note: t('fileIn.empty') }] : [
          { note: t('fileIn.rows', { rows: rows.length, columns: Math.max(...rows.map(({ length }) => length)) }) },
          preview(rows.slice(0, SEEN).map((row) => row.map((value) => (typeof value === 'string' ? value : engine.shownNumber(value.value, value.code))))),
          { id: 'fileInTo', field: 'text', late: true, picks: true, value: () => to, set: (text) => { to = withoutSheet(withoutDollars(text.trim()), openSheet(engine)); } },
          {
            id: 'fileInMake', icon: 'check', returns: () => isMade,
            run: cells(async () => { isMade = await putRows(engine, mayReplace, to, rows.map((row) => row.map((value) => (typeof value === 'string' && value ? { text: value } : value))), null); }),
          },
        ]),
      ];
    },
  };
  return {
    id: 'fileIn', icon: 'file-import',
    run: cells(async () => {
      list = await readList();
      if (!list) return null;
      [sheet, to, isMade] = [0, engine.chosenCells().match(/^[A-Z]+\d+/)?.[0] ?? 'A1', false];
      return page;
    }),
  };
}

/** @param {{mayReplace: () => Promise<boolean>, readList: () => Promise<object|null>}} options  readList: the person chooses a file, see session.js */
export const tidyingParts = (engine, cells, options) => [doublesPart(engine, cells), splitPart(engine, cells, options.mayReplace), filePart(engine, cells, options)];
