// Cells as a table with a design, and the menu "table" that is there while one of its cells is chosen.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { kindOfProblem } from '../problems.js';
import { oneOf } from './small-parts.js';
import { wordsPage } from './words.js';

const COUNTS = { none: 0, sum: 109, average: 101, count: 103, numbers: 102, most: 104, least: 105, spread: 107, variance: 110 }; // of SUBTOTAL, without the rows that are hidden
const KINDS = ['Light', 'Medium', 'Dark'];

function designName(name) {
  const [, kind, number] = name?.match(/^TableStyle(Light|Medium|Dark)(\d+)$/) ?? [];
  return kind ? t(`tableDesign.${kind}`, { number }) : name ?? t('part.none');
}
/** The designs as pictures, in the order of Excel. */
function designs(engine, isOn, put) {
  const names = engine.sheetTableStyles();
  const button = (name) => ({ id: `tableDesign-${name}`, name: designName(name), image: () => engine.sheetTablePicture(name), isOn: () => isOn(name), run: () => put(name) });
  const row = (id, names) => ({ id: `tableDesigns.${id}`, wraps: true, row: names.map(button) });
  const own = names.filter((name) => !KINDS.some((kind) => name.startsWith(`TableStyle${kind}`)));
  return [
    ...(own.length ? [row('own', own)] : []),
    ...KINDS.map((kind) => row(kind, names.filter((name) => name.startsWith(`TableStyle${kind}`)).sort((a, b) => a.match(/\d+/) - b.match(/\d+/)))),
  ];
}

/** Says why the engine would not take these cells. @returns {boolean} */
function isRefused({ api, Asc }, use, cells) {
  const code = api.asc_checkDataRange(Asc.c_oAscSelectionDialogType[use], cells, true);
  if (code !== Asc.c_oAscError.ID.No) toast(t(`problem.${kindOfProblem(Asc, code)}`, { code }));
  return code !== Asc.c_oAscError.ID.No;
}

/** @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells */
export function newTablePart(engine, cells) {
  const { api } = engine;
  const offer = () => api.asc_getAddFormatTableOptions() || null; // which cells would be in it, and whether the first of them look like names
  const rangeOf = (options) => options?.asc_getRange().replaceAll('$', '');
  let hasHead = true;
  const make = cells((design) => {
    const options = offer(), range = rangeOf(options);
    if (!options || isRefused(engine, 'FormatTable', range)) return;
    options.asc_setIsTitle(hasHead);
    options.asc_setRange(range); // the file would keep the $ signs
    api.asc_addAutoFilter(design, options);
  });
  return {
    id: 'asTable', needsAll: 'sheet', isOff: (now) => Boolean(now.table), hint: 'hint.isTable',
    opens() { hasHead = offer()?.asc_getIsTitle() ?? true; },
    follows: () => rangeOf(offer()),
    page: () => [
      { note: () => { const range = rangeOf(offer()); return range ? t('tableOf', { range }) : ''; } },
      { id: 'tableHasHead', isOn: () => hasHead, run: () => { hasHead = !hasHead; } },
      ...designs(engine, () => false, make),
    ],
  };
}

/** @param {object} newSlicer  a part */
export function tableMenu(engine, cells, newSlicer) {
  const { api, Asc } = engine, { c_oAscChangeTableStyleInfo: LOOK, c_oAscChangeSelectionFormatTable: CHOICE, c_oAscDeleteOptions: REMOVE } = Asc;
  const table = () => engine.sheetTable();
  const change = (option, key) => cells(() => { const now = table(); api.asc_changeFormatTableInfo(now.name, option, !now[key]); });
  const part = (id, option, key, more) => ({ id, isOn: ({ table }) => table?.[key], run: change(option, key), ...more });
  const setDesign = cells((design) => api.asc_changeAutoFilter(table().name, Asc.c_oAscChangeFilterOptions.style, design));
  const choose = (id, what) => ({ id, name: t(`tool.${id}`), text: t(`short.${id}`), run: cells(() => api.asc_changeSelectionFormatTable(table().name, what)) });
  const add = (id, icon, side, allowed) => ({ id, icon, isOff: ({ table }) => !table?.[allowed], hint: 'hint.inTable', run: cells(() => engine.addToTable(side)) });
  const remove = (id, icon, way, more) => ({ id, icon, ...more, run: cells(() => api.asc_deleteCellsInTable(table().name, way)) });

  const rename = cells((name) => {
    const old = table().name;
    if (name === old) return;
    const answer = api.asc_checkDefinedName(name, null);
    if (answer.asc_getStatus()) return api.asc_changeDisplayNameTable(old, name);
    toast(answer.asc_getReason() === Asc.c_oAscDefinedNameReason.Existed ? t('nameTaken', { name }) : t('nameWrong', { name }));
  });

  let range = '', isDone = false;
  const size = {
    id: 'tableRange', value: ({ table }) => table?.cells ?? '',
    opens() { range = table().cells; },
    page: () => [
      { id: 'tableCells', field: 'text', max: 40, value: () => range, set: (text) => { range = text; }, note: t('tableCells.note') },
      {
        id: 'tableResize', icon: 'check', returns: () => isDone,
        run: cells(() => {
          const wanted = range.trim().replaceAll('$', '').toUpperCase();
          isDone = !isRefused(engine, 'FormatTableChangeRange', wanted);
          if (isDone) api.asc_changeTableRange(table().name, wanted);
        }),
      },
    ],
  };
  const setWords = cells(({ title, words }) => {
    const texts = new Asc.AdvancedTableInfoSettings();
    texts.asc_setTitle(title);
    texts.asc_setDescription(words);
    api.asc_changeFormatTableInfo(table().name, LOOK.advancedSettings, texts);
  });

  return {
    id: 'table', isShown: (now) => Boolean(now.table),
    groups: [
      {
        id: 'tableLook',
        parts: [
          {
            id: 'tableDesign', value: ({ table }) => (table ? designName(table.design) : ''),
            page: () => [{ row: [{ id: 'tableDesign-none', icon: 'circle-off', name: t('part.none'), isOn: ({ table }) => !table?.design, run: () => setDesign(null) }] }, ...designs(engine, (name) => table()?.design === name, setDesign)],
          },
          part('tableHead', LOOK.rowHeader, 'head'), part('tableTotal', LOOK.rowTotal, 'total'),
          part('lookRows', LOOK.rowBanded, 'rows'), part('lookFirst', LOOK.columnFirst, 'first'), part('lookLast', LOOK.columnLast, 'last'), part('lookColumns', LOOK.columnBanded, 'columns'),
          part('tableFilter', LOOK.filterButton, 'filter', { isOff: ({ table }) => !table?.head, hint: 'hint.tableHead' }),
        ],
      },
      {
        id: 'cells',
        parts: [
          { id: 'choose', needsAll: 'nothing', row: [choose('chooseRow', CHOICE.row), choose('chooseColumn', CHOICE.column), choose('chooseData', CHOICE.data), choose('chooseTable', CHOICE.all)] },
          {
            id: 'addCells',
            row: [
              add('rowAbove', 'row-insert-top', 'above', 'mayAddAbove'), add('rowBelow', 'row-insert-bottom', 'below', 'mayAddBelow'),
              add('columnLeft', 'column-insert-left', 'left', 'mayAddColumn'), add('columnRight', 'column-insert-right', 'right', 'mayAddColumn'),
            ],
          },
          {
            id: 'removeCells',
            row: [
              remove('deleteRow', 'row-remove', REMOVE.DeleteRows, { isOff: ({ table }) => !table?.mayDeleteRow, hint: 'hint.inTable' }), remove('deleteColumn', 'column-remove', REMOVE.DeleteColumns),
              remove('deleteTable', 'table-off', REMOVE.DeleteTable),
            ],
          },
        ],
      },
      {
        id: 'tableData',
        parts: [
          {
            id: 'tableCounts', isOff: ({ table }) => !table?.total, hint: 'hint.tableTotal',
            value({ table }) { const id = Object.keys(COUNTS).find((id) => COUNTS[id] === table?.count); return table?.total && id ? t(`tableCounts.${id}`) : ''; },
            list: () => oneOf('tableCounts', COUNTS, (id) => t(`tableCounts.${id}`), () => table()?.count, cells((number) => engine.setTotal(number))),
          },
          { id: 'tableName', field: 'text', late: true, value: ({ table }) => table?.name, set: (text) => rename(text.trim()) },
          size,
          { id: 'tableToCells', icon: 'table-off', run: cells(() => api.asc_convertTableToRange(table().name)) },
          newSlicer,
          wordsPage('tableWords', () => table() ?? { title: '', words: '' }, setWords),
        ],
      },
    ],
  };
}
