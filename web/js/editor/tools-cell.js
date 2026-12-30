// The buttons of a sheet.
import { wholeCells } from './cells.js';
import { followDrawing } from './drawing.js';
import { clipboardGroup, editingGroup } from './menus/clipboard.js';
import { createComments } from './menus/comments.js';
import { drawingMenus } from './menus/drawing.js';
import { fileMenu } from './menus/file.js';
import { sheetAlignGroup } from './menus/sheet-align.js';
import { bordersPart } from './menus/sheet-borders.js';
import { fillParts } from './menus/sheet-fill.js';
import { functionParts } from './menus/sheet-functions.js';
import { sheetFontGroups } from './menus/sheet-font.js';
import { boxesGroup, sheetLinksGroup, sheetPicturesGroup } from './menus/sheet-insert.js';
import { kindOf, sheetNumberGroup } from './menus/sheet-numbers.js';
import { checkingParts } from './menus/sheet-checks.js';
import { tidyingParts } from './menus/sheet-data.js';
import { filterParts } from './menus/sheet-filters.js';
import { sortingParts } from './menus/sheet-sorting.js';
import { sheetPart } from './menus/sheet-page.js';
import { filterPage } from './menus/sheet-filter.js';
import { nameParts } from './menus/sheet-names.js';
import { outlineParts } from './menus/sheet-outline.js';
import { pasteParts } from './menus/sheet-paste.js';
import { newPivotPart, pivotMenu } from './menus/sheet-pivot.js';
import { placeOnSheet } from './menus/sheet-place.js';
import { pageLayout } from './menus/sheet-print.js';
import { sheetProtectionGroup } from './menus/sheet-protection.js';
import { rulesPart } from './menus/sheet-rules.js';
import { sizeParts } from './menus/sheet-sizes.js';
import { newSlicerPart, slicerGroups } from './menus/sheet-slicer.js';
import { newSparklinePart, sparklineMenu } from './menus/sheet-sparklines.js';
import { stylesPart } from './menus/sheet-styles.js';
import { newTablePart, tableMenu } from './menus/sheet-tables.js';
import { calculatingParts, lookingParts } from './menus/sheet-tracing.js';
import { viewGroups } from './menus/sheet-view.js';
import { signsGroup } from './menus/signs.js';
import { numbersInCells } from './menus/sheet-source.js';
import { whatIfParts } from './menus/sheet-what-if.js';
import { passOn } from './lock.js';
import { createState } from './state.js';
import { colours, fromAlign, fromColour, fromTextColour, textTools, toAlign, toColour } from './tools-text.js';

const FORMATS = { general: 'General', money: 'Currency', percent: 'Percent', date: 'Date' }; // the engine's names

/**
 * @param {{mayMerge: () => Promise<boolean>, mayDelete: (name: string) => Promise<boolean>, search: () => void, copying: object, file: object}} options
 *   mayMerge: asks whether all texts but the first may go. mayDelete: whether a sheet may. addPicture, choosePicture, keepPicture: as for a document.
 *   mayReplace: whether what is in cells may go. askWide, readList: see menus/sheet-sorting.js and menus/sheet-data.js.
 *   line: see menus/sheet-view.js. functionTexts: what is in function-texts.js. usedFunctions: {last, keep(names)}, the functions of the last time
 */
export function createCellTools(engine, { mayMerge, mayDelete, mayReplace, askWide, readList, search, copying, file, addPicture, choosePicture, keepPicture, functionTexts, usedFunctions, writer, line }) {
  const { api, on, Asc } = engine;
  const state = createState({ editing: false, isFormula: false });
  const drawing = followDrawing(engine, state);
  engine.onEmptyBox((kind, box) => { if (kind === 'picture') addPicture(box); }); // the place that a SmartArt keeps for one
  const comments = createComments(engine, writer, true);
  const letters = (look) => ({
    bold: look.asc_getFontBold(), italic: look.asc_getFontItalic(), underline: look.asc_getFontUnderline() > 0,
    size: look.asc_getFontSize(), colour: fromTextColour(look.asc_getFontColor()),
    font: look.asc_getFontName(), strike: look.asc_getFontStrikeout(), high: look.asc_getFontSuperscript(), low: look.asc_getFontSubscript(), underlined: engine.underlineOf(look),
  });
  on('asc_onSelectionChanged', (info) => {
    const look = info.asc_getXfs(), number = look.asc_getNumFormatInfo(), type = number.asc_getType();
    state.set({
      ...letters(look),
      align: fromAlign(look.asc_getHorAlign()),
      fill: fromColour(look.asc_getFillColor()),
      wrap: look.asc_getWrapText(),
      merged: info.asc_getMerge(),
      format: Object.keys(FORMATS).find((id) => Asc.c_oAscNumFormatType[FORMATS[id]] === type),
      horizontal: look.asc_getHorAlign(), vertical: look.asc_getVertAlign(), indent: look.asc_getIndent(), angle: look.asc_getAngle(), shrink: look.asc_getShrinkToFit(), reading: look.asc_getReadingOrder(),
      code: look.asc_getNumFormat(), kind: kindOf(type), hasThousands: number.asc_getSeparator() && look.asc_getNumFormat().includes('#,##0'),
      waits: engine.calculation().isWaiting, filterButtons: info.asc_getAutoFilterInfo()?.asc_getIsAutoFilter() ?? null,
      cellStyle: info.asc_getStyleName(), table: engine.sheetTable(), sparklines: info.asc_getSparklineInfo() ? engine.sparklines() : null, pivot: engine.pivot(),
      isCellLocked: look.asc_getLocked(), isFormulaHidden: Boolean(look.asc_getHidden()), refused: engine.refused(),
    });
  });
  on('asc_onEditorSelectionChanged', (look) => state.set(letters(look)));
  on('asc_onEditCell', (step) => {
    const { editEnd, editText, editEmptyCell, editFormula } = Asc.c_oAscCellEditorState;
    state.set({ editing: step !== editEnd, isFormula: step === editFormula || (state.now.isFormula && ![editEnd, editText, editEmptyCell].includes(step)) });
  });

  const cells = (change) => wholeCells(engine, change);
  const chosen = (change) => (value) => {
    if (state.now.editing && api.asc_GetSelectedText()) change(value); // letters in the open cell
    else cells(change)(value);
  };
  const text = textTools({
    bold: chosen((on) => api.asc_setCellBold(on)),
    italic: chosen((on) => api.asc_setCellItalic(on)),
    underline: chosen((on) => api.asc_setCellUnderline(on)),
    size: chosen((size) => api.asc_setCellFontSize(size)),
    colour: chosen((hex) => api.asc_setCellTextColor(toColour(engine, hex))),
    align: cells((name) => api.asc_setCellAlign(name && toAlign(name))), // null: texts left, numbers right
  });
  const fill = cells((hex) => api.asc_setCellBackgroundColor(hex && toColour(engine, hex)));

  function codeOf(id) {
    const wanted = new Asc.asc_CFormatCellsInfo();
    wanted.asc_setType(Asc.c_oAscNumFormatType[FORMATS[id]]);
    wanted.asc_setDecimalPlaces(id === 'percent' ? 0 : 2);
    wanted.asc_setSeparator(true);
    wanted.asc_setSymbol(api.asc_getLocale());
    return api.asc_getFormatCells(wanted)[0];
  }
  const format = (id, look) => ({ id, ...look, wide: true, isOn: (now) => now.format === id, run: cells(() => api.asc_setCellFormat(codeOf(id))) });

  function drawLines(...sides) {
    const lines = [];
    for (const side of sides) lines[Asc.c_oAscBorderOptions[side]] = new Asc.asc_CBorder(Asc.c_oAscBorderStyles.Thin, new Asc.asc_CColor());
    api.asc_setCellBorders(lines);
  }
  const OUTSIDE = ['Left', 'Top', 'Right', 'Bottom'], INSIDE = ['InnerV', 'InnerH'];

  /** @param {string} kind  the engine's name for a way to join the chosen cells */
  async function merge(kind) {
    const { [kind]: way, None } = Asc.c_oAscMergeOptions;
    if (way === None || !api.asc_mergeCellsDataLost(way) || await mayMerge()) api.asc_mergeCells(way);
  }

  const fills = [{ id: 'fill-none', icon: 'circle-off', isOn: (now) => now.fill === null, run: () => fill(null) }, ...colours('fill', fill)];
  const sheet = sheetPart(engine, cells, mayDelete);
  const layout = pageLayout(engine, cells, choosePicture), checking = checkingParts(engine, cells);
  const functions = functionParts(engine, cells, state, functionTexts, usedFunctions);
  const wrap = { id: 'wrap', icon: 'text-wrap', isOn: (now) => now.wrap, run: (now) => cells(() => api.asc_setCellTextWrap(!now.wrap))() };

  const looks = (tools) => passOn({ needsAll: 'format' }, tools);
  /** A menu whose parts all need the same, unless they or their group say something else. */
  const allFor = (needsAll, menu) => ({ ...menu, groups: menu.groups.map((group) => ({ needsAll, ...group })) });
  return {
    state,
    pages: { sheet: () => sheet, filter: () => filterPage(engine, cells), functions: () => functions.list, values: () => checking.find(({ id }) => id === 'pickValue'), comment: comments.pageHere },
    menus: [
      ...drawingMenus(engine, drawing, { choosePicture, keepPicture, place: placeOnSheet(engine, drawing), numbers: numbersInCells, slicer: slicerGroups(engine, drawing) }).map((menu) => allFor('text', menu)),
      tableMenu(engine, cells, newSlicerPart(engine, cells)),
      sparklineMenu(engine, cells),
      allFor('pivot', pivotMenu(engine, cells, newSlicerPart(engine, cells))),
      fileMenu(engine, 'cell', file),
      {
        id: 'home',
        groups: [
          { ...clipboardGroup(engine, copying, pasteParts(engine, copying, cells)), needsAll: 'text' },
          ...[
            ...sheetFontGroups(engine, { text, fill: fills, pickFill: fill }, { cells, chosen }),
            sheetAlignGroup(engine, { text, wrap, merge: cells(merge) }, cells),
            sheetNumberGroup(engine, cells),
          ].map((group) => ({ ...group, needsAll: 'format' })),
          { id: 'cellLooks', needsAll: 'format', parts: [stylesPart(engine, cells), newTablePart(engine, cells), rulesPart(engine, cells)] },
          { id: 'cells', parts: [...sizeParts(engine, cells), sheet] },
          { id: 'filling', needsAll: 'text', parts: fillParts(engine, cells) },
          editingGroup(engine, search),
        ],
      },
      { id: 'insert', groups: [{ id: 'tables', parts: [newPivotPart(engine), newTablePart(engine, cells), newSlicerPart(engine, cells)] }, sheetPicturesGroup(engine, addPicture), { id: 'sparklines', parts: [newSparklinePart(engine)] }, sheetLinksGroup(engine), boxesGroup(engine), { id: 'headers', needsAll: 'nothing', parts: [layout.words] }, signsGroup(engine)] },
      allFor('nothing', layout.menu),
      {
        id: 'formulas',
        groups: [
          { id: 'functions', needsAll: 'text', parts: [functions.sums, functions.list, functions.here] },
          { id: 'names', needsAll: 'nothing', parts: nameParts(engine) },
          { id: 'looking', needsAll: 'nothing', parts: lookingParts(engine) },
          { id: 'calculating', needsAll: 'nothing', parts: calculatingParts(engine) },
        ],
      },
      {
        id: 'data',
        groups: [
          { id: 'sorting', needsAll: 'sort', parts: sortingParts(engine, cells, askWide) },
          { id: 'filtering', needsAll: 'filter', parts: filterParts(engine, cells) },
          { id: 'checking', parts: checking },
          { id: 'outline', parts: outlineParts(engine, cells) },
          { id: 'whatIf', needsAll: 'nothing', parts: whatIfParts(engine, cells) }, // they look themselves which cells are locked
          { id: 'tidying', parts: tidyingParts(engine, cells, { mayReplace, readList }) },
        ],
      },
      { id: 'review', groups: [...comments.groups, sheetProtectionGroup(engine, cells)] },
      { id: 'view', groups: viewGroups(engine, cells, line) },
    ],
    groups: [
      [{ id: 'search', icon: 'search', needs: 'nothing', run: search }],
      looks([text.bold, text.italic, text.underline]),
      looks([
        text.size,
        text.colour,
        {
          id: 'fill',
          icon: 'bucket-droplet',
          colour: (now) => (now.fill ? `#${now.fill}` : 'none'),
          choices: fills,
        },
      ]),
      looks([
        { ...text.align, choices: text.align.choices.filter(({ id }) => id !== 'justify') },
        {
          id: 'format',
          icon: 'currency-rupee',
          choices: [format('general', { icon: '123' }), format('money', { icon: 'currency-rupee' }), format('percent', { icon: 'percentage' }), format('date', { icon: 'calendar' })],
        },
        wrap,
      ]),
      looks([
        {
          id: 'borders',
          icon: 'border-all',
          choices: [
            { id: 'allBorders', icon: 'border-all', wide: true, run: cells(() => drawLines(...OUTSIDE, ...INSIDE)) },
            { id: 'outerBorders', icon: 'border-outer', wide: true, run: cells(() => drawLines(...OUTSIDE)) },
            { id: 'noBorders', icon: 'border-none', wide: true, run: cells(() => drawLines()) },
          ],
        },
        {
          id: 'merge',
          needs: 'sheet',
          icon: 'arrows-join',
          isOn: (now) => now.merged > Asc.c_oAscMergeOptions.None,
          isOff: (now) => now.merged === Asc.c_oAscMergeOptions.Disabled, // one cell alone
          hint: 'chooseCells',
          run: (now) => cells(merge)(now.merged > Asc.c_oAscMergeOptions.None ? 'None' : 'MergeCenter'),
        },
      ]),
      [
        { id: 'sum', needs: 'text', icon: 'sum', run: cells(() => api.asc_insertInCell('SUM', Asc.c_oAscPopUpSelectorType.Func, true)) },
        {
          id: 'rowsColumns',
          needs: 'lines',
          icon: 'table-plus',
          choices: [
            { id: 'rowAbove', needs: 'newRows', icon: 'row-insert-top', wide: true, run: cells(() => api.asc_insertCells(Asc.c_oAscInsertOptions.InsertRows)) },
            { id: 'columnLeft', needs: 'newColumns', icon: 'column-insert-left', wide: true, run: cells(() => api.asc_insertCells(Asc.c_oAscInsertOptions.InsertColumns)) },
            { id: 'deleteRow', needs: 'noRows', icon: 'row-remove', wide: true, run: cells(() => api.asc_deleteCells(Asc.c_oAscDeleteOptions.DeleteRows)) },
            { id: 'deleteColumn', needs: 'noColumns', icon: 'column-remove', wide: true, run: cells(() => api.asc_deleteCells(Asc.c_oAscDeleteOptions.DeleteColumns)) },
          ],
        },
      ],
    ],
  };
}
