// The page about the open sheet: its name, its place, its colour, and the sheets that are hidden.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { copyName, newName, whatIsWrong } from '../sheet-names.js';
import { colours, fromColour, toColour } from '../tools-text.js';
import { moreColours } from './more-colours.js';

/** All sheets in their order: {index, name, isHidden, isOpen, colour}. */
export const sheetsOf = ({ api }) => Array.from({ length: api.asc_getWorksheetsCount() }, (_, index) => ({
  index, name: api.asc_getWorksheetName(index), isHidden: api.asc_isWorksheetHidden(index), isOpen: index === api.asc_getActiveWorksheetIndex(), colour: fromColour(api.asc_getWorksheetTabColor(index)),
}));

export const openSheet = (engine) => engine.api.asc_getWorksheetName(engine.api.asc_getActiveWorksheetIndex());

/** Behind the open one. */
export const addSheet = (engine) => engine.api.asc_addWorksheet(newName(sheetsOf(engine).map(({ name }) => name)));

/**
 * @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells
 * @param {(name: string) => Promise<boolean>} mayDelete
 */
export function sheetPart(engine, cells, mayDelete) {
  const { api } = engine;
  const all = () => sheetsOf(engine), open = () => all().find(({ isOpen }) => isOpen), seen = () => all().filter(({ isHidden }) => !isHidden), hidden = () => all().filter(({ isHidden }) => isHidden);
  const isOnlyOne = { isOff: () => seen().length < 2, hint: 'hint.onlySheet' };
  const choice = (id, { index, name }, run, isOn) => ({ id: `${id}-${index}`, name, isOn, run: cells(() => run(index)) });

  const rename = cells((name) => {
    if (name === open().name) return;
    const wrong = whatIsWrong(name, all().filter(({ isOpen }) => !isOpen).map((sheet) => sheet.name));
    if (wrong) toast(t(`sheetName.${wrong}`));
    else api.asc_renameWorksheet(name);
  });
  const copy = cells(() => {
    const { index, name } = open();
    api.asc_copyWorksheet(index + 1, [copyName(name, all().map((sheet) => sheet.name))], [index]);
  });
  const move = (before) => api.asc_moveWorksheet(before, [open().index]);
  const paint = cells((hex) => api.asc_setWorksheetTabColor(hex && toColour(engine, hex), [open().index]));
  const isPainted = (hex) => open().colour === hex;

  return {
    id: 'sheet', needs: 'nothing', needsAll: 'book', travels: true, follows: () => `${open().index} ${open().name}`,
    title: () => t('sheetTitle', { name: open().name }),
    value: () => open().name,
    page: () => [
      { id: 'sheetName', field: 'text', max: 31, late: true, value: () => open().name, set: rename },
      { id: 'sheetNew', icon: 'plus', run: cells(() => addSheet(engine)) },
      { id: 'sheetCopy', icon: 'copy', run: copy },
      {
        id: 'sheetPlace', ...isOnlyOne, value: () => t('sheetPlace.of', { number: seen().findIndex(({ isOpen }) => isOpen) + 1, count: seen().length }),
        list: () => [
          ...seen().filter(({ isOpen }) => !isOpen).map((sheet) => ({ ...choice('sheetPlace', sheet, move), name: t('sheetPlace.before', { name: sheet.name }) })),
          { id: 'sheetPlace-end', name: t('sheetPlace.end'), run: cells(() => move(all().length)) },
        ],
      },
      {
        id: 'sheetColour',
        row: [{ id: 'sheetColour-none', icon: 'circle-off', name: t('part.none'), isOn: () => isPainted(null), run: () => paint(null) }, ...colours('sheetColour', paint, () => open().colour)],
      },
      moreColours('sheetColour', () => open().colour, paint),
      { id: 'sheetHide', icon: 'eye-off', ...isOnlyOne, run: cells(() => api.asc_hideWorksheet([open().index])) },
      { id: 'sheetShow', isOff: () => !hidden().length, hint: 'hint.noHiddenSheet', value: () => String(hidden().length || ''), list: () => hidden().map((sheet) => choice('sheetShow', sheet, (index) => api.asc_showWorksheet(index))) },
      { id: 'sheetGo', needsAll: 'nothing', ...isOnlyOne, value: () => open().name, list: () => seen().map((sheet) => choice('sheetGo', sheet, (index) => api.asc_showWorksheet(index), () => sheet.isOpen)) },
      { id: 'sheetDelete', icon: 'trash', ...isOnlyOne, run: cells(async () => { const { index, name } = open(); if (await mayDelete(name)) api.asc_deleteWorksheet([index]); }) },
    ],
  };
}
