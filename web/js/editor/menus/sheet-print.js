// The menu "page layout" of a sheet: the paper, what goes on it and how large, and the theme.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { withoutDollars } from '../cell-names.js';
import { themeParts } from './design.js';
import { length, nameOfSize, oneOf, percent, round } from './small-parts.js';
import { pageWordsPart } from './sheet-words.js';

const INCH = 25.4, CM = 10; // mm
/** In mm. header and footer: from the edge of the paper. */
const margins = (side, top, header) => ({ left: side * INCH, right: side * INCH, top: top * INCH, bottom: top * INCH, header: header * INCH, footer: header * INCH });
const MARGINS = { normal: margins(0.7, 0.75, 0.3), wide: margins(1, 1, 0.5), narrow: margins(0.25, 0.75, 0.3) };
/** Upright, in mm. A file of Excel keeps a number for the size, and these are the ones that have one: any other would be lost. */
const SIZES = {
  A4: [210, 297], A3: [297, 420], A5: [148, 210], A2: [420, 594], B4: [250, 353], B5: [176, 250], 'B5 (JIS)': [182, 257],
  Letter: [215.9, 279.4], Legal: [215.9, 355.6], Foolscap: [215.9, 330.2], Executive: [184.2, 266.7], Tabloid: [279.4, 431.8],
  envelopeDL: [110, 220], envelopeC4: [229, 324], envelopeC5: [162, 229], envelopeC6: [114, 162], envelope9: [98.4, 225.4], envelope10: [104.8, 241.3], envelopeMonarch: [98.4, 190.5],
};
/** On how many pages the sheet has to fit: across and down. 0: as many as it takes. */
const FITS = { none: [0, 0], one: [1, 1], columns: [1, 0], rows: [0, 1] };
const near = (a, b) => Math.abs(a - b) < 0.3;

/**
 * @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells
 * @param {() => Promise<Blob|undefined>} choosePicture
 * @returns {{menu: object, words: object}} words: the page for header and footer, for other menus as well
 */
export function pageLayout(engine, cells, choosePicture) {
  let isForAll = false;
  const now = () => engine.sheetPages();
  const isAll = () => isForAll && now().sheets > 1;
  const change = cells((wanted) => engine.changeSheetPages(wanted, isAll()));
  const flip = (key) => ({ isOn: () => now()[key], run: () => change({ [key]: !now()[key] }) });
  const distance = (id, key) => length(id, () => now()[key], (mm) => change({ [key]: mm }), { max: 25 });

  // ---- the paper ----

  const nameOfMargins = () => { const page = now(); return Object.keys(MARGINS).find((id) => Object.entries(MARGINS[id]).every(([side, mm]) => near(page[side], mm))); };
  const inCm = (mm) => round(mm / CM);
  const marginList = {
    id: 'margins', value: () => { const id = nameOfMargins(); return id ? t(`margins.${id}`) : t('part.own'); },
    list: () => Object.entries(MARGINS).map(([id, wanted]) => ({
      id: `margins-${id}`, name: t('margins.size', { name: t(`margins.${id}`), outer: inCm(wanted.top), left: inCm(wanted.left), right: inCm(wanted.right) }),
      isOn: () => nameOfMargins() === id, run: () => change(wanted),
    })),
  };
  const marginsOwn = {
    id: 'marginsOwn',
    page: () => [
      distance('marginTop', 'top'), distance('marginBottom', 'bottom'), distance('marginLeft', 'left'), distance('marginRight', 'right'), distance('headerTop', 'header'), distance('headerBottom', 'footer'),
      { id: 'middleAcross', ...flip('middleAcross') }, { id: 'middleDown', ...flip('middleDown') },
    ],
  };
  const turn = (id, icon, isUpright) => ({ id, ...icon, isOn: () => now().isUpright === isUpright, run: () => change({ isUpright }) });
  const isSize = ([width, height]) => { const page = now(); return near(page.width, width) && near(page.height, height); };
  const size = {
    id: 'pageSize', value: () => { const id = Object.keys(SIZES).find((id) => isSize(SIZES[id])); return id ? nameOfSize(id) : t('part.own'); },
    list: () => Object.entries(SIZES).map(([id, [width, height]]) => ({
      id: `size-${id}`, name: t('size.cm', { name: nameOfSize(id), width: inCm(width), height: inCm(height) }), isOn: () => isSize([width, height]), run: () => change({ width, height }),
    })),
  };
  const words = pageWordsPart(engine, cells, isAll, choosePicture);

  // ---- what goes on it ----

  const sayNoCells = (example) => toast(t('cellsNotFound', { example }));
  /** A line for the names of cells. put() says whether there are such cells. */
  const cellsPart = (id, key, example, put, more) => ({
    id, field: 'text', late: true, value: () => now()[key], ...more,
    set: cells((text) => { if (withoutDollars(text) !== now()[key] && !put(withoutDollars(text))) sayNoCells(example); }),
  });
  const printArea = {
    id: 'printArea', value: () => now().area || t('printArea.all'),
    page: () => [
      cellsPart('printAreaCells', 'area', 'B2:D4', (text) => engine.setPrintArea(text.trim() || null), { picks: true, note: t('printAreaCells.note') }),
      { id: 'printAreaSet', icon: 'check', run: cells(() => engine.setPrintArea(engine.chosenCells())) },
      { id: 'printAreaAdd', icon: 'plus', isOff: () => !now().canAddArea, hint: 'hint.printAreaAdd', run: cells(() => engine.addPrintArea()) },
      { id: 'printAreaClear', icon: 'table', isOff: () => !now().area, hint: 'hint.printArea', run: cells(() => engine.setPrintArea(null)) },
    ],
  };
  const pageBreaks = {
    id: 'pageBreaks', value: () => String(now().breaks || ''),
    page: () => [
      { id: 'break-add', name: t('sheetBreak.add'), icon: 'page-break', returns: true, isOff: () => !now().canBreak, hint: 'hint.sheetBreak', run: cells(() => engine.addPageBreak()) },
      { id: 'break-remove', name: t('sheetBreak.remove'), icon: 'eraser', returns: true, isOff: () => !now().isBreak, hint: 'hint.noBreakHere', run: cells(() => engine.removePageBreak()) },
      { id: 'break-reset', name: t('sheetBreak.reset'), icon: 'trash', returns: true, isOff: () => !now().breaks, hint: 'hint.noBreaks', run: cells(() => engine.removeAllPageBreaks()) },
    ],
  };
  const FIRST_ROW = '1:1', FIRST_COLUMN = 'A:A';
  const setTitles = cells(({ rows, columns }) => engine.setPrintTitles(rows, columns));
  const firstOnly = (id, key, first) => ({ id, isOn: () => now()[key] === first, run: () => setTitles({ [key]: now()[key] === first ? '' : first }) });
  const printTitles = {
    id: 'printTitles', value: () => [now().rows, now().columns].filter(Boolean).join(', '),
    page: () => [
      firstOnly('titleFirstRow', 'rows', FIRST_ROW), firstOnly('titleFirstColumn', 'columns', FIRST_COLUMN),
      cellsPart('titleRows', 'rows', '1:2', (text) => engine.setPrintTitles(text.trim()), { picks: true }),
      cellsPart('titleColumns', 'columns', 'A:B', (text) => engine.setPrintTitles(undefined, text.trim()), { picks: true }),
      {
        id: 'titleFrozen', icon: 'lock', isOff: () => !now().frozenRows && !now().frozenColumns, hint: 'hint.noFrozen',
        run: () => setTitles({ rows: now().frozenRows, columns: now().frozenColumns }),
      },
    ],
  };
  const ORDERS = { down: false, over: true };
  const pageOrder = {
    id: 'pageOrder', value: () => t(`pageOrder.${now().isOverFirst ? 'over' : 'down'}`),
    list: () => oneOf('order', ORDERS, (id) => t(`pageOrder.${id}`), () => now().isOverFirst, (isOverFirst) => change({ isOverFirst })),
  };
  const byItself = { empty: t('part.byItself'), digits: 0, step: 1 };
  const firstPage = { id: 'firstPage', ...byItself, min: 0, max: 9999, start: 1, value: () => now().firstPage ?? undefined, set: (number) => change({ firstPage: number }) };

  // ---- how large ----

  const nameOfFit = () => { const { across, down, scale } = now(); return Object.keys(FITS).find((id) => FITS[id][0] === across && FITS[id][1] === down && (id !== 'none' || scale === 100)); };
  const fit = ([across, down]) => change(across || down ? { across, down } : { scale: 100 });
  const fitPages = {
    id: 'fitPages', value: () => { const id = nameOfFit(); return id ? t(`fitPages.${id}`) : t('part.own'); },
    list: () => Object.entries(FITS).map(([id, pages]) => ({ id: `fit-${id}`, name: t(`fitPages.${id}`), isOn: () => nameOfFit() === id, run: () => fit(pages) })),
  };
  const pages = (id, key) => ({ id, ...byItself, min: 1, max: 32767, value: () => now()[key] || undefined, set: (count) => change({ [key]: count ?? 0 }) });
  const scale = percent('printScale', () => now().scale, (percents) => change({ scale: percents }), { min: 10, max: 400 });

  return {
    words,
    menu: {
      id: 'pageLayout',
      groups: [
        {
          id: 'pages',
          parts: [
            { id: 'allSheets', isOn: isAll, isOff: () => now().sheets < 2, hint: 'hint.oneSheet', run: () => { isForAll = !isAll(); } },
            marginList, marginsOwn, { id: 'orientation', row: [turn('upright', { icon: 'rectangle-vertical' }, true), turn('sideways', { icon: 'rectangle' }, false)] }, size, words,
          ],
        },
        { id: 'printWhat', parts: [printArea, pageBreaks, printTitles, pageOrder, firstPage] },
        { id: 'printSize', parts: [fitPages, pages('pagesAcross', 'across'), pages('pagesDown', 'down'), scale] },
        { id: 'printLook', parts: ['gridShown', 'gridPrinted', 'namesShown', 'namesPrinted', 'blackPrinted'].map((id) => ({ id, ...flip(id) })) },
        { id: 'theme', needsAll: 'theme', parts: themeParts(engine, cells((theme) => engine.setTheme(theme))) },
      ],
    },
  };
}
