// The menu "insert" of a sheet, as far as it differs from that of a document.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { chartChoices, chartName, shapeRows, wordArtPart } from './insert.js';
import { addressOf } from './links.js';
import { sheetsOf } from './sheet-page.js';
import { smartArtPart } from './smart-art.js';

export function sheetPicturesGroup(engine, addPicture) {
  let charts = []; // those that suit the chosen cells
  const chart = (type) => { if (!engine.addChart(type)) toast(t('hint.numbersForChart')); };
  return {
    id: 'pictures', needsAll: 'drawings',
    parts: [
      { id: 'picture', icon: 'photo', closes: true, writes: false, run: () => addPicture() },
      { id: 'shape', page: () => shapeRows(engine, { prefix: 'shape', use: engine.addShape, closes: true, writes: false }) },
      smartArtPart(engine),
      {
        id: 'chartsThatSuit', isOff: () => !engine.hasNumbers(), hint: 'hint.numbersForChart',
        opens() { charts = engine.chartsThatSuit(); },
        page: () => [{ id: 'chartsToChoose', wraps: true, row: charts.map(({ type, picture, add }, i) => ({ id: `suits-${i + 1}`, name: chartName(type), image: picture, closes: true, writes: false, run: add })) }],
      },
      { id: 'chart', list: () => chartChoices(chart), value: () => '' },
    ],
  };
}

export const boxesGroup = (engine) => ({
  id: 'boxes', needsAll: 'drawings',
  parts: [{ id: 'textBox', icon: 'text-resize', closes: true, writes: true, run: () => engine.addShape('textRect') }, wordArtPart(engine)],
});

/** Links of cells and of shapes. */
export function sheetLinksGroup(engine) {
  const { api } = engine, FIRST = 'A1';
  let wanted = {}, isEdited = false; // wanted: as putLink() takes it. isEdited: is there another text to show?
  const here = () => engine.linkInSheet();
  const placeName = () => wanted.sheet ?? wanted.name ?? '';
  const isWrong = () => (wanted.sheet === null ? wanted.name === null && !wanted.address.trim() : !engine.areCells(wanted.cells));
  function put() {
    const isInFile = Boolean(placeName()), address = isInFile ? '' : addressOf(wanted.address);
    const usual = wanted.sheet === null ? wanted.name ?? address : `${wanted.sheet}!${wanted.cells.toUpperCase()}`;
    engine.putLink({ ...wanted, address, text: wanted.text === '' ? usual : isEdited ? wanted.text : null });
  }
  return {
    id: 'links', needsAll: 'links',
    parts: [{
      id: 'link', isOff: () => !here().canBe, hint: 'hint.linkOnOne',
      opens() { wanted = here(); isEdited = false; },
      page: () => [
        { id: 'linkAddress', field: 'url', value: () => wanted.address, set: (address) => { Object.assign(wanted, { address, sheet: null, cells: null, name: null }); }, isOff: () => Boolean(placeName()) },
        ...(wanted.text === null ? [] : [{ id: 'linkText', field: 'text', value: () => wanted.text, set: (text) => { isEdited = true; wanted.text = text; } }]),
        {
          id: 'linkPlace', value: placeName,
          list: () => [
            { id: 'place-none', name: t('link.address'), isOn: () => !placeName(), run: () => Object.assign(wanted, { sheet: null, cells: null, name: null }) },
            ...sheetsOf(engine).filter(({ isHidden }) => !isHidden).map(({ index, name }) => ({ id: `place-${index}`, name, icon: 'table', isOn: () => wanted.sheet === name, run: () => Object.assign(wanted, { sheet: name, cells: wanted.cells ?? FIRST, name: null }) })),
            ...engine.namesOfCells().map((name, i) => ({ id: `place-name-${i}`, name, icon: 'bookmark', isOn: () => wanted.name === name, run: () => Object.assign(wanted, { sheet: null, cells: null, name }) })),
          ],
        },
        { id: 'linkCell', field: 'text', isOff: () => wanted.sheet === null, hint: 'hint.linkSheet', value: () => wanted.cells ?? '', set: (cells) => { wanted.cells = cells.trim(); } },
        { id: 'linkTip', field: 'text', max: 255, value: () => wanted.tip, set: (tip) => { wanted.tip = tip.trim(); } },
        { id: 'linkMake', icon: 'link', closes: true, isOff: isWrong, hint: 'hint.address', run: put },
        ...(wanted.isThere ? [{ id: 'linkRemove', icon: 'unlink', closes: true, run: () => api.asc_removeHyperlink() }] : []),
      ],
    }],
  };
}
