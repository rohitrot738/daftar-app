// The words above and below the pages of a sheet: header and footer, each with three parts.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { FIELDS, dress, lookOf, readWords, retype, shownOf, writeWords } from '../page-words.js';
import { colours } from '../tools-text.js';
import { USUAL_FONTS } from './font.js';
import { moreColours } from './more-colours.js';
import { length, oneOf } from './small-parts.js';

const LONGEST = 255; // letters and codes of a header, in Excel
const HIGHEST = 20; // mm, of a new picture
const SIDES = ['header', 'footer'], PLACES = ['left', 'middle', 'right'];
const TO_CHOOSE = ['page', 'pages', 'date', 'time', 'file', 'sheet']; // of the fields. A folder can only come from a file
const NEW_LINE = '⏎'; // in a line of the menu
const PAGES = { all: 'all', first: 'first', even: 'even' };

/** Ready ones, with the codes of the file. */
const ready = () => {
  const page = `&C${t('ready.page', { page: '&P' })}`, pages = `&C${t('ready.pages', { page: '&P', pages: '&N' })}`;
  return [
    { id: 'page', name: t('ready.page', { page: 1 }), header: '', footer: page }, { id: 'pages', name: t('ready.pages', { page: 1, pages: 5 }), header: '', footer: pages },
    { id: 'sheet', name: t('ready.sheet'), header: '&C&A', footer: page }, { id: 'file', name: t('ready.file'), header: '&L&F&R&D', footer: pages }, { id: 'none', name: t('part.none'), header: '', footer: '' },
  ];
};

/**
 * @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells
 * @param {() => boolean} isAll  whether a change is for all sheets
 * @param {() => Promise<Blob|undefined>} choosePicture
 */
export function pageWordsPart(engine, cells, isAll, choosePicture) {
  let chosen = PAGES.all;
  const names = Object.fromEntries(Object.keys(FIELDS).map((field) => [field, t(`pageField.${field}`)]));
  const now = () => engine.pageWords();
  const isOther = { first: () => now().isFirstOther, even: () => now().isEvenOther };
  /** The pages which the words are for. */
  const which = () => { if (!isOther[chosen]?.()) chosen = PAGES.all; return chosen; };
  const put = cells((change) => engine.setPageWords(change, isAll()));

  // ---- one part ----

  const items = (side, place) => readWords(now()[which()][side])[place];
  /** The words of a side with other items in one place, or null when they are too long. */
  function withItems(side, place, changed) {
    const { usualSize, [which()]: words } = now(), raw = writeWords({ ...readWords(words[side]), [place]: changed }, usualSize);
    if (raw.length <= LONGEST) return raw;
    toast(t('pageWords.tooLong', { most: LONGEST }));
    return null;
  }
  function change(side, place, make) {
    const raw = withItems(side, place, make(items(side, place)));
    if (raw !== null && (isAll() || raw !== now()[which()][side])) put({ [which()]: { [side]: raw } });
  }
  const shown = (side, place) => shownOf(items(side, place), names);
  const type = (side, place) => (text) => { if (text !== shown(side, place)) change(side, place, (before) => retype(before, text, names)); };
  /** A field behind what is there. */
  const withField = (before, field) => {
    const last = before.at(-1), look = last?.look ?? {};
    return [...before, ...(last && last.char !== ' ' && last.char !== '\n' ? [{ char: ' ', look }] : []), { field, look }];
  };

  async function addPicture(side, place) {
    try {
      const picture = await choosePicture();
      if (!picture) return;
      const before = items(side, place), raw = withItems(side, place, before.some(({ field }) => field === 'picture') ? before : withField(before, 'picture'));
      if (raw === null || !engine.finishTyping()) return;
      await engine.addPagePicture(which(), side, PLACES.indexOf(place), picture, HIGHEST, { [which()]: { [side]: raw } }, isAll());
      engine.refresh();
    } catch {
      toast(t('noPicture'));
    }
  }

  function partPage(side, place) {
    const look = () => lookOf(items(side, place)), dressed = (wanted) => change(side, place, (before) => dress(before, wanted));
    const written = { isOff: () => !items(side, place).length, hint: 'hint.wordsFirst' };
    const flip = (id, icon, key, name, other) => ({ id, icon, name, ...written, isOn: () => Boolean(look()[key]), run: () => dressed({ [key]: !look()[key], ...(other && { [other]: false }) }) });
    const size = () => { const all = new Set(items(side, place).map(({ look }) => look.size ?? now().usualSize)); return all.size > 1 ? undefined : [...all][0] ?? now().usualSize; };
    const colour = () => { const { colour } = look(); return /^[0-9A-F]{6}$/.test(colour) ? colour : null; };
    const pick = (hex) => dressed({ colour: hex });
    const font = (name, wanted) => ({ id: `wordsFont-${wanted ?? 'usual'}`, name, font: wanted && engine.fontAddress(wanted), isOn: () => look().font === wanted, run: () => dressed({ font: wanted }) });
    const height = () => now()[which()].pictures[side + PLACES.indexOf(place)];
    return [
      { id: 'wordsHere', field: 'lines', late: true, value: () => shown(side, place), set: type(side, place) },
      {
        id: 'wordsFields', wraps: true,
        row: [
          ...TO_CHOOSE.map((field) => ({ id: `field-${field}`, name: names[field], text: names[field], run: () => change(side, place, (before) => withField(before, field)) })),
          { id: 'field-picture', name: names.picture, text: names.picture, run: () => addPicture(side, place) },
        ],
      },
      length('wordsPicture', height, (mm) => engine.sizePagePicture(which(), side, PLACES.indexOf(place), mm, isAll()), { min: 0.25, max: 30, isOff: () => !height(), hint: 'hint.wordsPicture' }),
      {
        row: [
          flip('wordsBold', 'bold', 'bold', t('tool.bold')), flip('wordsItalic', 'italic', 'italic', t('tool.italic')), flip('wordsUnderline', 'underline', 'underline', t('tool.underline'), 'double'),
          flip('wordsStrike', 'strikethrough', 'strike', t('tool.strike')), flip('wordsHigh', 'superscript', 'high', t('tool.high'), 'low'), flip('wordsLow', 'subscript', 'low', t('tool.low'), 'high'),
        ],
      },
      { id: 'wordsDouble', ...written, isOn: () => look().double, run: () => dressed({ double: !look().double, underline: false }) },
      { id: 'wordsSize', step: 1, min: 1, max: 409, digits: 0, unit: t('unit.point'), ...written, value: size, set: (points) => dressed({ size: points }) },
      {
        id: 'wordsFont', ...written, value: () => look().font ?? t('part.byItself'),
        list: () => [font(t('part.byItself')), ...[...new Set([look().font, ...USUAL_FONTS, ...engine.fontNames()])].filter((name) => name && !name.startsWith('+')).map((name) => font(name, name))],
      },
      { id: 'wordsColour', row: [{ id: 'wordsColour-none', icon: 'circle-off', isOn: () => !look().colour, run: () => pick(undefined) }, ...colours('wordsColour', pick, colour)].map((tool) => ({ ...tool, ...written })) },
      { ...moreColours('wordsColour', colour, pick), ...written },
    ];
  }

  // ---- all of them ----

  const line = (side) => (place) => {
    const id = `words-${side}-${place}`, name = t(`pageWords.${place}`);
    return {
      id, name, field: 'text', late: true, value: () => shown(side, place).replaceAll('\n', NEW_LINE), set: (text) => type(side, place)(text.replaceAll(NEW_LINE, '\n')),
      more: { id: `${id}-page`, name: t('pageWords.more', { place: name }), title: t('pageWords.title', { side: t(`pageWords.${side}`), place: name }), page: () => partPage(side, place) },
    };
  };
  const isNow = ({ header, footer }) => { const words = now()[which()]; return words.header === header && words.footer === footer; };
  const flip = (id, key) => ({ id, isOn: () => now()[key], run: () => put({ [key]: !now()[key] }) });
  return {
    id: 'pageWords', opens: () => { chosen = PAGES.all; },
    page: () => [
      {
        id: 'wordsReady', value: () => ready().find(isNow)?.name ?? '',
        list: () => ready().map(({ id, name, header, footer }) => ({ id: `ready-${id}`, name, isOn: () => isNow({ header, footer }), run: () => put({ [which()]: { header, footer } }) })),
      },
      ...SIDES.flatMap((side) => [{ heading: t(`pageWords.${side}`) }, ...PLACES.map(line(side))]),
      { heading: t('pageWords.others') },
      flip('firstOther', 'isFirstOther'), flip('evenOther', 'isEvenOther'),
      {
        id: 'wordsFor', isOff: () => !isOther.first() && !isOther.even(), hint: 'hint.wordsFor', value: () => t(`wordsFor.${which()}`),
        list: () => oneOf('for', PAGES, (id) => t(`wordsFor.${id}`), which, (pages) => { chosen = pages; }).filter(({ id }) => isOther[id.slice(4)]?.() ?? true),
      },
      { heading: t('pageWords.place') },
      flip('wordsWithMargins', 'withMargins'), flip('wordsWithScale', 'withScale'),
    ],
  };
}
