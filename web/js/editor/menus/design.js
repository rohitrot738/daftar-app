// The menu "design" of a document: its theme, the look of its styles, and what is behind the text.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { USUAL_FONTS } from './font.js';
import { LINES, lineName, lineParts } from './line-parts.js';
import { moreColours } from './more-colours.js';
import { STYLE_SETS } from './style-sets.js';
import { colours, toColour } from '../tools-text.js';

const fonts = (heading, text = heading, headingHindi = 'Mangal', textHindi = headingHindi) => ({ heading, headingHindi, text, textHindi });
/** The pairs of fonts: for headings and for the text. */
const FONTS = [
  fonts('Calibri'), fonts('Cambria', 'Calibri', 'Aparajita', 'Mangal'), fonts('Calibri', 'Cambria', 'Mangal', 'Aparajita'), fonts('Cambria', 'Cambria', 'Aparajita'),
  fonts('Arial', 'Arial', 'Nirmala UI'), fonts('Arial', 'Times New Roman', 'Nirmala UI', 'Kokila'), fonts('Times New Roman', 'Arial', 'Kokila', 'Nirmala UI'),
  fonts('Times New Roman', 'Times New Roman', 'Kokila'), fonts('Courier New', 'Courier New', 'Mangal'),
];
/** Themes: the name of the colours in Office, and one of these pairs. */
const THEMES = {
  office: ['Office 2013 - 2022', 0], classic: ['Office 2007 - 2010', 1], sea: ['Blue Green', 0], leaf: ['Green', 4], clay: ['Orange Red', 1], paper: ['Paper', 7],
  ink: ['Grayscale', 4], wine: ['Red Violet', 2], sun: ['Yellow Orange', 4], evening: ['Violet II', 6],
};
/** before and after in points, line in heights of a line. */
const SPACING = {
  usual: { before: 0, after: 8, line: 1.08 }, none: { before: 0, after: 0, line: 1 }, compact: { before: 0, after: 4, line: 1 }, tight: { before: 0, after: 6, line: 1.15 },
  open: { before: 0, after: 10, line: 1.15 }, relaxed: { before: 0, after: 6, line: 1.5 }, double: { before: 0, after: 8, line: 2 },
};
const HINDI = /[\u0900-\u097f]/;
const near = (a, b) => Math.abs(a - b) < 0.03;
const rgb = (hex) => hex.match(/../g).map((part) => parseInt(part, 16));

/** What a set of colours is called here. The file's own keep their names. */
function coloursName({ name, own }) {
  if (own) return name || t('part.own');
  return t(`scheme.${name.toLowerCase().replace(/[^a-z0-9]+/g, '-')}`);
}

/**
 * The theme of a document or a workbook, its colours and its fonts.
 * @param {(theme: {colours?: number, fonts?: object}) => void} [put]
 */
export function themeParts(engine, put = engine.setTheme) {
  const sameFonts = (one) => { const now = engine.themeFonts(); return Object.keys(one).every((key) => one[key] === now[key]); };
  const fontsName = ({ heading, text }) => (heading === text ? heading : t('themeFonts.pair', { heading, text }));
  const themes = () => {
    const all = engine.themeColours();
    return Object.entries(THEMES).map(([id, [name, pair]]) => ({ id, colours: all.find((one) => one.name === name), fonts: FONTS[pair] }));
  };
  const isTheme = ({ colours, fonts }) => colours.on && sameFonts(fonts);
  const ownFont = (key) => ({
    id: `themeFont-${key}`, name: t(`themeFont.${key}`), value: () => engine.themeFonts()[key] || t('part.none'),
    list: () => [...new Set([engine.themeFonts()[key], ...USUAL_FONTS, ...engine.fontNames()])].filter((name) => name && !name.startsWith('+')).map((name) => ({
      id: `themeFont-${key}-${name}`, name, font: engine.fontAddress(name), isOn: () => engine.themeFonts()[key] === name,
      run: () => put({ fonts: { ...engine.themeFonts(), [key]: name } }),
    })),
  });
  return [
    {
      id: 'theme', value: () => { const now = themes().find(isTheme); return now ? t(`theme.${now.id}`) : ''; },
      list: () => themes().map((theme) => ({
        id: `theme-${theme.id}`, name: t(`theme.${theme.id}`), font: engine.fontAddress(theme.fonts.headingHindi), dots: theme.colours.accents, isOn: () => isTheme(theme),
        run: () => put({ colours: theme.colours.index, fonts: theme.fonts }),
      })),
    },
    {
      id: 'themeColours', value: () => coloursName(engine.themeColours().find(({ on }) => on)),
      list: () => engine.themeColours().map((one) => ({ id: `scheme-${one.index}`, name: coloursName(one), dots: one.accents, isOn: () => one.on, run: () => put({ colours: one.index }) })),
    },
    {
      id: 'themeFonts', value: () => fontsName(engine.themeFonts()),
      list: () => FONTS.map((pair, i) => ({ id: `fonts-${i}`, name: fontsName(pair), font: engine.fontAddress(pair.heading), isOn: () => sameFonts(pair), run: () => put({ fonts: pair }) })),
    },
    { id: 'themeFontsOwn', page: () => ['heading', 'headingHindi', 'text', 'textHindi'].map(ownFont) },
  ];
}

export function themeGroup(engine) {
  const isSpacing = (one) => { const now = engine.usualSpacing(); return Object.keys(one).every((key) => near(one[key], now[key] ?? -1)); };
  /** What a heading of the set looks like, in the colours of the document. */
  const preview = ({ looks }) => {
    const { size, bold, italic, colour, fill, below, middle } = looks['heading 1'], { accents } = engine.themeColours().find(({ on }) => on);
    const shown = (one) => one && (one.accent === 'paper' ? '#ffffff' : accents[one.accent]);
    return { size: size * 0.75, bold, italic, middle, colour: shown(colour), back: shown(fill), line: shown(below?.colour) };
  };
  return {
    id: 'theme',
    parts: [
      ...themeParts(engine),
      {
        id: 'styleSet', value: () => '',
        list: () => Object.entries(STYLE_SETS).map(([id, set]) => ({ id: `set-${id}`, name: t(`styleSet.${id}`), look: preview(set), run: () => engine.setLooks(set) })),
      },
      {
        id: 'paragraphSpacing', value: () => { const now = Object.keys(SPACING).find((id) => isSpacing(SPACING[id])); return now ? t(`spacing.${now}`) : t('part.own'); },
        list: () => Object.entries(SPACING).map(([id, one]) => ({ id: `spacing-${id}`, name: t(`spacing.${id}`), isOn: () => isSpacing(one), run: () => engine.setUsualSpacing(one) })),
      },
    ],
  };
}

// ---- what is behind the text ----

const READY = ['secret', 'draft', 'sample', 'noCopy', 'urgent']; // texts, in Hindi and in English
const MARK_SIZES = [0, 36, 40, 44, 48, 54, 60, 66, 72, 80, 90, 96, 105, 120, 144]; // 0: as large as the page allows
const NEW_MARK = { text: '', font: '', size: 0, colour: 'C0C0C0', slanted: true, faint: true };

function watermark(engine, choosePicture) {
  let mark = { ...NEW_MARK };
  const fontOf = ({ font, text }) => font || (HINDI.test(text) ? 'Nirmala UI' : 'Calibri');
  const put = (key) => (value) => { mark[key] = value; };
  const flip = (key) => ({ isOn: () => mark[key], run: () => { mark[key] = !mark[key]; } });
  const sizeName = (size) => (size ? `${size} ${t('unit.point')}` : t('part.byItself'));
  const ready = READY.flatMap((id) => [[id, t(`watermark.${id}`)], [`${id}-en`, t(`watermark.${id}.en`)]]);
  return {
    id: 'watermark',
    value: () => { const now = engine.watermark(); return now ? now.text ?? t('watermark.picture') : t('part.none'); },
    opens() {
      const now = engine.watermark();
      mark = { ...NEW_MARK, ...now, ...(now?.colour && { colour: now.colour.slice(1).toUpperCase() }) };
    },
    page: () => [
      { id: 'markReady', value: () => '', list: () => ready.map(([id, text]) => ({ id: `mark-${id}`, name: text, isOn: () => mark.text === text, run: () => put('text')(text) })) },
      { id: 'markText', field: 'text', value: () => mark.text, set: put('text') },
      {
        id: 'markFont', value: () => fontOf(mark),
        list: () => USUAL_FONTS.map((name) => ({ id: `markFont-${name}`, name, font: engine.fontAddress(name), isOn: () => fontOf(mark) === name, run: () => put('font')(name) })),
      },
      { id: 'markSize', value: () => sizeName(mark.size), list: () => MARK_SIZES.map((size) => ({ id: `markSize-${size}`, name: sizeName(size), isOn: () => mark.size === size, run: () => put('size')(size) })) },
      { id: 'markColour', row: colours('markColour', put('colour'), () => mark.colour) },
      moreColours('markColour', () => mark.colour, put('colour')),
      { id: 'markSlanted', ...flip('slanted') },
      { id: 'markFaint', ...flip('faint') },
      {
        id: 'markMake', icon: 'check', closes: true, writes: false, isOff: () => !mark.text?.trim(), hint: 'hint.watermark',
        run: () => engine.setWatermark({ ...mark, text: mark.text.trim(), font: fontOf(mark), colour: rgb(mark.colour) }),
      },
      {
        id: 'markPicture', icon: 'photo', closes: true, writes: false,
        async run() {
          try {
            const picture = await choosePicture();
            if (picture) engine.setPictureMark(picture, mark);
          } catch {
            toast(t('noPicture'));
          }
        },
      },
      { id: 'markRemove', icon: 'trash', closes: true, writes: false, isOff: () => !engine.watermark(), hint: 'hint.noWatermark', run: () => engine.onPage(() => engine.api.asc_WatermarkRemove()) },
    ],
  };
}

const PALE = { palePaper: 'FBF5E6', paleYellow: 'FFF2CC', paleOrange: 'FBE4D5', palePink: 'FBE4EC', paleBlue: 'DEEAF6', paleGreen: 'E2EFD9' };

function pageColour(engine) {
  const { api } = engine;
  const now = () => { const colour = api.asc_getPageColor(); return colour ? [colour.get_r(), colour.get_g(), colour.get_b()].map((part) => part.toString(16).padStart(2, '0')).join('').toUpperCase() : null; };
  const put = (hex) => engine.onPage(() => api.asc_putPageColor(hex && toColour(engine, hex)));
  return {
    id: 'pageColour', value: () => (now() ? `#${now()}` : t('part.none')),
    page: () => [
      {
        id: 'pageColours', wraps: true,
        row: [
          { id: 'pageColour-none', icon: 'circle-off', name: t('part.none'), isOn: () => !now(), run: () => put(null) },
          ...Object.entries(PALE).map(([name, hex]) => ({ id: `pageColour-${hex}`, name: t(`colour.${name}`), swatch: `#${hex}`, isOn: () => now() === hex, run: () => put(hex) })),
          ...colours('pageColour', put, now),
        ],
      },
      moreColours('pageColour', now, put),
    ],
  };
}

const SIDES = ['top', 'bottom', 'left', 'right'];
const WHERE = { all: 0, first: 1, notFirst: 2 };
const NEW_BORDER = { sides: SIDES, kind: LINES.single, size: 1, space: 24, colour: '000000', fromText: false, pages: WHERE.all };

function pageBorder(engine) {
  let isAll = true;
  const now = () => {
    const border = engine.pageBorder();
    return border.sides.length ? { ...border, colour: border.colour.slice(1).toUpperCase() } : { ...NEW_BORDER, sides: [] };
  };
  const hasOne = () => engine.api.asc_GetSectionsCount() < 2;
  const change = (part) => {
    const border = now();
    const next = { ...border, sides: border.sides.length ? border.sides : SIDES, ...part };
    engine.setPageBorder({ ...next, colour: rgb(next.colour) }, isAll);
  };
  const isOff = () => !now().sides.length;
  const side = (id, icon) => ({
    id: `border-${id}`, ...icon, name: t(`side.${id}`), isOn: () => now().sides.includes(id),
    run() { const { sides } = now(); change({ sides: sides.includes(id) ? sides.filter((other) => other !== id) : [...sides, id] }); },
  });
  return {
    id: 'pageBorder', value: () => (isOff() ? t('part.none') : lineName(now().kind)),
    page: () => [
      {
        id: 'borderSides',
        row: [
          { id: 'border-none', icon: 'border-none', name: t('part.none'), isOn: isOff, run: () => change({ sides: [] }) },
          { id: 'border-box', icon: 'border-outer', name: t('side.all'), isOn: () => now().sides.length === SIDES.length, run: () => change({ sides: SIDES }) },
          side('top', { icon: 'border-top' }), side('bottom', { icon: 'border-bottom' }), side('left', { icon: 'border-left' }), side('right', { icon: 'border-right' }),
        ],
      },
      ...lineParts(() => (isOff() ? null : now()), change),
      { id: 'borderSpace', step: 1, min: 0, max: 31, digits: 0, unit: t('unit.point'), isOff, value: () => now().space, set: (space) => change({ space }) },
      { id: 'borderFromText', isOff, hint: 'hint.border', isOn: () => now().fromText, run: () => change({ fromText: !now().fromText }) },
      {
        id: 'borderPages', isOff, hint: 'hint.border', value: () => t(`borderPages.${Object.keys(WHERE).find((id) => WHERE[id] === now().pages)}`),
        list: () => Object.entries(WHERE).map(([id, pages]) => ({ id: `borderPages-${id}`, name: t(`borderPages.${id}`), isOn: () => now().pages === pages, run: () => change({ pages }) })),
      },
      { id: 'borderAll', isOff: hasOne, hint: 'hint.oneSection', isOn: () => isAll, run: () => { isAll = !isAll; } },
    ],
  };
}

/** @param {() => Promise<Blob|undefined>} choosePicture */
export const backgroundGroup = (engine, choosePicture) => ({ id: 'background', parts: [watermark(engine, choosePicture), pageColour(engine), pageBorder(engine)] });
