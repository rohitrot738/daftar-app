// The groups "paragraph" and "box" of the menu "home" of a presentation.
import { t } from '../../strings.js';
import { colours } from '../tools-text.js';
import { moreColours } from './more-colours.js';
import { distances, lineDistances, paragraphSwitch, tabsPart } from './paragraph.js';
import { oneOf } from './small-parts.js';

const CM = 10; // the engine counts in mm

/** For parts that are of no use without text. */
export const WITH_TEXT = { isOff: (now) => !now.hasText, hint: 'chooseText' };
const WITH_LIST = { isOff: (now) => !now.marks?.kind, hint: 'hint.noMarks' };
const WITH_BOX = { isOff: (now) => !now.box, hint: 'hint.noBox' };

const SIGNS = { // as they look, and the letter and the font that make them
  dot: ['●', '•', 'Arial'], ring: ['○', 'o', 'Courier New'], square: ['■', '§', 'Wingdings'], diamonds: ['❖', 'v', 'Wingdings'], arrow: ['➢', 'Ø', 'Wingdings'], tick: ['✓', 'ü', 'Wingdings'], dash: ['–', '–', 'Arial'],
};
const FORMATS = { // the engine's numbers for the ways to number
  '1. 2. 3.': 12, '1) 2) 3)': 11, '(1) (2) (3)': 10, '\u0967. \u0968. \u0969.': 28, '\u0967) \u0968) \u0969)': 27, '\u0905. \u0906. \u0907.': 26, '\u0915. \u0916. \u0917.': 25,
  'A. B. C.': 5, 'A) B) C)': 4, 'a. b. c.': 2, 'a) b) c)': 1, 'I. II. III.': 34, 'i. ii. iii.': 31, '\u2460 \u2461 \u2462': 14,
};

/**
 * Keeps up to date in `state`: `marks`, what engine.slideList() gives, and `box`, what the engine says of the box or the shape that is chosen or has the caret.
 * Each is null where there is none. mayGoIn, mayGoOut: whether the lines can go one level further in or out.
 */
export function followSlideText(engine, state) {
  const { on, Asc } = engine, { Paragraph, Shape } = Asc.c_oAscTypeSelectElement;
  on('asc_onFocusObject', (objects) => {
    const get = (type) => objects.find((object) => object.get_ObjectType() === type)?.get_ObjectValue() ?? null;
    state.set({ marks: get(Paragraph) && engine.slideList(), box: get(Shape) });
  });
  on('asc_canIncreaseIndent', (mayGoIn) => state.set({ mayGoIn }));
  on('asc_canDecreaseIndent', (mayGoOut) => state.set({ mayGoOut }));
  on('asc_onVerticalTextAlign', (anchor) => state.set({ anchor }));
}

/** The two buttons for lists, for the row below, too. */
export const listTools = (engine) => [
  { id: 'bullets', icon: 'list', isOn: ({ marks }) => marks?.kind === 'signs' || marks?.kind === 'picture', run: ({ marks }) => engine.changeSlideList(marks?.kind === 'signs' || marks?.kind === 'picture' ? { isNone: true } : { sign: SIGNS.dot[1], font: SIGNS.dot[2] }) },
  { id: 'numbers', icon: 'list-numbers', isOn: ({ marks }) => marks?.kind === 'numbers', run: ({ marks }) => engine.changeSlideList(marks?.kind === 'numbers' ? { isNone: true } : { format: FORMATS['1. 2. 3.'] }) },
];

/** @param {() => Promise<Blob|null>} choosePicture */
export function slideParagraphGroup(engine, text, choosePicture) {
  const put = (what) => engine.changeSlideList(what);
  const known = ({ marks }) => (marks?.kind === 'signs' ? Object.keys(SIGNS).find((name) => SIGNS[name][1] === marks.sign && (SIGNS[name][2] !== 'Wingdings' || marks.font === 'Wingdings')) : undefined);
  const looks = (name) => `${SIGNS[name][0]}  ${t(`bullet.${name}`)}`;
  const format = ({ marks }) => (marks?.kind === 'numbers' ? marks.format : undefined);
  const { indentLeft, indentRight, indentFirst, spaceBefore, spaceAfter } = distances(engine);
  const { lineSpacing, lineExact } = lineDistances(engine);
  const colourOf = ({ marks }) => marks?.colour, paint = (colour) => put({ colour });
  return {
    id: 'paragraph', within: [WITH_TEXT],
    parts: [
      {
        row: [
          ...listTools(engine), { id: 'outdent', icon: 'indent-decrease', isOff: (now) => !now.mayGoOut, hint: 'hint.noLevel', run: () => engine.api.DecreaseIndent() },
          { id: 'indent', icon: 'indent-increase', isOff: (now) => !now.mayGoIn, hint: 'hint.noLevel', run: () => engine.api.IncreaseIndent() },
        ],
      },
      {
        id: 'bulletKind', value: (now) => (known(now) ? SIGNS[known(now)][0] : ''),
        list: () => Object.entries(SIGNS).map(([name, [, sign, font]]) => ({ id: `bulletKind-${name}`, name: looks(name), isOn: (now) => known(now) === name, run: () => put({ sign, font }) })),
      },
      {
        id: 'bulletOwn', field: 'text', late: true, max: 8, note: t('bullet.own'), value: (now) => (known(now) ? SIGNS[known(now)][0] : now.marks?.kind === 'signs' ? now.marks.sign : ''),
        set(text) {
          const sign = [...text].find((letter) => letter.trim() && letter.length === 1); // the engine draws no others
          if (sign) put({ sign });
        },
      },
      {
        id: 'bulletPicture', icon: 'photo',
        async run() {
          const picture = await choosePicture();
          if (picture) put({ picture: await engine.pictureAddress(picture) });
        },
      },
      {
        id: 'numberKind', value: (now) => Object.keys(FORMATS).find((name) => FORMATS[name] === format(now)) ?? '',
        list: () => Object.entries(FORMATS).map(([name, number]) => ({ id: `numberKind-${name}`, name, isOn: (now) => format(now) === number, run: () => put({ format: number }) })),
      },
      { id: 'numberFrom', step: 1, min: 1, max: 32767, digits: 0, value: (now) => (now.marks?.kind === 'numbers' ? now.marks.start : undefined), isOff: (now) => now.marks?.kind !== 'numbers', hint: 'hint.noNumbers', set: (start) => put({ start }) },
      { id: 'bulletColour', within: [WITH_LIST], row: [{ id: 'bulletColour-auto', icon: 'circle-half', isOn: (now) => colourOf(now) === null, run: () => paint(null) }, ...colours('bulletColour', paint, colourOf)] },
      { ...moreColours('bulletColour', colourOf, paint), within: [WITH_LIST] },
      { id: 'bulletSize', within: [WITH_LIST], step: 25, min: 25, max: 400, digits: 0, start: 100, unit: '%', value: (now) => now.marks?.size, set: (size) => put({ size }) },
      { id: 'align', row: text.align.choices },
      lineSpacing,
      lineExact,
      spaceBefore,
      spaceAfter,
      indentLeft,
      indentRight,
      indentFirst,
      tabsPart(engine),
      paragraphSwitch(engine, 'fromRight', 'get_RtlDirection', 'put_RtlDirection'),
    ],
  };
}

/** How the text stands in its box, in a shape or in the cells of a table. */
export function boxGroup(engine) {
  const { api, Asc } = engine, { normal, vert, vert270 } = Asc.c_oAscVertDrawingText, { Top, Center, Bottom } = Asc.c_oAscVAlign;
  const change = (write) => {
    const look = new Asc.asc_CShapeProperty();
    write(look);
    api.ShapeApply(look);
  };
  const place = (id, icon, anchor) => ({ id, ...icon, isOn: (now) => (now.box?.asc_getVerticalTextAlign() ?? now.anchor) === anchor, run: () => api.setVerticalAlign(anchor) });
  const turn = (id, icon, way) => ({ id, ...icon, isOn: (now) => (now.box?.asc_getVert() ?? normal) === way, run: () => api.setVert(way) });
  const FITS = { none: 0, shrinks: 2, grows: 1 }; // the engine's numbers
  return {
    id: 'box', within: [WITH_TEXT],
    parts: [
      { id: 'boxVertical', row: [place('boxTop', { icon: 'layout-align-top' }, Top), place('boxMiddle', { icon: 'layout-align-middle' }, Center), place('boxBottom', { icon: 'layout-align-bottom' }, Bottom)] },
      { id: 'boxDirection', within: [WITH_BOX], row: [turn('boxAcross', { icon: 'arrow-right' }, normal), turn('boxDown', { icon: 'arrow-down' }, vert), turn('boxUp', { icon: 'arrow-up' }, vert270)] },
      { id: 'boxColumns', within: [WITH_BOX], step: 1, min: 1, max: 16, digits: 0, value: (now) => now.box?.asc_getColumnNumber() ?? undefined, set: (count) => change((look) => look.asc_putColumnNumber(count)) },
      { id: 'boxGap', within: [WITH_BOX], step: 0.25, min: 0, max: 20, unit: t('unit.cm'), value: (now) => (now.box ? now.box.asc_getColumnSpace() / CM : undefined), set: (cm) => change((look) => look.asc_putColumnSpace(cm * CM)) },
      {
        id: 'boxFit', within: [WITH_BOX], value: (now) => { const fit = Object.keys(FITS).find((name) => FITS[name] === now.box?.asc_getTextFitType()); return fit ? t(`fit.${fit}`) : ''; },
        list: (now) => oneOf('boxFit', FITS, (name) => t(`fit.${name}`), () => now.box?.asc_getTextFitType(), (fit) => change((look) => look.asc_putTextFitType(fit))),
      },
    ],
  };
}
