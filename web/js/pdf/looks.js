// The colours and widths of marks and pens. The phone keeps which ones were taken last.
import { t } from '../strings.js';
import { make } from '../ui.js';

const COLOURS = { black: '000000', red: 'E53935', blue: '1E88E5', green: '43A047', pink: 'EC407A', yellow: 'FFE600' };
const OVER_TEXT = ['yellow', 'green', 'blue', 'pink', 'red'], OF_LINES = ['black', 'red', 'blue', 'green', 'pink'];

/** @param {boolean} isOver  it lies over the text, which must stay readable @returns {{color: string, name: string}[]} */
export const coloursFor = (isOver) => (isOver ? OVER_TEXT : OF_LINES).map((id) => ({ color: COLOURS[id], name: t(`colour.${id}`) }));

export const SIGN_COLOURS = [{ color: '1A237E', name: () => t('colour.blue') }, { color: COLOURS.black, name: () => t('colour.black') }];

export const OVER = 0.4; // so much of the colour covers what is below
const WIDTHS = { pen: [1, 2, 4], marker: [8, 14, 20] }; // points
const MARKS = { highlight: COLOURS.yellow, underline: COLOURS.red, strikeout: COLOURS.red };
const PENS = { tool: 'pen', pen: { color: COLOURS.blue, width: 2 }, marker: { color: COLOURS.yellow, width: 14 } };

/** @returns {{element: () => HTMLElement, name: string, width: number}[]} */
export const widthsFor = (tool) => [t('pdf.thin'), t('pdf.middle'), t('pdf.thick')].map((name, i) => ({
  name, width: WIDTHS[tool][i],
  element() {
    const dot = make('span', { className: 'dot' });
    dot.style.width = dot.style.height = `${[5, 10, 17][i]}px`;
    return dot;
  },
}));

const TEXT = { size: 12, color: COLOURS.black }; // size: points
const SIZES = [6, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 64];

/** The next size of letters. @param {number} way  1: larger, -1: smaller */
export const nextSize = (size, way) => (way > 0 ? SIZES.find((one) => one > size) : SIZES.findLast((one) => one < size)) ?? size;

export async function createLooks(settings) {
  const marks = { ...MARKS, ...await settings.get('pdfMarks') }, pens = { ...PENS, ...await settings.get('pdfPens') }, text = { ...TEXT, ...await settings.get('pdfText') };
  return {
    /** @param {string} kind  of a mark */
    colourOf: (kind) => marks[kind],
    keepColour(kind, color) {
      if (!(kind in marks)) return;
      marks[kind] = color;
      settings.set('pdfMarks', marks);
    },
    /** What is written on a page: {size, color}. */
    text,
    changeText(changes) {
      Object.assign(text, changes);
      settings.set('pdfText', text);
    },
    /** tool: 'pen', 'marker' or 'eraser' */
    pens,
    /** What the pen is like now, for pen.js. */
    pen: () => ({ isEraser: pens.tool === 'eraser', ...pens[pens.tool], opacity: pens.tool === 'marker' ? OVER : 1 }),
    changePen(changes) {
      if (changes.tool) pens.tool = changes.tool;
      else pens[pens.tool] = { ...pens[pens.tool], ...changes };
      settings.set('pdfPens', pens);
    },
  };
}
