// The buttons for text, which documents, sheets and presentations have in common.
import { t } from '../strings.js';

const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const COLOURS = {
  red: 'FF0000', orange: 'FFC000', yellow: 'FFFF00', green: '00B050', lightBlue: '00B0F0', blue: '0070C0', purple: '7030A0', darkRed: 'C00000',
  lightGreen: '92D050', darkBlue: '002060', white: 'FFFFFF', lightGrey: 'BFBFBF', grey: '7F7F7F', darkGrey: '404040', black: '000000',
};
const ALIGN = ['right', 'left', 'center', 'justify']; // by the engine's own numbers

/** The colours to choose from. `id` is also what the state calls the colour now, if there is no colourOf(now). */
export const colours = (id, pick, colourOf = (now) => now[id]) => Object.entries(COLOURS).map(([name, hex]) => ({
  id: `${id}-${hex}`, name: t(`colour.${name}`), swatch: `#${hex}`, isOn: (now) => colourOf(now) === hex, run: () => pick(hex),
}));

/** 'FF0000' as the engine wants it. null: whatever can be read on the paper. */
export function toColour({ Asc }, hex) {
  const colour = new Asc.asc_CColor();
  if (hex === null) colour.put_auto(true);
  const [r, g, b] = (hex ?? '000000').match(/../g).map((part) => parseInt(part, 16));
  colour.put_r(r);
  colour.put_g(g);
  colour.put_b(b);
  return colour;
}

// The engine's numbers. It reports a colour of the design in another way than it takes one.
const SCHEME = 3, TEXT = 15, TEXT_IN_PALETTE = 6;

/** The colour that the design of a presentation has for text. */
export function designColour({ Asc }) {
  const colour = new Asc.asc_CColor();
  colour.asc_putType(SCHEME);
  colour.asc_putValue(TEXT_IN_PALETTE);
  return colour;
}

/** A colour of the engine as 'FF0000', or null when it is the usual one. */
export function fromColour(colour) {
  if (!colour || colour.get_auto?.()) return null;
  return [colour.get_r(), colour.get_g(), colour.get_b()].map((part) => part.toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** The same for text, where the theme's own colour is the usual one, too. */
export function fromTextColour(colour) {
  return colour?.asc_getType?.() === SCHEME && colour.asc_getValue() === TEXT ? null : fromColour(colour);
}

export const toAlign = (name) => ALIGN.indexOf(name);
export const fromAlign = (number) => ALIGN[number];

/**
 * @param {object} set  what writes a value into the file: bold(on), italic(on), underline(on), size(points),
 *   colour('FF0000' or null), align(name, or null for the usual place)
 * @param {number[]} [sizes]  to choose from, in points
 */
export function textTools(set, sizes = SIZES) {
  const align = (id, icon) => ({ ...icon, id, isOn: (now) => now.align === id, run: (now) => set.align(now.align === id ? null : id) });
  const places = [
    align('left', { icon: 'align-left' }),
    align('center', { icon: 'align-center' }),
    align('right', { icon: 'align-right' }),
    align('justify', { icon: 'align-justified' }),
  ];
  return {
    bold: { id: 'bold', icon: 'bold', isOn: (now) => now.bold, run: (now) => set.bold(!now.bold) },
    italic: { id: 'italic', icon: 'italic', isOn: (now) => now.italic, run: (now) => set.italic(!now.italic) },
    underline: { id: 'underline', icon: 'underline', isOn: (now) => now.underline, run: (now) => set.underline(!now.underline) },
    size: {
      id: 'size',
      text: (now) => String(now.size || '–'),
      choices: sizes.map((size) => ({ id: `size-${size}`, name: String(size), text: String(size), isOn: (now) => now.size === size, run: () => set.size(size) })),
    },
    colour: {
      id: 'colour',
      icon: 'text-color',
      colour: (now) => now.colour && `#${now.colour}`,
      pick: set.colour,
      choices: [{ id: 'colour-auto', icon: 'circle-half', isOn: (now) => now.colour === null, run: () => set.colour(null) }, ...colours('colour', set.colour)],
    },
    align: { id: 'align', icon: (now) => (places.find((place) => place.isOn(now)) ?? places[0]).icon, choices: places },
  };
}
