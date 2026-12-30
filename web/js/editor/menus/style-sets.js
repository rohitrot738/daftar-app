// Looks for all styles of a document at once, for the menu "design". Colours and fonts come from the theme of the document,
// so that a look goes with any theme.
//
// A look: size, spread, before and after in points, line in heights of a line. heading: the font for headings.
// colour, fill: {accent: 0–5 or 'text' or 'paper', shade or tint: up to 255}. above, below, around: a line {colour, size, space}.

const accent = (number = 0) => ({ accent: number });
const dark = (number = 0) => ({ accent: number, shade: 0xBF });
const darker = (number = 0) => ({ accent: number, shade: 0x80 });
const pale = (number = 0) => ({ accent: number, tint: 0x33 });
const grey = { accent: 'text', tint: 0xA6 };
const PAPER = { accent: 'paper' };
const line = (colour, size = 0.5, space = 1) => ({ colour, size, space });

const usual = { before: 0, after: 8, line: 1.08 };
const quote = { italic: true, colour: { accent: 'text', tint: 0xBF }, before: 10, after: 8, middle: true };

/** Three headings make six: the last ones are as small as the text. */
function looks(title, subtitle, first, second, third, said = quote) {
  const small = { ...third, size: 11, above: undefined, below: undefined };
  return Object.fromEntries(Object.entries({
    title, subtitle, 'heading 1': first, 'heading 2': second, 'heading 3': third, 'heading 4': { ...small, italic: true }, 'heading 5': small,
    'heading 6': { ...small, italic: true, bold: undefined }, quote: said,
  }).map(([name, look]) => [name, { heading: !['subtitle', 'quote'].includes(name), before: 0, after: 0, ...look }]));
}

/** @type {Record<string, {spacing: object, looks: Record<string, object>}>} by names that stand for texts */
export const STYLE_SETS = {
  office: {
    spacing: usual,
    looks: looks({ size: 28, line: 1 }, { size: 11, colour: grey, after: 8 }, { size: 16, colour: dark(), before: 12 }, { size: 13, colour: dark(), before: 2 }, { size: 12, colour: darker(), before: 2 }),
  },
  plain: {
    spacing: { before: 0, after: 8, line: 1.15 },
    looks: looks({ size: 26, bold: true, after: 4, line: 1 }, { size: 13, colour: grey, after: 10 }, { size: 16, bold: true, before: 16, after: 4 }, { size: 13, bold: true, before: 10, after: 2 }, { size: 11, bold: true, before: 8 }),
  },
  lines: {
    spacing: usual,
    looks: looks(
      { size: 28, colour: dark(), below: line(accent(), 1, 4), after: 15, line: 1 }, { size: 12, italic: true, colour: accent(), after: 10 },
      { size: 16, bold: true, colour: dark(), below: line(accent()), before: 18, after: 6 }, { size: 13, bold: true, colour: accent(), before: 10, after: 3 }, { size: 12, colour: darker(), before: 8 },
    ),
  },
  bands: {
    spacing: { before: 5, after: 10, line: 1.15 },
    looks: looks(
      { size: 28, caps: true, spread: 0.5, colour: accent(), line: 1 }, { size: 11, caps: true, spread: 0.5, colour: grey, after: 25 },
      { size: 12, bold: true, caps: true, spread: 0.75, colour: PAPER, fill: accent(), around: line(accent(), 3, 0), before: 10 },
      { size: 11, caps: true, spread: 0.75, fill: pale(), around: line(pale(), 3, 0), before: 10 },
      { size: 11, caps: true, spread: 0.75, colour: darker(), above: line(accent(), 0.75, 2), before: 15 },
    ),
  },
  middle: {
    spacing: { before: 0, after: 10, line: 1.2 },
    looks: looks(
      { size: 30, middle: true, spread: 1, after: 6, line: 1 }, { size: 13, italic: true, middle: true, colour: grey, after: 18 },
      { size: 18, middle: true, colour: dark(), before: 18, after: 6 }, { size: 14, italic: true, middle: true, before: 12, after: 4 }, { size: 12, middle: true, colour: grey, before: 8, after: 2 },
    ),
  },
  large: {
    spacing: { before: 0, after: 10, line: 1.25 },
    looks: looks({ size: 42, colour: dark(1), after: 6, line: 0.95 }, { size: 16, colour: grey, after: 20 }, { size: 26, colour: dark(1), before: 20, after: 4 }, { size: 20, before: 12, after: 2 }, { size: 15, colour: grey, before: 8 }),
  },
  small: {
    spacing: { before: 0, after: 4, line: 1 },
    looks: looks({ size: 18, bold: true, after: 2, line: 1 }, { size: 11, colour: grey, after: 6 }, { size: 13, bold: true, colour: dark(), before: 8, after: 2 }, { size: 11.5, bold: true, before: 6 }, { size: 11, italic: true, before: 4 }, { ...quote, before: 4, after: 4 }),
  },
  colourful: {
    spacing: usual,
    looks: looks({ size: 32, bold: true, colour: dark(3), after: 4, line: 1 }, { size: 13, colour: dark(4), after: 12 }, { size: 18, bold: true, colour: dark(), before: 16, after: 4 }, { size: 14, bold: true, colour: dark(1), before: 10, after: 2 }, { size: 12, bold: true, colour: dark(5), before: 8 }),
  },
};
