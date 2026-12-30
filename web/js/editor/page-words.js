// The text above and below the pages of a sheet. A file keeps it as one line with codes: "&L&14Page &P&Cmiddle". Here it is
// a list of items for each of its three parts: {char, look} for a letter, {field, look} for what the app fills in.

/** What the app fills in, and the letters for it. */
export const FIELDS = { page: 'P', pages: 'N', date: 'D', time: 'T', file: 'F', sheet: 'A', folder: 'Z', picture: 'G' };
const PARTS = { L: 'left', C: 'middle', R: 'right' };
const SWITCHES = { underline: 'U', double: 'E', strike: 'S', high: 'X', low: 'Y', outline: 'O', shadow: 'H' };
const BOLD = /bold|fett|gras|negrit|grassetto/i, ITALIC = /italic|oblique|kursiv|cursiv|corsiv/i;
const CODE = /&(?:"([^",]*)(?:,([^"]*))?"|(\d+)|K([0-9A-Fa-f]{6}|\d\d[+-]\d{3})|([\s\S]))|([^&])/g;
const BLACK = '000000';

const keyOf = (all, letter) => Object.keys(all).find((key) => all[key] === letter);
/** Only what is set, so that two looks which are the same have the same keys. */
const tidy = (look) => Object.fromEntries(Object.entries(look).filter(([, value]) => value !== undefined && value !== false && value !== null));

/** @param {string|null} raw  @returns {{left: object[], middle: object[], right: object[]}} */
export function readWords(raw) {
  const parts = { left: [], middle: [], right: [] };
  let part = 'middle', look = {};
  const change = (what) => { look = tidy({ ...look, ...what }); };
  for (const [, font, style, size, colour, letter, char] of (raw ?? '').matchAll(CODE)) {
    if (char ?? (letter === '&')) parts[part].push({ char: char ?? '&', look });
    else if (font !== undefined) change({ font: font === '-' ? undefined : font, ...(style === undefined ? {} : { bold: BOLD.test(style), italic: ITALIC.test(style) }) });
    else if (size) change({ size: Number(size) });
    else if (colour) change({ colour: colour.toUpperCase() });
    else if (PARTS[letter]) [part, look] = [PARTS[letter], {}];
    else if (keyOf(FIELDS, letter)) parts[part].push({ field: keyOf(FIELDS, letter), look });
    else if (letter === 'B') change({ bold: !look.bold });
    else if (letter === 'I') change({ italic: !look.italic });
    else if (keyOf(SWITCHES, letter)) { const key = keyOf(SWITCHES, letter); change({ [key]: !look[key] }); }
  }
  return parts;
}

/** @param {{left: object[], middle: object[], right: object[]}} parts  @param {number} usualSize  of letters without a size */
export function writeWords(parts, usualSize = 11) {
  return Object.entries(PARTS).map(([letter, key]) => (parts[key].length ? `&${letter}${codesOf(parts[key], usualSize)}` : '')).join('');
}

function codesOf(items, usualSize) {
  let codes = '', now = {};
  for (const { char, field, look } of items) {
    if (look !== now) {
      if (look.size !== now.size) codes += `&${look.size ?? usualSize}`;
      if (look.colour !== now.colour) codes += `&K${look.colour ?? BLACK}`;
      for (const [key, letter] of Object.entries(SWITCHES)) if (look[key] !== now[key]) codes += `&${letter}`;
      if (['font', 'bold', 'italic'].some((key) => look[key] !== now[key])) codes += fontCode(look);
      now = look;
    }
    if (/&\d+$/.test(codes) && /\d/.test(char)) codes += fontCode(look); // else it would be a part of the size
    codes += field ? `&${FIELDS[field]}` : char === '&' ? '&&' : char;
  }
  return codes;
}
const fontCode = ({ font = '-', bold, italic }) => `&"${font},${[bold && 'Bold', italic && 'Italic'].filter(Boolean).join(' ') || 'Regular'}"`;

/** As a person sees it: "Page [page]". @param {Record<keyof FIELDS, string>} names  what stands between the brackets */
export const shownOf = (items, names) => items.map(({ char, field }) => char ?? `[${names[field]}]`).join('');

/** The items for what a person has written. What was there before keeps its looks, and what is new looks like the letters beside it. */
export function retype(items, text, names) {
  const fields = Object.entries(names).map(([field, name]) => [field, `[${name}]`]), typed = [];
  for (let at = 0; at < text.length;) {
    const field = fields.find(([, name]) => text.startsWith(name, at));
    typed.push(field ? { field: field[0] } : { char: text[at] });
    at += field ? field[1].length : 1;
  }
  const isSame = (a, b) => a.char === b.char && a.field === b.field, most = Math.min(items.length, typed.length);
  let before = 0, after = 0;
  while (before < most && isSame(items[before], typed[before])) before++;
  while (after < most - before && isSame(items.at(-1 - after), typed.at(-1 - after))) after++;
  const look = items[before - 1]?.look ?? items[before]?.look ?? {};
  return [...items.slice(0, before), ...typed.slice(before, typed.length - after).map((item) => ({ ...item, look })), ...items.slice(items.length - after)];
}

/** Gives all of it another look. @param {object} change  undefined or false: as usual */
export function dress(items, change) {
  const looks = new Map(); // the same object for the same look, as codesOf() expects it
  return items.map((item) => {
    if (!looks.has(item.look)) looks.set(item.look, tidy({ ...item.look, ...change }));
    return { ...item, look: looks.get(item.look) };
  });
}

/** What all letters have in common. */
export function lookOf([first, ...rest]) {
  if (!first) return {};
  return Object.fromEntries(Object.entries(first.look).filter(([key, value]) => rest.every(({ look }) => look[key] === value)));
}
