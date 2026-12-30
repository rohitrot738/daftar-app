// Divides the texts of one column into several.
import { valueOf } from './sorting.js';

/** What can stand between two columns, those first that are hardly ever a part of a text. */
export const SIGNS = { tab: '\t', semicolon: ';', comma: ',', space: ' ' };

/** @returns {string[]} the ids of the signs that divide most of these texts, or what is most usual */
export function guessSigns(texts) {
  const filled = texts.filter((text) => text.trim());
  const found = Object.keys(SIGNS).find((id) => filled.filter((text) => splitAt(text, [SIGNS[id]]).length > 1).length * 2 > filled.length);
  return [found ?? 'comma'];
}

/**
 * @param {string[]} signs  each of them divides the text
 * @param {{isJoined?: boolean}} options  isJoined: many of them beside each other are one
 */
export function splitAt(text, signs, { isJoined = false } = {}) {
  const pieces = [];
  const signAt = (at) => signs.find((sign) => sign && text.startsWith(sign, at));
  for (let at = 0; ;) {
    const quoted = text.slice(at).match(/^\s*"((?:[^"]|"")*)"\s*/), behind = quoted ? at + quoted[0].length : 0;
    // Blanks after the quote may be what divides, so only the quote itself counts for that.
    const isQuoted = quoted && (behind === text.length || signAt(behind) || signAt(behind - 1));
    let end = isQuoted ? (signAt(behind) || behind === text.length ? behind : behind - 1) : at;
    while (end < text.length && !signAt(end)) end += 1;
    pieces.push(isQuoted ? quoted[1].replaceAll('""', '"') : text.slice(at, end).trim());
    if (end >= text.length) break;
    at = end + signAt(end).length;
  }
  return isJoined && pieces.length > 1 ? pieces.filter((piece, i) => piece || i === 0) : pieces;
}

/** The numbers in a text like '2, 4', in order. */
export const placesIn = (text) => [...new Set((text.match(/\d+/g) ?? []).map(Number))].filter((place) => place > 0).sort((a, b) => a - b);

const letters = new Intl.Segmenter('hi');
/** @param {number[]} places  after so many letters begins another piece */
export function splitByWidth(text, places) {
  const all = Array.from(letters.segment(text), ({ segment }) => segment);
  return [0, ...places].map((from, i) => all.slice(from, places[i]).join('').trim());
}

/**
 * What a piece becomes.
 * @param {'auto'|'text'|'dayFirst'|'monthFirst'} kind
 * @returns {string|{text: string, code: string}|{day: string}}  as putRows() of the engine takes it
 */
export function cellFrom(piece, kind) {
  if (!piece || kind === 'auto') return piece;
  if (kind === 'text') return { text: piece, code: '@' };
  const isYearFirst = /^\d{3,}/.test(piece), date = valueOf(kind === 'monthFirst' && !isYearFirst ? piece.replace(/^(\d+)([^\d]+)(\d+)/, '$3$2$1') : piece, 'date');
  return date === null ? piece : { day: new Date(date).toISOString().slice(0, 10) };
}
