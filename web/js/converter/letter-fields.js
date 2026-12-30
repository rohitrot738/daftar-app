// The fields of a letter that goes to many people, as Word knows them, and the list of these people.
// A field's code comes in pieces: texts, and in between the codes of the fields that stand in it, each in pieces again:
// ['IF ', ['MERGEFIELD Sex'], ' = "M" "Mr" "Mrs"'].

/**
 * What a column is found by: Word writes "First Name" as First_Name, and takes capital letters for small ones.
 * @param {string} name
 */
export const keyOf = (name) => name.normalize('NFC').trim().toLowerCase().replace(/[^\p{L}\p{M}\p{N}]/gu, '_');

/** @typedef {Record<string, {text: string, number?: number}>} Person  what stands in the columns. number: as a sheet keeps it, also a date */

/**
 * @param {(string|{value: number, code: string|number})[][]} rows  what sheetsOf() gives
 * @param {(cell: {value: number, code: string|number}) => string} show  a number as the sheet shows it
 * @returns {{names: string[], people: Person[]}}  the first line that is not empty has the names
 */
export function listOf(rows, show) {
  const lines = rows.map((row) => row.map((cell) => (typeof cell === 'string' ? { text: cell } : { text: show(cell), number: cell.value }))).filter((row) => row.some(({ text }) => text.trim()));
  if (!lines.length) return { names: [], people: [] };
  const [head, ...people] = lines, names = [], keys = [];
  const count = Math.max(...lines.map((line) => line.findLastIndex(({ text }) => text.trim()) + 1));
  for (let i = 0; i < count; i++) {
    const wanted = head[i]?.text.replace(/\s+/g, ' ').trim() || columnName(i);
    let name = wanted;
    for (let number = 2; keys.includes(keyOf(name)); number++) name = `${wanted} ${number}`;
    names.push(name);
    keys.push(keyOf(name));
  }
  return { names, people: people.map((line) => Object.fromEntries(keys.map((key, i) => [key, line[i] ?? { text: '' }]))) };
}

const columnName = (index) => (index >= 26 ? columnName(Math.floor(index / 26) - 1) : '') + String.fromCharCode(65 + (index % 26));

/** A code as somebody would write it. */
export const codeText = (code) => code.map((piece) => (typeof piece === 'string' ? piece : `{${codeText(piece)}}`)).join('');

/** The names of the columns that a field asks for, also with the fields in it. */
export const fieldNames = (code) => {
  const [kind, name] = wordsOf(code, () => '');
  return [...(kind?.text.toUpperCase() === 'MERGEFIELD' && name ? [name.text] : []), ...code.filter(Array.isArray).flatMap(fieldNames)];
};

/**
 * @param {{person: Person, record: number, sequence: number, next: () => void, skip: () => void}} place
 *   record: which one of the list, sequence: which one that gets a letter, both from 1 on. next: goes on to the next person,
 *   skip: this one gets no letter
 * @returns {string|null} null: it is no such field, or has no such column, and stays as it is
 */
export function resultOf(code, place) {
  let isOurs = true;
  const words = wordsOf(code, (inner) => {
    const result = resultOf(inner, place);
    if (result === null) isOurs = false;
    return result ?? '';
  });
  if (!isOurs) return null;
  const [kind, ...rest] = words;
  switch (kind?.text.toUpperCase()) {
    case 'MERGEFIELD': return columnOf(rest, place.person);
    case 'MERGEREC': return String(place.record);
    case 'MERGESEQ': return String(place.sequence);
    case 'NEXT':
      place.next();
      return '';
    case 'NEXTIF': case 'SKIPIF': {
      const isSo = isTrue(rest);
      if (isSo) place[kind.text.toUpperCase() === 'NEXTIF' ? 'next' : 'skip']();
      return isSo === null ? null : '';
    }
    case 'IF': {
      if (!code.some(Array.isArray)) return null; // it doesn't ask for anything in the list
      const isSo = isTrue(rest);
      return isSo === null ? null : rest[isSo ? 3 : 4]?.text ?? '';
    }
    default: return null;
  }
}

/** @typedef {{person: Person, record: number}} Receiver  record: which one of the list, from 1 on */

/**
 * Where a letter begins, for resultOf(). Behind the last person everything is empty: for the rest of a page of labels.
 * @param {Receiver[]} people
 * @param {{at: number, sequence: number}} start
 */
export function placeAt(people, { at, sequence }) {
  const blank = Object.fromEntries(Object.keys(people[0]?.person ?? {}).map((key) => [key, { text: '' }]));
  return {
    at, sequence, isSkipped: false,
    get person() { return people[this.at]?.person ?? blank; },
    get record() { return people[this.at]?.record ?? people.length; },
    next() { this.at++; },
    skip() { this.isSkipped = true; },
  };
}

/**
 * With whom each letter begins. The fields themselves may go on to the next person, or leave one out.
 * @param {(place: object) => void} write  asks for the results of all fields of a letter, one after the other
 */
export function startsOf(people, write) {
  const starts = [];
  for (let at = 0; at < people.length;) {
    const start = { at, sequence: starts.length + 1 }, place = placeAt(people, start);
    write(place);
    if (!place.isSkipped) starts.push(start);
    at = place.at + 1;
  }
  return starts;
}

/** What stands between the blanks and in the quotes. isSwitch: like \* or \b */
function wordsOf(code, become) {
  const words = [];
  let word = null, isQuoted = false;
  const add = (text) => { (word ??= { text: '' }).text += text; };
  const end = () => {
    if (word) words.push(word);
    word = null;
  };
  for (const piece of code) {
    if (Array.isArray(piece)) {
      add(become(piece));
      continue;
    }
    for (let i = 0; i < piece.length; i++) {
      const letter = piece[i];
      if (letter === '\\' && (piece[i + 1] === '"' || piece[i + 1] === '\\')) {
        add(piece[++i]);
      } else if (/["“”]/.test(letter)) {
        if (!isQuoted) end();
        add('');
        if (isQuoted) end();
        isQuoted = !isQuoted;
      } else if (isQuoted) {
        add(letter);
      } else if (/\s/.test(letter)) {
        end();
      } else if (letter === '\\' && !word) {
        words.push({ text: piece[++i] ?? '', isSwitch: true });
      } else {
        add(letter);
      }
    }
  }
  end();
  return words;
}

function columnOf([name, ...rest], person) {
  const found = name && person[keyOf(name.text)];
  if (!found) return null;
  const after = (letter) => rest.filter((_, i) => rest[i - 1]?.isSwitch && rest[i - 1].text === letter).map(({ text }) => text);
  let { text } = found;
  if (!text) return '';
  const [picture] = after('#'), [date] = after('@');
  if (picture !== undefined) text = numberAs(picture, found.number ?? numberIn(text)) ?? text;
  if (date !== undefined && found.number !== undefined) text = dateAs(date, found.number);
  for (const way of after('*')) text = LETTERS[way.toLowerCase()]?.(text) ?? text;
  return `${after('b')[0] ?? ''}${text}${after('f')[0] ?? ''}`;
}

const LETTERS = {
  upper: (text) => text.toUpperCase(),
  lower: (text) => text.toLowerCase(),
  firstcap: (text) => text.charAt(0).toUpperCase() + text.slice(1),
  caps: (text) => text.replace(/(^|\s)(\S)/g, (_, before, letter) => before + letter.toUpperCase()),
};

/** The number that a text shows, or null. */
function numberIn(text) {
  const bare = text.trim().replace(/^(-?)\s*(?:₹|\$|€|£|Rs\.?)\s*/i, '$1').replace(/,(?=\d)/g, '');
  return /^-?\d*\.?\d+%?$/.test(bare) ? parseFloat(bare) / (bare.endsWith('%') ? 100 : 1) : null;
}

/** @returns {string|null} a number like the picture "₹ #,##0.00" */
function numberAs(picture, number) {
  const [, before, digits, after] = picture.match(/^([^#0]*)([#0,.]*)(.*)$/s);
  if (number === null || !digits) return null;
  const places = digits.split('.')[1]?.length ?? 0;
  return before + new Intl.NumberFormat('en-IN', { useGrouping: digits.includes(','), minimumFractionDigits: places, maximumFractionDigits: places }).format(number) + after;
}

/** A day of a sheet like the picture "d MMMM yyyy". */
function dateAs(picture, day) {
  const date = new Date(Math.round((day - 25569) * 86_400_000)); // the days of a sheet are counted from 1900 on
  const part = (options) => new Intl.DateTimeFormat('en-GB', { timeZone: 'UTC', ...options }).formatToParts(date).find(({ type }) => type in options).value;
  const two = (number) => String(number).padStart(2, '0'), hours = date.getUTCHours(), minutes = date.getUTCMinutes(), seconds = date.getUTCSeconds();
  const isHalf = /am\/pm/i.test(picture), hour = isHalf ? hours % 12 || 12 : hours;
  const PARTS = {
    d: date.getUTCDate(), dd: two(date.getUTCDate()), ddd: part({ weekday: 'short' }), dddd: part({ weekday: 'long' }),
    M: date.getUTCMonth() + 1, MM: two(date.getUTCMonth() + 1), MMM: part({ month: 'short' }), MMMM: part({ month: 'long' }),
    yy: two(date.getUTCFullYear() % 100), yyyy: date.getUTCFullYear(), h: hour, hh: two(hour), H: hours, HH: two(hours), m: minutes, mm: two(minutes), s: seconds, ss: two(seconds),
  };
  return picture.replace(/'([^']*)'|am\/pm|d{1,4}|M{1,4}|yyyy|yy|h{1,2}|H{1,2}|m{1,2}|s{1,2}/gi, (found, quoted) => {
    if (quoted !== undefined) return quoted;
    if (/^am/i.test(found)) return hours < 12 ? 'AM' : 'PM';
    return PARTS[found] ?? PARTS[found.toLowerCase()] ?? found;
  });
}

/** Whether a comparison is so: [one, sign, other, …]. null: it is none */
function isTrue([one, { text: sign } = {}, other]) {
  if (!one || !other) return null;
  const [a, b] = [one, other].map(({ text }) => numberIn(text)), isNumber = a !== null && b !== null;
  const isLess = isNumber ? a < b : one.text < other.text;
  const pattern = new RegExp(`^${other.text.replace(/[.+^${}()|[\]\\]/g, '\\$&').replaceAll('*', '.*').replaceAll('?', '.')}$`, 's');
  const isSame = isNumber ? a === b : pattern.test(one.text);
  switch (sign) {
    case '=': return isSame;
    case '<>': return !isSame;
    case '<': return isLess;
    case '>': return !isLess && !isSame;
    case '<=': return isLess || isSame;
    case '>=': return !isLess;
    default: return null;
  }
}
