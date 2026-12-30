// The list of people that a letter goes to, and the letter as one of them gets it. Nothing of this is in the file.
import { fieldNames, keyOf, listOf, placeAt, resultOf, startsOf } from '../converter/letter-fields.js';

/** How a column and a value can be compared, as Word writes it. */
const SIGNS = {
  equal: ['=', (value) => value], not: ['<>', (value) => value],
  more: ['>', (value) => value], moreEqual: ['>=', (value) => value], less: ['<', (value) => value], lessEqual: ['<=', (value) => value],
  has: ['=', (value) => `*${value}*`], hasNot: ['<>', (value) => `*${value}*`],
  empty: ['=', () => ''], full: ['<>', () => ''],
};
export const COMPARISONS = Object.keys(SIGNS);
export const needsValue = (sign) => sign !== 'empty' && sign !== 'full';

const quote = (text) => `"${text.replace(/["\\]/g, '\\$&')}"`;

/** The code of the field for a column. before: a text that stands there only when the column has something */
export const columnCode = (name, before) => [` MERGEFIELD ${/^\w+$/.test(name) ? name : quote(name)} ${before ? `\\b ${quote(before)} ` : ''}`];

/** @param {'IF'|'SKIPIF'|'NEXTIF'} kind  @param {...(string|Array)[]} texts  for IF the two to choose from, each with fields in it */
export function ruleCode(kind, { column, sign, value }, ...texts) {
  const [mark, wordsOf] = SIGNS[sign], inside = (text) => text.replace(/["\\]/g, '\\$&');
  const pieces = [` ${kind} `, columnCode(column), ` ${mark} ${quote(wordsOf(value))} `];
  for (const text of texts) pieces.push('"', ...[text].flat(1).map((piece) => (typeof piece === 'string' ? inside(piece) : piece.code)), '" ');
  return pieces.reduce((code, piece) => { // texts beside each other are one
    if (typeof piece === 'string' && typeof code.at(-1) === 'string') code.push(code.pop() + piece);
    else code.push(piece);
    return code;
  }, []);
}

/**
 * @param {object} engine
 * @param {() => void} changed  what is shown on the screen has changed
 */
export function createMail(engine, changed) {
  let file = null; // {id, name, sheets}
  let lists = [], sheet = 0; // what listOf() makes of each sheet
  let order = []; // the lines of the list, in the order of the letters
  let chosen = new Set(); // lines
  const matches = new Map(); // the name of a field that is no column → the column that fills it
  let letters = [], at = 0; // the lines with which the letters begin while one of them is shown, and which one that is

  const list = () => lists[sheet] ?? { names: [], people: [] };
  const fields = () => engine.mailFields();
  const isShown = () => engine.isMailShown();

  function use(number) {
    sheet = number;
    order = list().people.map((_, line) => line);
    chosen = new Set(order);
    matches.clear();
  }

  /** @returns {boolean} false: there is nobody in the file, and the list from before stays */
  function take(taken) {
    const made = taken.sheets.map(({ rows }) => listOf(rows, engine.formatNumber)), first = made.findIndex(({ people }) => people.length);
    if (first < 0) return false;
    file = taken;
    lists = made;
    use(first);
    return true;
  }

  const personOf = (line) => ({ ...list().people[line], ...Object.fromEntries([...matches].map(([field, column]) => [field, list().people[line][column]])) });
  /** Those who are chosen. record: at which place of the list they are */
  const receivers = () => order.map((line, i) => ({ line, record: i + 1 })).filter(({ line }) => chosen.has(line)).map((one) => ({ ...one, person: personOf(one.line) }));
  const resultsFor = (codes, place) => codes.map((story) => story.map((code) => resultOf(code, place)));

  /** Shows the letter that begins with this line of the list, or the first one. @returns {Promise<boolean>} false: there is none */
  async function show(line) {
    const codes = fields(), people = receivers();
    const starts = codes.some(({ length }) => length) ? startsOf(people, (place) => resultsFor(codes, place)) : [];
    if (!starts.length) {
      await end();
      return false;
    }
    letters = starts.map((start) => ({ ...start, line: people[start.at].line }));
    at = Math.max(0, letters.findIndex((one) => one.line === line));
    await engine.showMail(resultsFor(codes, placeAt(people, letters[at])));
    changed();
    return true;
  }

  async function end() {
    if (!isShown()) return;
    await engine.showMail(null);
    changed();
  }

  /** The list has become another one. The letter on the screen follows. */
  const followList = () => isShown() && show(letters[at].line);

  return {
    take,
    /** @returns {string|undefined} the name of the file */
    fileName: () => file?.name,
    /** The names of the sheets. */
    sheets: () => file?.sheets.map(({ name }) => name) ?? [],
    sheet: () => sheet,
    chooseSheet(number) {
      use(number);
      followList();
    },

    // ---- people ----
    /** The names of the columns. */
    columns: () => list().names,
    /** What stands in a column of a line. */
    text: (line, column) => list().people[line][keyOf(list().names[column])].text,
    /** All lines of the list, in their order. */
    lines: () => order,
    isChosen: (line) => chosen.has(line),
    count: () => chosen.size,
    choose(lines) {
      chosen = new Set(lines);
      followList();
    },
    arrange(lines) {
      order = lines;
      followList();
    },
    receivers,
    /** Whether a condition is true for a line. */
    fits: (line, condition) => resultOf(ruleCode('IF', condition, '1', '0'), placeAt([{ person: list().people[line], record: 1 }], { at: 0, sequence: 1 })) === '1',

    // ---- the fields in the letter ----
    /** The names of the columns that the letter asks for, each once. */
    names: () => [...new Map(fields().flat().flatMap(fieldNames).map((name) => [keyOf(name), name])).values()],
    /** The number of the column that fills a field, -1 for none. */
    columnFor: (name) => list().names.findIndex((column) => keyOf(column) === (matches.get(keyOf(name)) ?? keyOf(name))),
    match(name, column) {
      matches.set(keyOf(name), keyOf(list().names[column]));
      followList();
    },
    /** What the first of the chosen people gets for some texts and codes, or null without a list. */
    example(pieces) {
      const [first] = receivers();
      return first ? pieces.map((piece) => (typeof piece === 'string' ? piece : resultOf(piece.code, placeAt([first], { at: 0, sequence: 1 })) ?? piece.shown)).join('') : null;
    },

    // ---- the letter of one person ----
    isShown, show, end,
    /** @returns {{number: number, count: number, line: number}} which letter is shown, from 1 on, how many there are, and with whom it begins */
    place: () => ({ number: at + 1, count: letters.length, line: letters[at]?.line }),
    /** The lines with which the letters begin. */
    starts: () => letters.map(({ line }) => line),
    go: (by) => show(letters[at + by].line),
    /** Those who are in the letter on the screen: one, or more with fields that go on to the next. */
    shownReceivers: () => receivers().slice(letters[at].at, letters[at + 1]?.at),
  };
}
