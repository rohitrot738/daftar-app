// What a function takes, as function-texts.js has it: 'sumCells (cells condition)+'. And the functions in a formula.

/** @returns {{before: object[], again: object[], after: object[]}} each {word, isNeeded}. again: what comes as often as one likes */
function partsOf(takes) {
  const wordsOf = (text) => (text.match(/\w+\??/g) ?? []).map((word) => ({ word: word.replace('?', ''), isNeeded: !word.endsWith('?') }));
  const { before, group, one, after } = takes.match(/^(?<before>[^(+]*?)(?:\((?<group>[^)]*)\)\+|(?<one>\w+)\+)(?<after>.*)$/)?.groups ?? { before: takes, after: '' };
  return { before: wordsOf(before), again: wordsOf(group ?? one ?? ''), after: wordsOf(after) };
}

const single = ({ word, isNeeded }) => ({ id: word, word, number: 0, isNeeded });
const timed = (number) => ({ word, isNeeded }) => ({ id: `${word}-${number}`, word, number, isNeeded: isNeeded && number === 1 });

/** How often what may come again is filled. */
const timesOf = (values) => Math.max(0, ...Object.keys(values).filter((id) => values[id]).map((id) => Number(id.split('-')[1] ?? 0)));

/**
 * The lines to fill in, with room for one more of those that may come again.
 * @param {Record<string, string>} values  what is filled in, by the id of the line
 * @returns {{id: string, word: string, number: number, isNeeded: boolean}[]} number: 0 when it comes only once
 */
export function fieldsOf(takes, values = {}) {
  const { before, again, after } = partsOf(takes);
  const times = Math.max(timesOf(values) + 1, again.length === 1 ? 2 : 1); // at once two numbers to add, but only one pair
  return [...before.map(single), ...(again.length ? Array.from({ length: times }, (_, i) => again.map(timed(i + 1))).flat() : []), ...after.map(single)];
}

/** What stands between the brackets of the function. */
export function textsOf(takes, values) {
  const { before, again, after } = partsOf(takes), textOf = ({ id }) => values[id] ?? '';
  const rounds = Array.from({ length: again.length ? timesOf(values) : 0 }, (_, i) => again.map(timed(i + 1)).map(textOf)).filter((round) => round.some(Boolean));
  const texts = [...before.map(single).map(textOf), ...rounds.flat(), ...after.map(single).map(textOf)];
  while (texts.length && !texts.at(-1)) texts.pop();
  return texts;
}

/** The other way round. */
export function valuesOf(takes, texts) {
  const { before, again, after } = partsOf(takes), inTheMiddle = texts.length - before.length;
  const rounds = again.length ? Math.max(0, after.length && inTheMiddle % again.length === after.length % again.length ? (inTheMiddle - after.length) / again.length : Math.ceil(inTheMiddle / again.length)) : 0;
  const fields = [...before.map(single), ...Array.from({ length: rounds }, (_, i) => again.map(timed(i + 1))).flat(), ...after.map(single)];
  return Object.fromEntries(fields.map(({ id }, i) => [id, texts[i]]).filter(([, text]) => text));
}

const NAME = /[\p{L}_][\p{L}\p{M}\p{N}_.]*$/u, CLOSES = { '(': ')', '{': '}', '[': ']' };

/** The functions of a formula in their order: {name, start, end, texts}. texts: what each has between its brackets */
export function callsIn(formula) {
  if (!formula.startsWith('=')) return [];
  const calls = [], open = [];
  for (let at = 1; at < formula.length; at++) {
    const sign = formula[at], inner = open.at(-1);
    if (sign === '"' || (sign === "'" && inner?.sign !== '[')) { // a text, or the name of a sheet. A doubled sign in it opens it again at once
      const end = formula.indexOf(sign, at + 1);
      if (end < 0) break;
      at = end;
    } else if (sign in CLOSES) {
      const name = sign === '(' ? formula.slice(0, at).match(NAME)?.[0] : undefined;
      open.push({ sign, name, start: at - (name?.length ?? 0), cuts: [at] });
    } else if (sign === CLOSES[inner?.sign]) {
      open.pop();
      if (!inner.name) continue;
      const cuts = [...inner.cuts, at], texts = cuts.slice(1).map((cut, i) => formula.slice(cuts[i] + 1, cut).trim());
      calls.push({ name: inner.name.toUpperCase(), start: inner.start, end: at + 1, texts: texts.length === 1 && !texts[0] ? [] : texts });
    } else if (sign === ',' && inner?.sign === '(') inner.cuts.push(at);
  }
  return calls.sort((one, other) => one.start - other.start);
}

/** The functions that have all words of the text in their name or in what is said about them. Those with such a name come first. */
export function findFunctions(functions, text) {
  const wanted = text.trim().toLowerCase().split(/\s+/).filter(Boolean);
  if (!wanted.length) return [];
  const placeOf = ({ name, hi, en }) => {
    const low = name.toLowerCase(), about = `${low} ${hi} ${en}`.toLowerCase();
    if (!wanted.every((word) => about.includes(word))) return -1;
    return low === wanted[0] ? 0 : low.startsWith(wanted[0]) ? 1 : low.includes(wanted[0]) ? 2 : 3;
  };
  return Object.values(functions).map((one) => ({ one, place: placeOf(one) })).filter(({ place }) => place >= 0).sort((a, b) => a.place - b.place).map(({ one }) => one);
}

const DAY = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/, NUMBER = /^[-+]?(\d+(\.\d*)?|\.\d+)%?$/, GROUPS = /^[-+]?\d{1,3}(,\d{2,3})*,\d{3}(\.\d+)?%?$/;
const quoted = (text) => `"${text.replaceAll('"', '""')}"`;
const digits = (text) => text.replace(/[\u0966-\u096f]/g, (digit) => String(digit.charCodeAt(0) - 0x0966));

/** A number as people write it, as a formula takes it: 1,50,000 and 2,5 and those with the digits of Hindi. null: it is none */
function numberIn(text) {
  const plain = GROUPS.test(text) ? text.replaceAll(',', '') : text.replace(/^([-+]?\d+),(\d{1,2})(%?)$/, '$1.$2$3');
  return NUMBER.test(plain) ? plain : null;
}

/**
 * What a person writes for a function, as a formula takes it. Words get their quotation marks, a day becomes a date, and conditions like >5 are texts.
 * @param {string} word  what it is for, of function-texts.js
 * @param {(text: string) => boolean} isExpression  is it something that the sheet knows?
 */
export function argumentOf(typed, word, isExpression) {
  if (!typed.trim()) return typed && quoted(typed); // a space between two words
  const text = typed.trim().replace(/^=\s*/, ''), plain = digits(text), number = numberIn(plain);
  if (number !== null) return number;
  const [, day, month, year] = plain.match(DAY) ?? [];
  if (day && day >= 1 && day <= 31 && month >= 1 && month <= 12) return `DATE(${year},${Number(month)},${Number(day)})`;
  const [, sign, rest] = (word === 'condition' && plain.match(/^(>=|<=|<>|>|<)\s*(.*)$/)) || [];
  if (sign) return /^\$?[a-z]{1,3}\$?\d+$/i.test(rest) ? `"${sign}"&${rest}` : quoted(sign + (numberIn(rest) ?? rest));
  if (isExpression(plain) || /^[a-z][a-z\d.]*\(/i.test(plain)) return plain;
  const pieces = callsIn(`=F(${plain})`)[0]?.texts ?? [];
  return pieces.length > 1 && pieces.every((piece) => piece && isExpression(piece)) ? plain : quoted(text);
}
