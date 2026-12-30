// Puts the rows of a table, or the lines of a text, in order.

const MONTHS = [
  ['january', 'jan', '\u091c\u0928\u0935\u0930\u0940', '\u091c\u0928'], ['february', 'feb', '\u092b\u0930\u0935\u0930\u0940', '\u092b\u093c\u0930\u0935\u0930\u0940', '\u092b\u0930'], ['march', 'mar', '\u092e\u093e\u0930\u094d\u091a'], ['april', 'apr', '\u0905\u092a\u094d\u0930\u0948\u0932'], ['may', '\u092e\u0908'], ['june', 'jun', '\u091c\u0942\u0928'],
  ['july', 'jul', '\u091c\u0941\u0932\u093e\u0908'], ['august', 'aug', '\u0905\u0917\u0938\u094d\u0924'], ['september', 'sep', 'sept', '\u0938\u093f\u0924\u0902\u092c\u0930', '\u0938\u093f\u0924\u092e\u094d\u092c\u0930'], ['october', 'oct', '\u0905\u0915\u094d\u091f\u0942\u092c\u0930', '\u0905\u0915\u094d\u0924\u0942\u092c\u0930'], ['november', 'nov', '\u0928\u0935\u0902\u092c\u0930', '\u0928\u0935\u092e\u094d\u092c\u0930'],
  ['december', 'dec', '\u0926\u093f\u0938\u0902\u092c\u0930', '\u0926\u093f\u0938\u092e\u094d\u092c\u0930'],
].map((names) => names.map((name) => name.normalize('NFC')));

const dictionary = new Intl.Collator(['hi', 'en'], { sensitivity: 'variant' });
/** The digits of Hindi as the others. */
const plain = (text) => text.normalize('NFC').replace(/[\u0966-\u096f]/g, (digit) => String(digit.charCodeAt(0) - 0x966)).trim();

function toNumber(text) {
  // A sign or brackets, the money, the number, and then what was counted: "₹ 1,200", "(500)", "90/-", "12 किलो"
  const found = plain(text).match(/^(\()?\s*([-+−]?)\s*(?:₹|\$|€|£|rs\.?|inr|\u0930\u0941\.?|\u0930\u0941\u092a\u092f\u0947)?\s*([-+−]?)\s*(\d[\d,]*(?:\.\d+)?|\.\d+)\s*(?:\/-|%|[\p{L}\p{M}.]+(?:\s[\p{L}\p{M}.]+)?)?\s*(\))?$/iu);
  if (!found) return null;
  const [, open, before, after, digits, close] = found;
  const isLess = (open && close) || /[-−]/.test(before + after);
  return Number(digits.replaceAll(',', '')) * (isLess ? -1 : 1);
}

function toDate(text) {
  const words = plain(text).toLowerCase();
  let day, month, year;
  const inFigures = words.match(/^(\d{1,4})([/.-])(\d{1,2})\2(\d{1,4})$/);
  if (inFigures) {
    [, day, , month, year] = inFigures;
    if (day.length === 4) [day, year] = [year, day];
  } else {
    const parts = words.match(/[\p{L}\p{M}]+|\d+/gu) ?? [], numbers = parts.filter((part) => /^\d+$/.test(part));
    month = MONTHS.findIndex((names) => parts.some((part) => names.includes(part))) + 1;
    if (!month || numbers.length !== 2) return null;
    [day, year] = numbers;
  }
  [day, month, year] = [Number(day), Number(month), Number(year) + (year.length <= 2 ? 2000 : 0)];
  const date = new Date(Date.UTC(year, month - 1, day));
  return date.getUTCMonth() === month - 1 && date.getUTCDate() === day ? date.getTime() : null;
}

/** What a text is worth as a 'text', a 'number' or a 'date'. null: it is none, or empty. */
export function valueOf(text, kind) {
  if (!text?.trim()) return null;
  return kind === 'number' ? toNumber(text) : kind === 'date' ? toDate(text) : text.trim();
}

/** What all of these texts are; empty ones do not count. @returns {'text'|'number'|'date'} */
export function kindOf(texts) {
  const filled = texts.filter((text) => text?.trim());
  return (filled.length && ['date', 'number'].find((kind) => filled.every((text) => valueOf(text, kind) !== null))) || 'text';
}

const compare = (a, b) => (typeof a === 'string' ? dictionary.compare(a, b) : a - b);

/**
 * @param {string[][]} rows
 * @param {{column: number, kind: 'text'|'number'|'date', isDown?: boolean}[]} keys  the second one counts where the first is the same
 * @returns {number[]} the places that the rows had, in the new order. What a key cannot read comes last
 */
export function newOrder(rows, keys) {
  const values = rows.map((row) => keys.map(({ column, kind }) => valueOf(row[column], kind)));
  const isBefore = (a, b) => {
    for (const [i, { isDown }] of keys.entries()) {
      const [one, other] = [values[a][i], values[b][i]];
      if (one === null || other === null) {
        if (one !== other) return one === null ? 1 : -1;
        continue;
      }
      const result = compare(one, other);
      if (result) return isDown ? -result : result;
    }
    return a - b;
  };
  return rows.map((_, i) => i).sort(isBefore);
}
