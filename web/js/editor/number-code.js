// The codes in which a workbook says how a number is shown, like #,##0.00;[Red]-#,##0.00.

// What a code is made of: "words", \one sign, [colours, conditions, money], _ and * with the sign after them, words that mean something, others.
const PIECE = /"[^"]*"|\\.|\[[^\]]*\]|[_*].|AM\/PM|A\/P|E[+-]|General|[\p{L}\p{M}]+|[^\p{L}\p{M}]/giu;
const OF_A_DATE = /^[dmyhs]+$/i, MEANS_SOMETHING = /^(?:"|\\|\[|[_*].|AM\/PM$|A\/P$|E[+-]$|General$)/is;
const PLAIN = /^[\s\d#?.,;:%/$+\-()!^&'~{}<>=@]$/; // signs that need no quotes
const MOST_SECTIONS = 4; // above zero; below; zero; text

/**
 * A code as Excel accepts it. Letters that mean nothing in it get quotes: 0 किलो → 0" किलो".
 * @returns {string|null} null: it is not whole. Excel would call a file with it damaged
 */
export function toCode(typed) {
  const sections = [[]];
  for (const piece of typed.trim().match(PIECE) ?? []) {
    if (piece === ';') sections.push([]);
    else sections.at(-1).push(piece);
  }
  if (sections.length > MOST_SECTIONS || !typed.trim()) return null;
  const made = [];
  for (const pieces of sections) {
    // Beside digits a letter like m is no month but a word. Only seconds have digits of their own: ss.0
    const isNumber = /[0#?]/.test(pieces.filter((piece) => piece.length === 1).join('')) && !/s\.0/i.test(pieces.join(''));
    let section = '', words = '';
    const finish = () => {
      if (words) section += `"${words}"`;
      words = '';
    };
    for (const [i, piece] of pieces.entries()) {
      if (piece === '"' || piece === '[' || piece === ']' || piece === '\\' || piece === '_' || piece === '*') return null;
      const isWord = !PLAIN.test(piece) && !MEANS_SOMETHING.test(piece) && (isNumber || !OF_A_DATE.test(piece));
      if (isWord) {
        if (!words && section.endsWith(' ')) { // the blank before a word belongs to it
          section = section.slice(0, -1);
          words = ' ';
        }
        words += piece;
      } else if (words && piece === ' ' && i < pieces.length - 1 && /^[\p{L}\p{M}]/u.test(pieces[i + 1])) words += piece;
      else {
        finish();
        section += /^general$/i.test(piece) ? 'General' : piece;
      }
    }
    finish();
    made.push(section);
  }
  return made.join(';');
}

const NUMBER = /^[^"\\[]*(?:(?:"[^"]*"|\\.|\[[^\]]*\])[^"\\[]*)*$/;
/** Is it a code for plain numbers, money or percent? */
const isPlainNumber = (code) => NUMBER.test(code) && /0/.test(bare(code)) && !/[?/E@dmyhs]|General/i.test(bare(code));
const bare = (code) => code.replace(/"[^"]*"|\\.|\[[^\]]*\]|[_*]./g, '');
const USUAL = '#,##0.00';

/** The same code with the thousands apart, or not. */
export function withThousands(code, isApart) {
  if (!isPlainNumber(code)) return isApart ? USUAL : '0.00';
  const plain = code.replaceAll('#,##0', '0');
  return isApart ? plain.replace(/("[^"]*"|\\.|\[[^\]]*\])|(?<![0.])0(?!0*E)/g, (all, kept) => kept ?? '#,##0') : plain;
}

/** The ways to show a number below zero, each as {id, code}. The rest of the look stays. */
export function belowZero(code) {
  const number = isPlainNumber(code) ? code.split(';')[0].replace(/_./g, '').trim() : USUAL;
  return [
    { id: 'minus', code: number },
    { id: 'red', code: `${number};[Red]-${number}` },
    { id: 'brackets', code: `${number}_);(${number})` },
    { id: 'redBrackets', code: `${number}_);[Red](${number})` },
  ];
}
