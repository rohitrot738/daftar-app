// The rules that Excel has for the names of sheets. A file that breaks them is damaged for Excel.
const SIGNS = /[:\\/?*[\]]|^'|'$/;

const isTaken = (name, others) => [...others, 'History'].some((other) => other.toLowerCase() === name.toLowerCase());

/** @returns {'empty'|'long'|'signs'|'taken'|null} null: a good name */
export function whatIsWrong(name, others) {
  if (!name.trim()) return 'empty';
  if (name.length > 31) return 'long';
  if (SIGNS.test(name)) return 'signs';
  return isTaken(name, others) ? 'taken' : null;
}

export function newName(others) {
  let number = others.length + 1;
  while (isTaken(`Sheet${number}`, others)) number++;
  return `Sheet${number}`;
}

/** As Excel names a copy: 'खर्च (2)'. */
export function copyName(name, others) {
  const base = name.replace(/ \(\d+\)$/, ''), letters = Array.from(new Intl.Segmenter('hi').segment(base), ({ segment }) => segment); // a letter stays together with its vowel sign
  for (let number = 2; ; number++) {
    const end = ` (${number})`;
    while (letters.join('').length + end.length > 31) letters.pop();
    const made = letters.join('') + end;
    if (!isTaken(made, others)) return made;
  }
}
