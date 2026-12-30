// What can be done with the file at this moment. The state of a document has a `lock` when that is not everything:
//   'viewing'   the file is shown as it will be, or as it was before the recorded changes
//   'reading'   the person only wants to read it
//   'letter'    it is a letter to many people, shown as one of them gets it
//   'readOnly', 'comments', 'tracking', 'forms'   the file is protected: nothing may be changed, or only comments be
//               written, or the text be changed with every change recorded, or forms be filled
// A tool or a part says with `needs` what it does: 'nothing' to the file, or something to its 'comments', its 'protection' or
// its recorded changes ('decisions'), or only to how it is shown: 'result' for a letter as one person gets it, 'look' for the
// rest. Without that it changes the text. It can be a function of the state.
//
// The state of a sheet has `refused` when the open sheet or the order of the sheets is protected: what of these is not possible with
// the chosen cells just now, by the words of `needs`. 'text': something is written into them. 'format', 'columnSizes', 'rowSizes', 'newColumns',
// 'newRows', 'noColumns', 'noRows' (some are taken away), 'newLines', 'noLines', 'lines' (neither rows nor columns, and neither of these two), 'links', 'sort', 'filter', 'pivot', 'drawings': a protected sheet can leave that open. 'book': sheets
// come, go, or get another name or place. 'theme': all sheets look different. 'about': what the file says of itself. Without `needs` it is for a sheet that is not protected.
//
// With `needsAll` a part or a group of a menu speaks for all parts in it that say nothing themselves. With `within` it says when
// all of them are of no use, like the parts about text where no text is chosen: a list of {isOff(now), hint, isEmpty}. isEmpty: what
// they are about is not even there, like the slide in a presentation without slides, so nothing about it is asked then.
import { t } from '../strings.js';

const ALLOWED = {
  viewing: ['look'],
  reading: ['look', 'result'],
  letter: ['result'],
  readOnly: ['look', 'result', 'protection'],
  comments: ['look', 'result', 'comments', 'protection'],
  tracking: ['look', 'result', 'text', 'comments', 'protection'],
  forms: ['look', 'result', 'protection'],
};
const IN_DOCUMENTS = ['look', 'result', 'comments', 'protection', 'decisions'];
const EVEN_ON_A_PROTECTED_SHEET = ['look', 'result', 'protection', 'about', 'view'];

const needOf = ({ needs, needsAll }, now) => (typeof needs === 'function' ? needs(now) : needs) ?? needsAll;

function isLocked(tool, now) {
  const what = needOf(tool, now), { lock, refused } = now;
  if (what === 'nothing') return false;
  if (lock) return !ALLOWED[lock].includes(IN_DOCUMENTS.includes(what) ? what : 'text');
  if (refused) return Boolean(refused[what] ?? (refused.sheet && !EVEN_ON_A_PROTECTED_SHEET.includes(what)));
  return false;
}

const outside = ({ within }, now) => within?.find((one) => one.isOff(now));

export const isOff = (tool, now) => isLocked(tool, now) || Boolean(outside(tool, now) || tool.isOff?.(now));

/** What to say when somebody wants to use it all the same. @returns {string|undefined} */
export function whyOff(tool, now) {
  if (!isLocked(tool, now)) {
    const { hint } = outside(tool, now) ?? tool;
    return hint && t(hint);
  }
  const what = needOf(tool, now);
  return t(`locked.${now.lock ?? (what === 'book' || what === 'theme' ? what : 'sheet')}`);
}

// What a part tells about the thing it is for, and what it tells when there is none.
const TELL = { value: undefined, isOn: false, note: '', unit: '', follows: undefined, piece: [], page: [], list: [] };

function askOnlyWhereSomethingIs(within, part) {
  const empty = within?.filter((one) => one.isEmpty) ?? [];
  if (!empty.length) return part;
  const careful = { ...part };
  for (const key in TELL) {
    const ask = part[key];
    if (typeof ask === 'function') careful[key] = (now, ...more) => (empty.some((one) => one.isOff(now)) ? TELL[key] : ask(now, ...more));
  }
  return careful;
}

/** The parts of a menu, a page or a row of buttons with what stands over them all. */
export function passOn({ needsAll, within }, parts) {
  if (!needsAll && !within) return parts;
  return parts.map((part) => {
    const all = { needsAll, within: within && [...within, ...part.within ?? []] }, forItsOwn = { needsAll: part.needsAll ?? needsAll, within: all.within ?? part.within };
    return askOnlyWhereSomethingIs(within, {
      ...part, ...(needsAll && !part.needs && !part.needsAll && { needsAll }), ...(within && { within: all.within }),
      ...(part.row && { row: passOn(forItsOwn, part.row) }), ...(part.choices && { choices: passOn(forItsOwn, part.choices) }), ...(part.piece && { piece: (now) => passOn(all, part.piece(now)) }),
      ...(part.more && { more: passOn(all, [part.more])[0] }),
    });
  });
}
