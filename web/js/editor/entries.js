// A list in levels to write in, line by line, as in the text pane of a SmartArt in Office.
import { t } from '../strings.js';
import { make } from '../ui.js';

const STEP = 20; // px for each level

/**
 * @param {{entries: () => {id: string, text: string, level: number, isHelper: boolean}[], put: Function, next: Function, drop: Function, touched: Function, goesTo: () => string|null, areFixed: () => boolean}} part
 *   put(id, text), next(id): a line below this one is wanted. drop(id): this empty one can go. touched(id): the caret is there. goesTo(): the one to be written now, told once
 * @param {(tool: object) => void} tap  uses a part: it is a change to the file
 */
export function createEntries(part, tap) {
  const element = make('div', { className: 'entries' });
  let known = new Map();

  function create(id) {
    const its = make('textarea', { rows: 1, autocomplete: 'off', enterKeyHint: 'enter', maxLength: 2000, placeholder: t('smartText.empty') });
    const grow = () => { its.style.height = 'auto'; its.style.height = `${its.scrollHeight}px`; };
    const one = { id, its, grow, element: make('div', { className: 'entry' }, its), text: '' };
    const put = () => { if (its.value !== one.text) tap({ run: () => part.put(id, one.text = its.value) }); };
    its.onfocus = () => { part.touched(id); tap({ run() {} }); }; // the buttons know what they are about now
    its.oninput = grow;
    its.onchange = put;
    its.addEventListener('beforeinput', (event) => {
      if (!['insertLineBreak', 'insertParagraph'].includes(event.inputType)) return;
      event.preventDefault();
      put();
      tap({ run: () => part.next(id) });
    });
    its.onkeydown = (event) => {
      if (event.key !== 'Backspace' || its.value || event.isComposing) return;
      event.preventDefault();
      const all = [...known.values()], at = all.indexOf(one), next = all[at - 1] ?? all[at + 1];
      if (!next) return;
      put();
      next.its.focus(); // before this one goes: the engine takes the keyboard when nothing has it
      tap({ run: () => part.drop(id) });
    };
    return one;
  }

  function update() {
    const entries = part.entries(), before = known;
    known = new Map(entries.map(({ id }) => [id, before.get(id) ?? create(id)]));
    const written = document.activeElement;
    for (const [id, one] of before) if (!known.has(id)) one.element.remove();
    for (const [i, one] of [...known.values()].entries()) if (element.children[i] !== one.element) element.insertBefore(one.element, element.children[i] ?? null);
    if (written !== document.activeElement && element.contains(written)) written.focus(); // it was moved to another place
    for (const [i, { id, text, level, isHelper }] of entries.entries()) {
      const { its, element, grow } = known.get(id), one = known.get(id);
      Object.assign(element.dataset, { level, helper: isHelper ? 'yes' : '' });
      element.style.paddingLeft = `${16 + (level - 1) * STEP}px`;
      its.ariaLabel = isHelper ? t('smartText.helper', { number: i + 1, level }) : t('smartText.line', { number: i + 1, level });
      its.readOnly = part.areFixed();
      if (one.text !== text || its.value !== text && its !== document.activeElement) {
        its.value = one.text = text;
        grow();
      } else if (!its.style.height) grow();
    }
    const next = part.goesTo();
    if (next) known.get(next)?.its.focus();
  }
  return { element, update };
}
