// The fields of a form in a PDF. A finger ticks a box at once. For a text or a choice there is a sheet with the phone's own keyboard,
// and from there it goes on to the next field.
import { button } from '../editor/saving.js';
import { t } from '../strings.js';
import { ask, icon, make, openSheet, toast } from '../ui.js';
import { fromDay } from './dates.js';

const FILLED = ['text', 'choice', 'list']; // the kinds with a sheet
const same = (one, other) => one.length === other.length && one.every((part, i) => part === other[i]);

/** Why the form does not take something. */
function reasonOf({ kind, pattern, least, most, said }) {
  if (said) return said;
  if (least !== undefined && most !== undefined) return t('form.between', { least, most });
  if (least !== undefined) return t('form.atLeast', { least });
  if (most !== undefined) return t('form.atMost', { most });
  if (kind === 'number') return t('form.number');
  if (kind === 'percent') return t('form.percent');
  if (kind === 'time') return t('form.time');
  return pattern ? t('form.pattern', { pattern }) : t('form.refused');
}

/**
 * @param {object} pdf  see engine.js
 * @param {(field: object) => void} sign  a finger has touched a field for a signature
 */
export function createForm(pdf, holder, sign) {
  const frame = make('div', { className: 'here', hidden: true });
  let current = null, isWarned = false; // current: the id of the field that is filled in now
  holder.append(frame);

  function show() {
    const seen = current && pdf.fieldSeen(current);
    frame.hidden = !seen;
    if (seen) Object.assign(frame.style, { left: `${seen.left}px`, top: `${seen.top}px`, width: `${seen.right - seen.left}px`, height: `${seen.bottom - seen.top}px` });
  }
  pdf.onPainted(show);
  function turnTo(id) {
    current = id;
    show();
    if (id) pdf.goToField(id);
  }

  const canFill = ({ kind, isFixed, isCounted }) => FILLED.includes(kind) && !isFixed && !isCounted;
  const isEmpty = ({ text, chosen }) => !(text ?? '') && !chosen?.length;

  /** What the form says to a change that it has taken. */
  async function hear({ said, isStrange }) {
    if (said) await ask({ title: t('form.says'), text: said, buttons: [button('ok')] });
    if (!isStrange || isWarned) return;
    isWarned = true;
    toast(t('form.strange'));
  }

  // ---- the sheet ----

  /** A text, or a choice that may also be an own text. done: it is ready, and the sheet can close */
  function writing(field, done) {
    const { label, text, format: { kind, pattern }, most, isLong, isSecret, options } = field;
    const input = make(isLong ? 'textarea' : 'input', { value: text, ariaLabel: label, autocomplete: 'off', enterKeyHint: isLong ? 'enter' : 'next', ...(isLong ? { rows: 3 } : { type: isSecret ? 'password' : 'text' }) });
    if (most) input.maxLength = most;
    if (kind === 'number' || kind === 'percent') input.inputMode = 'decimal';
    const calendar = kind === 'date' && fromDay(new Date(), pattern) ? make('label', { className: 'icon-button day' }, icon('calendar'), make('input', {
      type: 'date', ariaLabel: t('form.day'),
      onchange({ target }) {
        const [year, month, day] = target.value.split('-').map(Number);
        if (year) input.value = fromDay(new Date(year, month - 1, day), pattern);
      },
    })) : null;
    return {
      parts: [make('div', { className: 'line' }, input, ...(calendar ? [calendar] : [])), ...(options ? [listOf(options, [], (i) => {
        input.value = options[i];
        done();
      })] : [])],
      input,
      hint: [...(kind === 'date' && pattern ? [t('form.pattern', { pattern })] : []), ...(most ? [t('form.limit', { most })] : [])],
      give: () => (input.value === text ? null : () => pdf.fillField(field.id, input.value)),
      written: () => input.value,
    };
  }
  function choosing(field, done) {
    let { chosen } = field;
    const { options, isMany } = field, was = chosen;
    const list = listOf(options, chosen, (i, buttons) => {
      chosen = !isMany ? [i] : chosen.includes(i) ? chosen.filter((one) => one !== i) : [...chosen, i].sort((a, b) => a - b);
      buttons.forEach((one, k) => { one.ariaPressed = String(chosen.includes(k)); });
      if (!isMany) done();
    });
    return { parts: [list], input: null, hint: isMany ? [t('form.many')] : [], give: () => (same(chosen, was) ? null : () => pdf.chooseOptions(field.id, chosen)), written: () => chosen.map((i) => options[i]).join('') };
  }
  function listOf(options, chosen, take) {
    const buttons = options.map((option, i) => make('button', { ariaPressed: String(chosen.includes(i)), onclick: () => take(i, buttons) }, make('span', { textContent: option || t('form.nothing') }), icon('check')));
    return make('div', { className: 'choices options' }, ...buttons);
  }

  function open(first) {
    const body = make('div', { className: 'talk field' }), close = openSheet(t('form'), body), dialog = body.closest('dialog');
    let now = null, isDone = false, isBusy = false; // now: the field that is shown, and what is written there

    /** Hands over what was written. @returns {Promise<string>} why the form does not take it, or nothing */
    async function take() {
      const change = now.give();
      if (!change) return '';
      await pdf.readyForText(now.written());
      const told = change();
      if (told.refused) return reasonOf(told.refused);
      await hear(told);
      return '';
    }
    /** Takes what was written, and goes to another field or closes. */
    async function goOn(id) {
      if (isBusy) return;
      isBusy = true;
      try {
        const problem = await take();
        if (problem) {
          now.warning.textContent = problem;
          now.input?.focus();
          return;
        }
        if (id) return put(id);
        isDone = true;
        close();
      } finally {
        isBusy = false;
      }
    }

    function put(id) {
      const all = pdf.fields().filter(canFill), at = all.findIndex((one) => one.id === id), field = pdf.field(id), old = [...body.children];
      const part = (field.kind === 'text' || field.isFree ? writing : choosing)(field, () => goOn()), warning = make('p', { className: 'mistake', role: 'alert' });
      const way = (step, ariaLabel, sign) => make('button', { className: 'icon-button', ariaLabel, disabled: !all[at + step], onclick: () => goOn(all[at + step].id) }, sign);
      const hint = [...(field.isNeeded ? [t('form.needed')] : []), ...part.hint].join(' ');
      now = { ...part, warning };
      body.append(make('h2', { textContent: field.label || t('form.field') }), ...part.parts, ...(hint ? [make('p', { className: 'hint', textContent: hint })] : []), warning,
        make('div', { className: 'ways' }, way(-1, t('form.before'), icon('chevron-left')), make('span', { textContent: `${at + 1} / ${all.length}` }), way(1, t('form.next'), icon('chevron-right')),
          make('button', { className: 'button', textContent: t('button.ok'), onclick: () => goOn() })));
      if (part.input) {
        part.input.oninput = () => { warning.textContent = ''; };
        part.input.onkeydown = ({ key, isComposing }) => { if (key === 'Enter' && !isComposing && !field.isLong) goOn(all[at + 1]?.id); };
        part.input.focus(); // before the old one goes, so that the keyboard stays
      }
      for (const element of old) element.remove();
      dialog.scrollTop = 0;
      body.querySelector('.options [aria-pressed=true]')?.scrollIntoView({ block: 'center' });
      turnTo(id);
    }

    dialog.classList.add('over');
    dialog.addEventListener('close', async () => {
      if (!isDone) { // the back key, or a tap beside it: what was written counts all the same
        const problem = await take();
        if (problem) toast(problem);
      }
      turnTo(null);
    });
    put(first);
  }

  return {
    /** Whether there is something to fill in. */
    exists: () => pdf.fields().some(({ kind, isFixed }) => !isFixed && !['button', 'other'].includes(kind)),
    /** Goes to the first field that is still empty, from the page that is seen on. */
    start() {
      const all = pdf.fields().filter(canFill), empty = all.filter(isEmpty), page = pdf.current();
      const next = empty.find((field) => field.page >= page) ?? empty[0] ?? all[0];
      if (next) open(next.id);
      else toast(t('form.tapBox'));
    },
    /**
     * A finger has touched a field.
     * @param {boolean} isCovered  there is also a mark at this place
     * @returns {boolean} whether the touch was for the field
     */
    touch(id, isCovered) {
      const field = pdf.field(id), { kind, isFixed, isCounted } = field;
      if (isCovered && (isFixed || !['text', 'tick', 'radio', 'choice', 'list'].includes(kind))) return false;
      if (kind === 'other') return false;
      if (isFixed || isCounted) toast(isCounted ? t('form.counted') : t('form.fixed'));
      else if (kind === 'sign') sign(field);
      else if (FILLED.includes(kind)) open(id);
      else pdf.readyForText('').then(() => hear(kind === 'button' ? pdf.pressButton(id) : pdf.tickField(id)));
      return true;
    },
  };
}
