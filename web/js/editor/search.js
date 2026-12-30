// The bar for finding, and for replacing where something can change. It takes the place of the head and the buttons: the keyboard needs the room.
import { t } from '../strings.js';
import { icon, make, toast } from '../ui.js';

const NEXT = 1, PREVIOUS = -1, HERE = 0;

/**
 * @param {HTMLElement} bar  an empty element
 * @param {'word'|'cell'|'slide'} type
 * @param {() => string|undefined} [whyNot]  the reason why nothing can be replaced now. Without it nothing ever can
 */
export function createSearch(bar, engine, type, whyNot) {
  let isReplacingAll = false;

  const input = (label, enterKeyHint) => make('input', { ariaLabel: label, placeholder: label, autocomplete: 'off', autocapitalize: 'none', spellcheck: false, enterKeyHint });
  const field = input(t('search'), 'search'), other = input(t('search.other'), 'done'), place = make('output');
  const small = (label, sign, onclick) => make('button', { className: 'icon-button', ariaLabel: label, onclick }, sign);
  const wide = (textContent, onclick) => make('button', { className: 'button quiet', textContent, onclick });
  const choice = (label) => {
    const button = wide(label, () => {
      button.ariaPressed = String(!isOn(button));
      look();
    });
    button.ariaPressed = 'false';
    return button;
  };
  const isOn = (button) => button.ariaPressed === 'true';

  const capitals = choice(t('search.capitals')), whole = choice(type === 'cell' ? t('search.cell') : t('search.word'));
  const choices = make('div', { hidden: Boolean(whyNot) }, capitals, whole);
  const more = small(t('search.choices'), icon('adjustments-horizontal'), () => {
    choices.hidden = !choices.hidden;
    more.ariaExpanded = String(!choices.hidden);
  });
  more.ariaExpanded = 'false';
  bar.append(
    make('div', {}, small(t('back'), icon('arrow-left'), close), field, place,
      small(t('search.previous'), icon('chevron-up'), () => go(PREVIOUS)), small(t('search.next'), icon('chevron-down'), () => go(NEXT))),
    ...(whyNot ? [make('div', {}, more, other, wide(t('search.replace'), () => replace(false)), wide(t('search.all'), () => replace(true)))] : []),
    choices,
  );

  // The keyboard stays while the buttons are used, and its keys are not for the file.
  bar.onmousedown = (event) => { if (!event.target.matches('input') || !isCellFinished()) event.preventDefault(); };
  for (const type of ['keydown', 'keypress', 'keyup']) bar.addEventListener(type, (event) => event.stopPropagation());
  const onEnter = (action) => ({ key, isComposing }) => { if (key === 'Enter' && !isComposing) action(); }; // no value: false would keep every key from the field
  field.oninput = look;
  field.onkeydown = onEnter(() => go(NEXT));
  other.onkeydown = onEnter(() => replace(false));

  engine.onPlace(tell);
  if (whyNot) engine.onReplaced((count) => {
    if (!isReplacingAll) return find(NEXT, true); // a sheet does not go on by itself
    isReplacingAll = false;
    toast(t('search.replaced', { count }));
    look();
  });

  function tell() {
    const [number, count] = (!isReplacingAll && field.value && engine.place()) || [];
    if (count === undefined) place.textContent = '';
    else place.textContent = count ? `${number || '–'}/${count}` : t('search.none');
  }

  /** Somebody can write in a cell while the bar is open. A formula with a mistake has to be put right first. */
  const isCellFinished = () => bar.contains(document.activeElement) || engine.finishTyping();
  const options = (isForReplacing) => ({ matchCase: isOn(capitals), whole: isOn(whole), replace: isForReplacing });

  /** @returns {number} how many places there are */
  function find(where, isForReplacing = false) {
    if (!isCellFinished()) return 0;
    const count = engine.find(field.value, options(isForReplacing), where);
    tell();
    return count;
  }

  function go(where) {
    if (field.value) find(where);
  }

  /** Something else is looked for now. */
  function look() {
    if (field.value) return find(HERE);
    engine.endFind();
    tell();
  }

  function replace(isAll) {
    if (!field.value) return;
    const reason = whyNot();
    if (reason) return toast(reason);
    const before = String(engine.place());
    const count = find(HERE, true);
    // When another place has been chosen meanwhile, nobody has seen yet what would be replaced.
    if (!count || (!isAll && String(engine.place()) !== before)) return;
    isReplacingAll = isAll;
    engine.replace(field.value, options(true), other.value, isAll);
    if (!isAll && !engine.place()) find(NEXT); // a document forgets the search with the last place
  }

  function close() {
    if (bar.hidden) return false;
    engine.endFind();
    engine.showFound(false);
    bar.hidden = true;
    delete document.documentElement.dataset.searching;
    document.activeElement.blur();
    return true;
  }

  return {
    open() {
      engine.finishTyping();
      bar.hidden = false;
      document.documentElement.dataset.searching = '';
      engine.showFound(true);
      field.focus();
      field.select();
      if (field.value) look();
    },
    /** @returns {boolean} whether it was open */
    close,
  };
}
