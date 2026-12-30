// The menu beside what is chosen in the file: cut, copy, paste and the like. It comes after two taps on
// a word, a finger that stays, a tap on a picture or a link, or a tap where the caret or the chosen cell already
// is. It goes with the next thing that a person does.
import { t } from '../strings.js';
import { make } from '../ui.js';
import { hasSize, isNear, isSame } from './selection.js';

const HOLD = 500, SECOND_TAP = 300; // ms
const TREMBLE = 10; // px
const GAP = 16, EDGE = 8; // px between the menu and what it is for, and to the edges of the file

const BUTTONS = {
  text: ['open', 'look', 'cut', 'copy', 'paste', 'selectAll', 'comment'],
  caret: ['open', 'change', 'comment', 'paste', 'selectWord', 'selectAll'],
  object: ['open', 'look', 'cut', 'copy', 'paste', 'delete'],
  cells: ['open', 'look', 'cut', 'copy', 'paste', 'clear', 'comment'],
  slide: ['paste', 'selectAll'],
};

/**
 * @param {object} engine
 * @param {{cut(), copy(), paste(), open(), comment(), change()}} others  the last two only where a file can have them: a sheet has comments on whole cells, and no changes
 * @param {(needs: string) => boolean} can  see lock.js
 * @param {HTMLElement} holder  where the file is
 */
export function createPopup(engine, { cut, copy, paste, open, comment, change }, can, holder) {
  const menu = make('div', { className: 'popup', role: 'toolbar', ariaLabel: t('menu'), hidden: true });
  menu.onmousedown = (event) => event.preventDefault(); // the keyboard stays
  holder.append(menu);
  let shown = null; // {chosen, at, hasAll}: what the menu is for, while it is open

  // ---- the menu ----

  /**
   * @param {object|null} chosen  from engine.selection()
   * @param {number[]} [at]  where the finger was; for an empty slide the menu comes there
   * @param {boolean} [hasAll]  everything is chosen already
   */
  function show(chosen, at, hasAll = false) {
    if (!chosen) return;
    const mayWrite = can('text'), mayType = mayWrite || engine.canType();
    const isUseful = {
      open: engine.linkHere() !== null,
      look: can('format') && engine.hasLook(chosen.kind), cut: mayType, paste: mayType, delete: mayWrite, clear: mayWrite, selectWord: chosen.word, selectAll: chosen.all && !hasAll,
      comment: chosen.kind === 'cells' ? engine.commentHere() !== null : Boolean(comment && change) && (chosen.kind === 'text' ? can('comments') : engine.commentHere() !== null), change: Boolean(change) && engine.changeHere() !== -1,
    };
    menu.replaceChildren(...BUTTONS[chosen.kind].filter((id) => isUseful[id] ?? true).map((id) => {
      const button = make('button', { textContent: t(`menu.${id}`), onclick: () => run(id) });
      button.dataset.tool = id;
      return button;
    }));
    menu.hidden = false;
    menu.hidden = !place(chosen.box ?? [...at, ...at]);
    shown = menu.hidden ? null : { chosen, at, hasAll };
  }

  /** Above the box if there is room, else below, else on it. @returns {boolean} false: the box is out of sight */
  function place([left, top, right, bottom]) {
    const { clientWidth: width, clientHeight: height } = holder, { offsetWidth, offsetHeight } = menu;
    if (right < 0 || left > width || bottom < 0 || top > height) return false;
    const above = top - GAP - offsetHeight, below = bottom + GAP;
    const y = above >= EDGE ? above : below + offsetHeight + EDGE <= height ? below : (Math.max(top, 0) + Math.min(bottom, height) - offsetHeight) / 2;
    const x = (Math.max(left, 0) + Math.min(right, width) - offsetWidth) / 2;
    menu.style.left = `${Math.max(EDGE, Math.min(x, width - EDGE - offsetWidth))}px`;
    menu.style.top = `${y}px`;
    return true;
  }

  /** Also when it would come in a moment. @returns {boolean} whether it was open */
  function close() {
    clearTimeout(timer);
    const wasOpen = shown !== null;
    shown = null;
    menu.hidden = true;
    return wasOpen;
  }

  // ---- what its buttons do ----

  function run(id) {
    close();
    engine.finishWord();
    actions[id]();
  }

  const { api, Asc } = engine;
  const actions = {
    cut,
    copy,
    paste,
    selectWord() {
      engine.selectWord();
      show(engine.selection());
    },
    selectAll() {
      api.asc_EditSelectAll();
      show(engine.selection(), null, true);
    },
    open,
    look: () => engine.pasteLook(),
    comment,
    change,
    delete: () => api.asc_Remove(),
    clear: () => api.asc_emptyCells(Asc.c_oAscCleanOptions.Text),
  };

  // ---- when it comes ----

  let finger = null; // on the file
  let timer; // until the menu comes

  /**
   * Shows the menu when the file rests: it scrolls on after a finger, and moves when the keyboard takes room.
   * @param {{chosen: object, at: number[], hasAll: boolean}} what  chosen: as it was at the last look
   */
  function showWhenStill({ chosen: last, ...what }, wait = 100) {
    timer = setTimeout(() => {
      const chosen = engine.selection();
      if (chosen?.kind !== last.kind) return;
      if (isNear(last, chosen, 0)) show(chosen, what.at, what.hasAll);
      else showWhenStill({ chosen, ...what });
    }, wait);
  }

  /** What a tap has chosen gets the menu, and so does the place where the caret, the chosen cells or nothing was before it. */
  function isWantedAfterTap({ before, was }, chosen) {
    if (chosen?.answers) return false; // the tap was for one of its own buttons
    if (chosen?.kind === 'text' || (chosen?.kind === 'cells' && engine.hasLook())) return true;
    if (chosen?.kind === 'object' || (chosen && (engine.linkHere() !== null || (chosen.kind === 'cells' && engine.commentHere() !== null)))) return !(was && isSame(before, chosen));
    return chosen !== null && !was && isSame(before, chosen);
  }

  /** After scrolling and zooming the menu is back. A finger that has moved a handle has chosen something new. */
  function isWantedAfterMove({ before, was, isAlone }, chosen) {
    if (chosen?.kind !== before?.kind || !['text', 'object', 'cells'].includes(chosen?.kind)) return false;
    return was !== null || (isAlone && !hasSize(before.box, chosen.box));
  }

  function down(event) {
    if (menu.contains(event.target)) return;
    if (engine.inkMode()) return; // it draws
    const was = shown;
    close();
    if (finger) clearTimeout(finger.timer);
    if (!event.isPrimary) { // two fingers zoom
      if (finger) Object.assign(finger, { isAlone: false, hasMoved: true });
      return;
    }
    finger = holder.contains(event.target) ? { x: event.clientX, y: event.clientY, target: event.target, since: event.timeStamp, was, before: engine.selection(), isAlone: true } : null;
    if (finger) finger.timer = setTimeout(rest, HOLD, finger);
  }

  function rest(finger) {
    finger.timer = null;
    finger.isHeld = engine.chooseAt(finger.x, finger.y, finger.target);
  }

  function move(event) {
    if (!finger || !event.isPrimary || Math.hypot(event.clientX - finger.x, event.clientY - finger.y) <= TREMBLE) return;
    finger.hasMoved = true;
    clearTimeout(finger.timer);
  }

  function up(event) {
    if (!finger || !event.isPrimary) return;
    const tap = finger, { left, top } = holder.getBoundingClientRect(), at = [tap.x - left, tap.y - top];
    finger = null;
    clearTimeout(tap.timer);
    if (!tap.hasMoved) { // a busy phone tells late that the finger has come or gone, but the events know their own time
      const isLong = event.timeStamp - tap.since >= HOLD;
      if (isLong && tap.timer) rest(tap);
      if (!isLong && tap.isHeld) {
        tap.isHeld = false;
        engine.takeAsTap(tap.x, tap.y, tap.target);
      }
    }
    timer = setTimeout(() => { // the engine hears of the finger after us
      const chosen = engine.selection();
      if (tap.isHeld) {
        if (chosen?.kind === 'text' || chosen?.kind === 'caret') engine.focusText(); // the engine has hidden the keyboard
        show(chosen, at);
      } else if (tap.hasMoved) {
        if (isWantedAfterMove(tap, chosen)) showWhenStill({ ...tap.was, at, chosen });
      } else if (isWantedAfterTap(tap, chosen)) {
        showWhenStill({ at, chosen }, SECOND_TAP);
      }
    });
  }

  // The engine keeps some of these events for itself, so they are heard on their way to it.
  const listen = (names, fn) => names.forEach((name) => document.addEventListener(name, fn, true));
  listen(['pointerdown'], down);
  listen(['pointermove'], move);
  listen(['pointerup', 'pointercancel'], up);
  listen(['keydown', 'input'], close);
  // The keyboard has taken room or given it back.
  new ResizeObserver(() => {
    const was = shown;
    if (!was) return;
    close();
    showWhenStill(was);
  }).observe(holder);

  return { close };
}
