// What fingers do on the pages besides scrolling and zooming, which the engine does. Two taps show a place larger, and
// a long press chooses the word there. Two handles choose more or less, and a small menu says what can be done with it.
import { make } from '../ui.js';

const HOLD = 500, TREMBLE = 10; // ms and px of a long press
const TWICE = 300, BESIDE = 24; // ms and px between two taps
const STILL = 200; // ms until the menu comes back
const NEAR_EDGE = 40, STEP = 12; // px: there the pages move on under a handle, so far each time

/**
 * @param {object} popup  see popup.js
 * @param {(x: number, y: number) => boolean} tap  a single one. Whether it was for something: people tick boxes that are close to each other fast
 */
export function createFingers(pdf, holder, popup, tap) {
  const handles = Object.fromEntries(['start', 'end'].map((end) => {
    const handle = make('div', { className: 'handle', hidden: true });
    handle.dataset.end = end;
    return [end, handle];
  }));
  holder.append(handles.start, handles.end, popup.element);

  // ---- where the handles and the menu are ----

  let held = null; // the handle that a finger has taken
  let finger = null; // on the pages
  let frame = 0, timer, was = null;

  pdf.onPainted(() => { frame ||= requestAnimationFrame(update); });

  function update() {
    frame = 0;
    const now = pdf.chosen(), where = popup.where();
    if (!now && held) return; // both handles are at the same place for a moment
    for (const end in handles) {
      const handle = handles[end], place = now?.[end].bottom;
      handle.hidden = !place || place.y < 0 || place.y > holder.clientHeight || place.x < 0 || place.x > holder.clientWidth;
      if (!handle.hidden) Object.assign(handle.style, { left: `${place.x}px`, top: `${place.y}px` });
    }
    if (where === was && !popup.element.hidden) return;
    was = where;
    popup.hide();
    comeBack();
  }

  function comeBack() {
    clearTimeout(timer);
    timer = setTimeout(() => held || finger || popup.show(), STILL);
  }

  // ---- the handles ----

  /** The finger is below the letters, and stays so far from them. */
  function follow() {
    pdf.moveEnd(held.x - held.right, held.y - held.below);
    const { top, bottom } = holder.getBoundingClientRect(), y = held.y - held.below;
    const isAtTop = y < top + NEAR_EDGE, isAtBottom = y > bottom - NEAR_EDGE;
    if (!isAtTop && !isAtBottom) return;
    pdf.scrollBy(isAtTop ? -STEP : STEP);
    held.next ||= setTimeout(() => {
      if (!held) return;
      held.next = 0;
      follow();
    }, 30);
  }

  for (const end in handles) {
    const handle = handles[end];
    handle.onpointerdown = (event) => {
      event.preventDefault();
      const now = pdf.chosen();
      if (!now || held) return;
      handle.setPointerCapture(event.pointerId);
      const { left, top } = holder.getBoundingClientRect(), { top: upper, bottom: lower } = now[end];
      held = { x: event.clientX, y: event.clientY, right: event.clientX - left - (upper.x + lower.x) / 2, below: event.clientY - top - (upper.y + lower.y) / 2, next: 0 };
      pdf.holdEnd(end === 'end');
      popup.hide();
    };
    handle.onpointermove = (event) => {
      if (!held) return;
      Object.assign(held, { x: event.clientX, y: event.clientY });
      follow();
    };
    handle.onpointerup = handle.onpointercancel = () => {
      if (!held) return;
      clearTimeout(held.next);
      held = null;
      if (!pdf.chosen()) pdf.chooseNothing();
      update();
      comeBack();
    };
  }

  // ---- taps ----

  let last = null; // the first one of two taps

  function down(event) {
    if (popup.element.contains(event.target) || event.target.closest('.handle, .frame')) return;
    clearTimeout(finger?.timer);
    if (!event.isPrimary) { // two fingers zoom
      if (finger) finger.hasMoved = true;
      return;
    }
    finger = holder.contains(event.target) ? { x: event.clientX, y: event.clientY, since: event.timeStamp, hasMoved: false, isHeld: false } : null;
    if (finger) finger.timer = setTimeout(rest, HOLD, finger);
  }

  function rest(finger) {
    finger.isHeld = true;
    pdf.chooseWord(finger.x, finger.y);
  }

  function move(event) {
    if (!finger || !event.isPrimary || Math.hypot(event.clientX - finger.x, event.clientY - finger.y) <= TREMBLE) return;
    finger.hasMoved = true;
    clearTimeout(finger.timer);
  }

  function up(event) {
    if (!finger || !event.isPrimary) return;
    const at = finger, isLong = event.timeStamp - at.since >= HOLD; // a busy phone tells late of the finger, but the events know their time
    finger = null;
    clearTimeout(at.timer);
    comeBack();
    if (event.type === 'pointercancel' || at.hasMoved) return;
    if (isLong && !at.isHeld) rest(at);
    if (!isLong && at.isHeld) pdf.chooseNothing();
    if (isLong) return;
    const isSecond = last && at.since - last.since < TWICE + 100 && Math.hypot(at.x - last.x, at.y - last.y) < BESIDE;
    last = isSecond ? null : at;
    setTimeout(() => { // the engine hears of the finger after us
      if (isSecond) pdf.zoomAt(at.x, at.y);
      else if (tap(at.x, at.y)) last = null;
    });
  }

  // A finger that goes up in full swing would throw the page, and the next tap would only stop that, see neverThrows() in ui.js. The
  // engine moves the pages by itself. The buttons over them want their clicks.
  holder.addEventListener('touchstart', (event) => event.target.closest('.popup') || event.preventDefault(), { passive: false });

  // The engine keeps some of these events for itself, so they are heard on their way to it.
  document.addEventListener('pointerdown', down, true);
  document.addEventListener('pointermove', move, true);
  for (const name of ['pointerup', 'pointercancel']) document.addEventListener(name, up, true);

  return {
    /** Looks again where everything belongs. */
    update,
    /** @returns {boolean} whether something was chosen */
    close() {
      if (popup.close()) return true;
      if (!pdf.chosen()) return false;
      pdf.chooseNothing();
      return true;
    },
  };
}
