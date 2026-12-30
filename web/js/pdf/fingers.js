// What fingers do on the pages besides scrolling and zooming, which the engine does. Two taps show a place larger, and
// a long press chooses the word there. Two handles choose more or less, and a small menu copies it.
import { t } from '../strings.js';
import { make, toast } from '../ui.js';

const HOLD = 500, TREMBLE = 10; // ms and px of a long press
const TWICE = 300, BESIDE = 24; // ms and px between two taps
const STILL = 200; // ms until the menu comes back
const EDGE = 8, GAP = 10, KNOB = 24; // px
const NEAR_EDGE = 40, STEP = 12; // px: there the pages move on under a handle, so far each time

export function createFingers(pdf, holder, platform) {
  const handles = Object.fromEntries(['start', 'end'].map((end) => {
    const handle = make('div', { className: 'handle', hidden: true });
    handle.dataset.end = end;
    return [end, handle];
  }));
  const menu = make('div', { className: 'popup', hidden: true, role: 'toolbar', ariaLabel: t('menu') });
  const choice = (id, textContent, onclick) => {
    const button = make('button', { textContent, onclick });
    button.dataset.tool = id;
    return button;
  };
  menu.append(choice('copy', t('menu.copy'), copy), choice('selectAll', t('menu.selectAll'), () => pdf.chooseAll()));
  holder.append(handles.start, handles.end, menu);

  async function copy() {
    const text = pdf.chosenText();
    if (!text) return toast(t('pdf.noText'));
    const html = make('p', { textContent: text }).outerHTML.replaceAll('\n', '<br>');
    try {
      if (!await platform.copy(text, html)) toast(t('copied'));
      pdf.chooseNothing();
    } catch {
      toast(t('notCopied'));
    }
  }

  // ---- where the handles and the menu are ----

  let held = null; // the handle that a finger has taken
  let finger = null; // on the pages
  let frame = 0, timer, was = '';

  pdf.onPainted(() => { frame ||= requestAnimationFrame(update); });

  function update() {
    frame = 0;
    const now = pdf.chosen(), said = JSON.stringify(now);
    if (!now && held) return; // both handles are at the same place for a moment
    for (const end in handles) {
      const handle = handles[end], place = now?.[end].bottom;
      handle.hidden = !place || place.y < 0 || place.y > holder.clientHeight || place.x < 0 || place.x > holder.clientWidth;
      if (!handle.hidden) Object.assign(handle.style, { left: `${place.x}px`, top: `${place.y}px` });
    }
    if (said === was && !menu.hidden) return;
    was = said;
    menu.hidden = true;
    comeBack();
  }

  function comeBack() {
    clearTimeout(timer);
    timer = setTimeout(showMenu, STILL);
  }

  function showMenu() {
    const now = pdf.chosen();
    if (!now || held || finger) return;
    menu.hidden = false;
    const { clientWidth: width, clientHeight: height } = holder, { offsetWidth, offsetHeight } = menu;
    const top = Math.min(now.start.top.y, now.end.top.y), bottom = Math.max(now.start.bottom.y, now.end.bottom.y) + KNOB;
    menu.hidden = bottom < 0 || top > height;
    const above = top - GAP - offsetHeight, below = bottom + GAP;
    const y = above >= EDGE ? above : below + offsetHeight + EDGE <= height ? below : (height - offsetHeight) / 2;
    const isOneLine = now.end.bottom.y - now.start.top.y < 1.5 * (now.start.bottom.y - now.start.top.y);
    const middle = isOneLine ? (now.start.top.x + now.end.top.x) / 2 : width / 2;
    menu.style.left = `${Math.max(EDGE, Math.min(middle - offsetWidth / 2, width - EDGE - offsetWidth))}px`;
    menu.style.top = `${y}px`;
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
      menu.hidden = true;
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
    if (menu.contains(event.target) || event.target.className === 'handle') return;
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
    const tap = finger, isLong = event.timeStamp - tap.since >= HOLD; // a busy phone tells late of the finger, but the events know their time
    finger = null;
    clearTimeout(tap.timer);
    comeBack();
    if (event.type === 'pointercancel' || tap.hasMoved) return;
    if (isLong && !tap.isHeld) rest(tap);
    if (!isLong && tap.isHeld) pdf.chooseNothing();
    if (isLong) return;
    const isSecond = last && tap.since - last.since < TWICE + 100 && Math.hypot(tap.x - last.x, tap.y - last.y) < BESIDE;
    last = isSecond ? null : tap;
    if (isSecond) setTimeout(() => pdf.zoomAt(tap.x, tap.y)); // the engine hears of the finger after us
  }

  // The engine keeps some of these events for itself, so they are heard on their way to it.
  document.addEventListener('pointerdown', down, true);
  document.addEventListener('pointermove', move, true);
  for (const name of ['pointerup', 'pointercancel']) document.addEventListener(name, up, true);

  return {
    /** @returns {boolean} whether something was chosen */
    close() {
      if (!pdf.chosen()) return false;
      pdf.chooseNothing();
      return true;
    },
  };
}
