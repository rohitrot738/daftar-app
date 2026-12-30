// The menus, with the names that they have in Office and what Office has in them. They share one panel between the file
// and the buttons: the file stays in sight, and what is chosen in it stays chosen.
//
// A menu is {id, groups: [{id, parts}], isShown(now), isAway(now), whileOpen(isOpen)}; the parts are described in parts.js. whileOpen()
// runs when the person comes to this menu, and when they leave it. One with isShown() is about
// what is at the caret, like a table. It is there with it, before the others, and is the one to be seen first, but not
// while waits(now) says that the person is at something else there, like writing. One with isAway() is an ordinary one that
// is of no use at times. Another one may have the same id then.
import { t } from '../strings.js';
import { icon, make, toast } from '../ui.js';
import { withoutDollars } from './cell-names.js';
import { isOff, passOn, whyOff } from './lock.js';
import { createChoice, createPart } from './parts.js';
import { nameOf } from './tool-row.js';

/**
 * @param {HTMLElement} place  an empty element
 * @param {{state: object, menus: object[]}} tools
 * @param {() => void} changed  a menu has been opened or closed
 */
export function createMenus(place, { state, menus }, engine, changed) {
  const areShown = () => menus.filter(({ isShown, isAway }) => (isShown?.(state.now) ?? true) && !isAway?.(state.now));
  let menu = menus.find(({ id }) => id === 'home') ?? menus.find(({ isShown }) => !isShown), usual = menu; // usual: the last one that is always there
  const areFirst = (shown) => shown.filter(({ isShown, waits }) => isShown && !waits?.(state.now));
  let known = areShown(), first = areFirst(known);
  const path = []; // the parts whose lists and pages are open, one within the other
  let places = []; // how far those behind the open one were scrolled
  let isPageAlone = false; // it was asked for from elsewhere, and there is no menu behind it
  let shown = [], hadKeyboard = false, scrolled = 0;
  let followed; // what the open page depends on, as it was when the page was made
  let seen = null; // the menu that is open, or null
  let picking = null; // {part, cells, show}: cells for this part are being chosen on the sheet

  const context = { state, tap, open: openList, pick };

  /** @returns {boolean} true: it cannot be used now, and the person knows why */
  function isRefused(tool) {
    if (!isOff(tool, state.now)) return false;
    const reason = whyOff(tool, state.now);
    if (reason) toast(reason);
    return true;
  }

  function tap(tool) {
    endPicking();
    if (isRefused(tool)) return;
    const closes = typeof tool.closes === 'function' ? tool.closes() : tool.closes;
    if (closes) close(); // before it runs: it may open something else
    else if (path.at(-1)?.list) back();
    if (tool.leadsTo) return openList(...passOn(tool, [tool.leadsTo(state.now)]));
    const done = tool.run(state.now), page = path.at(-1);
    engine.refresh();
    if (closes && (tool.writes ?? hadKeyboard)) engine.focusText();
    if (typeof done?.then !== 'function') return leavePage(tool);
    done.then((next) => { // it has asked the person something, or read a file
      engine.refresh();
      if (place.hidden || path.at(-1) !== page) return;
      if (next?.page) openList(...passOn(tool, [next]));
      else leavePage(tool);
    });
  }
  function leavePage({ returns }) {
    if (path.length && (typeof returns === 'function' ? returns() : returns)) back();
  }

  function pick(part, show) {
    const isSame = picking?.part === part;
    endPicking();
    if (isSame || isRefused(part)) return;
    picking = { part, cells: null, show };
    show(part.value(state.now) ?? '');
    engine.startChoosing(part.value(state.now) ?? '', (cells) => {
      picking.cells = withoutDollars(cells);
      show(picking.cells);
    });
    toast(t('hint.pick'));
  }

  /** The cells that were chosen last count, and the sheet is as it was. */
  function endPicking() {
    if (!picking) return;
    const { part, cells, show } = picking;
    picking = null;
    engine.endChoosing();
    show(null);
    if (cells !== null) tap({ ...part, run: () => part.set(cells) });
  }

  function fill(head, made) {
    shown = made;
    place.replaceChildren(head, make('div', { className: 'parts' }, ...made.flatMap(({ heading, element }) => (heading ? [heading, element] : [element]))));
    update();
  }

  function tellMenus() {
    const now = place.hidden || isPageAlone ? null : menu;
    if (now === seen) return;
    seen?.whileOpen?.(false);
    now?.whileOpen?.(true);
    seen = now;
  }

  function showMenu() {
    tellMenus();
    path.length = 0;
    places = [];
    const tabs = make('div', { role: 'tablist', ariaLabel: t('tool.menu') }, ...known.map((other) => {
      const tab = make('button', { className: 'menu', role: 'tab', textContent: t(`menus.${other.id}`), ariaSelected: String(other === menu), onclick: () => choose(other) });
      tab.dataset.menu = other.id;
      return tab;
    }));
    const head = make('div', { className: 'head' }, tabs, cross());
    fill(head, menu.groups.flatMap((group) => passOn(group, group.parts).map((part, i) => ({
      heading: i ? null : make('h3', { textContent: t(`group.${group.id}`) }), ...createPart(part, context),
    }))));
    tabs.querySelector('[aria-selected=true]').scrollIntoView({ block: 'nearest', inline: 'center' });
    place.lastChild.scrollTop = scrolled;
  }

  function choose(other) {
    menu = other;
    if (!other.isShown) usual = other;
    scrolled = 0;
    if (!place.hidden) showMenu();
  }

  /** Something else is at the caret: its menu comes, and that of the last one goes. */
  function follow() {
    const now = areShown(), before = known, wereFirst = first, isSame = (some, others) => some.length === others.length && some.every((one, i) => one === others[i]);
    first = areFirst(now);
    if (isSame(now, before) && isSame(first, wereFirst)) return;
    known = now;
    if (!now.includes(usual)) usual = now.find(({ id }) => id === usual.id) ?? now.find(({ id }) => id === 'home');
    if (path.some(({ travels }) => travels)) {
      if (!now.includes(menu)) menu = usual;
      return;
    }
    const come = first.find((one) => !wereFirst.includes(one)), hasStepped = place.hidden && wereFirst.includes(menu) && !first.includes(menu); // back, as long as nobody looks at it
    if (come && !(come === menu && path.length)) choose(come); // the person may be at a page of it already
    else if (!now.includes(menu) || hasStepped) choose(first[0] ?? usual);
    else if (!place.hidden && !path.length && !isSame(now, before)) showMenu();
  }

  /** Shows the list or the page of a part in the place of the menu. */
  function openList(part) {
    endPicking();
    if (isRefused(part)) return;
    if (path.length) places.push(place.lastChild.scrollTop);
    else if (!isPageAlone) scrolled = place.lastChild.scrollTop;
    part.opens?.(state.now);
    path.push(part);
    show(part);
  }

  /** From a list to what was there before it. */
  function back() {
    endPicking();
    path.pop();
    if (path.length) show(path.at(-1), places.pop());
    else if (isPageAlone) closeByHand();
    else showMenu();
  }

  function show(part, top = 0) {
    const head = make('div', { className: 'head' }, small(t('back'), icon('arrow-left'), back), make('h2', { textContent: (typeof part.title === 'function' ? part.title() : part.title) ?? nameOf(part) }), cross());
    if (part.page) {
      followed = part.follows?.(state.now);
      fill(head, passOn(part, part.page(state.now)).map((one) => createPart(one, context)));
      place.lastChild.scrollTop = top;
      if (!top) place.querySelector('.parts > .part[aria-pressed=true]')?.scrollIntoView({ block: 'center' });
      return;
    }
    fill(head, passOn(part, part.list(state.now)).map((tool) => createChoice(tool, context)));
    place.lastChild.scrollTop = top;
    if (!top) place.querySelector('[aria-pressed=true]')?.scrollIntoView({ block: 'center' });
  }

  const small = (label, sign, onclick) => make('button', { className: 'icon-button', ariaLabel: label, onclick }, sign);
  const cross = () => small(t('part.close'), icon('x'), closeByHand);

  function update() {
    if (!picking) follow(); // while cells are chosen for a chart, the chart itself is not
    const page = path.at(-1);
    if (!picking && page?.follows && page.follows(state.now) !== followed) show(page, place.lastChild.scrollTop);
    else for (const { update } of shown) update(state.now);
  }

  /** @param {object} [part]  shows its page and no menu */
  function open(part) {
    if (part && isRefused(part)) return;
    hadKeyboard = engine.hasKeyboard();
    engine.leaveText(); // the menu needs the room
    place.hidden = false;
    isPageAlone = Boolean(part);
    path.length = 0;
    places = [];
    if (part) openList(part);
    else showMenu();
    changed();
  }

  function close() {
    if (place.hidden) return false;
    endPicking();
    place.hidden = true;
    shown = [];
    path.length = 0;
    place.replaceChildren();
    tellMenus();
    changed();
    return true;
  }

  /** The person goes on writing where they were. */
  function closeByHand() {
    if (close() && hadKeyboard) engine.focusText();
  }

  /** What is being written in a line of the menu counts now. */
  const finishWriting = () => { if (place.contains(document.activeElement)) document.activeElement.blur(); };

  // A tap on a button must not choose text or take the keyboard, and keys typed here are not for the file.
  place.onmousedown = (event) => { if (!event.target.matches('input, textarea')) event.preventDefault(); };
  place.addEventListener('click', ({ target }) => { if (!target.matches('input, textarea')) finishWriting(); }, true); // before the button hears of it
  for (const type of ['keydown', 'keypress', 'keyup']) place.addEventListener(type, (event) => event.stopPropagation());
  // Whatever else is touched than the sheet, the choice of cells is over first.
  document.addEventListener('pointerdown', ({ target }) => { if (picking && !target.closest('#menu, #holder, .tab')) endPicking(); }, true);
  state.onChange(update);

  return {
    isOpen: () => !place.hidden,
    /** Whether the finger chooses cells on the sheet for a line of the menu. */
    isPicking: () => picking !== null,
    /** Shows only the page of a part. */
    openPage(part) {
      finishWriting();
      close();
      open(part);
    },
    toggle() {
      finishWriting();
      if (place.hidden) open();
      else closeByHand();
    },
    close() {
      finishWriting();
      return close();
    },
    /** For the back key: a list first, then the menu. @returns {boolean} whether there was one */
    back() {
      if (place.hidden) return false;
      finishWriting();
      if (path.length) back();
      else closeByHand();
      return true;
    },
  };
}
