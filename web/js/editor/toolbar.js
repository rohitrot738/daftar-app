// The row of buttons under the file, and above it the panel with the choices of one button or with the menus.
//
// A tool is {
//   id           also its name: the text "tool.<id>", unless it has a `name`
//   icon, text or swatch   what is on the button: an icon's name, a short text or a colour;
//                each may be a function of the state
//   colour(now)  a colour to show in the icon, like '#ff0000'
//   isOn(now)    for a button that is on or off
//   isOff(now)   when it can't be used; `hint` says what to do then
//   needs        see lock.js
//   run(now)     what a tap does
//   choices      tools for the panel. opens(now): the panel opens only then, otherwise the tool runs
//   leadsTo      in the place of run: a part whose page is shown
//   wide         shows the name beside the icon
//   isShown(now) for a button that is not always there
// }
import { toast } from '../ui.js';
import { isOff as isOffNow, whyOff } from './lock.js';
import { createMenus } from './menus.js';
import { createRow, nameOf } from './tool-row.js';

/**
 * @param {{bar: HTMLElement, panel: HTMLElement, menu: HTMLElement, file: HTMLElement}} places  file: a tap on it closes what is open
 * @param {{state: object, groups: object[][], menus?: object[]}} tools
 * @param {object} engine
 */
export function createToolbar({ bar, panel, menu, file }, { state, groups, menus }, engine) {
  let open = null; // the tool whose choices are in the panel
  const isOff = (tool) => isOffNow(tool, state.now);
  const opens = (tool) => tool.choices !== undefined && !isOff(tool) && (tool.opens?.(state.now) ?? true);

  function tap(tool) {
    if (isOff(tool)) {
      const reason = whyOff(tool, state.now);
      return reason && toast(reason);
    }
    engine.finishWord(); // the open word belongs to what was chosen before
    if (tool === menuTool) {
      const hasLetters = state.now.editing && !state.now.isFormula && engine.api.asc_GetSelectedText(); // chosen in the open cell: the menus may change them alone
      if (!hasLetters && !engine.finishTyping()) return; // of a cell. The engine says what is wrong with its formula
      close();
      return allMenus.toggle();
    }
    allMenus?.close();
    if (opens(tool)) return tool === open ? close() : show(tool);
    if (!open?.choices.includes(tool)) close();
    if (tool.leadsTo) return allMenus.openPage(tool.leadsTo);
    tool.run(state.now);
  }

  function show(tool) {
    open = tool;
    panel.ariaLabel = nameOf(tool);
    choices.fill([tool.choices]);
    panel.hidden = false;
    update();
    panel.querySelector('[aria-pressed=true]')?.scrollIntoView({ block: 'nearest', inline: 'center' });
  }

  /** @returns {boolean} whether the panel was open */
  function close() {
    if (!open) return false;
    open = null;
    panel.hidden = true;
    choices.fill([]);
    update();
    return true;
  }

  function update() {
    if (open && !opens(open)) return close();
    buttons.update();
    choices.update();
  }

  const menuTool = { id: 'menu', icon: 'menu-2', needs: 'nothing', run() {} };
  const allMenus = menus && createMenus(menu, { state, menus }, engine, () => { state.now.isMenuOpen = allMenus.isOpen(); buttons.update(); });
  const isExpanded = (tool) => (tool === menuTool ? allMenus.isOpen() : tool === open);
  const buttons = createRow(bar, state, tap, (tool) => tool === menuTool || opens(tool) ? String(isExpanded(tool)) : null);
  const choices = createRow(panel, state, tap);
  buttons.fill(menus ? [[menuTool], ...groups] : groups);
  update();
  state.onChange(update);
  let opened = 0, before = 0; // how many pages the file itself has opened, and how many before this touch
  file.addEventListener('pointerdown', () => { before = opened; }, true);
  file.addEventListener('pointerup', ({ target }) => {
    if (target.closest('.popup')) return; // it lies over the file, and may open a page of the menus
    setTimeout(() => { // after the engine has seen where the finger was
      if (opened !== before) return; // it was at a button in the file, like that of a filter
      close();
      if (!allMenus?.isPicking()) allMenus?.close();
    });
  }, true); // before the slides, which keep it for themselves
  return {
    /** For the back key. @returns {boolean} whether something was open */
    back: () => allMenus?.back() || close(),
    /** Shows the page of a part of the menus. */
    openPage(part) {
      opened++;
      close();
      allMenus.openPage(part);
    },
  };
}
