// The tabs below the cells. A tap on the open one shows what can be done with it.
import { t } from '../strings.js';
import { icon, make, toast } from '../ui.js';
import { isOff, whyOff } from './lock.js';
import { addSheet, sheetsOf } from './menus/sheet-page.js';

/**
 * @param {() => void} openPage  shows the page about the open sheet
 * @param {{now: object}} state  of the tools. isFormula: a formula is being written, and the cells of another sheet can be chosen for it
 */
export function createSheetTabs(row, engine, openPage, state) {
  const { api, on, finishTyping } = engine;

  function tap(index, isOpen) {
    if (state.now.isFormula) return isOpen || api.asc_showWorksheet(index);
    if (finishTyping()) isOpen ? openPage() : api.asc_showWorksheet(index);
  }

  function add() {
    const plus = { needs: 'book' };
    if (isOff(plus, state.now)) toast(whyOff(plus, state.now));
    else if (finishTyping()) addSheet(engine);
  }

  function show() {
    const tabs = sheetsOf(engine).filter(({ isHidden }) => !isHidden).map(({ index, name, isOpen, colour }) => {
      const tab = make('button', { className: 'tab', role: 'tab', ariaSelected: String(isOpen), onclick: () => tap(index, isOpen) }, name);
      if (colour) tab.style.setProperty('--tab', `#${colour}`);
      if (isOpen) tab.append(icon('chevron-down'));
      return tab;
    });
    row.replaceChildren(...tabs, make('button', { className: 'icon-button', ariaLabel: t('sheet.add'), onclick: add }, icon('plus')));
    row.querySelector('[aria-selected=true]').scrollIntoView({ block: 'nearest', inline: 'center' });
  }
  for (const event of ['asc_onSheetsChanged', 'asc_onActiveSheetChanged', 'asc_onUpdateTabColor']) on(event, show);

  row.onmousedown = (event) => event.preventDefault();
}
