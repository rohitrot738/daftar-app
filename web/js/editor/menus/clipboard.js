// The groups "clipboard" and "editing" of the menu "home".
import { drawingsList } from './drawings-list.js';

/**
 * @param {{cut(), copy(), paste(), pasteText()}} copying
 * @param {object[]} [more]  parts that only one kind of file has
 */
export function clipboardGroup(engine, copying, more = []) {
  const nothing = () => !engine.hasChosen();
  return {
    id: 'clipboard',
    parts: [{ row: [
      { id: 'cut', icon: 'scissors', isOff: nothing, hint: 'hint.chooseFirst', run: () => copying.cut() },
      { id: 'copy', icon: 'copy', needs: 'nothing', isOff: nothing, hint: 'hint.chooseFirst', run: () => copying.copy() },
      { id: 'paste', icon: 'clipboard', run: () => copying.paste() },
      { id: 'pasteText', icon: 'clipboard-text', run: () => copying.pasteText() },
    ] }, ...more],
  };
}

/** @param {() => void} search  opens the bar for finding and replacing */
export const editingGroup = (engine, search) => ({
  id: 'editing',
  parts: [
    { id: 'search', icon: 'search', needs: 'nothing', closes: true, writes: false, run: search },
    { id: 'selectAll', icon: 'select-all', needs: 'nothing', run: () => engine.api.asc_EditSelectAll() },
    drawingsList(engine),
  ],
});
