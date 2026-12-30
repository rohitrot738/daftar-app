// Help while a formula is being written: the functions that begin with these letters, and what the function at the caret takes.
import { make } from '../ui.js';
import { hintOf } from './menus/sheet-functions.js';

const MOST = 20;

/**
 * @param {{helps: HTMLElement, hint: HTMLElement}} places  helps: takes the place of the buttons while it has something to offer
 * @param {{functions: object, words: object}} texts  see function-texts.js
 */
export function createFormulaHelp({ helps, hint }, engine, texts) {
  const { api, on, Asc } = engine;

  on('asc_onFormulaCompleteMenu', (found) => {
    const { Func } = Asc.c_oAscPopUpSelectorType, known = (found ?? []).map((one) => ({ name: one.asc_getName(), type: one.asc_getType() })).filter(({ name, type }) => type !== Func || texts.functions[name]);
    helps.replaceChildren(...known.slice(0, MOST).map(({ name, type }) => make('button', { className: 'tool', textContent: name, onclick() { engine.finishWord(); api.asc_insertInCell(name, type, false); } })));
    helps.hidden = !known.length;
    helps.scrollLeft = 0;
  });

  on('asc_onFormulaInfo', (name, place, info) => {
    const fields = name && hintOf(name, Math.max(1, info?.asc_getActiveArgPos() ?? 1) - 1, texts);
    hint.hidden = !fields;
    if (!fields) return;
    hint.replaceChildren(`${name}(`, ...fields.flatMap(({ text, isNow }, i) => [i ? ', ' : '', isNow ? make('b', { textContent: text }) : text]), ')');
    hint.querySelector('b')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  });

  for (const place of [helps, hint]) place.onmousedown = (event) => event.preventDefault(); // the keyboard stays
}
