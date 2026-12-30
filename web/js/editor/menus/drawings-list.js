// The list of all pictures, shapes and charts of a document, a slide or a sheet: here several are chosen together, get their names, and are hidden and shown.
// It is in the menu of what is chosen, and in the menu "home", where also those are found that nobody sees.
import { t } from '../../strings.js';

export const chosenOf = (engine) => engine.drawings().filter(({ isChosen }) => isChosen);

export function nameOf({ kind, name, title, text, isHidden }, number) {
  const words = [name, title || text].filter(Boolean).join(', '), all = `${number}. ${t(`drawing.${kind}`)}${words && `: ${words}`}`;
  return isHidden ? t('drawing.hidden', { name: all }) : all;
}

/** @param {{value?: function}} [more]  what the line shows that opens the list */
export function drawingsList(engine, more = {}) {
  const chosen = () => chosenOf(engine);
  /** A chosen one goes, another one comes to the others. One that stands in the text is chosen alone. */
  function choose({ id, floats, isChosen }) {
    const others = chosen().filter((one) => one.floats && one.id !== id).sort((a, b) => a.turn - b.turn).map((one) => one.id);
    engine.onPage(() => engine.chooseDrawings(isChosen && others.length ? others : floats ? [...others, id] : [id]));
  }
  const areSeen = () => chosen().length > 0 && chosen().every(({ isHidden }) => !isHidden);

  function page() {
    const all = engine.drawings();
    if (!all.length) return [{ note: t('hint.noDrawings') }];
    return [
      { id: 'drawingSeen', needs: 'drawings', isOff: () => !chosen().length, hint: 'hint.chooseInList', isOn: areSeen, run: () => engine.showDrawings(!areSeen()) },
      { id: 'drawingName', needs: 'drawings', field: 'text', late: true, isOff: () => chosen().length !== 1, hint: 'hint.chooseInList', value: () => (chosen().length === 1 ? chosen()[0].name : ''), set: (name) => engine.nameDrawing(name.trim()) },
      { heading: t('drawing.all') },
      ...all.map((one, i) => {
        const now = () => engine.drawings().find(({ id }) => id === one.id);
        return { id: `drawing-${i + 1}`, needs: 'nothing', name: nameOf(one, i + 1), isOn: () => now()?.isChosen, run: () => choose(now()) };
      }),
    ];
  }
  return { id: 'drawingsList', needs: 'nothing', travels: true, follows: () => engine.drawings().map(nameOf).join('\n'), page, ...more };
}
