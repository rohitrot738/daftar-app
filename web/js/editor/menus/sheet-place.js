// How a picture, a shape or a chart of a sheet lies over the cells.
import { t } from '../../strings.js';
import { oneOf } from './small-parts.js';
import { wordsPage } from './words.js';

const WAYS = { all: 2, place: 1, none: 0 }; // the engine's numbers: goes with its cells and grows with them, only goes with them, or stays

/** @param {(() => object|null) & {change: Function}} drawing  what followDrawing() gives */
export function placeOnSheet(engine, drawing) {
  const { change } = drawing;
  const wayName = (id) => t(`goesWith.${id}`);
  const inOrder = (order) => ({ run: () => change({ order }) });
  const isWay = (key) => ({ isOn: () => drawing()?.[key], run: () => change({ [key]: !drawing()[key] }) });
  return {
    id: 'drawingOnSheet',
    parts: [
      { id: 'drawingOrder', row: [{ id: 'toFront', icon: 'stack-front', ...inOrder(0) }, { id: 'forward', icon: 'stack-forward', ...inOrder(1) }, { id: 'backward', icon: 'stack-backward', ...inOrder(3) }, { id: 'toBack', icon: 'stack-back', ...inOrder(2) }] },
      {
        id: 'goesWith', value: () => { const way = Object.keys(WAYS).find((id) => WAYS[id] === drawing()?.goesWith); return way ? wayName(way) : ''; },
        list: () => oneOf('goesWith', WAYS, wayName, () => drawing()?.goesWith, (goesWith) => change({ goesWith })),
      },
      { id: 'drawingPrints', ...isWay('prints') },
      { id: 'drawingLocked', ...isWay('isLocked') },
      { id: 'drawingTextLocked', isOff: () => !drawing()?.hasText, hint: 'hint.noText', ...isWay('isTextLocked') },
      wordsPage('drawingWords', () => drawing() ?? { title: '', words: '' }, change),
    ],
  };
}
