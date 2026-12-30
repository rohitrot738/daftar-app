// Where a picture, a shape, a chart or a table lies on a slide.
import { length } from './small-parts.js';
import { wordsPage } from './words.js';

const FAR = 150; // cm. The widest slide has 142, and things may lie beside it

/**
 * @param {(() => object|null) & {change: Function}} thing  what is chosen, with a title and words, like what followDrawing() gives
 * @param {(step: number) => void} order  puts it before or behind the others, by the engine's numbers
 */
export function placeOnSlide(engine, thing, order = (step) => thing.change({ order: step })) {
  const far = (id, key) => length(id, () => engine.placeOnSlide()[key], (mm) => engine.moveOnSlide({ [key]: mm }), { min: -FAR, max: FAR });
  const inOrder = (step) => ({ run: () => order(step) });
  return {
    id: 'drawingOnSlide',
    parts: [
      far('drawingX', 'x'), far('drawingY', 'y'),
      { id: 'drawingOrder', row: [{ id: 'toFront', icon: 'stack-front', ...inOrder(0) }, { id: 'forward', icon: 'stack-forward', ...inOrder(1) }, { id: 'backward', icon: 'stack-backward', ...inOrder(3) }, { id: 'toBack', icon: 'stack-back', ...inOrder(2) }] },
      wordsPage('drawingWords', () => thing() ?? { title: '', words: '' }, thing.change),
    ],
  };
}
