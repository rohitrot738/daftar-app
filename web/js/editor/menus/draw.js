// The menu "draw" of a document, and its buttons in the row while the finger draws.
import { t } from '../../strings.js';
import { colours } from '../tools-text.js';
import { moreColours } from './more-colours.js';
import { percent } from './small-parts.js';

const PENS = [{ id: 'pen1', icon: 'ballpen' }, { id: 'pen2', icon: 'ballpen' }, { id: 'pen3', icon: 'ballpen' }, { id: 'pencil', icon: 'pencil' }, { id: 'highlighter', icon: 'highlight' }];

/** @param {ReturnType<import('../ink.js').createInk>} ink */
export function drawMenu(engine, ink) {
  const begins = { closes: true, writes: false };
  const pens = PENS.map(({ id, icon }) => ({
    id, icon, colour: () => `#${ink.now.looks[id].colour}`, isOn: () => ink.now.pen === id, ...begins, run: () => ink.choosePen(id),
  }));
  const pickColour = (colour) => ink.changeLook({ colour }), colourNow = () => ink.look().colour;
  const penLook = {
    id: 'penLook', needs: 'nothing', value: () => t(`tool.${ink.now.pen}`), follows: () => ink.now.pen,
    page: () => [
      { id: 'penColour', row: colours('penColour', pickColour, colourNow) },
      moreColours('penColour', colourNow, pickColour),
      { id: 'penWidth', step: 0.25, min: 0.1, max: 20, unit: t('unit.mm'), value: () => ink.look().width, set: (width) => ink.changeLook({ width }) },
      percent('penFaint', () => ink.look().faint, (faint) => ink.changeLook({ faint }), { max: 90 }),
    ],
  };
  const starts = (mode) => ({ ...begins, run: () => ink.start(mode) });
  const eraser = { id: 'inkEraser', icon: 'eraser', ...starts('eraser') };
  const setting = (id, isOn, values) => ({ id, needs: 'nothing', isOn, run: () => ink.change(values()) });

  const isOnFor = (...modes) => ({ ink: mode }) => modes.includes(mode);
  const withPen = { isShown: isOnFor('pen', 'eraser') };
  return {
    groups: [
      { id: 'pens', parts: [{ row: pens }, penLook] },
      { id: 'inkRemoving', parts: [eraser, { id: 'inkRemoveAll', icon: 'trash', isOff: () => !engine.hasInk(), hint: 'hint.noInk', run: () => engine.removeInk() }] },
      {
        id: 'inkHelp',
        parts: [
          setting('inkStraight', () => ink.now.isStraight, () => ({ isStraight: !ink.now.isStraight })),
          setting('inkShapes', () => ink.now.makesShapes, () => ({ makesShapes: !ink.now.makesShapes })),
          setting('inkFinger', () => !ink.now.onlyPen, () => ({ onlyPen: !ink.now.onlyPen })),
        ],
      },
      { id: 'inkChoosing', parts: [{ id: 'inkLasso', icon: 'lasso', ...starts('lasso') }, { id: 'inkToShape', icon: 'arrows-exchange', isOff: () => !engine.hasChosenInk(), hint: 'hint.noChosenInk', run: () => ink.toShapes() }] },
      { id: 'shapesByHand', parts: [{ id: 'drawFree', icon: 'scribble', ...starts('free') }, { id: 'drawCorners', icon: 'polygon', ...starts('corners') }, { id: 'drawCurve', icon: 'vector-spline', ...starts('curve') }] },
      { id: 'tableByHand', parts: [{ id: 'tablePen', icon: 'table-plus', ...starts('tablePen') }, { id: 'tableEraser', icon: 'table-off', ...starts('tableEraser') }] },
    ],
    row: [
      [{ id: 'drawEnd', icon: 'check', wide: true, needs: 'nothing', isShown: ({ ink: mode }) => Boolean(mode), run: () => ink.stop() }],
      [...pens.map((pen) => ({ ...pen, isOn: ({ ink: mode }) => mode === 'pen' && pen.isOn() })), { ...eraser, isOn: isOnFor('eraser') }, { id: 'penLook', icon: 'adjustments-horizontal', needs: 'nothing', leadsTo: penLook }]
        .map((tool) => ({ ...tool, ...withPen })),
    ],
  };
}
