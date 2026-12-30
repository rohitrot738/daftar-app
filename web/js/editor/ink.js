// The pens of the menu "draw", and what the finger does with them now. The state says it in `ink`: null, or a mode as in engine.startInk().
import { t } from '../strings.js';
import { toast } from '../ui.js';
import { shapeOf } from './ink-shapes.js';
import { isOff } from './lock.js';

/** width in mm. faint: how much shines through, in percent */
const USUAL = {
  pen1: { colour: '000000', width: 0.5, faint: 0 }, pen2: { colour: 'FF0000', width: 0.5, faint: 0 }, pen3: { colour: '0070C0', width: 0.5, faint: 0 },
  pencil: { colour: '404040', width: 0.35, faint: 25 }, highlighter: { colour: 'FFFF00', width: 4, faint: 50 },
};

/**
 * @param {object} kept  what keep() got last time: {pen, isStraight, makesShapes, onlyPen, looks}
 * @param {(settings: object) => void} keep
 */
export function createInk(engine, state, kept, keep) {
  const now = { pen: 'pen1', isStraight: false, makesShapes: false, onlyPen: false, ...kept, looks: { ...USUAL, ...kept?.looks } };
  const look = () => now.looks[now.pen];
  const follow = () => state.set({ ink: engine.inkMode() });
  for (const event of ['asc_onInkDrawerStop', 'asc_onTableDrawModeChanged', 'asc_onTableEraseModeChanged']) engine.on(event, follow);

  /** The lasso has gone around these drawings, or this shape was made by hand. */
  function done(ids) {
    if (ids.length) engine.chooseDrawings(ids);
    else toast(t('ink.nothing'));
    follow();
  }
  function begin(mode) {
    engine.onPage(() => engine.startInk(mode, {
      pen: { ...look(), colour: look().colour.match(/../g).map((part) => parseInt(part, 16)), isFlat: now.pen === 'highlighter' },
      isStraight: now.isStraight, shapeOf: now.makesShapes ? shapeOf : null, onlyPen: now.onlyPen, mayDot: () => !state.now.isMenuOpen, done,
    }));
    state.set({ ink: mode });
  }
  const explain = (mode) => toast(now.onlyPen ? t('ink.onlyPen') : t(`ink.${mode}`));
  /** What is on goes on, with the new settings. */
  function change(values) {
    Object.assign(now, values);
    keep(now);
    if (state.now.ink) begin(state.now.ink);
    else state.set({});
  }

  state.onChange((now) => { if (now.ink && isOff({}, now)) engine.stopInk(); }); // it is only read from now on

  return {
    now,
    look,
    start(mode) {
      const wasOn = state.now.ink === mode;
      begin(mode);
      if (!wasOn) explain(mode);
    },
    choosePen(pen) {
      const goesOn = state.now.ink === 'pen';
      Object.assign(now, { pen });
      keep(now);
      begin('pen');
      if (!goesOn) explain('pen');
    },
    changeLook: (values) => change({ looks: { ...now.looks, [now.pen]: { ...look(), ...values } } }),
    change,
    stop: () => engine.stopInk(),
    toShapes() {
      if (!engine.inkToShapes(shapeOf)) toast(t('ink.noShape'));
    },
  };
}
