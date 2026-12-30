// Looking at the formulas of a sheet: from where they get their numbers, what is wrong with them, and when they are calculated.
import { t } from '../../strings.js';
import { meaningOf } from './sheet-functions.js';
import { openSheet } from './sheet-page.js';

export function lookingParts(engine) {
  const { api } = engine;

  /** A cell of another sheet has the name of that before it. */
  const placeOf = ({ sheet, cell }) => (sheet === openSheet(engine) ? cell : `${sheet}!${cell}`);
  const go = ({ sheet, cell }) => api.asc_findCell(`'${sheet.replaceAll("'", "''")}'!${cell}`);
  const watchPart = (watch, i) => ({
    id: `watch-${i}`, name: placeOf(watch), under: watch.formula, value: () => engine.watches()[i]?.value ?? '', travels: true,
    page: () => [
      { id: 'watchGo', icon: 'arrow-right', run: () => go(watch) },
      { id: 'watchRemove', icon: 'trash', returns: true, run: () => engine.removeWatches(i) },
    ],
  });

  return [
    { id: 'arrowsTo', icon: 'arrow-bar-to-right', run: () => api.asc_TracePrecedents() },
    { id: 'arrowsFrom', icon: 'arrow-bar-right', run: () => api.asc_TraceDependents() },
    { id: 'arrowsAway', icon: 'eraser', isOff: () => !engine.hasArrows(), hint: 'hint.noArrows', run: engine.removeArrows },
    { id: 'showFormulas', isOn: () => api.asc_getShowFormulas(), run: () => api.asc_setShowFormulas(!api.asc_getShowFormulas()) },
    {
      id: 'errorCells', travels: true, follows: () => JSON.stringify(engine.errorCells()),
      page() {
        const found = engine.errorCells();
        if (!found.length) return [{ note: t('errorCells.none') }];
        return found.map(({ cell, error }, i) => ({ id: `error-${i}`, name: `${cell}: ${error}`, under: meaningOf(error), choice: true, run: () => api.asc_findCell(cell) }));
      },
    },
    {
      id: 'watches', travels: true, follows: () => JSON.stringify(engine.watches().map((watch) => [placeOf(watch), watch.formula])),
      page: () => [
        { id: 'watchAdd', icon: 'plus', run: engine.addWatches },
        ...engine.watches().map(watchPart),
        ...(engine.watches().length ? [{ id: 'watchesClear', icon: 'trash', run: () => engine.removeWatches(null) }] : []),
      ],
    },
  ];
}

export function calculatingParts(engine) {
  const now = () => engine.calculation(), repeat = (change) => engine.setRepeats({ ...now(), ...change });
  return [
    { id: 'byHand', isOn: () => now().isByHand, run: () => engine.setByHand(!now().isByHand) },
    { id: 'calcNow', icon: 'calculator', value: () => (now().isWaiting ? t('calcNow.waits') : ''), run: () => engine.calculate(false) },
    { id: 'calcSheet', icon: 'table', run: () => engine.calculate(true) },
    {
      id: 'iterate', value: () => (now().repeats ? t('part.on') : ''),
      page: () => [
        { note: t('iterate.about') },
        { id: 'iterateOn', isOn: () => now().repeats, run: () => repeat({ repeats: !now().repeats }) },
        { id: 'iterateTimes', step: 10, min: 1, max: 32767, digits: 0, value: () => now().times, set: (times) => repeat({ times }) },
        { id: 'iterateChange', step: 0.001, min: 0, max: 1000, digits: 6, value: () => now().change, set: (change) => repeat({ change }) },
      ],
    },
  ];
}
