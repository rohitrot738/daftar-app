// The menu "view" of a sheet: where its pages end, what stays in place when it is moved, what is shown and how large. Only the line above the cells is the app's own,
// the rest is kept in the file, but for how large it is.
import { t } from '../../strings.js';

/** @param {{isShown: boolean, show: (isShown: boolean) => void}} line  the line above the cells */
export function viewGroups(engine, cells, line) {
  const now = () => engine.sheetView(document.getElementById('menu').offsetHeight);
  const seen = { needs: 'view' }; // possible also on a sheet that nobody may change
  const change = cells((wanted) => engine.changeSheetView(wanted));
  const showOfPage = cells((id) => engine.changeSheetPages({ [id]: !engine.sheetPages()[id] }));

  // ---- what stays in place ----

  const is = (columns, rows) => { const view = now(); return view.columns === columns && view.rows === rows; };
  const stay = cells(({ columns, rows }) => engine.freeze(columns, rows));
  const choice = (id, columns, rows) => ({ choice: true, id, name: t(`tool.${id}`), ...seen, isOn: () => is(columns, rows), run: () => stay({ columns, rows }) });
  const nameOf = ({ columns, rows }) => {
    const pages = engine.sheetPages();
    return [rows > 0 && t('freeze.rows', { rows: pages.frozenRows }), columns > 0 && t('freeze.columns', { columns: pages.frozenColumns.replace(/^(\w+):\1$/, '$1') })].filter(Boolean).join(', ');
  };
  const freeze = {
    id: 'freeze', ...seen, travels: true, value: () => nameOf(now()) || t('part.none'), follows: () => { const { cell, mayStay } = now(); return cell + mayStay; },
    page() {
      const { cell, before, mayStay } = now(), isFirst = !before.columns && !before.rows;
      return [
        { note: t('freeze.text') },
        choice('freezeNone', 0, 0), choice('freezeRow', 0, 1), choice('freezeColumn', 1, 0),
        {
          choice: true, id: 'freezeHere', name: t('freeze.before', { cell }), ...seen, isOn: () => !is(0, 0) && !is(0, 1) && !is(1, 0) && is(before.columns, before.rows),
          isOff: () => isFirst || !mayStay, ...(isFirst ? { hint: 'hint.freezeFirst' } : { hint: 'hint.freezeRoom' }), run: () => stay(before),
        },
      ];
    },
  };

  const flip = (id) => ({ id, ...seen, isOn: () => engine.sheetPages()[id], run: () => showOfPage(id) });
  return [
    {
      id: 'views',
      parts: [
        { choice: true, id: 'viewSheet', name: t('tool.viewSheet'), ...seen, isOn: () => !now().withPages, run: () => change({ withPages: false }) },
        { choice: true, id: 'viewPages', name: t('tool.viewPages'), ...seen, isOn: () => now().withPages, run: () => change({ withPages: true }) },
        freeze,
      ],
    },
    {
      id: 'zooming',
      parts: [
        { id: 'zoom', needs: 'nothing', unit: '%', step: 10, min: 10, max: 400, digits: 0, value: () => engine.zoom(), set: (percent) => engine.setZoom(percent) },
        { id: 'zoom100', icon: 'zoom-reset', needs: 'nothing', run: () => engine.setZoom(100) },
        { id: 'zoomChosen', icon: 'zoom-in', needs: 'nothing', closes: true, run: () => engine.zoomToChosen() },
      ],
    },
    {
      id: 'showing',
      parts: [
        { id: 'formulaLine', needs: 'nothing', isOn: () => line.isShown, run: () => line.show(!line.isShown) },
        flip('gridShown'), flip('namesShown'),
        { id: 'zerosShown', ...seen, isOn: () => now().zerosShown, run: () => change({ zerosShown: !now().zerosShown }) },
        { id: 'sheetMirror', ...seen, isOn: () => now().isTurned, run: () => change({ isTurned: !now().isTurned }) },
      ],
    },
  ];
}
