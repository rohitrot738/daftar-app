// The numbers of a chart in a document: a table that somebody fills in, for the workbook in the chart is not seen.
import { t } from '../../strings.js';

/** @param {() => void} changed  the chart is another one now */
export function numbersInTable(engine, changed) {
  let chosen = null, isLong = false; // chosen: [row, column] of the cell that was touched last, both from 0, -1 for its heads
  let table;
  const data = () => (table === undefined ? table = engine.chartData() : table);
  engine.onChosen(() => { table = undefined; });
  function changeData(what, value) {
    const isDone = engine.changeChartData(what, value);
    table = undefined;
    changed();
    return isDone;
  }
  const row = () => chosen?.[0] ?? -1, column = () => chosen?.[1] ?? -1;
  const part = {
    id: 'chartData', isOff: () => !data(), hint: 'hint.noTable',
    opens() { chosen = null; isLong = false; },
    follows: () => (data() ? `${data().rows} ${data().series.length} ${data().kind} ${isLong} ${data().hasBook}` : ''),
    page: () => (data() ? [
      ...(data().hasBook ? [{ note: t('hint.book') }] : []),
      {
        id: 'chartTable-cells',
        grid() {
          const { series, categories, rows, kind, isScatter } = data();
          return {
            names: series.map(({ name }) => name), heads: categories, values: series.map(({ values }) => values), most: isLong ? rows : undefined,
            areHeadsNumbers: isScatter && kind === 'number', areHeadsFixed: kind === 'levels',
          };
        },
        nameOf: (at) => t('series.name', { number: at + 1 }), headOf: (at) => t('row.name', { number: at + 1 }),
        put(at, side, text) {
          if (at < 0) return changeData('name', [side, text]);
          if (side < 0) return changeData('category', [at, text]);
          return changeData('value', [side, at, text === '' ? null : Number(text)]);
        },
        touched: (at, side) => { chosen = [at, side]; },
      },
      ...(!isLong && data().rows > 100 ? [{ id: 'rowsMore', icon: 'chevron-down', run: () => { isLong = true; } }] : []),
      ...(data().kind === 'levels' ? [] : [
        { id: 'rowAdd', icon: 'row-insert-bottom', run: () => changeData('addRow', row() < 0 ? data().rows - 1 : row()) },
        { id: 'rowRemove', icon: 'row-remove', isOff: () => row() < 0 || data().rows < 2, hint: 'hint.touchRow', run: () => changeData('removeRow', row()) },
      ]),
      { id: 'seriesAdd', icon: 'column-insert-right', run: () => changeData('addSeries', [column() < 0 ? data().series.length - 1 : column(), t('series.name', { number: data().series.length + 1 })]) },
      { id: 'seriesRemove', icon: 'column-remove', isOff: () => column() < 0 || data().series.length < 2, hint: 'hint.touchColumn', run: () => changeData('removeSeries', column()) },
      {
        id: 'seriesOrder',
        row: [
          { id: 'seriesLeft', icon: 'arrow-left', isOff: () => column() < 1, hint: 'hint.touchColumn', run() { changeData('moveSeries', [column(), -1]); chosen[1]--; } },
          { id: 'seriesRight', icon: 'arrow-right', isOff: () => column() < 0 || column() > data().series.length - 2, hint: 'hint.touchColumn', run() { changeData('moveSeries', [column(), 1]); chosen[1]++; } },
        ],
      },
      ...(data().isScatter || data().kind === 'levels' ? [] : [{ id: 'dataSwap', icon: 'table-row', run: () => { chosen = null; changeData('swap'); } }]),
    ] : []),
  };
  return { parts: [part], categories: () => data()?.categories ?? [] };
}
