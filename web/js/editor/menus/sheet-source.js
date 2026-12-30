// Which cells a chart on a sheet shows: what Excel calls "Select data".
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { withoutDollars } from '../cell-names.js';
import { oneOf } from './small-parts.js';

const GAPS = { gap: 'gap', line: 'line', zero: 'zero' };

/** @param {() => void} changed  the chart is another one now */
export function numbersInCells(engine, changed) {
  let now = null; // as chartSource() of the engine gives it. The last one stays while cells are being chosen: the chart is not the chosen thing then
  const read = () => { now = engine.chartSource() ?? now; return now; };
  function change(series, what, value) {
    const code = engine.changeChartSource(series, what, value);
    read();
    changed();
    if (code !== engine.Asc.c_oAscError.ID.No) toast(t('problem.chartCells'));
  }
  const cellsPart = (id, value, set) => ({ id, field: 'text', late: true, picks: true, value: () => withoutDollars(value()), set: (text) => { if (text !== withoutDollars(value())) set(text); } });
  const nameOf = ({ shown }, i) => shown || t('series.name', { number: i + 1 });

  function seriesPart(i) {
    const one = () => now.series[i] ?? now.series.at(-1);
    const at = { id: `source-${i}` };
    const move = (id, icon, by, isOff) => ({ id, icon, isOff, hint: 'hint.noPlace', run: () => { const from = i; i += by; change(from, by < 0 ? 'up' : 'down'); } });
    return {
      ...at, name: nameOf(one(), i), title: () => nameOf(one(), i), value: () => withoutDollars(one()?.values ?? ''),
      follows: () => { read(); return `${i} ${one()?.shown} ${now.series.length}`; },
      page: () => [
        cellsPart('sourceName', () => (one().isNameInCells ? `=${one().name}` : one().name), (text) => change(i, 'name', text.trim())),
        ...(now.isScatter ? [cellsPart('sourcePlaces', () => one().places, (text) => change(i, 'places', text))] : []),
        cellsPart('sourceValues', () => one().values, (text) => change(i, 'values', text)),
        { id: 'sourceOrder', row: [move('sourceUp', 'arrow-up', -1, () => i < 1), move('sourceDown', 'arrow-down', 1, () => i > now.series.length - 2)] },
        { id: 'sourceRemove', icon: 'trash', isOff: () => now.series.length < 2, hint: 'hint.onlySeries', returns: true, run: () => change(i, 'remove') },
      ],
    };
  }

  const part = {
    id: 'chartSource', isOff: () => !engine.chartSource(), hint: 'hint.noSource',
    value: () => withoutDollars(engine.chartSource()?.cells ?? ''),
    opens: read,
    follows: () => { read(); return JSON.stringify(now?.series.map(({ shown }) => shown)) + now?.isScatter; },
    page: () => [
      cellsPart('sourceCells', () => now.cells, (text) => change(null, 'cells', text)),
      ...(now.cells ? [] : [{ note: t('source.apart') }]),
      { id: 'dataSwap', icon: 'table-row', run: () => change(null, 'swap') },
      ...(now.isScatter ? [] : [cellsPart('sourceNames', () => now.categories, (text) => change(null, 'categories', text.trim()))]),
      { heading: t('sourceSeries') },
      ...now.series.map((_, i) => seriesPart(i)),
      { id: 'sourceAdd', icon: 'plus', leadsTo() { change(null, 'add'); return seriesPart(now.series.length - 1); } },
      { heading: t('sourceEmpty') },
      { note: t('source.empty') },
      { id: 'sourceGaps', value: () => t(`gaps.${now.gaps}`), list: () => oneOf('gaps', GAPS, (id) => t(`gaps.${id}`), () => now.gaps, (kind) => change(null, 'gaps', kind)) },
      { id: 'sourceHidden', isOn: () => now.hasHidden, run: () => change(null, 'hasHidden', !now.hasHidden) },
    ],
  };
  return { parts: [part], categories: engine.chartRowNames };
}
