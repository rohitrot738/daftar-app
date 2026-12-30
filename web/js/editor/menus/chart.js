// What the menu "chart" has beside the size and the place of a chart: its kind, its numbers, its parts and their looks.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { createLooks } from '../looks.js';
import { chartChoices, chartName } from './insert.js';
import { fillName, fillParts } from './fill-parts.js';
import { linePart } from './line-parts.js';
import { oneOf, percent } from './small-parts.js';

// The engine's numbers.
const LEGENDS = { none: 0, bottom: 4, top: 2, left: 1, right: 3, topRight: 8, overLeft: 5, overRight: 6 };
const PLACES = { bottom: 1, bestFit: 2, middle: 3, inBase: 4, inEnd: 5, left: 6, outEnd: 7, right: 8, top: 9 };
const UNITS = { none: 0, hundreds: 3, thousands: 10, tenThousands: 7, lakh: 4, millions: 5, crore: 6, tenCrore: 2, billions: 1, trillions: 8 };
const LABELS = { beside: 2, low: 1, high: 0, none: 3 };
const TICKS = { none: 2, in: 1, out: 3, cross: 0 };
const TRENDS = { line: 1, exp: 0, log: 2, poly: 4, power: 5, average: 3 };
const ERRORS = { standard: 4, percent: 2, fixed: 1, deviation: 3 };
const POINTS = { none: 4, circle: 0, square: 7, diamond: 2, triangle: 9, x: 10, plus: 6, star: 8, dash: 1 };
const SEPARATORS = { comma: ', ', space: ' ', semicolon: '; ', line: '\n' };
const FORMATS = { source: null, plain: 'General', whole: '0', decimals: '0.00', groups: '#,##0', lakhs: '[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;##,##0', rupees: '"\u20b9"#,##0', percent: '0%', short: '0.0E+00' };
const STOCK = 26;
const COMBINED = new Set([0, 1, 2, 7, 10, 8, 9, 22, 23, 24].map((type) => `chart-${type}`)); // those that can be together in one chart
const MOST_POINTS = 60; // parts of a series that get a line of their own in the list

/**
 * @param {object} engine
 * @param {object} save  the part that keeps what is chosen as a picture
 * @param {(engine: object, changed: () => void) => {parts: object[], categories: () => string[]}} createNumbers  the parts for its numbers, and the names of its rows
 * @returns {object[]} groups
 */
export function chartGroups(engine, save, createNumbers) {
  const { readFill, readLine, toFill, toLine } = createLooks(engine);
  let known, looks = new Map(); // read once for each look at them
  const forget = () => { known = undefined; looks.clear(); };
  engine.onChosen(forget);
  const chart = () => (known === undefined ? known = engine.chart() : known);
  const change = (values) => { engine.changeChart(values); forget(); };

  // ---- the chart itself ----

  const type = {
    id: 'chartType', value: () => chartName(chart()?.type),
    list: () => chartChoices((type) => { if (!engine.changeChartType(type)) toast(type === STOCK ? t('hint.needsFour') : t('hint.needsTwo')); forget(); }, (_, type) => chart()?.type === type),
  };
  const styles = {
    id: 'chartStyle', isOff: () => chart()?.isNew, hint: 'hint.newChart', follows: () => chart()?.type,
    page: () => [{
      id: 'chartStyles', wraps: true,
      row: engine.chartStyles().map((image, i) => ({ id: `chartStyle-${i + 1}`, name: t('chartStyle.name', { number: i + 1 }), image, isOn: () => chart()?.style === i + 1, run() { engine.changeChartStyle(i + 1); forget(); } })),
    }],
  };
  const palettes = {
    id: 'chartColours', isOff: () => chart()?.isNew, hint: 'hint.newChart', value: () => '',
    list: () => engine.chartPalettes().map((dots, i) => ({ id: `palette-${i}`, name: t('palette.name', { number: i + 1 }), dots, run() { engine.paintChart(i); forget(); } })),
  };

  // ---- its numbers ----

  const numbers = createNumbers(engine, forget);

  // ---- its parts ----

  const title = {
    id: 'chartTitle', isOff: () => chart()?.isNew, hint: 'hint.newChart', value: () => (chart()?.title ? chart().title.text || t('chartTitle.usual') : t('part.none')),
    page: () => [
      { id: 'chartTitleText', field: 'text', late: true, value: () => chart()?.title?.text, set: (text) => change({ title: text.trim() ? { text: text.trim() } : null }) },
      {
        id: 'chartTitlePlace',
        row: [
          { id: 'title-none', text: t('part.none'), name: t('part.none'), isOn: () => !chart()?.title, run: () => change({ title: null }) },
          { id: 'title-above', text: t('chartTitle.above'), name: t('chartTitle.above'), isOn: () => chart()?.title && !chart().title.overlay, run: () => change({ title: { overlay: false } }) },
          { id: 'title-over', text: t('chartTitle.over'), name: t('chartTitle.over'), isOn: () => chart()?.title?.overlay, run: () => change({ title: { overlay: true } }) },
        ],
      },
    ],
  };

  const axisName = ({ kind, across, second }) => {
    const name = kind === 'series' ? t('axis.deep') : across ? t('axis.across') : t('axis.up');
    return second ? `${name}, ${t('axis.second')}` : name;
  };
  function axisPage(i) {
    const axis = () => chart()?.axes[i], put = (values) => change({ axis: { index: i, ...values } });
    const isOff = () => !axis()?.shown;
    const isOn = (id, key, more) => ({ id, isOn: () => axis()?.[key], run: () => put({ [key]: !axis()[key] }), ...more });
    const number = (id, key, isRight, hint) => ({
      id, field: 'number', late: true, note: t('axis.auto'), value: () => axis()?.[key],
      set(text) {
        const value = text === '' ? null : Number(text);
        if (value !== null && !isRight(value)) toast(hint);
        else put({ [key]: value });
      },
    });
    const below = (value) => axis().most === null || value < axis().most, above = (value) => axis().least === null || value > axis().least;
    const from = (id, prefix, values, name, key = prefix) => ({ id, value: () => name(Object.keys(values).find((one) => values[one] === axis()?.[key]) ?? 'own'), list: () => oneOf(prefix, values, name, () => axis()?.[key], (value) => put({ [key]: value })) });
    return [
      isOn('axisShown', 'shown'),
      { id: 'axisTitle', field: 'text', late: true, value: () => axis()?.title, set: (text) => put({ title: text.trim() }) },
      ...(axis().across || axis().kind === 'series' ? [] : [isOn('axisTurned', 'turned', { isOff: () => axis()?.title === null, hint: 'hint.noAxisTitle' })]),
      isOn('axisMajor', 'major'), isOn('axisMinor', 'minor'),
      ...(axis().kind === 'value' ? [
        number('axisLeast', 'least', below, t('hint.axisLeast')), number('axisMost', 'most', above, t('hint.axisMost')), number('axisStep', 'step', (value) => value > 0, t('hint.axisStep')),
        { id: 'axisLog', isOn: () => axis()?.log !== null, run: () => put({ log: axis().log === null ? 10 : null }) },
        from('axisUnits', 'units', UNITS, (id) => t(`units.${id}`)),
      ] : []),
      isOn('axisBackwards', 'backwards'),
      { ...from('axisLabels', 'labels', LABELS, (id) => t(`labels.${id}`)), isOff },
      { ...from('axisTicks', 'ticks', TICKS, (id) => t(`ticks.${id}`)), isOff },
      ...(axis().kind === 'series' ? [] : [{ ...from('axisFormat', 'format', FORMATS, (id) => t(`format.${id}`)), isOff }]),
    ];
  }
  const axes = {
    id: 'chartAxes', isOff: () => !chart()?.axes.length, hint: 'hint.noAxes', follows: () => chart()?.axes.length,
    page: () => chart().axes.map((axis, i) => ({ id: `axis-${i}`, name: axisName(axis), value: () => (chart()?.axes[i]?.shown ? chart().axes[i].title : t('axis.hidden')), page: () => axisPage(i) })),
  };

  const legend = {
    id: 'chartLegend', isOff: () => chart()?.isNew, hint: 'hint.newChart', value: () => t(`legend.${Object.keys(LEGENDS).find((id) => LEGENDS[id] === chart()?.legend) ?? 'own'}`),
    list: () => oneOf('legend', LEGENDS, (id) => t(`legend.${id}`), () => chart()?.legend, (legend) => change({ legend })),
  };

  const NEW_LABELS = { value: true, series: false, category: false, percent: false, separator: ', ' };
  const labels = () => chart()?.labels, putLabels = (values) => {
    const now = { ...NEW_LABELS, ...labels(), ...values };
    change({ labels: now.value || now.series || now.category || now.percent ? now : null });
  };
  const label = (id, key) => ({ id, isOff: () => !labels(), isOn: () => labels()?.[key], run: () => putLabels({ [key]: !labels()[key] }) });
  const chartLabels = {
    id: 'chartLabels', isOff: () => chart()?.isNew, hint: 'hint.newChart', value: () => (labels() ? '' : t('part.none')),
    page: () => [
      { id: 'labelsShown', isOn: () => Boolean(labels()), run: () => (labels() ? change({ labels: null }) : putLabels({})) },
      label('labelValue', 'value'), ...(chart().isRound ? [label('labelPercent', 'percent')] : []), label('labelSeries', 'series'), label('labelCategory', 'category'),
      {
        id: 'labelPlace', isOff: () => !labels() || !chart().labelPlaces.length, hint: 'hint.noLabelPlace', value: () => (labels() && chart().labelPlaces.length ? t(`labelPlace.${Object.keys(PLACES).find((id) => PLACES[id] === labels().place) ?? 'own'}`) : ''),
        list: () => oneOf('place', Object.fromEntries(Object.entries(PLACES).filter(([, number]) => chart().labelPlaces.includes(number))), (id) => t(`labelPlace.${id}`), () => labels()?.place, (place) => putLabels({ place })),
      },
      { id: 'labelSeparator', row: oneOf('separator', SEPARATORS, (id) => t(`separator.${id}`), () => labels()?.separator, (separator) => putLabels({ separator })).map((part) => ({ ...part, text: part.name, isOff: () => !labels() })) },
    ],
  };

  const chartTable = {
    id: 'chartTable', isOff: () => !chart()?.hasRoomForTable, hint: 'hint.noChartTable', value: () => (chart()?.table ? (chart().table.keys ? t('chartTable.keys') : t('chartTable.plain')) : t('part.none')),
    page: () => [
      { id: 'tableShown', isOn: () => !!chart()?.table, run: () => change({ table: chart().table ? null : { keys: true } }) },
      { id: 'tableKeys', isOn: () => !!chart()?.table?.keys, isOff: () => !chart()?.table, run: () => change({ table: { keys: !chart().table.keys } }) },
      { note: t('hint.chartTable') },
    ],
  };

  /** @param {number|null} i  for this series, or for all of them */
  function trend(i) {
    const has = () => (chart()?.series ?? []).filter((series) => (i === null || series.index === i) && series.trend !== undefined), now = () => has()[0]?.trend;
    const put = (values) => change({ trend: { series: i, now: { ...now(), ...values } } });
    const is = (...kinds) => now() && kinds.includes(now().kind), notAverage = { isOff: () => !now() || is(TRENDS.average) };
    const step = (id, key, more) => ({ id, value: () => now()?.[key], set: (value) => put({ [key]: value }), ...more });
    return {
      id: 'chartTrend', isOff: () => !has().length, hint: 'hint.noTrend', value: () => (now() ? t(`trend.${Object.keys(TRENDS).find((id) => TRENDS[id] === now().kind)}`) : t('part.none')), follows: () => now()?.kind,
      page: () => [
        {
          id: 'trendKind', value: () => (now() ? t(`trend.${Object.keys(TRENDS).find((id) => TRENDS[id] === now().kind)}`) : t('part.none')),
          list: () => [{ id: 'trend-none', name: t('part.none'), isOn: () => !now(), run: () => change({ trend: { series: i, now: null } }) }, ...oneOf('trend', TRENDS, (id) => t(`trend.${id}`), () => now()?.kind, (kind) => put({ kind }))],
        },
        ...(is(TRENDS.poly) ? [step('trendOrder', 'order', { step: 1, min: 2, max: 6, digits: 0 })] : []),
        ...(is(TRENDS.average) ? [step('trendPeriod', 'period', { step: 1, min: 2, max: 255, digits: 0 })] : []),
        step('trendForward', 'forward', { step: 0.5, min: 0, max: 1000, ...notAverage }), step('trendBackward', 'backward', { step: 0.5, min: 0, max: 1000, ...notAverage }),
        { id: 'trendEquation', isOn: () => now()?.equation, run: () => put({ equation: !now().equation }), ...notAverage },
        { id: 'trendSquare', isOn: () => now()?.square, run: () => put({ square: !now().square }), ...notAverage },
      ],
    };
  }

  function errors(i) {
    const has = () => (chart()?.series ?? []).filter((series) => (i === null || series.index === i) && series.errors !== undefined), now = () => has()[0]?.errors;
    const put = (values) => change({ errors: { series: i, now: values } });
    const name = () => (now() ? t(`error.${Object.keys(ERRORS).find((id) => ERRORS[id] === now().kind) ?? 'own'}`) : t('part.none'));
    return {
      id: 'chartErrors', isOff: () => !has().length, hint: 'hint.noErrors', value: name,
      page: () => [
        { id: 'errorKind', value: name, list: () => [{ id: 'error-none', name: t('part.none'), isOn: () => !now(), run: () => put(null) }, ...oneOf('error', ERRORS, (id) => t(`error.${id}`), () => now()?.kind, (kind) => put({ kind }))] },
        { id: 'errorValue', step: 1, min: 0, max: 1e9, isOff: () => typeof now()?.value !== 'number', value: () => now()?.value ?? undefined, set: (value) => put({ kind: now().kind, value }) },
      ],
    };
  }

  const hasForm = () => chart() && ['gap', 'hole', 'turn', 'view', 'dropLines'].some((key) => chart()[key] !== null);
  const form = {
    id: 'chartForm', isOff: () => !hasForm(), hint: 'hint.noForm', follows: () => chart()?.type,
    page() {
      const has = (key, ...parts) => (chart()[key] === null ? [] : parts);
      const isOn = (id) => ({ id, isOn: () => chart()?.[id], run: () => change({ [id]: !chart()[id] }) });
      const degrees = { step: 10, digits: 0, unit: '\u00b0' };
      const put = (key) => (value) => change({ [key]: value });
      return [
        ...has('gap', percent('barGap', () => chart()?.gap, put('gap'), { step: 10, max: 500 })), ...has('overlap', percent('barOverlap', () => chart()?.overlap, put('overlap'), { step: 10, min: -100 })),
        ...has('hole', percent('ringHole', () => chart()?.hole, put('hole'), { min: 10, max: 90 })), ...has('turn', { id: 'pieTurn', ...degrees, min: 0, max: 360, value: () => chart()?.turn, set: put('turn') }),
        ...has('view',
          { id: 'viewX', ...degrees, min: -90, max: 90, value: () => chart()?.view?.x, set: (x) => change({ view: { x } }) }, { id: 'viewY', ...degrees, min: 0, max: 360, value: () => chart()?.view?.y, set: (y) => change({ view: { y } }) },
          { id: 'viewStraight', isOn: () => chart()?.view?.straight, run: () => change({ view: { straight: !chart().view.straight } }) }),
        ...has('barsBetween', isOn('barsBetween')), ...has('dropLines', isOn('dropLines')), ...has('highLow', isOn('highLow')),
      ];
    },
  };

  // ---- the looks of its parts ----

  const lookOf = (name) => {
    if (!looks.has(name)) {
      const look = chart() && engine.chartPart(name);
      looks.set(name, look && { fill: readFill(look.fill), line: readLine(look.line) });
    }
    return looks.get(name);
  };
  function lookParts(name, { hasFill = () => true } = {}) {
    const fill = () => lookOf(name)?.fill ?? { kind: null, faint: 0 }, put = (look) => { engine.changeChartPart(name, look); forget(); };
    return [
      ...(hasFill() ? [{ id: 'partFill', value: () => fillName(fill()), follows: () => fill().kind, page: () => fillParts(['none', 'colour', 'gradient', 'pattern'], fill, (now) => put({ fill: toFill(now) }), engine) }] : []),
      linePart('partLine', () => lookOf(name)?.line, (line) => put({ line: toLine(line) })),
    ];
  }
  const look = (name, isOff) => ({ id: `look-${name}`, isOff: () => chart()?.isNew || isOff?.(), hint: 'hint.noSuchPart', page: () => lookParts(name) });

  function seriesParts(i) {
    const now = () => chart()?.series[i], name = `series:${i}`;
    const put = (what, value) => change({ [what]: { series: i, now: value } });
        return [
      ...lookParts(name, { hasFill: () => now().hasFill }),
      ...(now().points ? [
        { id: 'seriesPointForm', wraps: true, row: oneOf('points', POINTS, (id) => t(`points.${id}`), () => now()?.points?.symbol, (symbol) => put('points', { symbol })).map((part) => ({ ...part, text: part.name })) },
        { id: 'pointSize', step: 1, min: 2, max: 72, digits: 0, unit: t('unit.point'), isOff: () => now()?.points?.symbol === POINTS.none, value: () => now()?.points?.size, set: (size) => put('points', { size }) },
      ] : []),
      ...(now().smooth === null ? [] : [{ id: 'seriesSmooth', isOn: () => now()?.smooth, run: () => put('smooth', !now().smooth) }]),
      ...(now().apart === null ? [] : [percent('seriesApart', () => now()?.apart, (apart) => put('apart', apart), { max: 400 })]),
      {
        id: 'seriesPoints', isOff: () => !now()?.count, hint: 'hint.noSuchPart',
        page: () => Array.from({ length: Math.min(now().count, MOST_POINTS) }, (_, at) => ({
          id: `point-${at}`, name: numbers.categories()[at] || t('row.name', { number: at + 1 }), page: () => lookParts(`point:${i}:${at}`, { hasFill: () => now().hasFill }),
        })),
      },
      ...(now().canCombine ? [{ id: 'seriesType', value: () => chartName(now()?.type), list: () => chartChoices((type) => put('kind', type), (_, type) => now()?.type === type).filter(({ id }) => COMBINED.has(id)) }] : []),
      { id: 'seriesSecond', isOff: () => !now()?.canBeSecond, hint: 'hint.noSecond', isOn: () => now()?.second, run: () => put('second', !now().second) },
      trend(i), errors(i),
    ];
  }
  const series = {
    id: 'chartSeries', isOff: () => !chart()?.series.length, hint: 'hint.newChart', follows: () => `${chart()?.series.length} ${chart()?.type}`,
    page: () => (chart().series.length === 1 ? seriesParts(0) : chart().series.map(({ name }, i) => ({ id: `series-${i}`, name: name || t('series.name', { number: i + 1 }), follows: () => `${chart()?.series[i]?.type} ${chart()?.series.length}`, page: () => seriesParts(i) }))),
  };

  return [
    { id: 'chartItself', parts: [type, ...numbers.parts, styles, palettes, save] },
    { id: 'chartParts', parts: [title, axes, legend, chartLabels, chartTable, trend(null), errors(null), form] },
    { id: 'chartLooks', parts: [series, look('area'), look('plot'), look('title', () => !chart()?.title), look('legend', () => !chart()?.legend)] },
  ];
}
