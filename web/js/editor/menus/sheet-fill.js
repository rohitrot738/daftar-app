// Filling cells from the first of them, numbers and dates that go on, and clearing cells.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { numberOf } from '../parts.js';
import { oneOf } from './small-parts.js';

/** @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells */
export function fillParts(engine, cells) {
  const { api, Asc } = engine, { c_oAscFillType: FILL, c_oAscSeriesInType: IN, c_oAscCleanOptions: CLEAR } = Asc;
  const KINDS = { linear: Asc.c_oAscSeriesType.linear, growth: Asc.c_oAscSeriesType.growth, date: Asc.c_oAscSeriesType.date, autoFill: Asc.c_oAscSeriesType.autoFill };
  const UNITS = { day: Asc.c_oAscDateUnitType.day, weekday: Asc.c_oAscDateUnitType.weekday, month: Asc.c_oAscDateUnitType.month, year: Asc.c_oAscDateUnitType.year };
  const CLEARS = { all: CLEAR.All, looks: CLEAR.Format, content: CLEAR.Text, comments: CLEAR.Comments, links: CLEAR.Hyperlinks };
  let series = {};

  function begin() {
    const found = api.asc_GetSeriesSettings();
    series = { goesDown: found.asc_getSeriesIn() === IN.columns, kind: found.asc_getType() ?? KINDS.linear, unit: found.asc_getDateUnit() ?? UNITS.day, isGuessed: false, step: String(found.asc_getStepValue() ?? 1), stop: '' };
  }
  const put = (part) => { series = { ...series, ...part }; };
  const isDate = () => series.kind === KINDS.date;
  const isOwn = () => series.kind !== KINDS.autoFill && !series.isGuessed; // the person says how it goes on
  const kindName = (id) => t(`series.${id}`), unitName = (id) => t(`series.${id}`);
  const nameOf = (values, value) => Object.keys(values).find((id) => values[id] === value);

  function make() {
    const step = numberOf(series.step), stop = isDate() ? engine.dayNumber(series.stop) : numberOf(series.stop);
    if (isOwn() && step === null) return toast(t('seriesNoStep'));
    if (isOwn() && series.stop.trim() && stop === null) return toast(t('seriesNoStop'));
    if ((stop === null || !isOwn()) && engine.needsLastNumber(series.goesDown)) return toast(t('seriesNoEnd'));
    const all = api.asc_GetSeriesSettings();
    all.asc_setSeriesIn(series.goesDown ? IN.columns : IN.rows);
    all.asc_setType(series.kind);
    all.asc_setDateUnit(series.unit);
    all.asc_setTrend(series.isGuessed);
    if (isOwn()) all.asc_setStepValue(step);
    all.asc_setStopValue(isOwn() ? stop : null);
    api.asc_FillCells(FILL.series, all);
  }
  const way = (id, icon, type) => ({ id, ...icon, run: cells(() => api.asc_FillCells(type)) });
  return [
    { id: 'fillCells', row: [way('fillDown', { icon: 'arrow-down' }, FILL.fillDown), way('fillRight', { icon: 'arrow-right' }, FILL.fillRight), way('fillUp', { icon: 'arrow-up' }, FILL.fillUp), way('fillLeft', { icon: 'arrow-left' }, FILL.fillLeft)] },
    {
      id: 'series', opens: begin, follows: isDate,
      page: () => [
        { id: 'seriesIn', row: [{ id: 'seriesIn-columns', text: t('series.down'), name: t('series.down'), isOn: () => series.goesDown, run: () => put({ goesDown: true }) }, { id: 'seriesIn-rows', text: t('series.right'), name: t('series.right'), isOn: () => !series.goesDown, run: () => put({ goesDown: false }) }] },
        { id: 'seriesKind', value: () => kindName(nameOf(KINDS, series.kind)), list: () => oneOf('seriesKind', KINDS, kindName, () => series.kind, (kind) => put({ kind, isGuessed: false })) },
        { id: 'seriesUnit', isOff: () => !isDate(), hint: 'hint.seriesDates', value: () => unitName(nameOf(UNITS, series.unit)), list: () => oneOf('seriesUnit', UNITS, unitName, () => series.unit, (unit) => put({ unit })) },
        { id: 'seriesTrend', isOff: () => ![KINDS.linear, KINDS.growth].includes(series.kind), hint: 'hint.seriesNumbers', isOn: () => series.isGuessed, run: () => put({ isGuessed: !series.isGuessed }) },
        { id: 'seriesStep', field: 'text', isOff: () => !isOwn(), value: () => series.step, set: (step) => put({ step }) },
        { id: 'seriesStop', field: isDate() ? 'date' : 'text', isOff: () => !isOwn(), value: () => series.stop, set: (stop) => put({ stop }) },
        { id: 'seriesMake', icon: 'check', returns: true, run: cells(make) },
      ],
    },
    { id: 'clearCells', value: () => '', list: () => oneOf('clearCells', CLEARS, (id) => t(`clear.${id}`), () => null, cells((what) => api.asc_emptyCells(what))) },
  ];
}
