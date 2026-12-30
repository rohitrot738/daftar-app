// Pivot tables: the page that makes one, and the menu "pivot" that is there while one of its cells is chosen.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { withoutDollars } from '../cell-names.js';
import { filterPage } from './sheet-filter.js';
import { oneOf } from './small-parts.js';
import { wordsPage } from './words.js';

const AREAS = ['rows', 'columns', 'values', 'filters'];
const VALUES = -2; // the number of the "field" that stands for the names of several values
const same = (...ids) => Object.fromEntries(ids.map((id) => [id, id]));
const COUNTS = same('sum', 'count', 'average', 'most', 'least', 'product', 'numbers', 'spread', 'spreadAll', 'variance', 'varianceAll'); // as in Excel
const SHOWN = same('plain', 'ofTotal', 'ofColumn', 'ofRow', 'percentOf', 'ofParentRow', 'ofParentColumn', 'ofParent', 'difference', 'percentMore', 'running', 'runningPercent', 'rankUp', 'rankDown', 'index');
const WITH_FIELD = ['percentOf', 'difference', 'percentMore', 'running', 'runningPercent', 'rankUp', 'rankDown', 'ofParent'], WITH_ITEM = ['percentOf', 'difference', 'percentMore'];
const LAYOUTS = same('compact', 'outline', 'table'), SUMS = same('none', 'top', 'bottom'), SUBTOTALS = same('auto', 'none', 'own');
const TOTALS = { both: [true, true], below: [true, false], beside: [false, true], none: [false, false] }; // the row below, the column beside
const FORMATS = { general: 'General', whole: '#,##0', number: '#,##0.00', money: '[$₹-4009]#,##0.00', percent: '0.00%', date: 'dd/mm/yyyy' };
const KINDS = ['Light', 'Medium', 'Dark'];

/** Says why the engine would not take these cells. @returns {boolean} */
function isRefused(problem) {
  if (problem) toast(t(`pivotProblem.${problem}`));
  return Boolean(problem);
}
const cellsPart = (id, value, set, more) => ({ id, field: 'text', late: true, picks: true, value: () => withoutDollars(value()), set: (text) => { if (text !== withoutDollars(value())) set(withoutDollars(text)); }, ...more });

export function newPivotPart(engine) {
  let cells = '', place = '', isApart = true;
  return {
    id: 'pivot',
    opens() { cells = engine.pivotCells(); place = ''; isApart = true; },
    follows: () => isApart,
    page: () => [
      { note: t('pivot.note') },
      cellsPart('pivotData', () => cells, (text) => { cells = text; }),
      { id: 'pivotApart', isOn: () => isApart, run: () => { isApart = !isApart; } },
      ...(isApart ? [] : [cellsPart('pivotPlace', () => place, (text) => { place = text; })]),
      {
        id: 'pivotMake', icon: 'check', isOff: () => !cells || !(isApart || place), hint: 'hint.pivotCells',
        run: () => { if (!isRefused(engine.pivotProblem(cells, isApart ? null : place))) engine.addPivot(cells, isApart ? null : place); },
      },
    ],
  };
}

function designName(name) {
  const [, kind, number] = name?.match(/^PivotStyle(Light|Medium|Dark)(\d+)$/) ?? [];
  return kind ? t(`tableDesign.${kind}`, { number }) : name || t('part.none');
}

/** @param {object} newSlicer  a part */
export function pivotMenu(engine, cells, newSlicer) {
  const now = () => engine.pivot();
  const change = cells((wanted) => engine.changePivot(wanted)), changeLook = cells((wanted) => engine.changePivotLook(wanted));
  const nameOf = (index) => (index === VALUES ? t('pivot.names') : now().fields[index].name);
  const standsIn = (area, place) => { const one = now()?.[area][place]; return area === 'values' ? one?.field : one; };
  const nameAt = (area, place) => (area === 'values' ? now().values[place].name : nameOf(standsIn(area, place)));
  const all = ({ pivot }) => JSON.stringify([pivot?.rows, pivot?.columns, pivot?.values, pivot?.filters, pivot?.fields]);

  // ---- one field in one of the four areas ----

  /**
   * Its items in groups: dates by month and year, numbers in steps, others as they are chosen.
   * @param {() => number} index  @param {(field: number) => void} moved  the field has another place now
   */
  function groupPart(index, moved) {
    const PARTS = ['years', 'quarters', 'months', 'days', 'hours', 'minutes', 'seconds'], known = () => engine.pivotGroup(index());
    let wanted = null, chosen = new Set();
    const isWhole = ({ kind, parts, step, from, to }) => (kind === 'date' ? parts.length > 0 && from !== '' && to !== '' && from < to : [step, from, to].every((text) => text !== '' && Number.isFinite(Number(text))) && Number(step) > 0 && Number(from) < Number(to));
    const make = cells(() => {
      const before = known(), changed = Object.fromEntries(['from', 'to'].filter((key) => wanted[key] !== before[key]).map((key) => [key, wanted[key]]));
      moved(engine.groupPivot(index(), { ...changed, step: Number(wanted.step), ...(wanted.kind === 'date' && { parts: wanted.parts }) }));
    });
    const put = (key, field) => ({ field, value: () => wanted[key], set: (text) => { wanted = { ...wanted, [key]: text }; } });
    const byDays = () => wanted.parts.length === 1 && wanted.parts[0] === 'days';
    return {
      id: 'pivotGroup', value: () => (field().isGrouped ? t('pivot.filtered') : t('part.none')),
      opens() { const { kind, parts, step, from, to } = known(); wanted = { kind, parts, step: String(step), from, to }; chosen = new Set(); },
      follows: () => { const group = known(); return group && JSON.stringify([group, wanted.parts]); },
      page() {
        const group = known();
        if (!group) return [{ note: t('pivot.gone') }];
        const { kind, items, isGrouped } = group;
        if (kind === 'text') {
          const groups = () => items.filter(({ item, isGroup }) => isGroup && chosen.has(item)).map(({ item }) => item);
          return [
            { note: t('pivot.groupNote') },
            ...items.map(({ item, name }) => ({ id: `pivotGroupItem-${item}`, name, isOn: () => chosen.has(item), run() { if (!chosen.delete(item)) chosen.add(item); } })),
            { id: 'pivotGroupMake', icon: 'fold', isOff: () => chosen.size < 2, hint: 'hint.pivotGroup', returns: true, run: cells(() => moved(engine.groupPivot(index(), { items: [...chosen] }))) },
            ...(isGrouped ? [{ id: 'pivotUngroup', icon: 'zoom-in', isOff: () => !groups().length, hint: 'hint.pivotUngroup', returns: true, run: cells(() => moved(engine.ungroupPivot(index(), groups()))) }] : []),
          ];
        }
        return [
          ...(kind === 'date' ? PARTS.map((part) => ({ id: `pivotPart-${part}`, name: t(`pivotPart.${part}`), isOn: () => wanted.parts.includes(part), run() { const { parts } = wanted; wanted = { ...wanted, parts: parts.includes(part) ? parts.filter((one) => one !== part) : [...parts, part] }; } })) : []),
          ...(kind === 'number' || byDays() ? [{ id: 'pivotStep', ...put('step', 'number'), name: kind === 'date' ? t('pivot.stepDays') : t('tool.pivotStep') }] : []),
          { id: 'pivotFrom', ...put('from', kind === 'date' ? 'date' : 'number') }, { id: 'pivotUntil', ...put('to', kind === 'date' ? 'date' : 'number') },
          { id: 'pivotGroupMake', icon: 'fold', isOff: () => !isWhole(wanted), hint: 'hint.pivotSteps', returns: true, run: make },
          ...(isGrouped ? [{ id: 'pivotUngroup', icon: 'zoom-in', returns: true, run: cells(() => moved(engine.ungroupPivot(index()))) }] : []),
        ];
      },
    };
    function field() { return engine.pivotField(index()) ?? {}; }
  }

  /** A page that goes with its field when that moves. */
  function fieldPart(startArea, startPlace) {
    let area = startArea, place = startPlace, isOut = false;
    const index = () => standsIn(area, place), value = () => now().values[place];
    const field = () => engine.pivotField(index());
    const changeField = cells((wanted) => engine.changePivotField(index(), wanted)), changeValue = cells((wanted) => engine.changePivotValue(place, wanted));
    const shift = cells((by) => { engine.shiftPivotField(area, place, place + by); place += by; });
    const move = cells((to) => {
      const before = now()[to].length;
      engine.movePivotField(area, place, to);
      if (now()[to].length > before) { area = to; place = now()[to].length - 1; if (index() === VALUES) place -= 1; }
    });
    const order = {
      id: 'pivotOrder',
      row: [
        { id: 'pivotUp', icon: 'arrow-up', isOff: () => place < 1, hint: 'hint.noFieldThere', run: () => shift(-1) },
        { id: 'pivotDown', icon: 'arrow-down', isOff: () => place >= (now()?.[area].length ?? 0) - 1, hint: 'hint.noFieldThere', run: () => shift(1) },
      ],
    };
    const areas = (allowed) => ({ id: 'pivotTo', row: allowed.map((to) => ({ id: `pivotTo-${to}`, name: t(`pivotArea.${to}`), text: t(`pivotArea.${to}`), isOn: () => area === to, run: () => { if (to !== area) move(to); } })) });
    const out = { id: 'pivotOut', icon: 'trash', returns: true, run: cells(() => { isOut = true; engine.removePivotField(area, place); }) };
    const name = (value, put) => ({ id: 'pivotFieldName', field: 'text', late: true, value, set: (text) => { if (text.trim() && text.trim() !== value()) put({ name: text.trim() }); } });

    function valueParts() {
      const { shown, against } = value();
      const fields = [...now().rows, ...now().columns].filter((index) => index !== VALUES);
      const show = (shown) => changeValue({ shown, ...(WITH_FIELD.includes(shown) && { against: fields.includes(value().against) ? value().against : fields.at(-1) ?? 0 }), ...(WITH_ITEM.includes(shown) && { item: 'previous' }) });
      const items = () => [{ name: t('pivot.previous'), item: 'previous' }, { name: t('pivot.next'), item: 'next' }, ...engine.pivotItems(against)];
      return [
        name(() => value().name, changeValue),
        { id: 'pivotBy', value: () => t(`pivotBy.${value().by}`), list: () => oneOf('pivotBy', COUNTS, (id) => t(`pivotBy.${id}`), () => value().by, (by) => changeValue({ by })) },
        { id: 'pivotShown', value: () => t(`pivotShown.${value().shown}`), list: () => oneOf('pivotShown', SHOWN, (id) => t(`pivotShown.${id}`), () => value().shown, show) },
        ...(WITH_FIELD.includes(shown) ? [{ id: 'pivotAgainst', value: () => nameOf(value().against), list: () => fields.map((index) => ({ id: `pivotAgainst-${index}`, name: nameOf(index), isOn: () => value().against === index, run: () => changeValue({ against: index, ...(WITH_ITEM.includes(shown) && { item: 'previous' }) }) })) }] : []),
        ...(WITH_ITEM.includes(shown) ? [{ id: 'pivotItem', value: () => items().find(({ item }) => item === value().item)?.name ?? '', list: () => items().map(({ name, item }) => ({ id: `pivotItem-${item}`, name, isOn: () => value().item === item, run: () => changeValue({ item }) })) }] : []),
        { id: 'pivotCode', value: () => { const id = Object.keys(FORMATS).find((id) => FORMATS[id] === value().code); return id ? t(`pivotCode.${id}`) : value().code; }, list: () => oneOf('pivotCode', FORMATS, (id) => t(`pivotCode.${id}`), () => value().code, (code) => changeValue({ code })) },
      ];
    }
    const group = groupPart(index, (field) => { place = now()[area].indexOf(field); isOut = place < 0; });
    const filter = () => ({ ...filterPage(engine, cells), id: 'pivotFilter', opens: () => engine.filterPivot(index()), value: () => (field()?.isFiltered ? t('pivot.filtered') : t('part.none')) });
    function headParts() {
      const own = () => field().ownSubtotals;
      const ways = () => [
        { id: 'pivotSort-none', name: t('pivotSort.none'), way: 'none', by: null }, { id: 'pivotSort-up', name: t('pivotSort.up'), way: 'up', by: null }, { id: 'pivotSort-down', name: t('pivotSort.down'), way: 'down', by: null },
        ...now().values.flatMap(({ name }, by) => [{ id: `pivotSort-${by}-up`, name: t('pivotSort.byUp', { name }), way: 'up', by }, { id: `pivotSort-${by}-down`, name: t('pivotSort.byDown', { name }), way: 'down', by }]),
      ];
      const isSorted = ({ way, by }) => field().sort === way && field().sortBy === by;
      return [
        name(() => field().name, changeField),
        { id: 'pivotSort', value: () => ways().find(isSorted)?.name ?? '', list: () => ways().map((one) => ({ id: one.id, name: one.name, isOn: () => isSorted(one), run: cells(() => engine.sortPivot(index(), one.way, one.by)) })) },
        filter(), group,
        { id: 'pivotOpen', isOn: () => !field()?.isClosed, isOff: () => place >= (now()?.[area].filter((one) => one !== VALUES).length ?? 0) - 1, hint: 'hint.pivotLast', run: cells(() => engine.openPivotField(index(), field().isClosed)) },
        {
          id: 'pivotSubtotal', value: () => t(`pivotSubtotal.${field().subtotals}`),
          list: () => oneOf('pivotSubtotal', SUBTOTALS, (id) => t(`pivotSubtotal.${id}`), () => field().subtotals, (kind) => changeField({ subtotals: kind === 'own' ? ['sum'] : kind })),
        },
        ...(field().subtotals === 'own' ? Object.keys(COUNTS).map((id) => ({
          id: `pivotOwn-${id}`, name: t(`pivotBy.${id}`), isOn: () => own()?.includes(id), isOff: () => own()?.length === 1 && own().includes(id), hint: 'hint.pivotOwn',
          run: () => changeField({ subtotals: own().includes(id) ? own().filter((one) => one !== id) : [...own(), id] }),
        })) : []),
        ...(area === 'rows' ? [
          { id: 'pivotFieldLayout', value: () => t(`pivotLayout.${field().layout}`), list: () => oneOf('pivotFieldLayout', LAYOUTS, (id) => t(`pivotLayout.${id}`), () => field().layout, (layout) => changeField({ layout })) },
          { id: 'pivotRepeat', isOn: () => field()?.repeats, isOff: () => field()?.layout === 'compact', hint: 'hint.pivotCompact', run: () => changeField({ repeats: !field().repeats }) },
          { id: 'pivotBlank', isOn: () => field()?.hasBlanks, run: () => changeField({ hasBlanks: !field().hasBlanks }) },
        ] : []),
        { id: 'pivotEmpty', isOn: () => field()?.hasEmpty, run: () => changeField({ hasEmpty: !field().hasEmpty }) },
      ];
    }
    return {
      id: `pivot${area[0].toUpperCase()}${area.slice(1)}-${place}`, name: nameAt(area, place), title: () => nameAt(area, place), travels: true,
      follows: (state) => { const known = index() ?? null; return isOut || known === null ? null : JSON.stringify([area, place, known === VALUES || area === 'values' ? value() : field()?.subtotals, field()?.name, field()?.isFiltered, field()?.isGrouped]) + all(state); },
      page() {
        if (isOut || index() === undefined) return [{ note: t('pivot.gone') }];
        if (index() === VALUES) return [{ note: t('pivot.namesNote') }, order, areas(['rows', 'columns'])];
        return [...(area === 'values' ? valueParts() : area === 'filters' ? [name(() => field().name, changeField), filter()] : headParts()), order, areas(AREAS), out];
      },
    };
  }

  // ---- the areas ----

  function areaPart(id, area) {
    const names = ({ pivot }) => (pivot ? pivot[area].map((_, place) => nameAt(area, place)).join(', ') : '');
    return {
      id, value: names, follows: all, travels: true,
      page: () => [
        { note: t(`pivotNote.${area}`) },
        ...now()[area].map((_, place) => fieldPart(area, place)),
        {
          id: 'pivotAdd', value: () => '',
          list: () => now().fields.map(({ name }, index) => ({ id: `pivotAdd-${index}`, name, index })).filter(({ index }) => area === 'values' || !now()[area].includes(index))
            .map(({ id, name, index }) => ({ id, name, run: cells(() => engine.putPivotField(index, area)) })),
        },
      ],
    };
  }
  const fields = {
    id: 'pivotFields', travels: true, follows: all, value: ({ pivot }) => (pivot ? t('pivot.used', { used: pivot.fields.filter(({ isUsed }) => isUsed).length, all: pivot.fields.length }) : ''),
    page: () => [{ note: t('pivot.fields') }, ...now().fields.map(({ name }, index) => ({ id: `pivotField-${index}`, name, isOn: ({ pivot }) => pivot?.fields[index]?.isUsed, run: cells(({ pivot }) => engine.togglePivotField(index, !pivot.fields[index].isUsed)) }))],
  };
  const here = {
    id: 'pivotHere', isOff: ({ pivot }) => !pivot?.here, hint: 'hint.pivotHere', value: ({ pivot }) => (pivot?.here ? nameAt(pivot.here.area, pivot.here.place) : ''), icon: 'pencil',
    leadsTo: ({ pivot }) => fieldPart(pivot.here.area, pivot.here.place),
  };

  // ---- the whole table ----

  const design = {
    id: 'pivotDesign', value: ({ pivot }) => (pivot ? designName(pivot.design) : ''),
    page() {
      const names = engine.pivotDesigns();
      const row = (id, names) => ({ id: `tableDesigns.${id}`, wraps: true, row: names.map((name) => ({ id: `pivotDesign-${name}`, name: designName(name), image: () => engine.pivotPicture(name), isOn: ({ pivot }) => pivot?.design === name, run: () => changeLook({ design: name }) })) });
      const own = names.filter((name) => !KINDS.some((kind) => name.startsWith(`PivotStyle${kind}`)));
      return [
        { row: [{ id: 'pivotDesign-none', icon: 'circle-off', name: t('part.none'), isOn: ({ pivot }) => !pivot?.design, run: () => changeLook({ design: null }) }] },
        ...(own.length ? [row('own', own)] : []),
        ...KINDS.map((kind) => row(kind, names.filter((name) => name.startsWith(`PivotStyle${kind}`)).sort((a, b) => a.match(/\d+/) - b.match(/\d+/)))),
      ];
    },
  };
  const lookPart = (id, key) => ({ id, isOn: ({ pivot }) => pivot?.[key], run: ({ pivot }) => changeLook({ [key]: !pivot[key] }) });
  const part = (id, key, more) => ({ id, isOn: ({ pivot }) => pivot?.[key], run: ({ pivot }) => change({ [key]: !pivot[key] }), ...more });
  const totals = ({ pivot }) => Object.keys(TOTALS).find((id) => TOTALS[id][0] === pivot?.totalRows && TOTALS[id][1] === pivot?.totalColumns);
  const setSource = cells((text) => { if (!isRefused(engine.pivotProblem(text, null))) change({ cells: text }); });

  return {
    id: 'pivot', isShown: (now) => Boolean(now.pivot),
    groups: [
      { id: 'pivotFields', parts: [here, fields, areaPart('pivotRows', 'rows'), areaPart('pivotColumns', 'columns'), areaPart('pivotValues', 'values'), areaPart('pivotFilters', 'filters')] },
      {
        id: 'pivotLook',
        parts: [
          design, lookPart('pivotHeads', 'heads'), lookPart('pivotTopHeads', 'topHeads'), lookPart('pivotBandedRows', 'bandedRows'), lookPart('pivotBandedColumns', 'bandedColumns'),
          { id: 'pivotLayout', value: ({ pivot }) => (pivot ? t(`pivotLayout.${pivot.layout}`) : ''), list: () => oneOf('pivotLayout', LAYOUTS, (id) => t(`pivotLayout.${id}`), () => now()?.layout, (layout) => change({ layout })) },
          { id: 'pivotSums', value: ({ pivot }) => (pivot ? t(`pivotSums.${pivot.subtotals}`) : ''), list: () => oneOf('pivotSums', SUMS, (id) => t(`pivotSums.${id}`), () => now()?.subtotals, (subtotals) => change({ subtotals })) },
          {
            id: 'pivotTotals', value: (state) => (state.pivot ? t(`pivotTotals.${totals(state)}`) : ''),
            list: () => Object.entries(TOTALS).map(([id, [totalRows, totalColumns]]) => ({ id: `pivotTotals-${id}`, name: t(`pivotTotals.${id}`), isOn: (state) => totals(state) === id, run: () => change({ totalRows, totalColumns }) })),
          },
          part('pivotRepeats', 'repeats', { isOff: ({ pivot }) => pivot?.layout === 'compact', hint: 'hint.pivotCompact' }), part('pivotBlanks', 'hasBlanks'), part('pivotButtons', 'hasButtons'),
        ],
      },
      {
        id: 'pivotNumbers',
        parts: [
          { id: 'pivotRefresh', icon: 'refresh', run: cells(() => engine.refreshPivot(false)) },
          { id: 'pivotRefreshAll', icon: 'refresh-dot', run: cells(() => engine.refreshPivot(true)) },
          cellsPart('pivotSource', () => now()?.cells ?? '', setSource),
          { id: 'pivotDetails', icon: 'zoom-in', isOff: ({ pivot }) => !pivot?.hasDetails, hint: 'hint.pivotNumber', run: cells(() => engine.api.asc_pivotShowDetails()) },
          { id: 'pivotItemOpen', icon: 'fold', isOff: ({ pivot }) => !pivot?.canOpen, hint: 'hint.pivotItem', run: cells(() => engine.openPivotItem()) },
        ],
      },
      {
        id: 'pivotAll',
        parts: [
          { id: 'pivotName', field: 'text', late: true, value: ({ pivot }) => pivot?.name, set: (text) => { if (text.trim() && text.trim() !== now().name) change({ name: text.trim() }); } },
          newSlicer,
          wordsPage('pivotWords', () => now() ?? { title: '', words: '' }, change),
          { id: 'pivotChoose', icon: 'select-all', run: cells(() => engine.choosePivot()) },
          { id: 'pivotClear', icon: 'eraser', run: cells(() => engine.emptyPivot()) },
          { id: 'pivotRemove', icon: 'trash', run: cells(() => engine.removePivot()) },
        ],
      },
    ],
  };
}
