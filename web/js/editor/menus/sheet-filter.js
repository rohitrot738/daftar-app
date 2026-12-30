// The page of a filter: for a column with a button in its first row, and for a field of a pivot table. engine.filter() says which one is meant.
import { getLanguage, t } from '../../strings.js';
import { oneOf } from './small-parts.js';

const MOST = 200; // so many values stand on the page, the others are found by their name
const MANY = 8; // more than this need a search
const TEXTS = ['contains', 'containsNot', 'is', 'isNot', 'begins', 'beginsNot', 'ends', 'endsNot'], NUMBERS = ['is', 'isNot', 'more', 'atLeast', 'less', 'atMost', 'between', 'outside'], DATES = ['less', 'more', 'atMost', 'atLeast', 'between'];
const DAYS = ['today', 'yesterday', 'tomorrow', 'thisWeek', 'lastWeek', 'nextWeek', 'thisMonth', 'lastMonth', 'nextMonth', 'thisQuarter', 'lastQuarter', 'nextQuarter', 'thisYear', 'lastYear', 'nextYear', 'untilToday',
  ...Array.from({ length: 12 }, (_, i) => `month${i + 1}`), ...Array.from({ length: 4 }, (_, i) => `quarter${i + 1}`)];
const AVERAGES = ['aboveAverage', 'belowAverage'], ENDS = ['top', 'bottom'], WITH_TWO = ['between', 'outside'];
const LETTERS = [{ id: 'filterUp', icon: 'sort-ascending-letters', way: 'up' }, { id: 'filterDown', icon: 'sort-descending-letters', way: 'down' }], NUMERALS = [{ id: 'filterUp', icon: 'sort-ascending-numbers', way: 'up' }, { id: 'filterDown', icon: 'sort-descending-numbers', way: 'down' }];
const same = (ids) => Object.fromEntries(ids.map((id) => [id, id]));

/** What can be asked of this column. @param {boolean} hasSums  of a sum in the pivot table, and not of the names */
function asksFor({ kind, isPivot }, hasSums) {
  if (hasSums) return [...NUMBERS, ...ENDS];
  if (kind === 'date') return [...DATES, 'period'];
  if (kind === 'number') return [...NUMBERS, ...ENDS, ...AVERAGES];
  return isPivot ? [...TEXTS, ...NUMBERS.slice(2)] : TEXTS;
}

/** The filter as the page about rules has it: {by, is, first, second, period, count, unit, also, alsoIs, alsoFirst}. */
function ruleOf({ kind, way, rules, isAnd, period, best, by }) {
  const rule = { by, is: kind === 'date' && by < 0 ? 'less' : kind === 'text' && by < 0 ? 'contains' : 'more', first: '', second: '', period: 'thisMonth', count: 10, unit: 'items', also: 'none', alsoIs: 'less', alsoFirst: '' };
  if (way === 'best') return { ...rule, is: best.isTop ? 'top' : 'bottom', count: best.count, unit: best.unit };
  if (way === 'period') return AVERAGES.includes(period) ? { ...rule, is: period } : { ...rule, is: 'period', period };
  if (way !== 'rule') return rule;
  const [one, other] = rules;
  if (!other) return { ...rule, is: one.is, first: one.value };
  if (one.is === 'atLeast' && other.is === 'atMost' && isAnd) return { ...rule, is: 'between', first: one.value, second: other.value };
  if (one.is === 'less' && other.is === 'more' && !isAnd) return { ...rule, is: 'outside', first: one.value, second: other.value };
  return { ...rule, is: one.is, first: one.value, also: isAnd ? 'and' : 'or', alsoIs: other.is, alsoFirst: other.value };
}
/** The same for the engine. */
function toEngine({ by, is, first, second, period, count, unit, also, alsoIs, alsoFirst }) {
  if (ENDS.includes(is)) return { best: { count, isTop: is === 'top', unit }, by };
  if (AVERAGES.includes(is)) return { period: is };
  if (is === 'period') return { period };
  if (is === 'between') return { rules: [{ is: 'atLeast', value: first }, { is: 'atMost', value: second }], isAnd: true, by };
  if (is === 'outside') return { rules: [{ is: 'less', value: first }, { is: 'more', value: second }], isAnd: false, by };
  return { rules: [{ is, value: first }, ...(also === 'none' ? [] : [{ is: alsoIs, value: alsoFirst }])], isAnd: also === 'and', by };
}

export function filterPage(engine, cells) {
  const now = () => engine.filter();
  const set = cells((wanted) => engine.setFilter(wanted));
  let draft = null; // the values with a tick, while there is none: a filter that shows nothing is not made
  let search = '', takesMany = false, last = null, version = 0;

  const isShown = (i) => (draft ? draft.has(i) : Boolean(now()?.values[i]?.isShown));
  const areShown = (numbers) => numbers.length > 0 && numbers.every(isShown);
  function show(numbers) {
    draft = numbers.length ? null : new Set();
    if (numbers.length) set({ shown: [...numbers].sort((a, b) => a - b), takesMany });
  }
  function toggle(numbers) {
    const isIn = areShown(numbers), rest = now().values.map((_, i) => i).filter((i) => isShown(i) && !numbers.includes(i));
    show(isIn ? rest : [...rest, ...numbers]);
  }
  const nameOf = ({ text }) => text || t('filter.blank');
  const ticks = (id, numbers) => ({ id, isOn: () => areShown(numbers), run: () => toggle(numbers) });
  const tick = (i) => ({ ...ticks(`filterValue-${i}`, [i]), name: nameOf(now().values[i]) });

  /** Dates by their months: a page for each. */
  function months(numbers) {
    const { values } = now(), found = new Map();
    for (const i of numbers) {
      const { year, month } = values[i], id = `${year}-${month}`;
      if (!found.has(id)) found.set(id, []);
      found.get(id).push(i);
    }
    return [...found].map(([id, days]) => {
      const [year, month] = id.split('-').map(Number);
      return {
        id: `filterMonth-${id}`, name: new Date(year, month, 1).toLocaleDateString(`${getLanguage()}-IN`, { month: 'long', year: 'numeric' }), value: () => t('filter.some', { some: days.filter(isShown).length, all: days.length }),
        page: () => [ticks('filterDays', days), ...days.map(tick)],
      };
    });
  }

  // ---- by a rule ----

  function rulePart() {
    let rule;
    const change = (more) => () => { rule = { ...rule, ...more }; };
    const hasSums = () => rule.by >= 0, isDate = () => now()?.kind === 'date' && !hasSums();
    const names = (id) => (isDate() ? t(`filterDate.${id}`) : t(`filterIs.${id}`));
    const list = (id, value, ids, put) => ({ id, value, list: () => ids().map((one) => ({ id: `${id}-${one}`, name: names(one), isOn: () => value() === names(one), run: change(put(one)) })) });
    const field = (id, key) => ({ id, field: isDate() ? 'date' : 'text', value: () => rule[key], set: (text) => { rule[key] = text; } });
    const isWhole = () => (['period', ...ENDS, ...AVERAGES].includes(rule.is) || (rule.first !== '' && (!WITH_TWO.includes(rule.is) || rule.second !== '') && (rule.also === 'none' || rule.alsoFirst !== '')));
    const units = () => (now().isPivot ? ['items', 'percent', 'sum'] : ['items', 'percent']);
    return {
      id: 'filterRule', opens() { rule = ruleOf(now()); },
      value: () => { const filter = now(); return filter && ['rule', 'best', 'period'].includes(filter.way) ? t('filter.isOn') : t('part.none'); },
      follows: () => (now() ? JSON.stringify([rule.by, rule.is, rule.also]) : null),
      page() {
        const filter = now();
        if (!filter) return [{ note: t('filter.gone') }];
        const by = ['names', ...filter.sums.map((_, i) => String(i))], nameBy = (id) => (id === 'names' ? t('filter.names') : filter.sums[id]);
        return [
          ...(filter.sums.length ? [{ id: 'filterBy', value: () => nameBy(hasSums() ? rule.by : 'names'), list: () => by.map((id) => ({ id: `filterBy-${id}`, name: nameBy(id), isOn: () => rule.by === (id === 'names' ? -1 : Number(id)), run() { rule = { ...rule, by: id === 'names' ? -1 : Number(id) }; const asks = asksFor(filter, hasSums()); if (!asks.includes(rule.is)) rule.is = asks[0]; } })) }] : []),
          list('filterIs', () => names(rule.is), () => asksFor(filter, hasSums()), (is) => ({ is })),
          ...(rule.is === 'period' ? [{ id: 'filterPeriod', value: () => t(`filterPeriod.${rule.period}`), list: () => DAYS.map((period) => ({ id: `filterPeriod-${period}`, name: t(`filterPeriod.${period}`), isOn: () => rule.period === period, run: change({ period }) })) }]
            : ENDS.includes(rule.is) ? [
              { id: 'filterCount', step: 1, min: 1, max: 500, digits: 0, value: () => rule.count, set: (count) => change({ count })() },
              { id: 'filterUnit', value: () => t(`filterUnit.${rule.unit}`), list: () => oneOf('filterUnit', same(units()), (id) => t(`filterUnit.${id}`), () => rule.unit, (unit) => change({ unit })()) },
            ]
              : AVERAGES.includes(rule.is) ? []
                : WITH_TWO.includes(rule.is) ? [{ ...field('filterFirst', 'first'), name: t('filter.from') }, field('filterSecond', 'second')] : [field('filterFirst', 'first')]),
          ...(!filter.isPivot && [...TEXTS, 'more', 'atLeast', 'less', 'atMost'].includes(rule.is) ? [
            { id: 'filterAlso', value: () => t(`filterAlso.${rule.also}`), list: () => oneOf('filterAlso', same(['none', 'and', 'or']), (id) => t(`filterAlso.${id}`), () => rule.also, (also) => change({ also })()) },
            ...(rule.also === 'none' ? [] : [list('filterAlsoIs', () => names(rule.alsoIs), () => asksFor(filter, false).filter((id) => [...TEXTS, 'more', 'atLeast', 'less', 'atMost'].includes(id)), (alsoIs) => ({ alsoIs })), field('filterAlsoFirst', 'alsoFirst')]),
          ] : []),
          { id: 'filterApply', icon: 'check', isOff: () => !isWhole(), hint: 'hint.filterValue', returns: true, run: () => { draft = null; set(toEngine(rule)); } },
        ];
      },
    };
  }

  // ---- by a colour ----

  const colourPart = {
    id: 'filterColour', value: () => (now()?.way === 'colour' ? t('filter.isOn') : t('part.none')),
    page() {
      const { cellColours, fontColours } = now() ?? { cellColours: [], fontColours: [] };
      const row = (id, colours, isFont) => ({ id, wraps: true, row: colours.map((hex) => ({
        id: `${id}-${hex ?? 'none'}`, name: hex ?? t('part.none'), ...(hex ? { swatch: `#${hex}` } : { icon: 'circle-off' }),
        isOn: () => { const colour = now()?.colour; return Boolean(colour) && colour.isFont === isFont && colour.hex === hex; }, run: () => { draft = null; set({ colour: { isFont, hex } }); },
      })) });
      return [...(cellColours.length ? [row('filterCell', cellColours, false)] : []), ...(fontColours.length ? [row('filterFont', fontColours, true)] : [])];
    },
  };

  /** Everything on the page depends on this. */
  function stateOf() {
    const filter = now();
    if (filter !== last) { last = filter; version += 1; if (filter?.way !== 'all') draft = null; }
    return JSON.stringify([filter ? version : null, search, takesMany]);
  }
  return {
    id: 'filter', needsAll: 'filter', title: () => now()?.name ?? t('tool.filter'), follows: stateOf,
    opens() { draft = null; search = ''; takesMany = now()?.takesMany ?? true; },
    page() {
      const filter = now();
      if (!filter) return [{ note: t('filter.gone') }];
      const { values, isPage, isPivot, way } = filter, wanted = search.toLocaleLowerCase();
      const found = values.map((_, i) => i).filter((i) => nameOf(values[i]).toLocaleLowerCase().includes(wanted));
      const dated = found.filter((i) => values[i].year !== undefined), others = found.filter((i) => values[i].year === undefined);
      return [
        ...(isPage ? [] : [{ id: 'filterSort', row: (filter.kind === 'text' ? LETTERS : NUMERALS).map((one) => ({ ...one, isOn: () => now()?.sort === one.way && now().sortBy < 0, run: cells(() => engine.sortFiltered(one.way)) })) }]),
        { id: 'filterClear', icon: 'filter-off', isOff: () => now()?.way === 'all' && !draft, hint: 'hint.filterNone', run: () => { draft = null; if (now().way !== 'all') set(null); } },
        ...(isPage ? [] : [rulePart()]),
        ...(!isPivot && filter.cellColours.length + filter.fontColours.length > 0 ? [colourPart] : []),
        { heading: t('filter.values') },
        ...(isPage ? [{ id: 'filterMany', isOn: () => takesMany, run: () => { takesMany = !takesMany; } }] : []),
        ...(values.length > MANY ? [{ id: 'filterSearch', field: 'text', late: true, value: () => search, set: (text) => { search = text.trim(); } }] : []),
        ...(!found.length ? [{ note: t('filter.nothing') }]
          : !takesMany ? [{ id: 'filterAll', choice: true, isOn: () => now()?.way === 'all', run: () => { if (way !== 'all') set(null); } }, ...others.concat(dated).slice(0, MOST).map((i) => ({ ...tick(i), choice: true, isOn: () => way !== 'all' && isShown(i), run: () => show([i]) }))]
            : [
              ...(search ? [{ id: 'filterOnly', icon: 'check', run: () => show(found) }] : []), ticks('filterAll', found),
              ...(dated.length ? months(dated) : []), ...others.slice(0, MOST).map(tick),
            ]),
        ...(others.length > MOST ? [{ note: t('filter.more', { count: others.length - MOST }) }] : []),
      ];
    },
  };
}
