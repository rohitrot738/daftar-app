// Rows and columns in groups that fold, and a sum for each part of a list.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { columnName, listParts, withoutList } from './sheet-sorting.js';

const WAYS = ['sum', 'count', 'average', 'most', 'least', 'product', 'numbers', 'spread', 'spreadAll', 'variance', 'varianceAll'];

/** Lines that were chosen, by their names: 2–5, 8 */
const namesOf = (lines) => lines.map(([first, last]) => (first === last ? first : `${first}–${last}`)).join(', ');

function levelName(level, depth) {
  if (level > depth) return t('groups.levelAll');
  return level === 1 ? t('groups.levelFirst') : t('groups.level', { number: level });
}

function groupsPart(engine, cells) {
  const read = () => engine.groupsHere();
  function linesParts(kind) {
    const isRows = kind === 'rows', now = () => read()[kind];
    const { lines, depth } = now(), isOne = lines.length === 1 && lines[0][0] === lines[0][1], names = namesOf(lines);
    const headings = isRows ? [t('groups.row', { names }), t('groups.rows', { names })] : [t('groups.column', { names }), t('groups.columns', { names })];
    return [
      { heading: headings[isOne ? 0 : 1] },
      {
        id: `${kind}Group`, name: t('groups.make'), icon: 'indent-increase', isOff: () => now().isAll || now().isDeepest,
        ...(now().isDeepest ? { hint: 'hint.groupDeepest' } : isRows ? { hint: 'hint.groupAllRows' } : { hint: 'hint.groupAllColumns' }), run: cells(() => engine.groupLines(isRows, false)),
      },
      { id: `${kind}Fold`, name: t('groups.fold'), icon: 'eye-off', isOff: () => !now().canFold, hint: 'hint.groupNoneOpen', run: cells(() => engine.foldLines(isRows, true)) },
      { id: `${kind}Open`, name: t('groups.open'), icon: 'eye', isOff: () => !now().canOpen, hint: 'hint.groupNoneFolded', run: cells(() => engine.foldLines(isRows, false)) },
      { id: `${kind}Ungroup`, name: t('groups.remove'), icon: 'indent-decrease', isOff: () => !now().canUngroup, hint: 'hint.groupNone', run: cells(() => engine.groupLines(isRows, true)) },
      ...(depth ? [{
        id: `${kind}Level`, name: isRows ? t('groups.rowsLevel') : t('groups.columnsLevel'), value: () => (now().shown ? levelName(now().shown, depth) : ''),
        list: () => Array.from({ length: depth + 1 }, (_, i) => ({
          id: `${kind}Level-${i + 1}`, name: levelName(i + 1, depth), isOn: () => now().shown === i + 1, run: cells(() => engine.showLevel(isRows, i + 1)),
        })),
      }] : []),
    ];
  }
  return {
    id: 'groups', follows: () => JSON.stringify(read()),
    page: () => [
      ...linesParts('rows'), ...linesParts('columns'),
      { heading: t('groups.sheet') },
      { id: 'sumsBelow', isOn: () => read().isBelow, run: cells(() => engine.setSumsPlace(true, !read().isBelow)) },
      { id: 'sumsRight', isOn: () => read().isRight, run: cells(() => engine.setSumsPlace(false, !read().isRight)) },
      { id: 'groupsClear', icon: 'trash', isOff: () => !read().rows.depth && !read().columns.depth, hint: 'hint.groupNoneSheet', run: cells(engine.clearGroups) },
    ],
  };
}

function subtotalsPart(engine, cells) {
  let list, wanted;
  function read(isWide) {
    list = engine.sumsPlan(isWide);
    if (list.problem) return;
    const last = list.columns.length - 1, number = list.numbers.filter((i) => i > 0).at(-1);
    wanted = { isWide, hasHead: list.hasHead, by: 0, how: number === undefined ? 'count' : 'sum', of: [number ?? last], isReplacing: list.sums > 0, isBreaking: false, isBelow: list.isBelow };
    look();
  }
  /** Sorting is only needed when rows of one part stand apart. */
  function look() { wanted.isSorting = !engine.areTogether(wanted, wanted.by); }
  const nameOf = (i) => columnName({ list, wanted }, i), has = (i) => wanted.of.includes(i);
  const toggle = (id, change = () => {}) => ({ isOn: () => wanted[id], run: () => { wanted[id] = !wanted[id]; change(); } });
  /** What the engine said when it did nothing. */
  const tell = (problem) => { if (problem) toast(t(`listProblem.${problem}`)); };
  function make() {
    const way = t(`pivotBy.${wanted.how}`), isSum = wanted.how === 'sum';
    const words = { part: isSum ? t('sums.part') : t('sums.partBy', { way }), all: isSum ? t('sums.all') : t('sums.allBy', { way }), empty: t('sums.empty') };
    tell(engine.makeSums({ ...wanted, words }));
  }
  return {
    id: 'subtotals', opens: () => read(true), follows: () => JSON.stringify([list, wanted?.hasHead, wanted?.by, wanted?.of.length === 0]),
    page: () => (list.problem ? withoutList(list) : [
      ...listParts(() => ({ list, wanted }), read),
      { id: 'sumsBy', value: () => nameOf(wanted.by), list: () => list.columns.map((_, i) => ({ id: `sumsBy-${i}`, name: nameOf(i), isOn: () => wanted.by === i, run: () => { wanted.by = i; look(); } })) },
      { id: 'sumsHow', value: () => t(`pivotBy.${wanted.how}`), list: () => WAYS.map((how) => ({ id: `sumsHow-${how}`, name: t(`pivotBy.${how}`), isOn: () => wanted.how === how, run: () => { wanted.how = how; } })) },
      { heading: t('sums.of') },
      ...list.columns.map((_, i) => ({ id: `sumsOf-${i}`, name: nameOf(i), isOn: () => has(i), run: () => { wanted.of = has(i) ? wanted.of.filter((one) => one !== i) : [...wanted.of, i].sort((a, b) => a - b); } })),
      { heading: t('sums.how') },
      { id: 'sumsSort', ...toggle('isSorting') },
      ...(list.sums ? [{ id: 'sumsReplace', ...toggle('isReplacing', look) }] : []),
      { id: 'sumsBreaks', ...toggle('isBreaking') },
      { id: 'sumsUnder', ...toggle('isBelow') },
      {
        id: 'sumsMake', icon: 'check', isOff: () => !wanted.of.length || wanted.of.length === list.columns.length, ...(wanted.of.length ? { hint: 'hint.sumsNoPlace' } : { hint: 'hint.noColumn' }), returns: true,
        run: cells(make),
      },
      { id: 'sumsRemove', icon: 'trash', isOff: () => !list.sums, hint: 'hint.noSums', returns: true, run: cells(() => tell(engine.removeSums(wanted))) },
    ]),
  };
}

export const outlineParts = (engine, cells) => [groupsPart(engine, cells), subtotalsPart(engine, cells)];
