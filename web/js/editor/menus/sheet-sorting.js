// The rows of a sheet in order: at once by the column of the chosen cell, or by several columns and by colours.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { oneOf } from './small-parts.js';

const same = (ids) => Object.fromEntries(ids.map((id) => [id, id]));

/** What a page about a list says when there is none. @returns {object[]} its parts */
export const withoutList = ({ problem }) => [{ note: t(`listProblem.${problem}`) }];

/**
 * What two pages have in common: which cells are meant, and whether their first row has the names of the columns.
 * @param {() => {list: object, wanted: object}} now  list: what the engine says about the cells, wanted: what the person has made of it
 * @param {(isWide: boolean) => void} read  asks the engine again, with the cells beside the chosen ones or without them
 */
export function listParts(now, read) {
  const { list } = now();
  return [
    { note: t('sort.cells', { cells: list.cells }) },
    ...(list.asks ? [{ id: 'sortWide', isOn: () => now().list.isWide, run: () => read(!now().list.isWide) }] : []),
    {
      id: 'sortHeader', isOn: () => now().wanted.hasHead && !now().wanted.isAcross, isOff: () => list.isHeadFixed || Boolean(now().wanted.isAcross), hint: 'hint.headFixed',
      run: () => { now().wanted.hasHead = !now().wanted.hasHead; },
    },
  ];
}
/** The name of a column as the person sees it. */
export const columnName = ({ list, wanted }, place) => (wanted.hasHead && list.names[place]) || t('sort.column', { number: list.columns[place] });

/** @param {() => Promise<'widen'|'onlyChosen'|null>} askWide  whether the cells beside the chosen ones go along */
export function sortingParts(engine, cells, askWide) {
  const quick = (isDown) => cells(async () => {
    let problem = engine.sortQuickly(isDown);
    if (problem === 'ask') {
      const answer = await askWide();
      problem = answer && engine.sortQuickly(isDown, answer === 'widen');
    }
    if (problem) toast(t(`listProblem.${problem}`));
  });

  let list, wanted;
  function read(isWide) {
    list = engine.listPlan(isWide);
    const { hasHead, isAcross, isCase, levels } = list;
    wanted = { isWide, hasHead, isAcross, isCase, levels };
  }
  const nameOf = (place) => (wanted.isAcross ? t('sort.row', { number: list.rows[place] }) : columnName({ list, wanted }, place));
  const places = () => (wanted.isAcross ? list.rows : list.columns.slice(0, list.names.length)).map((_, i) => i);
  const free = () => places().filter((place) => !wanted.levels.some((level) => level.place === place));
  function wayOf({ by, isDown }) {
    if (by === 'value') return isDown ? t('sort.valueDown') : t('sort.valueUp');
    return isDown ? t('sort.colourDown') : t('sort.colourUp');
  }
  const newLevel = (place) => ({ place, by: 'value', isDown: false, hex: null });

  function levelPart(level) {
    const place = () => wanted.levels.indexOf(level);
    const colours = () => engine.coloursIn(wanted, level.place)[level.by];
    const move = (by) => () => {
      const from = place();
      [wanted.levels[from], wanted.levels[from + by]] = [wanted.levels[from + by], level];
    };
    function look(by = level.by) {
      level.by = by;
      if (by !== 'value') level.hex = colours().find((hex) => hex) ?? null; // what somebody sees at once is a colour, and not that there is none
    }
    return {
      title: () => nameOf(level.place), follows: () => JSON.stringify([level, place()]),
      page: () => [
        { id: 'levelColumn', value: () => nameOf(level.place), list: () => places().map((i) => ({ id: `levelColumn-${i}`, name: nameOf(i), isOn: () => level.place === i, run: () => { level.place = i; look(); } })) },
        { id: 'levelBy', value: () => t(`levelBy.${level.by}`), list: () => oneOf('levelBy', same(['value', 'fill', 'letters']), (by) => t(`levelBy.${by}`), () => level.by, look) },
        ...(level.by === 'value' ? [] : [{
          id: 'levelColour', wraps: true, row: colours().map((hex) => ({
            id: `levelColour-${hex ?? 'none'}`, name: hex ?? t('part.none'), ...(hex ? { swatch: `#${hex}` } : { icon: 'circle-off' }), isOn: () => level.hex === hex, run: () => { level.hex = hex; },
          })),
        }]),
        { id: 'levelWay', value: () => wayOf(level), list: () => [['up', false], ['down', true]].map(([way, isDown]) => ({ id: `levelWay-${way}`, name: wayOf({ ...level, isDown }), isOn: () => level.isDown === isDown, run: () => { level.isDown = isDown; } })) },
        { id: 'levelUp', icon: 'arrow-up', isOff: () => place() <= 0, hint: 'hint.levelFirst', run: move(-1) },
        { id: 'levelDown', icon: 'arrow-down', isOff: () => place() === wanted.levels.length - 1, hint: 'hint.levelLast', run: move(1) },
        { id: 'levelRemove', icon: 'trash', isOff: () => wanted.levels.length === 1, hint: 'hint.levelOnly', returns: true, run: () => { wanted.levels.splice(place(), 1); } },
      ],
    };
  }

  return [
    { id: 'quickSort', row: [{ id: 'quickUp', icon: 'sort-ascending', run: quick(false) }, { id: 'quickDown', icon: 'sort-descending', run: quick(true) }] },
    {
      id: 'sortCells', opens: () => read(true), follows: () => JSON.stringify([list, wanted]),
      page: () => (list.problem ? withoutList(list) : [
        ...listParts(() => ({ list, wanted }), read),
        ...wanted.levels.map((level, i) => ({ id: `sortLevel-${i}`, name: nameOf(level.place), over: i ? t('sort.by.2') : t('sort.by.1'), value: () => wayOf(level), ...levelPart(level) })),
        {
          id: 'sortAdd', icon: 'plus', isOff: () => !free().length, hint: 'hint.noMoreLevels',
          leadsTo() {
            const last = wanted.levels.at(-1).place, level = newLevel(free().find((place) => place > last) ?? free()[0]);
            wanted.levels.push(level);
            return levelPart(level);
          },
        },
        { id: 'sortCase', isOn: () => wanted.isCase, run: () => { wanted.isCase = !wanted.isCase; } },
        {
          id: 'sortAcross', isOn: () => wanted.isAcross, isOff: () => list.isAcrossFixed, hint: 'hint.acrossFixed',
          run: () => { Object.assign(wanted, { isAcross: !wanted.isAcross, levels: [newLevel(0)] }); },
        },
        { id: 'sortMake', icon: 'check', returns: true, run: cells(() => engine.sortCells(wanted)) },
      ]),
    },
  ];
}
