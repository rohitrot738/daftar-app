// Names for cells, for a formula and for a number, as in "=SUM(दाम)".
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { withoutDollars, withoutSheet } from '../cell-names.js';
import { openSheet, sheetsOf } from './sheet-page.js';

export function nameParts(engine) {
  const { api } = engine;
  /** The cells of a name as the person sees them: those of the open sheet without its name. */
  const shown = (cells) => withoutSheet(withoutDollars(cells), openSheet(engine));
  const sheetName = (index) => (index === null ? t('nameWhere.all') : api.asc_getWorksheetName(index));

  function existing(name) {
    let now = name;
    const change = ({ name = now.name, cells = now.cells }) => {
      const wrong = engine.putName(now, name.trim(), cells, now.sheet);
      if (wrong) toast(t(`cellsName.${wrong}`));
      else now = engine.names().find((one) => one.name === name.trim() && one.sheet === now.sheet) ?? now;
    };
    return {
      name: now.name, under: now.sheet === null ? undefined : t('nameWhere.only', { sheet: sheetName(now.sheet) }), value: () => shown(now.cells),
      title: () => now.name, travels: true, follows: () => now.name,
      page: () => [
        { id: 'nameName', field: 'text', late: true, value: () => now.name, set: (text) => { if (text.trim() !== now.name) change({ name: text }); } },
        { id: 'nameCells', field: 'text', late: true, picks: true, max: 8000, value: () => shown(now.cells), set: (text) => { if (text !== shown(now.cells)) change({ cells: text }); } },
        { id: 'nameUse', needs: 'text', icon: 'plus', closes: true, writes: true, run: () => engine.beginCell(`=${now.name}`) },
        { id: 'nameGo', icon: 'arrow-right', isOff: () => !engine.isCells(now.cells), hint: 'hint.noCells', run: () => api.asc_findCell(now.cells) },
        { id: 'nameRemove', icon: 'trash', returns: true, run: () => engine.removeName(now) },
      ],
    };
  }

  let made = { name: '', cells: '', sheet: null }, isMade = false;
  const make = {
    id: 'nameNew',
    opens() { made = { name: engine.proposedName(), cells: engine.chosenCells(), sheet: null }; },
    page: () => [
      { id: 'nameName', field: 'text', value: () => made.name, set: (text) => { made.name = text; } },
      { id: 'nameCells', field: 'text', late: true, picks: true, max: 8000, value: () => made.cells, set: (text) => { made.cells = text; } },
      {
        id: 'nameWhere', value: () => sheetName(made.sheet),
        list: () => [null, ...sheetsOf(engine).map(({ index }) => index)].map((index) => ({ id: `nameWhere-${index ?? 'all'}`, name: sheetName(index), isOn: () => made.sheet === index, run: () => { made.sheet = index; } })),
      },
      {
        id: 'nameMake', icon: 'check', isOff: () => !made.name.trim(), hint: 'hint.noName', returns: () => isMade,
        run() {
          const wrong = engine.putName(null, made.name.trim(), made.cells, made.sheet);
          isMade = !wrong;
          if (wrong) toast(t(`cellsName.${wrong}`));
        },
      },
    ],
  };

  const edges = { top: true, left: false, bottom: false, right: false };
  const edge = (id, side) => ({ id, isOn: () => edges[side], run: () => { edges[side] = !edges[side]; } });
  return [
    {
      id: 'names', travels: true, follows: () => JSON.stringify(engine.names()),
      page: () => (engine.names().length ? engine.names().map((one, i) => ({ id: `name-${i}`, ...existing(one) })) : [{ note: t('names.none') }]),
    },
    make,
    {
      id: 'namesFrom', isOff: () => !/:/.test(engine.chosenCells()), hint: 'hint.wholeTable',
      page: () => [
        { note: t('namesFrom.about') },
        edge('namesTop', 'top'), edge('namesLeft', 'left'), edge('namesBottom', 'bottom'), edge('namesRight', 'right'),
        {
          id: 'namesMake', icon: 'check', isOff: () => !Object.values(edges).includes(true), hint: 'hint.noEdge', returns: true,
          run() {
            const { made, kept } = engine.namesFrom(edges);
            toast(kept ? t('names.madeSome', { made, kept }) : t('names.made', { made }));
          },
        },
      ],
    },
  ];
}
