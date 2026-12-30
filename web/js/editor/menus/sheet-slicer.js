// Slicers: the page that puts them on the sheet, and what is in the menu "slicer" that is there while one is chosen.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { length, oneOf } from './small-parts.js';

const MOST = 200; // so many values stand on the page, the others are found by their name
const MANY = 8; // more than this need a search
const KINDS = ['Light', 'Other', 'Dark'];

function designName(name) {
  const [, kind, number] = name?.match(/^SlicerStyle(Light|Other|Dark)(\d+)$/) ?? [];
  return kind ? t(`slicerDesign.${kind}`, { number }) : name ?? '';
}

export function newSlicerPart(engine, cells) {
  let chosen = [];
  return {
    id: 'newSlicer', isOff: () => !engine.slicerFields(), hint: 'hint.slicerSource', opens() { chosen = []; },
    page: () => [
      { note: t('slicer.note') },
      ...(engine.slicerFields() ?? []).map((name, i) => ({ id: `slicerField-${i}`, name, isOn: () => chosen.includes(name), run() { chosen = chosen.includes(name) ? chosen.filter((one) => one !== name) : [...chosen, name]; } })),
      { id: 'slicerMake', icon: 'check', isOff: () => !chosen.length, hint: 'hint.slicerFields', closes: true, run: cells(() => engine.addSlicers(chosen)) },
    ],
  };
}

/** @param {(() => object|null) & {change: Function}} drawing  what followDrawing() gives */
export function slicerGroups(engine, drawing) {
  const now = () => engine.slicer();
  const change = (wanted) => engine.changeSlicers(wanted);
  const alone = { isOff: () => now()?.count !== 1, hint: 'hint.oneSlicer' };

  // ---- which rows are seen ----

  let draft = null; // the values with a tick, while there is none: a slicer that shows nothing is not possible
  let search = '', last = null, version = 0;
  const isShown = (i) => (draft ? draft.has(i) : Boolean(now()?.values?.[i]?.isShown));
  const areShown = (numbers) => numbers.length > 0 && numbers.every(isShown);
  const shown = () => now()?.values?.filter((value) => value.isShown).length ?? 0;
  const isWhole = () => shown() === (now()?.values?.length ?? 0);
  function show(numbers) {
    draft = numbers.length ? null : new Set();
    if (numbers.length) engine.showInSlicer(numbers);
  }
  function toggle(numbers) {
    const isIn = areShown(numbers), rest = now().values.map((_, i) => i).filter((i) => isShown(i) && !numbers.includes(i));
    show(isIn ? rest : [...rest, ...numbers]);
  }
  const plainName = ({ text }) => text || t('filter.blank');
  const nameOf = (value) => (value.isEmpty && now().marksEmpty ? t('slicer.empty', { name: plainName(value) }) : plainName(value));
  const items = {
    id: 'slicerItems', ...alone, opens() { draft = null; search = ''; },
    value: () => { const { values } = now() ?? {}; return !values ? '' : isWhole() ? t('tool.filterAll') : t('filter.some', { some: shown(), all: values.length }); },
    follows() {
      const slicer = now();
      if (slicer !== last) { last = slicer; version += 1; if (!isWhole()) draft = null; }
      return JSON.stringify([slicer ? version : null, search]);
    },
    page() {
      const values = now()?.values;
      if (!values) return [{ note: t('slicer.gone') }];
      const wanted = search.toLocaleLowerCase(), found = values.map((_, i) => i).filter((i) => plainName(values[i]).toLocaleLowerCase().includes(wanted));
      return [
        ...(values.length > MANY ? [{ id: 'slicerSearch', name: t('tool.filterSearch'), field: 'text', late: true, value: () => search, set: (text) => { search = text.trim(); } }] : []),
        ...(!found.length ? [{ note: t('filter.nothing') }] : [
          ...(search ? [{ id: 'slicerOnly', name: t('tool.filterOnly'), icon: 'check', run: () => show(found) }] : []),
          { id: 'slicerAll', name: t('tool.filterAll'), isOn: () => areShown(found), run: () => toggle(found) },
          ...found.slice(0, MOST).map((i) => ({ id: `slicerItem-${i}`, name: nameOf(values[i]), isOn: () => isShown(i), run: () => toggle([i]) })),
        ]),
        ...(found.length > MOST ? [{ note: t('filter.more', { count: found.length - MOST }) }] : []),
      ];
    },
  };
  const pivots = {
    id: 'slicerPivots', isOff: () => !now()?.pivots?.length, hint: 'hint.slicerPivots',
    value: () => { const pivots = now()?.pivots; return pivots?.length ? t('filter.some', { some: pivots.filter(({ isRuled }) => isRuled).length, all: pivots.length }) : ''; },
    page: () => [
      { note: t('slicer.pivots') },
      ...(now()?.pivots ?? []).map(({ name, sheet }, i) => ({ id: `slicerPivot-${i}`, name: t('slicer.pivot', { name, sheet }), isOn: () => now()?.pivots?.[i]?.isRuled, run: () => engine.ruleWithSlicer(i, !now().pivots[i].isRuled) })),
    ],
  };

  // ---- how it looks ----

  const field = (id, key, set) => ({ id, field: 'text', late: true, value: () => now()?.[key] ?? '', set });
  const toggled = (id, key, more) => ({ id, isOn: () => now()?.[key], run: () => change({ [key]: !now()[key] }), ...more });
  const design = {
    id: 'slicerDesign', value: () => designName(now()?.design),
    page() {
      const all = engine.slicerDesigns(), isKind = (kind) => ({ name }) => name.startsWith(`SlicerStyle${kind}`);
      const row = (id, designs) => ({ id: `tableDesigns.${id}`, wraps: true, row: designs.map(({ name, picture }) => ({ id: `slicerDesign-${name}`, name: designName(name), image: picture, isOn: () => now()?.design === name, run: () => change({ design: name }) })) });
      const own = all.filter((one) => !KINDS.some((kind) => isKind(kind)(one)));
      return [...(own.length ? [row('own', own)] : []), row('Light', all.filter(isKind('Light'))), row('Other', all.filter(isKind('Other'))), row('Dark', all.filter(isKind('Dark')))];
    },
  };
  function rename(text) {
    const name = text.trim();
    if (!name || name === now().name) return;
    if (engine.hasSlicer(name)) toast(t('nameTaken', { name }));
    else change({ name });
  }

  return [
    {
      id: 'slicerRows',
      parts: [items, { id: 'slicerClear', icon: 'filter-off', isOff: () => now()?.count !== 1 || isWhole(), hint: 'hint.filterNone', run: () => engine.showInSlicer(null) }, pivots, { id: 'slicerRemove', icon: 'trash', closes: true, run: () => engine.api.asc_Remove() }],
    },
    {
      id: 'slicerLook',
      parts: [
        design, field('slicerTitle', 'title', (title) => change({ title })), toggled('slicerHasTitle', 'hasTitle'),
        { id: 'slicerColumns', step: 1, min: 1, max: 20, digits: 0, value: () => now()?.columns, set: (columns) => change({ columns }) },
        length('drawingWidth', () => drawing()?.width, (width) => drawing.change({ width }), { min: 1 }), length('drawingHeight', () => drawing()?.height, (height) => drawing.change({ height }), { min: 1 }),
        length('slicerButtonHeight', () => now()?.buttonHeight, (buttonHeight) => change({ buttonHeight }), { step: 0.1, min: 0.3, max: 5 }), length('slicerButtonWidth', () => now()?.buttonWidth, (buttonWidth) => change({ buttonWidth }), { min: 0.5 }),
      ],
    },
    {
      id: 'slicerSettings',
      parts: [
        {
          id: 'slicerSort', value: () => (now()?.sort ? t(`slicerSort.${now().sort}`) : ''),
          list: () => oneOf('slicerSort', { up: 'up', down: 'down' }, (id) => t(`slicerSort.${id}`), () => now()?.sort, (sort) => change({ sort })),
        },
        toggled('slicerEmptyGone', 'hidesEmpty'),
        toggled('slicerEmptyPale', 'marksEmpty', { isOff: () => now()?.hidesEmpty, hint: 'hint.slicerEmpty' }),
        toggled('slicerEmptyLast', 'putsEmptyLast', { isOff: () => now()?.hidesEmpty || !now()?.marksEmpty, hint: 'hint.slicerEmpty' }),
        toggled('slicerFixed', 'isFixed'),
        { ...field('slicerName', 'name', rename), ...alone },
        { id: 'slicerSource', ...alone, value: () => now()?.source ?? '', page: () => [{ facts: [[t('slicer.source'), now()?.source ?? ''], [t('slicer.formula'), now()?.formula ?? '']] }] },
      ],
    },
  ];
}
