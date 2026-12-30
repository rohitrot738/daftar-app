// Looks that depend on what is in the cells: rules with a look, bars, colours and signs beside the numbers. The rules
// themselves are plain data, see sheet-rules.js of the engine.
import { t } from '../../strings.js';
import { make, toast } from '../../ui.js';
import { colours } from '../tools-text.js';
import { moreColours } from './more-colours.js';
import { oneOf } from './small-parts.js';

// The kinds of rules with a look, in the order of Excel, and what each of them asks for
const KINDS = {
  greater: 'one', less: 'one', between: 'two', equal: 'one', greaterEqual: 'one', lessEqual: 'one', notBetween: 'two', notEqual: 'one',
  contains: 'text', notContains: 'text', begins: 'text', ends: 'text', date: 'when', duplicate: 'nothing', unique: 'nothing', top: 'count', bottom: 'count', average: 'how',
  blank: 'nothing', notBlank: 'nothing', error: 'nothing', notError: 'nothing', formula: 'formula',
};
const WHENS = ['yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth'];
const HOWS = ['above', 'below', 'aboveEqual', 'belowEqual', 'above1', 'below1', 'above2', 'below2', 'above3', 'below3'];
const NO_LOOK = { fill: null, colour: null, line: null, bold: false, italic: false, underline: false, strike: false };
const LOOKS = [{ colour: '9C0006', fill: 'FFC7CE' }, { colour: '9C5700', fill: 'FFEB9C' }, { colour: '006100', fill: 'C6EFCE' }, { fill: 'FFC7CE' }, { colour: '9C0006' }, { line: '9C0006' }].map((look) => ({ ...NO_LOOK, ...look }));
const NEW = { kind: 'greater', values: ['', ''], text: '', when: 'today', count: '10', isPercent: false, how: 'above', look: LOOKS[0], isStopping: false };

const VALUED = ['number', 'percent', 'percentile', 'formula']; // the limits that need a value
const BAR_LOW = ['autoLow', 'lowest', ...VALUED], BAR_HIGH = ['autoHigh', 'highest', ...VALUED], SCALE_LOW = ['lowest', ...VALUED], SCALE_HIGH = ['highest', ...VALUED];
const MIDDLE = { type: 'percentile', value: '50', colour: 'FFEB84', isFrom: true };
const BAR_COLOURS = ['blue', 'green', 'red', 'orange', 'lightBlue', 'pink']; // of Excel's bars, first fading ones and then full ones
const SCALE_COLOURS = { F8696B: 'red', FFEB84: 'yellow', '63BE7B': 'green', FCFCFF: 'white', '5A8AC6': 'blue', FFEF9C: 'yellow' };
const MOST = 100; // so many rules of other cells are listed

const same = (a, b) => Object.keys(a).every((part) => a[part] === b[part]);
const named = (values) => Object.fromEntries(values.map((value) => [value, value]));

// ---- pictures ----

/** Words in a look, as the cells will have it. */
function sample({ fill, colour, line, bold, italic, underline, strike }) {
  const element = make('span', { className: 'sample', textContent: t('ruleSample') });
  Object.assign(element.style, {
    background: fill ? `#${fill}` : '#fff', color: colour ? `#${colour}` : '#000', borderColor: line ? `#${line}` : '', fontWeight: bold ? 700 : 400, fontStyle: italic ? 'italic' : 'normal',
    textDecoration: [underline && 'underline', strike && 'line-through'].filter(Boolean).join(' '),
  });
  return element;
}
/** Some cells below each other, each with this in it. */
const cellsWith = (looks) => make('span', { className: 'cells' }, ...looks.map((look) => { const inside = make('i'); Object.assign(inside.style, look); return inside; }));
const barPicture = ({ colour, isFaded }) => cellsWith([90, 60, 35].map((width) => ({
  width: `${width}%`, background: isFaded ? `linear-gradient(90deg, #${colour}, #fff)` : `#${colour}`, boxShadow: isFaded ? `inset 0 0 0 1px #${colour}` : '',
})));
const between = (a, b) => [0, 2, 4].map((i) => Math.round((parseInt(a.slice(i, i + 2), 16) + parseInt(b.slice(i, i + 2), 16)) / 2).toString(16).padStart(2, '0')).join('');
/** @param {string[]} limits  the colours, that of the smallest number first */
function scalePicture(limits) {
  const [low, high] = [limits[0], limits[limits.length - 1]], middle = limits.length > 2 ? limits[1] : between(low, high);
  return cellsWith([high, middle, low].map((colour) => ({ width: '100%', background: `#${colour}` })));
}

/** A row of colours, the first of which is none, and a page with more. */
const coloursOrNone = (id, now, put) => [
  { id, row: [{ id: `${id}-none`, icon: 'circle-off', name: t('part.none'), isOn: () => now() === null, run: () => put(null) }, ...colours(id, put, now)] },
  moreColours(id, now, put),
];

/** @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells */
export function rulesPart(engine, cells) {
  let signs, draft = NEW, isDone = false, seen = null;

  /** The rules of the sheet. All parts of a page ask at the same time. */
  function rules() {
    if (!seen) {
      seen = engine.rules();
      queueMicrotask(() => { seen = null; });
    }
    return seen;
  }
  const find = (id) => rules().find((rule) => rule.id === id);
  const put = (part) => { draft = { ...draft, ...part }; };
  const allSigns = () => (signs ??= engine.ruleSigns());
  /** @param {(number|null)[]} icons  the sign of the smallest number first */
  const signsPicture = (icons) => make('span', { className: 'signs' }, ...icons.slice().reverse().map((sign) => (sign === null ? make('i') : make('img', { src: allSigns().pictures[sign], alt: '' }))));
  function signName(sign) {
    if (sign === null) return t('part.none');
    const { sets } = allSigns(), set = sets.findIndex((signs) => signs.includes(sign));
    return `${t(`signSet.${set}`)}, ${sets[set].indexOf(sign) + 1}`;
  }

  const save = cells(() => {
    const problem = engine.putRule(draft);
    if (problem) toast(t(`ruleProblem.${problem}`));
    isDone = !problem;
  });
  const maker = (name) => ({ id: 'rulePut', name, icon: 'check', returns: () => isDone, run: save });
  const stops = () => ({ id: 'ruleStop', isOn: () => draft.isStopping, run: () => put({ isStopping: !draft.isStopping }) });

  // ---- rules with a look ----

  const words = (id, now, set, more) => ({ id, field: 'text', value: now, set, ...more });
  const value = (id, i) => words(id, () => draft.values[i], (text) => put({ values: draft.values.map((old, at) => (at === i ? text : old)) }));
  /** What a kind asks for. first: the cell for which formulas are written */
  const asks = {
    one: () => [value('ruleFirst', 0), { note: t('ruleValues') }],
    two: () => [value('ruleFirst', 0), value('ruleSecond', 1), { note: t('ruleValues') }],
    text: () => [words('ruleText', () => draft.text, (text) => put({ text }))],
    when: () => [{ id: 'ruleWhen', value: () => t(`ruleWhen.${draft.when}`), list: () => oneOf('ruleWhen', named(WHENS), (id) => t(`ruleWhen.${id}`), () => draft.when, (when) => put({ when })) }],
    count: () => [words('ruleCount', () => draft.count, (count) => put({ count })), { id: 'rulePercent', isOn: () => draft.isPercent, run: () => put({ isPercent: !draft.isPercent }) }],
    how: () => [{ id: 'ruleHow', value: () => t(`ruleHow.${draft.how}`), list: () => oneOf('ruleHow', named(HOWS), (id) => t(`ruleHow.${id}`), () => draft.how, (how) => put({ how })) }],
    formula: (first) => [words('ruleFormula', () => draft.values[0], (text) => put({ values: [text, ''] }), { note: t('ruleFormulaNote', { cell: first }) })],
    nothing: () => [],
  };
  const putLook = (part) => put({ look: { ...draft.look, ...part } });
  const letters = (id, icon, part) => ({ id, ...icon, isOn: () => draft.look[part], run: () => putLook({ [part]: !draft.look[part] }) });
  const conditionParts = (first) => [
    { id: 'ruleKind', value: () => t(`ruleKind.${draft.kind}`), list: () => oneOf('ruleKind', named(Object.keys(KINDS)), (id) => t(`ruleKind.${id}`), () => draft.kind, (kind) => put({ kind })) },
    ...asks[KINDS[draft.kind]](first),
    { id: 'ruleLooks', wraps: true, row: LOOKS.map((look, i) => ({ id: `ruleLook-${i}`, name: t('ruleLook', { number: i + 1 }), draws: () => sample(look), isOn: () => same(look, draft.look), run: () => put({ look }) })) },
    ...coloursOrNone('ruleFill', () => draft.look.fill, (fill) => putLook({ fill })),
    ...coloursOrNone('ruleColour', () => draft.look.colour, (colour) => putLook({ colour })),
    { id: 'ruleLetters', row: [letters('ruleBold', { icon: 'bold' }, 'bold'), letters('ruleItalic', { icon: 'italic' }, 'italic'), letters('ruleUnderline', { icon: 'underline' }, 'underline'), letters('ruleStrike', { icon: 'strikethrough' }, 'strike')] },
    ...coloursOrNone('ruleLine', () => draft.look.line, (line) => putLook({ line })),
    stops(),
  ];

  // ---- bars, colours and signs ----

  const change = (i, part) => put({ points: draft.points.map((point, at) => (at === i ? { ...point, ...part } : point)) });
  /** One limit: what it is, and its value. The names stay where they are when another limit goes. @param {() => number} at */
  const limit = (id, types, at) => [
    { id, value: () => t(`limit.${draft.points[at()].type}`), list: () => oneOf(id, named(types), (type) => t(`limit.${type}`), () => draft.points[at()].type, (type) => change(at(), { type })) },
    {
      id: `${id}Value`, field: 'text', isOff: () => !VALUED.includes(draft.points[at()].type), hint: 'hint.limitValue',
      value: () => (VALUED.includes(draft.points[at()].type) ? draft.points[at()].value : ''), set: (value) => change(at(), { value }),
    },
  ];
  const first = () => 0, last = () => draft.points.length - 1;
  const showsValue = () => ({ id: 'ruleShowsValue', isOn: () => draft.isValueShown, run: () => put({ isValueShown: !draft.isValueShown }) });
  const putBar = (part) => put({ bar: { ...draft.bar, ...part } });
  const oneOfBar = (id, part, values, name) => ({ id, value: () => name(draft.bar[part]), list: () => oneOf(id, named(values), name, () => draft.bar[part], (value) => putBar({ [part]: value })) });
  const scaleColour = (id, at) => [
    { id, row: colours(id, (colour) => change(at(), { colour }), () => draft.points[at()].colour) }, moreColours(id, () => draft.points[at()].colour, (colour) => change(at(), { colour })),
  ];
  const hasMiddle = () => draft.points.length > 2;
  const count = () => draft.icons.length;
  const putSigns = (icons) => put({ icons, points: icons.length === count() ? draft.points : icons.map((_, i) => ({ type: 'percent', value: String(Math.round((100 * i) / icons.length)), colour: null, isFrom: true })) });
  /** The sign for the numbers above a limit. That of the smallest numbers has none. */
  function signParts(i) {
    const { isFrom } = draft.points[i], top = count() - i;
    return [
      {
        id: `sign-${i}`, name: t('signNumber', { number: top }), title: t('signNumber', { number: top }), draws: () => signsPicture([draft.icons[i]]), value: () => signName(draft.icons[i]),
        page: () => {
          const pick = (sign) => put({ icons: draft.icons.map((old, at) => (at === i ? sign : old)) }), isOn = (sign) => () => draft.icons[i] === sign;
          return [
            { row: [{ id: 'signPicture-none', icon: 'circle-off', name: t('part.none'), isOn: isOn(null), run: () => pick(null), returns: true }] },
            { wraps: true, row: allSigns().pictures.map((_, sign) => ({ id: `signPicture-${sign}`, name: signName(sign), draws: () => signsPicture([sign]), isOn: isOn(sign), run: () => pick(sign), returns: true })) },
          ];
        },
      },
      ...(i ? [
        { id: `signFrom-${i}`, name: isFrom ? t('signFrom') : t('signAbove'), field: 'text', value: () => draft.points[i].value, set: (value) => change(i, { value }) },
        { id: `signKind-${i}`, name: t('signKind'), value: () => t(`limit.${draft.points[i].type}`), list: () => oneOf(`signKind-${i}`, named(VALUED), (type) => t(`limit.${type}`), () => draft.points[i].type, (type) => change(i, { type })) },
        { id: `signMore-${i}`, name: t('signMore'), isOn: () => draft.points[i].isFrom, run: () => change(i, { isFrom: !draft.points[i].isFrom }) },
      ] : [{ note: t('signRest') }]),
    ];
  }
  const pictureParts = {
    bar: () => [
      { id: 'barColour', row: colours('barColour', (colour) => putBar({ colour }), () => draft.bar.colour) }, moreColours('barColour', () => draft.bar.colour, (colour) => putBar({ colour })),
      { id: 'barIsFaded', isOn: () => draft.bar.isFaded, run: () => putBar({ isFaded: !draft.bar.isFaded }) },
      showsValue(),
      ...limit('barLow', BAR_LOW, first), ...limit('barHigh', BAR_HIGH, last),
      ...coloursOrNone('barLine', () => draft.bar.line, (line) => putBar({ line })),
      ...coloursOrNone('barNegative', () => draft.bar.negative, (negative) => putBar({ negative })),
      ...coloursOrNone('barNegativeLine', () => draft.bar.negativeLine, (negativeLine) => putBar({ negativeLine })),
      oneOfBar('barSide', 'side', ['context', 'right', 'left'], (side) => t(`barSide.${side}`)), oneOfBar('barAxis', 'axis', ['automatic', 'middle', 'none'], (axis) => t(`barAxis.${axis}`)),
      { id: 'barAxisColour', row: colours('barAxisColour', (axisColour) => putBar({ axisColour }), () => draft.bar.axisColour) }, moreColours('barAxisColour', () => draft.bar.axisColour, (axisColour) => putBar({ axisColour })),
    ],
    scale: () => [
      ...limit('scaleLow', SCALE_LOW, first), ...scaleColour('scaleLowColour', first),
      { id: 'scaleHasMiddle', isOn: hasMiddle, run: () => { const [low] = draft.points, high = draft.points[last()]; put({ points: hasMiddle() ? [low, high] : [low, MIDDLE, high] }); } },
      ...(hasMiddle() ? [...limit('scaleMiddle', VALUED, () => 1), ...scaleColour('scaleMiddleColour', () => 1)] : []),
      ...limit('scaleHigh', SCALE_HIGH, last), ...scaleColour('scaleHighColour', last),
    ],
    signs: () => [
      { id: 'signsSet', value: () => '', page: () => [{ wraps: true, row: allSigns().sets.map((icons, i) => ({ id: `signsSet-${i}`, name: t(`signSet.${i}`), draws: () => signsPicture(icons), isOn: () => String(icons) === String(draft.icons), run: () => putSigns(icons), returns: true })) }] },
      { id: 'signsTurned', icon: 'flip-vertical', run: () => put({ icons: draft.icons.slice().reverse() }) },
      showsValue(),
      ...draft.icons.map((_, i) => signParts(count() - 1 - i)).flat(),
    ],
  };

  // ---- the rules that are there ----

  function nameOf({ kind, values, text, when, count, isPercent, how }) {
    const name = t(`ruleKind.${kind}`);
    const more = {
      one: () => values[0], two: () => t('ruleTwo', { first: values[0], second: values[1] }), text: () => text, when: () => t(`ruleWhen.${when}`), count: () => (isPercent ? `${count}%` : count),
      how: () => t(`ruleHow.${how}`), formula: () => values[0],
    }[KINDS[kind]];
    return more ? `${name}: ${more()}` : name;
  }
  function pictureOf({ kind, look, bar, points, icons }) {
    if (kind === 'bar') return barPicture(bar);
    if (kind === 'scale') return scalePicture(points.map(({ colour }) => colour));
    return kind === 'signs' ? signsPicture(icons) : sample(look);
  }
  /** The rule beside this one that is about the same cells as far as the page shows, or undefined. */
  function beside(id, step) {
    const group = rules().filter(({ isHere }) => isHere === find(id)?.isHere);
    return group[group.findIndex((rule) => rule.id === id) + step];
  }
  /** One that is higher wins where two give the same cell a look. */
  const move = (id, step) => cells(() => {
    const ids = rules().map((rule) => rule.id).filter((other) => other !== id), next = ids.indexOf(beside(id, step).id);
    ids.splice(step < 0 ? next : next + 1, 0, id);
    engine.orderRules(ids);
    seen = null;
  });
  const ruleLine = (rule) => ({
    id: `rule-${rule.id}`, name: nameOf(rule), over: rule.cells, title: t(`ruleKind.${rule.kind}`), draws: () => pictureOf(rule),
    opens() { draft = find(rule.id) ?? rule; },
    follows: () => JSON.stringify([Boolean(find(rule.id)), draft.kind, draft.points?.map(({ isFrom }) => isFrom), draft.icons]),
    page: () => (find(rule.id) ? [
      { note: t('ruleFor', { cells: find(rule.id).cells }) },
      ...(pictureParts[draft.kind]?.() ?? conditionParts(rule.first)),
      maker(t('ruleChange')),
      {
        id: 'ruleOrder',
        row: [
          { id: 'ruleUp', icon: 'arrow-up', isOff: () => !beside(rule.id, -1), hint: 'hint.ruleFirst', run: move(rule.id, -1) },
          { id: 'ruleDown', icon: 'arrow-down', isOff: () => !beside(rule.id, 1), hint: 'hint.ruleLast', run: move(rule.id, 1) },
        ],
      },
      { id: 'ruleCells', icon: 'select-all', value: () => engine.ruleCells().cells, returns: true, run: cells(() => engine.moveRule(rule.id)) },
      { id: 'ruleDelete', icon: 'trash', returns: true, run: cells(() => engine.removeRule(rule.id)) },
    ] : [{ note: t('ruleGone') }]),
  });

  // ---- the page ----

  const presets = (id, kind, buttons) => ({
    id, page: () => [{ note: t('ruleFor', { cells: engine.ruleCells().cells }) }, { wraps: true, row: buttons().map((button, i) => ({ ...button, returns: true, run: cells(() => engine.putRulePreset(kind, i)) })) }],
  });
  const clear = cells((where) => engine.clearRules(where));
  return {
    id: 'rules',
    follows: () => JSON.stringify([engine.ruleCells(), rules()]),
    page(now) {
      const { cells: range } = engine.ruleCells(), here = rules().filter(({ isHere }) => isHere), others = rules().filter(({ isHere }) => !isHere);
      const listed = (heading, some) => (some.length ? [{ heading }, ...some.slice(0, MOST).map(ruleLine), ...(some.length > MOST ? [{ note: t('ruleMore', { number: some.length - MOST }) }] : [])] : []);
      return [
        { note: t('ruleFor', { cells: range }) },
        {
          id: 'ruleNew', opens() { draft = NEW; }, follows: () => draft.kind + engine.ruleCells().cells,
          page() { const { cells: range, first: cell } = engine.ruleCells(); return [{ note: t('ruleFor', { cells: range }) }, ...conditionParts(cell), maker(t('tool.rulePut'))]; },
        },
        presets('ruleBars', 'bar', () => engine.rulePresets().bars.map((bar, i) => {
          const colour = t(`colour.${BAR_COLOURS[i % BAR_COLOURS.length]}`);
          return { id: `ruleBar-${i}`, name: bar.isFaded ? t('barFaded', { colour }) : t('barFull', { colour }), draws: () => barPicture(bar) };
        })),
        presets('ruleScales', 'scale', () => engine.rulePresets().scales.map((limits, i) => ({ id: `ruleScale-${i}`, name: limits.slice().reverse().map((hex) => t(`colour.${SCALE_COLOURS[hex]}`)).join(', '), draws: () => scalePicture(limits) }))),
        presets('ruleSigns', 'signs', () => allSigns().sets.map((icons, i) => ({ id: `ruleSign-${i}`, name: t(`signSet.${i}`), draws: () => signsPicture(icons) }))),
        ...listed(t('rulesHere'), here), ...listed(t('rulesElsewhere'), others),
        {
          id: 'rulesClear', isOff: () => !rules().length, hint: 'hint.noRules', value: () => '',
          list: () => oneOf('rulesClear', named(['cells', ...(now.table ? ['table'] : []), 'sheet']), (id) => t(`rulesClear.${id}`), () => null, clear),
        },
      ];
    },
  };
}
