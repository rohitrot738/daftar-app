// The group "paragraph" of the menu "home" of a document, and what presentations have of it, too.
import { t } from '../../strings.js';
import { colours, fromColour, toColour } from '../tools-text.js';
import { moreColours } from './more-colours.js';
import { sortPage } from './sort.js';

export const MM_PER_POINT = 25.4 / 72;
const CM = 10; // the engine counts in mm
const AUTO = 1, AT_LEAST = 0, EXACT = 2; // the engine's numbers for the rule of a line's height: times, at least, exactly
const NONE = 0, SINGLE = 1; // kinds of a border
const DROP = 1, MARGIN = 2; // where a drop cap stands. 0: it is an ordinary letter

const round = (number) => Math.round(number * 100) / 100;

/** Keeps what this group shows up to date in `state`: `paragraph` is what the engine says, or null in a picture. */
export function followParagraph({ on, Asc }, state) {
  on('asc_onFocusObject', (objects) => state.set({
    paragraph: objects.find((object) => object.get_ObjectType() === Asc.c_oAscTypeSelectElement.Paragraph)?.get_ObjectValue() ?? null,
  }));
}

const symbol = (sign, font) => JSON.stringify({
  Type: 'bullet', Lvl: [{ lvlJc: 'left', suff: 'tab', numFmt: { val: 'bullet' }, lvlText: sign, rPr: { rFonts: { ascii: font, cs: font, eastAsia: font, hAnsi: font } } }],
});
const number = (format, text) => JSON.stringify({ Type: 'number', Lvl: [{ lvlJc: 'left', suff: 'tab', numFmt: { val: format }, lvlText: text }] });
/** Every level has its own: from the first to the ninth. */
const levels = (parts) => JSON.stringify({
  Type: 'number',
  Lvl: Array.from({ length: 9 }, (_, i) => {
    const [format, text] = parts[i % parts.length];
    return { lvlJc: 'left', suff: 'tab', numFmt: { val: format }, lvlText: text.replace('#', `%${i + 1}`).replace('…', Array.from({ length: i + 1 }, (_, j) => `%${j + 1}.`).join('')), pPr: { ind: { left: 720 + 360 * i, firstLine: -360 } } };
  }),
});

const BULLETS = {
  dot: ['●', symbol('·', 'Symbol')], ring: ['○', symbol('o', 'Courier New')], square: ['■', symbol('§', 'Wingdings')], diamonds: ['❖', symbol('v', 'Wingdings')],
  arrow: ['➢', symbol('Ø', 'Wingdings')], tick: ['✓', symbol('ü', 'Wingdings')], dash: ['–', symbol('–', 'Arial')],
};
const NUMBERS = {
  '1. 2. 3.': number('decimal', '%1.'), '1) 2) 3)': number('decimal', '%1)'), '(1) (2) (3)': number('decimal', '(%1)'),
  '\u0967. \u0968. \u0969.': number('hindiNumbers', '%1.'), '\u0905. \u0906. \u0907.': number('hindiConsonants', '%1.'), '\u0915. \u0916. \u0917.': number('hindiVowels', '%1.'), // these are the names in the format
  'A. B. C.': number('upperLetter', '%1.'), 'a) b) c)': number('lowerLetter', '%1)'), 'a. b. c.': number('lowerLetter', '%1.'),
  'I. II. III.': number('upperRoman', '%1.'), 'i. ii. iii.': number('lowerRoman', '%1.'),
};
const LEVELS = {
  '1) a) i)': levels([['decimal', '#)'], ['lowerLetter', '#)'], ['lowerRoman', '#)']]),
  '1. 1.1. 1.1.1.': levels([['decimal', '…']]),
  '❖ ➢ ■': JSON.stringify({ Type: 'bullet', Lvl: Array.from({ length: 9 }, (_, i) => ({ ...JSON.parse(symbol(['v', 'Ø', '§'][i % 3], 'Wingdings')).Lvl[0], pPr: { ind: { left: 720 + 360 * i, firstLine: -360 } } })) }),
};

const spacing = (now) => now.paragraph?.get_Spacing();

/** The room around a paragraph. The menu "layout" has it, too. */
export function distances({ api }) {
  const points = (mm) => (mm >= 0 ? round(mm / MM_PER_POINT) : undefined); // below: like on a web page, or several
  const around = (id, get, side) => ({ id, step: 6, min: 0, max: 1584, digits: 1, start: 0, unit: t('unit.point'), value: (now) => points(spacing(now)?.[get]()), set: (value) => api.put_LineSpacingBeforeAfter(side, value * MM_PER_POINT) });
  const indent = (id, get, set, min) => ({
    id, step: 0.25, min, max: 50, start: 0, unit: t('unit.cm'), value: (now) => { const mm = now.paragraph?.get_Ind()?.[get](); return Number.isFinite(mm) ? round(mm / CM) : undefined; }, set: (cm) => set(cm * CM),
  });
  return {
    indentLeft: indent('indentLeft', 'get_Left', (mm) => api.put_PrIndent(mm), -20),
    indentRight: indent('indentRight', 'get_Right', (mm) => api.put_PrIndentRight(mm), -20),
    indentFirst: indent('indentFirst', 'get_FirstLine', (mm) => api.put_PrFirstLineIndent(mm), -20),
    spaceBefore: around('spaceBefore', 'get_Before', 0),
    spaceAfter: around('spaceAfter', 'get_After', 1),
  };
}

/** Changes the chosen paragraphs, in one step: `put` writes into the engine's properties what becomes different. */
export const changeParagraphs = ({ api, Asc }) => (put) => {
  const change = new Asc.asc_CParagraphProperty();
  put(change);
  api.paraApply(change);
};

/** How far a line is from the next one: so many times its height, exactly so much, or that at least. */
export function lineDistances({ api }) {
  const setLine = (rule, value) => api.put_PrLineSpacing(rule, value);
  const lineOf = (rule) => (now) => (spacing(now)?.get_LineRule() === rule ? spacing(now).get_Line() / MM_PER_POINT : undefined);
  const height = (id, rule) => ({ id, step: 1, min: 1, max: 1584, digits: 1, start: 12, unit: t('unit.point'), value: lineOf(rule), set: (points) => setLine(rule, points * MM_PER_POINT + 1e-6) }); // the engine cuts what is less than a whole twentieth
  return {
    lineSpacing: { id: 'lineSpacing', row: [1, 1.15, 1.5, 2, 2.5, 3].map((times) => ({ id: `lines-${times}`, text: String(times), name: t('lines', { times }), isOn: (now) => spacing(now)?.get_LineRule() === AUTO && Math.abs(spacing(now).get_Line() - times) < 0.01, run: () => setLine(AUTO, times) })) },
    lineExact: height('lineExact', EXACT),
    lineAtLeast: height('lineAtLeast', AT_LEAST),
  };
}

/** The page for the places where a tab stops. */
export function tabsPart(engine) {
  const { Asc } = engine, { Left, Center, Right, Decimal } = Asc.c_oAscTabType, TABS = { tabLeft: Left, tabCenter: Center, tabRight: Right, tabDecimal: Decimal };
  const next = { at: 2.5, kind: Left };
  const stops = (now) => { const tabs = now.paragraph?.get_Tabs(); return Array.from({ length: tabs?.get_Count() ?? 0 }, (_, i) => tabs.get_Tab(i)); };
  const setStops = (all) => changeParagraphs(engine)((change) => {
    const tabs = new Asc.asc_CParagraphTabs();
    for (const [mm, kind] of all) tabs.add_Tab(new Asc.asc_CParagraphTab(mm, kind));
    change.put_Tabs(tabs);
  });
  const plain = (tab) => [tab.get_Pos(), tab.get_Value()];
  return {
    id: 'tabs',
    value: (now) => stops(now).map((tab) => round(tab.get_Pos() / CM)).join(' · '),
    follows: (now) => String(stops(now).map(plain)),
    page: (now) => [
      { id: 'tabAt', step: 0.5, min: 0, max: 50, unit: t('unit.cm'), value: () => next.at, set: (cm) => { next.at = cm; } },
      { id: 'tabKind', row: Object.entries(TABS).map(([id, kind]) => ({ id, text: () => t(`tool.${id}`), isOn: () => next.kind === kind, run: () => { next.kind = kind; } })) },
      { id: 'tabAdd', icon: 'plus', run: (now) => setStops([...stops(now).map(plain).filter(([mm]) => Math.abs(mm - next.at * CM) > 0.1), [next.at * CM, next.kind]]) },
      ...stops(now).map((tab, i) => ({
        id: `tabRemove-${i}`, icon: 'x', name: t('tab.remove', { cm: round(tab.get_Pos() / CM) }),
        run: (now) => setStops(stops(now).map(plain).filter((_, j) => j !== i)),
      })),
    ],
  };
}

/** A switch for something that the engine says of a paragraph with `get` and takes with `put`. */
export const paragraphSwitch = (engine, id, get, put) => ({ id, isOn: (now) => now.paragraph?.[get](), run: (now) => changeParagraphs(engine)((change) => change[put](!now.paragraph?.[get]())) });

/**
 * @param {object} text  the tools of pageText()
 * @param {object[]} lists  the buttons for lists that are in the row below, too
 */
export function paragraphGroup(engine, text, lists) {
  const { api, Asc } = engine;
  const apply = changeParagraphs(engine);

  // ---- lists ----

  const kinds = (id, all) => ({
    id,
    list: () => Object.entries(all).map(([name, value]) => {
      const [text, json] = Array.isArray(value) ? [t(`bullet.${name}`), value[1]] : [name, value];
      return { id: `${id}-${name}`, name: Array.isArray(value) ? `${value[0]}  ${text}` : text, isOn: () => api.asc_IsCurrentNumberingPreset(json, id !== 'listLevels'), run: () => api.put_ListTypeCustom(json) };
    }),
    value: () => '',
  });
  const noNumbers = (now) => now.list !== 'numbers';

  // ---- order ----

  /** What stands before, between and behind the tabs. */
  function columns() {
    const rows = engine.paragraphTexts().map((line) => line.split('\t').map((part) => part.trim())), most = Math.max(...rows.map(({ length }) => length));
    return rows.map((row) => Array.from({ length: most }, (_, i) => row[i] ?? ''));
  }

  const { indentLeft, indentRight, indentFirst, spaceBefore, spaceAfter } = distances(engine);
  const { lineSpacing, lineExact, lineAtLeast } = lineDistances(engine);

  // ---- colour and borders ----

  const shade = (now) => {
    const shd = now.paragraph?.get_Shade();
    return shd && shd.get_Value() !== Asc.c_oAscShd.Nil ? fromColour(shd.get_Color()) : null;
  };
  const putShade = (hex) => api.put_ParagraphShade(true, toColour(engine, hex), true);
  const SIDES = ['Top', 'Bottom', 'Left', 'Right', 'Between'];
  const hasBorder = (now, side) => now.paragraph?.get_Borders()?.[`get_${side}`]()?.get_Value() === SINGLE;
  const setBorders = (sides, isOn) => apply((change) => {
    const borders = new Asc.asc_CParagraphBorders();
    for (const side of sides) {
      const border = new Asc.asc_CTextBorder();
      border.put_Value(isOn ? SINGLE : NONE);
      border.put_Size(isOn ? 0.5 * MM_PER_POINT : 0);
      border.put_Space(isOn ? (side === 'Left' || side === 'Right' ? 4 : 1) * MM_PER_POINT : 0);
      border.put_Color(toColour(engine, '000000'));
      borders[`put_${side}`](border);
    }
    change.put_Borders(borders);
  });
  const border = (id, icon, side) => ({ id, ...icon, isOn: (now) => hasBorder(now, side), run: (now) => setBorders([side], !hasBorder(now, side)) });
  const box = SIDES.slice(0, 4);

  const onOff = (id, get, put) => paragraphSwitch(engine, id, get, put);
  const outline = (now) => now.paragraph?.get_OutlineLvl() ?? -1;

  return {
    id: 'paragraph',
    parts: [
      { row: [...lists, { id: 'outdent', icon: 'indent-decrease', run: () => api.DecreaseIndent() }, { id: 'indent', icon: 'indent-increase', run: () => api.IncreaseIndent() }] },
      kinds('bulletKind', BULLETS),
      kinds('numberKind', NUMBERS),
      kinds('listLevels', LEVELS),
      { id: 'numberFrom', step: 1, min: 0, max: 32767, digits: 0, start: 1, value: (now) => (noNumbers(now) ? undefined : api.asc_GetCalculatedNumberingValue()), isOff: noNumbers, set: (value) => api.asc_RestartNumbering(value) },
      { id: 'numberOn', icon: 'list-numbers', isOff: noNumbers, hint: 'hint.noNumbers', run: () => api.asc_ContinueNumbering() },
      { id: 'align', row: text.align.choices },
      sortPage('paragraphSort', { texts: columns, isHeader: () => false, order: engine.orderParagraphs, isOff: () => engine.paragraphTexts().length < 2, hint: 'hint.oneParagraph', isText: true }),
      lineSpacing,
      lineExact,
      lineAtLeast,
      spaceBefore,
      spaceAfter,
      { id: 'contextual', isOn: (now) => now.paragraph?.get_ContextualSpacing(), run: (now) => apply((change) => change.put_ContextualSpacing(!now.paragraph?.get_ContextualSpacing())) },
      indentLeft,
      indentRight,
      indentFirst,
      {
        id: 'shade',
        row: [
          { id: 'shade-none', icon: 'circle-off', isOn: (now) => shade(now) === null, run: () => api.put_ParagraphShade(false, null, true) },
          ...colours('shade', putShade, shade),
        ],
      },
      moreColours('shade', shade, putShade),
      {
        id: 'paragraphBorders',
        row: [
          { id: 'borderNone', icon: 'border-none', isOn: (now) => !SIDES.some((side) => hasBorder(now, side)), run: () => setBorders(SIDES, false) },
          { id: 'borderBox', icon: 'square', isOn: (now) => box.every((side) => hasBorder(now, side)), run: (now) => setBorders(box, !box.every((side) => hasBorder(now, side))) },
          border('borderTop', { icon: 'border-top' }, 'Top'), border('borderBottom', { icon: 'border-bottom' }, 'Bottom'), border('borderLeft', { icon: 'border-left' }, 'Left'),
          border('borderRight', { icon: 'border-right' }, 'Right'), border('borderBetween', { icon: 'border-horizontal' }, 'Between'),
        ],
      },
      tabsPart(engine),
      onOff('keepLines', 'get_KeepLines', 'put_KeepLines'),
      onOff('keepNext', 'get_KeepNext', 'put_KeepNext'),
      onOff('widow', 'get_WidowControl', 'put_WidowControl'),
      onOff('pageBefore', 'get_PageBreakBefore', 'put_PageBreakBefore'),
      onOff('noLineNumbers', 'get_SuppressLineNumbers', 'put_SuppressLineNumbers'),
      onOff('fromRight', 'get_RtlDirection', 'put_RtlDirection'),
      {
        id: 'outline', value: (now) => (outline(now) >= 0 ? t('level', { level: outline(now) + 1 }) : t('level.text')),
        list: () => [-1, 0, 1, 2, 3, 4, 5, 6, 7, 8].map((level) => ({ id: `outline-${level + 1}`, name: level < 0 ? t('level.text') : t('level', { level: level + 1 }), isOn: (now) => outline(now) === level, run: () => api.put_ParagraphOutlineLvl(level) })),
      },
    ],
  };
}

/** The first letter of a paragraph: an ordinary one, a large one in the text, or one in the margin. */
export function dropCapRow({ api }) {
  const dropped = (now) => now.paragraph?.get_FramePr()?.get_DropCap() ?? 0;
  const drop = (id, icon, place) => ({
    id, ...icon, isOn: (now) => dropped(now) === place, isOff: (now) => place !== 0 && !dropped(now) && !now.paragraph?.get_CanAddDropCap(), hint: 'hint.dropCap',
    run(now) {
      if (dropped(now)) api.removeDropcap(true);
      if (place) api.asc_addDropCap(place === DROP);
    },
  });
  return { id: 'dropCap', row: [drop('dropNone', { icon: 'circle-off' }, 0), drop('dropIn', { icon: 'letter-case-upper' }, DROP), drop('dropMargin', { icon: 'indent-decrease' }, MARGIN)] };
}
