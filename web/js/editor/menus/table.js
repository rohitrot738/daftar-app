// The menu "table" of a document. It is there as long as the caret is in a table. What it says and does is about the
// chosen cells, or about the one at the caret.
import { t } from '../../strings.js';
import { placeParts } from './place.js';
import { length } from './small-parts.js';
import { sortPage } from './sort.js';
import { SIDES, tableParts } from './table-parts.js';
import { wordsPage } from './words.js';

// The names of the styles in the file, and what they are called here.
const FAMILIES = {
  'Table Grid': 'net', 'Table Grid Light': 'paleNet', 'Normal Table': 'bare', 'Plain Table': 'plain', 'Grid Table': 'grid', 'List Table': 'list',
  Lined: 'lined', Bordered: 'bordered', 'Bordered & Lined': 'both',
};
const GROUPS = { plain: ['net', 'paleNet', 'bare', 'plain'], grid: ['grid'], list: ['list'], lined: ['lined', 'bordered', 'both'], own: [undefined] };
/** @returns {{family: string|undefined, name: string}} */
function styleOf(name) {
  const [, base, number, accent] = name.match(/^(.+?)(?: (\d))?(?: Light| Dark| Colorful)?(?:\s*- Accent(?: (\d))?)?$/) ?? [];
  const family = FAMILIES[/^Table Grid Light$/.test(name) ? name : base];
  if (!family) return { name };
  const plainName = t(`tableStyle.${family}`, { number: number ?? '' }).trim();
  return { family, name: accent ? t('tableStyle.accent', { name: plainName, number: accent }) : plainName };
}

/**
 * @param {(() => object|null) & {change: Function}} table  what followTable() gives
 * @param {object} text  the tools of pageText()
 */
export function tableGroups(engine, table, text) {
  const { api, Asc } = engine;
  const { change } = table;
  const flip = (id, key, more) => ({ id, isOn: () => table()[key], run: () => change({ [key]: !table()[key] }), ...more });
  const is = (key, value) => ({ isOn: () => table()[key] === value, run: () => change({ [key]: value }) });
  const its = tableParts(engine, table, text, { groups: GROUPS, styleOf });

  const cells = {
    id: 'cells',
    parts: [
      its.choose, its.add, its.remove([{ id: 'deleteCells', icon: 'square-x', run: () => api.asc_RemoveTableCells() }]), its.merge, its.split,
      { id: 'splitTable', icon: 'arrows-split-2', run: () => engine.splitTable(), isOff: () => table().row === 0, hint: 'hint.laterRow' },
    ],
  };
  const design = { id: 'tableLook', parts: [its.style, ...its.looks, ...its.shade, its.borders] };
  const fit = (id, to) => ({ id, text: t(`short.${id}`), isOn: () => table().fit === to, run: () => change({ fit: to }) });
  const size = {
    id: 'tableSize',
    parts: [
      { id: 'tableFit', row: [fit('fitText', 'text'), fit('fitPage', 'page'), fit('fitFixed', 'fixed')] },
      its.columnWidth, its.rowHeight, flip('rowExact', 'rowExact', { isOff: () => !table().rowHeight, hint: 'hint.rowHeight' }), ...its.even,
    ],
  };
  const spacing = length('cellSpacing', () => table().spacing, (mm) => change({ spacing: mm }), { step: 0.05, max: 2 });
  const inCells = { id: 'cellText', parts: [...its.placeOfText, flip('cellWraps', 'wraps'), its.margins([flip('cellMarginsHere', 'ownMargins'), spacing])] };

  // ---- its place ----

  const floats = () => table().floats, unlessWrapped = { isOff: floats, hint: 'hint.wraps' };
  const acrossPage = {
    froms: { text: Asc.c_oAscHAnchor.Text, margin: Asc.c_oAscHAnchor.Margin, page: Asc.c_oAscHAnchor.Page },
    aligns: { left: Asc.c_oAscXAlign.Left, center: Asc.c_oAscXAlign.Center, right: Asc.c_oAscXAlign.Right, inside: Asc.c_oAscXAlign.Inside, outside: Asc.c_oAscXAlign.Outside },
    icons: { left: { icon: 'layout-align-left' }, center: { icon: 'layout-align-center' }, right: { icon: 'layout-align-right' } },
  };
  const downPage = {
    froms: { text: Asc.c_oAscVAnchor.Text, margin: Asc.c_oAscVAnchor.Margin, page: Asc.c_oAscVAnchor.Page },
    aligns: { top: Asc.c_oAscYAlign.Top, center: Asc.c_oAscYAlign.Center, bottom: Asc.c_oAscYAlign.Bottom, inside: Asc.c_oAscYAlign.Inside, outside: Asc.c_oAscYAlign.Outside },
    icons: { top: { icon: 'layout-align-top' }, center: { icon: 'layout-align-middle' }, bottom: { icon: 'layout-align-bottom' } },
  };
  const gap = (side) => length(`placeGap-${side}`, () => table().gaps[side], (mm) => change({ gaps: { ...table().gaps, [side]: mm } }), { name: t(`gap.${side}`), step: 0.1, max: 20 });
  const place = {
    id: 'tablePlace',
    parts: [
      {
        id: 'tableAlign',
        row: [
          { id: 'tableLeft', icon: 'layout-align-left', ...is('align', 0), ...unlessWrapped }, { id: 'tableCentre', icon: 'layout-align-center', ...is('align', 1), ...unlessWrapped },
          { id: 'tableRight', icon: 'layout-align-right', ...is('align', 2), ...unlessWrapped },
        ],
      },
      length('tableIndent', () => table().indent, (mm) => change({ indent: mm }), { min: -20, max: 50, start: 0, isOff: () => floats() || table().align !== 0 }),
      flip('tableWraps', 'floats', { isOff: () => !table().canFloat, hint: 'hint.cannotWrap' }),
      {
        id: 'tablePlace', isOff: () => !floats(), hint: 'hint.noWrap',
        page: () => [
          ...placeParts('X', acrossPage, () => table().placeX, (placeX) => change({ placeX })), ...placeParts('Y', downPage, () => table().placeY, (placeY) => change({ placeY })),
          ...SIDES.map(gap),
        ],
      },
    ],
  };

  // ---- its content ----

  const data = {
    id: 'tableData',
    parts: [
      sortPage('tableSort', { texts: engine.rowTexts, isHeader: () => table().row === 0 && table().header === true, order: engine.orderRows, isOff: () => !table().canSort, hint: 'hint.joinedCells', isText: true }),
      formula(engine),
      flip('tableHeader', 'header', { isOff: () => table().row !== 0, hint: 'hint.firstRow' }), flip('rowsWhole', 'whole'),
      {
        id: 'tableToText', value: () => '',
        list: () => Object.entries({ paragraph: [1], tab: [2], comma: [3, ','], semicolon: [3, ';'], space: [3, ' '] }).map(([id, [kind, sign]]) => ({
          id: `toText-${id}`, name: t(`toText.${id}`), closes: true, run: () => api.asc_ConvertTableToText(kind, sign?.charCodeAt(0), true),
        })),
      },
      wordsPage('tableWords', table, change),
    ],
  };
  return [cells, design, size, inCells, place, data];
}

// ---- formulas ----

const FUNCTIONS = {
  SUM: 'ABOVE', AVERAGE: 'ABOVE', COUNT: 'ABOVE', MAX: 'ABOVE', MIN: 'ABOVE', PRODUCT: 'ABOVE',
  ROUND: 'SUM(ABOVE), 2', INT: 'SUM(ABOVE)', ABS: 'A1', MOD: 'A1, 2', IF: 'A1>0, 1, 0', SIGN: 'A1', AND: 'A1>0, B1>0', OR: 'A1>0, B1>0', NOT: 'A1>0', DEFINED: 'A1',
};
const WHERE = ['ABOVE', 'LEFT', 'BELOW', 'RIGHT'], ANY = /\b(ABOVE|LEFT|BELOW|RIGHT)\b/i;
const LOOKS = { '': '', '0': '1235', '0.00': '1234.50', ',0': '1,235', ',0.00': '1,234.50', '\u20b9,0.00': '\u20b91,234.50', '0%': '12%', '0.00%': '12.35%' };

function formula({ api }) {
  let text = '', look = '';
  const lookName = (one) => (one ? LOOKS[one] ?? one : t('part.byItself'));
  return {
    id: 'tableFormula', value: () => '',
    opens() {
      [text, look] = api.asc_ParseTableFormulaInstrLine(api.asc_GetTableFormula()).map((part) => (part ?? '').replace(/^=/, '').trim());
      text ||= 'SUM(ABOVE)';
      look ??= '';
    },
    page: () => [
      { id: 'formulaText', field: 'text', value: () => text, set: (typed) => { text = typed.trim().replace(/^=/, ''); } },
      {
        id: 'formulaKind', value: () => text.match(/^[A-Z]+(?=\()/i)?.[0].toUpperCase() ?? '',
        list: () => Object.entries(FUNCTIONS).map(([name, usual]) => ({
          id: `formula-${name}`, name: t(`formula.${name}`), isOn: () => text.toUpperCase().startsWith(`${name}(`),
          run() { text = `${name}(${usual === 'ABOVE' ? text.match(ANY)?.[0] ?? usual : usual})`; },
        })),
      },
      {
        id: 'formulaPart', isOff: () => !ANY.test(text), hint: 'hint.formulaPart', value: () => { const [part] = text.match(ANY) ?? []; return part ? t(`formulaPart.${part.toUpperCase()}`) : ''; },
        list: () => WHERE.map((part) => ({ id: `formulaPart-${part}`, name: t(`formulaPart.${part}`), isOn: () => text.match(ANY)?.[0].toUpperCase() === part, run: () => { text = text.replace(ANY, part); } })),
      },
      { id: 'formulaLook', value: () => lookName(look), list: () => Object.keys(LOOKS).map((one) => ({ id: `formulaLook-${one}`, name: lookName(one), isOn: () => look === one, run: () => { look = one; } })) },
      { id: 'formulaMake', icon: 'check', returns: true, isOff: () => !text, hint: 'hint.equation', run: () => api.asc_AddTableFormula(api.asc_CreateInstructionLine(`=${text}`, look)) },
    ],
  };
}
