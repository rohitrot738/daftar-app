// What may be written in a cell: numbers and days between limits, words from a list, an own formula. And the words that a cell offers, and the cells that break their rule.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { withoutDollars, withoutSheet } from '../cell-names.js';
import { numberOf } from '../parts.js';
import { openSheet } from './sheet-page.js';
import { oneOf } from './small-parts.js';

const KINDS = ['any', 'whole', 'decimal', 'list', 'date', 'time', 'length', 'own'], WAYS = ['between', 'outside', 'is', 'isNot', 'more', 'atLeast', 'less', 'atMost'], FROM = ['typed', 'cells'], STYLES = ['stop', 'warn', 'inform'];
const NUMBERS = ['whole', 'decimal', 'length'], TIMES = ['date', 'time'];
const FIXED = /^=(?:(?:'(?:[^']|'')+'|[^'!:$]+)!)?\$[A-Z]{1,3}\$\d+(?::\$[A-Z]{1,3}\$\d+)?$/; // cells that stay the same for every cell of the rule
const MANY = 8, MOST = 200; // more words than MANY need a search, and so many stand on the page
const TITLE = 32, TEXT = 255; // so many letters a file keeps
const same = (ids) => Object.fromEntries(ids.map((id) => [id, id]));
const isTwo = (is) => is === 'between' || is === 'outside';
export const isFormula = (text) => text.startsWith('=');

/** A formula as the person has it on the page: cells that stay the same by their plain name. */
export const shownFormula = (engine, text) => (FIXED.test(text) ? withoutSheet(withoutDollars(text.slice(1)), openSheet(engine)) : text);

export function checkingParts(engine, cells) {
  let here, draft, hasFormula, isEverywhere, isDone;
  const put = (part) => { draft = { ...draft, ...part }; };
  const putInto = (name) => (part) => put({ [name]: { ...draft[name], ...part } });

  function read() {
    here = engine.checkHere();
    draft = {
      ...here, first: shownFormula(engine, here.first), second: shownFormula(engine, here.second),
      own: here.kind === 'own' ? here.first : '', from: here.kind === 'list' && !here.items ? 'cells' : 'typed', words: here.items?.join('\n') ?? '',
    };
    hasFormula = isFormula(here.first) || isFormula(here.second);
    isEverywhere = false;
  }

  /** What stands in a field, as the engine takes it. The name of a cell means that cell, for every cell of the rule. */
  function toEngine(text) {
    const plain = text.trim(), number = numberOf(plain);
    if (number !== null) return String(number);
    if (!isFormula(plain) && engine.isCells(plain)) return `=${withoutSheet(engine.fullCells(plain), openSheet(engine))}`;
    return plain;
  }
  /** Cells that were chosen on the sheet, without what everybody knows about them. */
  const tidy = (text) => (!isFormula(text.trim()) && engine.isCells(text) ? withoutSheet(withoutDollars(text.trim()), openSheet(engine)) : text);
  const make = cells(() => {
    const { kind, from, words, own, first, second } = draft, isList = kind === 'list', isTime = TIMES.includes(kind) && !hasFormula;
    const source = toEngine(first), limits = isTime ? { first, second } : { first: toEngine(first), second: toEngine(second) };
    const problem = engine.setCheck({
      ...draft, items: isList && from === 'typed' ? words.split('\n') : null,
      ...(isList ? { first: source && !isFormula(source) ? `=${source}` : source } : kind === 'own' ? { first: own } : limits),
    }, isEverywhere);
    isDone = !problem;
    if (problem) toast(t(`checkProblem.${problem}`));
  });

  const group = (kind) => (NUMBERS.includes(kind) ? 'numbers' : kind);
  function setKind(kind) {
    if (group(kind) !== group(draft.kind)) {
      put({ first: '', second: '' });
      hasFormula = false;
    }
    put({ kind });
  }
  const limit = (id, part) => ({
    id, name: isTwo(draft.is) ? t(`tool.${id}`) : t('checkValue'), value: () => draft[part], set: (text) => put({ [part]: tidy(text) }),
    ...(TIMES.includes(draft.kind) && !hasFormula ? { field: draft.kind } : { field: 'text', late: true, picks: true, max: 8000 }),
  });
  const limits = () => [
    { id: 'checkIs', value: () => t(`filterIs.${draft.is}`), list: () => oneOf('checkIs', same(WAYS), (is) => t(`filterIs.${is}`), () => draft.is, (is) => put({ is })) },
    limit('checkFirst', 'first'),
    ...(isTwo(draft.is) ? [limit('checkSecond', 'second')] : []),
    ...(TIMES.includes(draft.kind) ? [{ id: 'checkByCells', isOn: () => hasFormula, run: () => { hasFormula = !hasFormula; put({ first: '', second: '' }); } }] : [{ note: t('check.limits') }]),
  ];
  const parts = {
    any: () => [{ note: t('check.any') }],
    list: () => [
      { id: 'checkFrom', value: () => t(`checkFrom.${draft.from}`), list: () => oneOf('checkFrom', same(FROM), (from) => t(`checkFrom.${from}`), () => draft.from, (from) => put({ from })) },
      draft.from === 'typed'
        ? { id: 'checkItems', field: 'lines', max: 2000, value: () => draft.words, set: (words) => put({ words }) }
        : { id: 'checkCells', field: 'text', late: true, picks: true, max: 8000, value: () => draft.first, set: (text) => put({ first: tidy(text) }) },
      { id: 'checkArrow', isOn: () => draft.hasArrow, run: () => put({ hasArrow: !draft.hasArrow }) },
    ],
    own: () => [
      { id: 'checkOwn', field: 'text', max: 8000, value: () => draft.own, set: (own) => put({ own }) },
      { note: t('check.own', { cell: engine.ruleCells().first }) },
    ],
  };

  const putHint = putInto('hint'), putRefusal = putInto('refusal');
  const switchOf = (id, name, change) => ({ id, isOn: () => draft[name].isOn, run: () => change({ isOn: !draft[name].isOn }) });
  const wordsOf = (id, name, change) => [
    { id: `${id}Title`, field: 'text', max: TITLE, value: () => draft[name].title, set: (title) => change({ title, ...(title && { isOn: true }) }) },
    { id: `${id}Text`, field: 'lines', max: TEXT, value: () => draft[name].text, set: (text) => change({ text, ...(text && { isOn: true }) }) },
  ];
  const hintPart = {
    id: 'checkHint', value: () => (draft.hint.isOn ? draft.hint.title || draft.hint.text || t('part.on') : ''),
    page: () => [{ note: t('checkHint.about') }, switchOf('hintOn', 'hint', putHint), ...wordsOf('hint', 'hint', putHint)],
  };
  const refusalPart = {
    id: 'checkRefusal', value: () => (draft.refusal.isOn ? t(`refusalWay.${draft.refusal.way}`) : t('refusal.none')),
    page: () => [
      switchOf('refusalOn', 'refusal', putRefusal),
      { id: 'refusalWay', value: () => t(`refusalWay.${draft.refusal.way}`), list: () => oneOf('refusalWay', same(STYLES), (way) => t(`refusalWay.${way}`), () => draft.refusal.way, (way) => putRefusal({ way })) },
      ...wordsOf('refusal', 'refusal', putRefusal),
    ],
  };

  let values = [], search = '';
  return [
    {
      id: 'check', opens: read, follows: () => JSON.stringify([here, draft.kind, draft.is, draft.from, hasFormula]),
      page: () => [
        { note: t('check.cells', { cells: engine.chosenCells() }) },
        ...(here.state === 'several' ? [{ note: t('check.several') }] : here.state === 'some' ? [{ note: t('check.some') }] : []),
        { id: 'checkKind', value: () => t(`checkKind.${draft.kind}`), list: () => oneOf('checkKind', same(KINDS), (kind) => t(`checkKind.${kind}`), () => draft.kind, setKind) },
        ...(parts[draft.kind] ?? limits)(),
        ...(draft.kind === 'any' ? [] : [{ id: 'checkEmpty', isOn: () => draft.mayBeEmpty, run: () => put({ mayBeEmpty: !draft.mayBeEmpty }) }]),
        hintPart,
        ...(draft.kind === 'any' ? [] : [refusalPart]),
        ...(here.others ? [{ id: 'checkEverywhere', under: t('check.others', { count: here.others }), isOn: () => isEverywhere, run: () => { isEverywhere = !isEverywhere; } }] : []),
        { id: 'checkMake', icon: 'check', returns: () => isDone, run: make },
        { id: 'checkRemove', icon: 'trash', isOff: () => here.state === 'none', hint: 'hint.noCheck', returns: true, run: cells(engine.removeCheck) },
      ],
    },
    {
      id: 'pickValue', needsAll: 'text', isOff: () => !engine.valuesHere().length, hint: 'hint.noValues', opens() { values = engine.valuesHere(); search = ''; }, follows: () => JSON.stringify([values, search]),
      page() {
        const found = values.map((text, i) => ({ text, i })).filter(({ text }) => text.toLowerCase().includes(search.toLowerCase()));
        return [
          ...(values.length > MANY ? [{ id: 'valueSearch', field: 'text', late: true, value: () => search, set: (text) => { search = text.trim(); } }] : []),
          ...found.slice(0, MOST).map(({ text, i }) => ({ id: `value-${i}`, name: text, choice: true, closes: true, run: cells(() => engine.putValue(i)) })),
          ...(found.length > MOST ? [{ note: t('values.more', { count: found.length - MOST }) }] : []),
          ...(found.length ? [] : [{ note: t('values.none') }]),
        ];
      },
    },
    {
      id: 'wrongCells', needsAll: 'nothing', travels: true, follows: () => JSON.stringify(engine.wrongCells()),
      page() {
        const found = engine.wrongCells();
        if (!found.length) return [{ note: t('wrongCells.none') }];
        return found.slice(0, MOST).map(({ cell, text }, i) => ({ id: `wrong-${i}`, name: cell, under: text, choice: true, run: () => engine.api.asc_findCell(cell) }));
      },
    },
  ];
}
