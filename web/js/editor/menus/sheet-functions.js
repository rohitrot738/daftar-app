// The functions of a sheet: found by their names and by what they do, with a line for each thing that they take.
import { getLanguage, t } from '../../strings.js';
import { withoutSheet } from '../cell-names.js';
import { argumentOf, callsIn, fieldsOf, findFunctions, textsOf, valuesOf } from '../formula-parts.js';
import { openSheet } from './sheet-page.js';

const KINDS = ['money', 'logic', 'text', 'date', 'lookup', 'math', 'statistics', 'engineering', 'information', 'database', 'old'];
const USUAL = ['SUM', 'IF', 'SUMIF', 'COUNTIF', 'VLOOKUP', 'ROUND', 'PMT', 'TODAY']; // until the person has used others
const MOST = 50; // so many lines at once are enough to look through
const ERRORS = { '#DIV/0!': 'divided', '#NAME?': 'name', '#VALUE!': 'value', '#REF!': 'gone', '#N/A': 'missing', '#NUM!': 'number', '#NULL!': 'apart', '#SPILL!': 'spill', '#CALC!': 'list' };

/** What an error in a cell means. */
export const meaningOf = (error) => t(`cellError.${ERRORS[error] ?? 'other'}`);
/** What comes of a formula, in words. @param {{text: string, isError: boolean}|null} result  from the engine */
const inWords = (result) => (result ? t('function.result', { result: result.text }) + (result.isError ? `\n${meaningOf(result.text)}` : '') : t('function.unfinished'));

/** What stands for something that a function takes. The first words alone are enough where there is little room. */
const nameOf = ({ word, number }, words) => (number ? `${words[word][getLanguage()]} ${number}` : words[word][getLanguage()]);
const shortNameOf = (field, words) => nameOf(field, words).replace(/\s*[:,(].*?(?= \d+$|$)/, '…');

/**
 * @param {{functions: object, words: object}} texts  see function-texts.js
 * @param {{last: string[], keep: (names: string[]) => void}} used  the functions of the last time
 */
export function functionParts(engine, cells, state, { functions, words }, used) {
  const { api, Asc } = engine;
  const about = (name) => functions[name][getLanguage()];
  const cellHere = () => engine.chosenCells().split(/[:,]/)[0];
  function remember(name) {
    used.last = [name, ...used.last.filter((other) => other !== name)].slice(0, USUAL.length);
    used.keep(used.last);
  }

  /** The page of a function. @param {{formula: string, start: number, end: number, texts: string[]}} [call]  where it stands already */
  function pageOf(name, call) {
    const { takes } = functions[name];
    let values = {};
    const fields = () => fieldsOf(takes, values), missing = () => fields().find(({ id, isNeeded }) => isNeeded && !values[id]);
    const written = () => `${name}(${textsOf(takes, values).join(',')})`;
    const field = (one) => ({
      id: `arg-${one.id}`, name: one.isNeeded ? nameOf(one, words) : t('function.optional', { name: nameOf(one, words) }), field: 'text', late: true, picks: true, max: 8000,
      value: () => values[one.id] ?? '', set: (text) => { values[one.id] = argumentOf(withoutSheet(text, openSheet(engine)), one.word, engine.isExpression); },
    });
    return {
      title: name, opens() { values = call ? valuesOf(takes, call.texts) : {}; },
      page: () => [
        { note: about(name) },
        { piece: () => fields().map(field), follows: () => fields().map(({ id }) => id).join() },
        { note: () => (missing() ? t('function.missing', { name: nameOf(missing(), words) }) : inWords(engine.resultOf(`=${written()}`))) },
        {
          id: 'functionPut', name: t('function.put', { cell: cellHere() }), icon: 'check', closes: true, isOff: () => Boolean(missing()), hint: 'hint.missing',
          run() {
            remember(name);
            engine.putFormula(call ? call.formula.slice(0, call.start) + written() + call.formula.slice(call.end) : `=${written()}`);
          },
        },
      ],
    };
  }

  /** While a formula is being written the name goes to the caret. */
  const lineOf = (name) => (state.now.editing ? {
    id: `function-${name}`, name, under: about(name), choice: true, closes: true, writes: true,
    run() { remember(name); api.asc_insertInCell(name, Asc.c_oAscPopUpSelectorType.Func, false); },
  } : { id: `function-${name}`, name, under: about(name), ...pageOf(name) });

  let text = '';
  const list = {
    id: 'functions',
    opens() { text = ''; },
    page: () => [
      { id: 'findFunction', field: 'text', value: () => text, set: (written) => { text = written; } },
      { piece: () => (text.trim() ? found() : [{ heading: t('function.usual') }, ...often().map(lineOf), { heading: t('function.kinds') }, ...KINDS.map(kindPage)]), follows: () => text.trim() },
    ],
  };
  const often = () => [...new Set([...used.last.filter((name) => functions[name]), ...USUAL])].slice(0, USUAL.length);
  const kindPage = (kind) => ({ id: `kind-${kind}`, name: t(`functions.${kind}`), page: () => Object.values(functions).filter((one) => one.kind === kind).map(({ name }) => lineOf(name)) });
  function found() {
    const names = findFunctions(functions, text).map(({ name }) => name);
    if (!names.length) return [{ note: t('function.none') }];
    return [...names.slice(0, MOST).map(lineOf), ...(names.length > MOST ? [{ note: t('function.more') }] : [])];
  }

  const callsHere = () => { const formula = engine.formulaHere(); return callsIn(formula).filter(({ name }) => functions[name]).map((call) => ({ ...call, formula, text: formula.slice(call.start, call.end) })); };
  const sum = (name, look) => ({ ...look, wide: true, closes: true, writes: true, run: cells(() => api.asc_insertInCell(name, Asc.c_oAscPopUpSelectorType.Func, true)) });
  return {
    list,
    sums: {
      id: 'sums', wraps: true,
      row: [
        sum('SUM', { id: 'sum', icon: 'sum' }), sum('AVERAGE', { id: 'averageCells', icon: 'math-avg' }), sum('COUNT', { id: 'countCells', icon: '123' }),
        sum('MAX', { id: 'largest', icon: 'math-max' }), sum('MIN', { id: 'smallest', icon: 'math-min' }),
      ],
    },
    here: {
      id: 'formulaParts', isOff: () => !callsHere().length, hint: 'hint.noFunction', follows: () => engine.formulaHere(),
      page: () => [{ note: t('formulaParts.about') }, ...callsHere().map((call, i) => ({ id: `call-${i}`, name: call.text, value: () => engine.resultOf(`=${call.text}`)?.text ?? '', ...pageOf(call.name, call) }))],
    },
  };
}

/** What a function takes, while it is being written: {name, fields: [{text, isNow}]}. @param {number} now  which one the caret is at, from 0 */
export function hintOf(name, now, { functions, words }) {
  if (!functions[name]) return null;
  const { takes } = functions[name], filled = valuesOf(takes, Array(now + 1).fill('1'));
  return fieldsOf(takes, filled).map((field, i) => {
    const isNow = i === now, name = isNow ? nameOf(field, words) : shortNameOf(field, words);
    return { text: field.isNeeded ? name : `[${name}]`, isNow };
  });
}
