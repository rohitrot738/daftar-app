import assert from 'node:assert/strict';
import { test } from 'node:test';
import { argumentOf, callsIn, fieldsOf, findFunctions, textsOf, valuesOf } from '../../web/js/editor/formula-parts.js';
import { functionKinds, functions, words } from '../../web/js/function-texts.js';

const namesOf = (takes, values = {}) => fieldsOf(takes, values).map(({ id, isNeeded }) => (isNeeded ? id : `${id}?`));

test('every function has its words in both languages', () => {
  assert.equal(Object.keys(functions).length, 486);
  const used = new Set();
  for (const { name, kind, takes, hi, en } of Object.values(functions)) {
    assert.ok(functionKinds.includes(kind) && hi && /[\u0900-\u097f]/.test(hi) && en && !/[\u0900-\u097f]/.test(en), name);
    const taken = takes.match(/\w+/g) ?? [];
    assert.equal(new Set(taken).size, taken.length, `${name} takes something twice`);
    taken.forEach((word) => used.add(word));
  }
  assert.deepEqual([...used].sort(), Object.keys(words).sort());
  for (const [word, { hi, en }] of Object.entries(words)) assert.ok(hi && en, word);
});

test('what a function takes, one more at a time as they are filled', () => {
  assert.deepEqual(namesOf(''), []);
  assert.deepEqual(namesOf('test then else?'), ['test', 'then', 'else?']);
  assert.deepEqual(namesOf('number+'), ['number-1', 'number-2?']);
  assert.deepEqual(namesOf('number+', { 'number-1': 'A1', 'number-3': '5' }), ['number-1', 'number-2?', 'number-3?', 'number-4?']);
  assert.deepEqual(namesOf('sumCells (cells condition)+'), ['sumCells', 'cells-1', 'condition-1']);
  assert.deepEqual(namesOf('sumCells (cells condition)+', { 'cells-1': 'A:A' }), ['sumCells', 'cells-1', 'condition-1', 'cells-2?', 'condition-2?']);
  assert.deepEqual(namesOf('value (case result)+ otherwise?', { 'result-1': '1' }), ['value', 'case-1', 'result-1', 'case-2?', 'result-2?', 'otherwise?']);
  assert.deepEqual(namesOf('cells (byCells order?)+'), ['cells', 'byCells-1', 'order-1?']);
  assert.deepEqual(fieldsOf('text+')[1], { id: 'text-2', word: 'text', number: 2, isNeeded: false });
  assert.deepEqual(fieldsOf('text')[0], { id: 'text', word: 'text', number: 0, isNeeded: true });
});

test('from what is filled in to the formula, and back', () => {
  const both = (takes, values, texts) => {
    assert.deepEqual(textsOf(takes, values), texts);
    assert.deepEqual(valuesOf(takes, texts), values);
  };
  both('', {}, []);
  both('test then else?', { test: 'A1>5', then: '"हाँ"' }, ['A1>5', '"हाँ"']);
  both('value cells resultCells otherwise? matchMode? searchMode?', { value: 'A1', cells: 'B:B', resultCells: 'C:C', searchMode: '-1' }, ['A1', 'B:B', 'C:C', '', '', '-1']);
  both('number+', { 'number-1': 'A1', 'number-2': 'B2:C4' }, ['A1', 'B2:C4']);
  both('sumCells (cells condition)+', { sumCells: 'C:C', 'cells-1': 'A:A', 'condition-1': '">5"', 'cells-2': 'B:B', 'condition-2': '"चाय"' }, ['C:C', 'A:A', '">5"', 'B:B', '"चाय"']);
  both('value (case result)+ otherwise?', { value: 'A1', 'case-1': '1', 'result-1': '"एक"', 'case-2': '2', 'result-2': '"दो"' }, ['A1', '1', '"एक"', '2', '"दो"']);
  both('value (case result)+ otherwise?', { value: 'A1', 'case-1': '1', 'result-1': '"एक"', otherwise: '"और"' }, ['A1', '1', '"एक"', '"और"']);
  assert.deepEqual(textsOf('number+', { 'number-1': 'A1', 'number-3': 'C3' }), ['A1', 'C3'], 'what stays empty in between is left out');
});

test('finding the functions in a formula', () => {
  const calls = (formula) => callsIn(formula).map(({ name, start, end, texts }) => [name, formula.slice(start, end), texts]);
  assert.deepEqual(calls('=A1*2'), []);
  assert.deepEqual(calls('text SUM(A1)'), [], 'not a formula');
  assert.deepEqual(calls('=TODAY()'), [['TODAY', 'TODAY()', []]]);
  assert.deepEqual(calls('=SUM(A1:A3, B2)*2'), [['SUM', 'SUM(A1:A3, B2)', ['A1:A3', 'B2']]]);
  assert.deepEqual(calls('=IF(SUM(A1,A2)>5,"a,(b""",)'), [['IF', '=IF(SUM(A1,A2)>5,"a,(b""",)'.slice(1), ['SUM(A1,A2)>5', '"a,(b"""', '']], ['SUM', 'SUM(A1,A2)', ['A1', 'A2']]]);
  assert.deepEqual(calls("=sum('मेरी, (शीट)'!A1,{1,2;3,4},Table1[[#All],[a,b]])"), [['SUM', "sum('मेरी, (शीट)'!A1,{1,2;3,4},Table1[[#All],[a,b]])", ["'मेरी, (शीट)'!A1", '{1,2;3,4}', 'Table1[[#All],[a,b]]']]]);
  assert.deepEqual(calls('=(A1+A2)*NORM.S.DIST(1,TRUE)'), [['NORM.S.DIST', 'NORM.S.DIST(1,TRUE)', ['1', 'TRUE']]]);
  assert.deepEqual(calls('=SUM(A1'), [], 'it is not finished');
});

test('looking for a function by its name or by what it does', () => {
  const found = (text) => findFunctions(functions, text).map(({ name }) => name);
  assert.deepEqual(found(''), []);
  assert.deepEqual(found('sumi').slice(0, 2), ['SUMIF', 'SUMIFS']);
  assert.equal(found('sum')[0], 'SUM');
  assert.ok(found('sum').indexOf('IMSUM') > found('sum').indexOf('SUMXMY2'), 'names that begin with it come first');
  assert.ok(found('औसत').includes('AVERAGE'));
  assert.ok(found('average').includes('AVERAGEIF'));
  assert.ok(found('किस्त').includes('PMT') && found('EMI').includes('PMT'));
  assert.ok(found('वर्गमूल').includes('SQRT') && found('वर्ग मूल').includes('SQRT'));
  assert.ok(found('शर्त जोड़').includes('SUMIF'), 'all words, in any order');
  assert.deepEqual(found('कुछ नहीं ऐसा'), []);
});

test('what a person writes becomes what a formula takes', () => {
  const known = (text) => /^(\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?|\d+([-+*/]\d+)+|TRUE|दाम|".*")$/i.test(text);
  for (const [typed, wanted, word = 'number'] of [
    ['', ''], ['   ', '"   "'], [' A1:B3 ', 'A1:B3'], ['=A1', 'A1'], ['दाम', 'दाम'], ['TRUE', 'TRUE'], ['2+3', '2+3'], ['"x"', '"x"'],
    ['५', '5'], ['-2,5', '-2.5'], ['1,50,000', '150000'], ['1,500.50', '1500.50'], ['12%', '12%'], ['.5', '.5'],
    ['लाल सेब', '"लाल सेब"'], ['5 किलो', '"5 किलो"'], ['वह "राम"', '"वह ""राम"""'], ['-', '"-"'], ['१० बजे', '"१० बजे"'],
    ['15/8/2026', 'DATE(2026,8,15)', 'startDate'], ['०१-०९-२०२६', 'DATE(2026,9,1)', 'date'], ['8/15/2026', '8/15/2026'],
    ['>5', '">5"', 'condition'], ['<> चाय', '"<>चाय"', 'condition'], ['>= $B$1', '">="&$B$1', 'condition'], ['<१,०००', '"<1000"', 'condition'], ['>5', '">5"', 'text'], ['चाय*', '"चाय*"', 'condition'],
    ['SUM(1', 'SUM(1'], ['A1:A3,C1', 'A1:A3,C1', 'cells'], ['लाल, हरा', '"लाल, हरा"', 'text'],
  ]) assert.equal(argumentOf(typed, word, known), wanted, typed);
});
