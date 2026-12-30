// Which numbers give the result that somebody wants: one number for one result, and the best numbers within limits. What came out is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, dialog, enter, fill, inMenu, message, newestFile, oneEditor, openFile, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { boxOf, choose, fillIn, inFile, isOff, isOn, pick, pull, saved, undo, write } from '../support/menu-cell.mjs';

oneEditor('cell');

const facts = () => page.locator('#menu .facts tr').evaluateAll((rows) => rows.map((row) => [...row.cells].map((cell) => cell.innerText)));
const notes = async () => (await page.locator('#menu .note').allInnerTexts()).join('\n');
const openMenuAgain = async (id) => { await button('मेनू बंद करें').tap(); await openMenu(id); };
/** What the engine has in these cells now. */
const now = (...cells) => page.evaluate((cells) => cells.map((cell) => inside.Asc.editor.wbModel.getActiveWs().getRange2(cell).getValueWithoutFormat()), cells);
const canUndo = () => page.evaluate(() => inside.AscCommon.History.Index);

// ---- one number for one result ----

/** Opens the page and fills it in. */
async function seek(of, to, by) {
  if (!await page.locator('#menu').isVisible()) await openMenu('data');
  await use('goalSeek');
  if (of) await enter('seekOf', of);
  if (to) await enter('seekTo', to);
  if (by) await enter('seekBy', by);
  await use('seekRun');
}

test('a number that gives the wanted result', async () => {
  await write('data', { A1: '12\t40\t=A1*B1' });
  const before = await canUndo();
  await choose('C1');
  await openMenu('data');
  await use('goalSeek');
  assert.equal(await valueOf('seekOf'), 'C1', 'the cell with the formula that is chosen');
  await back();
  await seek(null, '600', 'A1');
  assert.match(await notes(), /मिल गया/);
  assert.deepEqual(await facts(), [['A1', '12 → 15'], ['C1', '480 → 600']]);
  const { A1, B1, C1 } = await inFile();
  assert.deepEqual([A1, B1, C1], [15, 40, '=A1*B1']);
  await undo();
  assert.deepEqual(await now('A1', 'C1'), ['12', '480'], 'one step');
  assert.equal(await canUndo(), before);
});

test('the numbers from before come back', async () => {
  await write('data', { A1: '12\t40\t=A1*B1' });
  await seek('C1', '600', 'A1');
  await use('seekBack');
  assert.deepEqual(await now('A1', 'C1'), ['12', '480']);
  assert.equal(await inMenu('seekRun').isVisible(), true, 'back on the page, to try something else');
  assert.deepEqual([await valueOf('seekOf'), await valueOf('seekTo'), await valueOf('seekBy')], ['C1', '600', 'A1']);
});

test('the rate of a loan, in a cell that shows it as a part of a hundred', async () => {
  await write('data', { A1: '500000\t240\t10%\t=-PMT(C1/12,B1,A1)' });
  await seek('D1', '4500', 'C1');
  assert.match(await notes(), /मिल गया/);
  const { C1 } = await inFile(), pay = (500000 * C1) / 12 / (1 - (1 + C1 / 12) ** -240);
  assert.ok(Math.abs(pay - 4500) < 1e-6, String(C1));
  assert.match((await facts())[0][1], /^10(\.00)?% → 9%$|^10(\.00)?% → 8\.\d+%$/, 'as the cell shows it');
});

test('through other cells and another sheet, and from an empty cell', async () => {
  await write('data', { A1: '\t18%', A3: '=A1*(1+B1)' });
  await page.evaluate(() => window.Asc.editor.asc_addWorksheet('Bill'));
  await fillIn({ B2: '=Sheet1!A3+20' });
  await seek('B2', '610', 'Sheet1!A1');
  assert.match(await notes(), /मिल गया/);
  assert.equal((await facts())[0][0], 'Sheet1!A1');
  assert.equal((await inFile(1)).A1, 500);
});

test('a result that can not be reached: it says so, and gives the nearest one', async () => {
  await write('data', { A1: '3\t=A1^2+5' });
  await seek('B1', '1', 'A1');
  assert.match(await notes(), /1 तक नहीं पहुँचा/);
  assert.deepEqual(await now('A1', 'B1'), ['3', '14'], 'nothing is changed');
  await use('seekNearest');
  const [a, b] = (await now('A1', 'B1')).map(Number);
  assert.ok(Math.abs(a) < 0.05 && Math.abs(b - 5) < 0.01, `${a} ${b}`);
  await undo();
  assert.deepEqual(await now('A1', 'B1'), ['3', '14']);
});

test('what is wrong with the cells is said, and nothing happens', async () => {
  await write('data', { A1: '12\t40\t=A1*B1\t=A1&"x"\tशब्द' });
  await use('goalSeek');
  await enter('seekOf', '');
  await back();
  await button('मेनू बंद करें').tap();
  await choose('B1');
  await openMenu('data');
  await use('goalSeek');
  assert.deepEqual([await valueOf('seekOf'), await isOff('seekRun')], ['', true], 'no formula is chosen');
  for (const [of, by, text] of [['B1', 'A1', 'B1 में फ़ॉर्मूला नहीं है'], ['C1', 'C1', 'C1 में फ़ॉर्मूला है'], ['C1', 'E1', 'E1 में शब्द लिखे हैं'], ['C1', 'A1:B1', 'एक ही सेल'], ['C1', 'hello', 'ऐसी कोई सेलें नहीं हैं'], ['D1', 'A1', 'D1 का नतीजा संख्या नहीं है']]) {
    await enter('seekOf', of);
    await enter('seekTo', '5');
    await enter('seekBy', by);
    await use('seekRun');
    await message(text);
  }
  assert.deepEqual(await now('A1', 'B1', 'C1', 'E1'), ['12', '40', '480', 'शब्द']);
});

test('a cell that is locked stays as it is', async () => {
  await write('data', { A1: '12\t40\t=A1*B1' });
  await page.evaluate(() => { const { editor: api } = window.Asc, protection = api.asc_getProtectedSheet(); protection.asc_setSheet(); api.asc_setProtectedSheet(protection); });
  await phone.wait(300);
  await seek('C1', '600', 'A1');
  await message('A1 में ताला लगा है');
  assert.deepEqual(await now('A1', 'C1'), ['12', '480']);
});

test('on a protected sheet the open cells can still be tried', async () => {
  await write('data', { A1: '12\t40\t=A1*B1', A3: '5\t2\t=A3*B3' });
  await page.evaluate(() => {
    const { editor: api } = window.Asc;
    api.asc_findCell('A1');
    api.asc_setCellLocked(false);
    const protection = api.asc_getProtectedSheet();
    protection.asc_setSheet();
    api.asc_setProtectedSheet(protection);
  });
  await phone.wait(300);
  await seek('C1', '600', 'A1');
  assert.match(await notes(), /मिल गया/);
  assert.deepEqual(await now('A1', 'C1'), ['15', '600']);
  await openMenuAgain('data');
  await use('solver');
  await enter('solverOf', 'C1');
  await enter('solverBy', 'A1');
  await use('limitNew');
  await enter('limitCells', 'A1');
  await enter('limitTo', '20');
  await back();
  await use('solverRun');
  assert.deepEqual(await now('A1', 'C1'), ['20', '800']);
  await openMenuAgain('data');
  await use('solver');
  await enter('solverBy', 'A1,A3');
  await use('solverRun');
  await message('A3 में ताला लगा है');
});

test('cells that open with a password are tried only after it', async () => {
  await write('review', { A1: '12\t40\t=A1*B1' });
  await use('openCells', 'openNew');
  await fill('openName', 'आम');
  await enter('openRange', 'A1');
  await use('openMake', 'openNew');
  await fill('openName', 'ताला');
  await enter('openRange', 'B1');
  await use('openPassword');
  await dialog().getByRole('textbox').fill('चाबी');
  await button('यह पासवर्ड लगाएँ').tap();
  await phone.wait(100);
  await use('openMake');
  await page.evaluate(() => { const { editor: api } = window.Asc, protection = api.asc_getProtectedSheet(); protection.asc_setSheet(); api.asc_setProtectedSheet(protection); });
  await phone.wait(300);
  await openMenuAgain('data');
  await seek('C1', '600', 'A1');
  assert.deepEqual(await now('A1', 'C1'), ['15', '600']);
  await openMenuAgain('data');
  await seek('C1', '1200', 'B1');
  await message('B1 में ताला लगा है');
  assert.equal(await page.evaluate(() => {
    const { editor: api } = window.Asc;
    api.asc_findCell('B1');
    return new Promise((resolve) => { api.asc_checkActiveCellPassword('चाबी', resolve); });
  }), true);
  await use('seekRun');
  assert.deepEqual(await now('B1', 'C1'), ['80', '1200']);
});

test('both cells are chosen with a finger', async () => {
  await write('data', { A1: '12\t40\t=A1*B1' });
  await use('goalSeek');
  await enter('seekTo', '40');
  await inMenu('seekOf').getByRole('button').tap();
  await pull([2, 0], [2, 0]);
  await inMenu('seekBy').getByRole('button').tap();
  await pull([1, 0], [1, 0]);
  await inMenu('seekBy').getByRole('button').tap();
  assert.deepEqual([await valueOf('seekOf'), await valueOf('seekBy')], ['C1', 'B1']);
  await use('seekRun');
  assert.equal((await facts())[0][1].split(' → ')[1].slice(0, 5), '3.333');
});

test('also while formulas wait to be calculated by hand', async () => {
  await write('formulas', { A1: '12\t40\t=A1*B1' });
  await use('byHand');
  await button('मेनू बंद करें').tap();
  await seek('C1', '600', 'A1');
  assert.deepEqual(await now('A1', 'C1'), ['15', '600']);
  await use('seekBack');
  assert.deepEqual(await now('A1', 'C1'), ['12', '480']);
  await button('मेनू बंद करें').tap();
  await fillIn({ B1: '50' });
  assert.deepEqual(await now('C1'), ['480'], 'it waits');
  await seek('C1', '700', 'A1');
  assert.deepEqual((await facts()).at(-1), ['C1', '600 → 700'], 'the old result is not taken for the one of these numbers');
  await openMenuAgain('formulas');
  await use('byHand');
});

// ---- the best numbers within limits ----

const PRODUCTS = { A1: 'माल\tकुर्सी\tमेज़', A2: 'कितने\t1\t1', A3: 'लकड़ी\t2\t5', A4: 'घंटे\t4\t3', A5: 'फ़ायदा\t300\t500', D2: '\n=SUMPRODUCT(B2:C2,B3:C3)\n=SUMPRODUCT(B2:C2,B4:C4)\n=SUMPRODUCT(B2:C2,B5:C5)', E3: '100\n120' };
/** A sheet with the empty page for the question. */
async function begin(data) {
  await write('data', data);
  await use('solver', 'solverClear');
}
/** Fills in what is given; limits: [cells, kind, to] */
async function setUp({ of, goal, exactly, by, limits = [], isSigned }) {
  if (of) await enter('solverOf', of);
  if (goal) await pick('solverGoal', `solverGoal-${goal}`);
  if (exactly) await enter('solverValue', exactly);
  if (by) await enter('solverBy', by);
  for (const [cells, kind, to] of limits) {
    await use('limitNew');
    await enter('limitCells', cells);
    if (kind !== 'atMost') await pick('limitKind', `limitKind-${kind}`);
    if (to !== undefined) await enter('limitTo', to);
    await back();
  }
  if (isSigned) await use('solverPositive');
}
const answer = () => page.locator('#menu').getByRole('heading', { name: 'सॉल्वर', exact: true }).waitFor();
async function solve(task = {}) {
  await setUp(task);
  await use('solverRun');
  await answer();
}

test('what brings the most, and the file remembers the question', async () => {
  await begin(PRODUCTS);
  await solve({ of: 'D5', by: 'B2:C2', limits: [['D3', 'atMost', 'E3'], ['D4', 'atMost', 'E4'], ['B2:C2', 'whole']] });
  assert.match(await notes(), /सबसे अच्छा हल मिल गया/);
  const { B2, C2, D5 } = await inFile();
  let best = 0;
  for (let b = 0; b <= 30; b++) for (let c = 0; 2 * b + 5 * c <= 100 && 4 * b + 3 * c <= 120; c++) best = Math.max(best, 300 * b + 500 * c);
  assert.equal(300 * B2 + 500 * C2, best);
  assert.ok(Number.isInteger(B2) && Number.isInteger(C2));
  assert.equal(D5, '=SUMPRODUCT(B2:C2,B5:C5)');
  assert.deepEqual((await facts()).at(-1), ['D5', `800 → ${best}`]);
  const names = Object.fromEntries([...(await saved('workbook')).matchAll(/<definedName ([^>]*)>([^<]*)</g)].map(([, tag, text]) => [tag.match(/name="([^"]*)"/)[1], { text: text.replaceAll('&quot;', '"'), tag }]));
  const said = Object.fromEntries(Object.entries(names).map(([name, { text }]) => [name, text]));
  for (const [name, text] of Object.entries({ solver_opt: 'Sheet1!$D$5', solver_adj: 'Sheet1!$B$2:$C$2', solver_typ: '1', solver_neg: '1', solver_eng: '2', solver_num: '3', solver_lhs1: 'Sheet1!$D$3', solver_rel1: '1', solver_rhs1: 'Sheet1!$E$3', solver_lhs3: 'Sheet1!$B$2:$C$2', solver_rel3: '4' })) assert.equal(said[name], text, name);
  assert.match(said.solver_rhs3, /^"?integer"?$/);
  for (const [name, { tag }] of Object.entries(names)) assert.ok(/hidden="1"/.test(tag) && /localSheetId="0"/.test(tag), `${name}: ${tag}`);
  await undo();
  assert.deepEqual(await now('B2', 'C2'), ['1', '1'], 'one step');
});

test('the names for the question are not among the names of the person', async () => {
  await begin(PRODUCTS);
  await solve({ of: 'D5', by: 'B2:C2', limits: [['D3:D4', 'atMost', 'E3:E4']] });
  assert.deepEqual(await page.evaluate(() => window.Daftar.names(window.Asc.editor).map((name) => name.name).filter((name) => /solver/.test(name))), []);
});

test('the question stays until it is cleared, also a changed one', async () => {
  await begin(PRODUCTS);
  await setUp({ of: 'D5', by: 'B2:C2', limits: [['D3', 'atMost', '100'], ['D4', 'atLeast', '10']] });
  assert.deepEqual([await inMenu('limit-0').innerText(), await inMenu('limit-1').innerText()].map((text) => text.replace(/\s+/g, ' ').trim()), ['D3 ≤ 100', 'D4 ≥ 10']);
  await use('limit-1');
  await pick('limitKind', 'limitKind-equal');
  await enter('limitTo', 'E4');
  await back();
  await use('limit-0', 'limitRemove');
  assert.equal(await inMenu('limit-1').count(), 0);
  await button('मेनू बंद करें').tap();
  await openMenu('data');
  await use('solver');
  assert.deepEqual([await valueOf('solverOf'), await valueOf('solverBy'), (await inMenu('limit-0').innerText()).replace(/\s+/g, ' ').trim()], ['D5', 'B2:C2', 'D4 = E4']);
  await use('solverClear');
  assert.deepEqual([await valueOf('solverOf'), await valueOf('solverBy'), await inMenu('limit-0').count(), await isOff('solverRun')], ['', '', 0, true]);
});

test('the least, exactly a number, and numbers below zero', async () => {
  await begin({ A1: '5\t5\t=20*A1+30*B1\t=A1+B1' });
  await solve({ of: 'C1', goal: 'min', by: 'A1:B1', limits: [['D1', 'atLeast', '10'], ['A1', 'atMost', '4']] });
  assert.deepEqual(await now('A1', 'B1'), ['4', '6']);
  await use('solverBack');
  assert.deepEqual(await now('A1', 'B1'), ['5', '5']);
  await solve({ goal: 'exact', exactly: '260' });
  assert.deepEqual((await now('C1')).map(Number), [260]);
  await back();
  await use('solverClear');
  await solve({ of: 'C1', goal: 'min', by: 'A1:B1', limits: [['A1:B1', 'atLeast', '-3']], isSigned: true });
  assert.deepEqual(await now('A1', 'B1'), ['-3', '-3']);
});

test('yes or no, and an order', async () => {
  await begin({ A1: '1\t5\t8\n1\t7\t11\n1\t4\t6\n1\t3\t4', D1: '=SUMPRODUCT(A1:A4,B1:B4)\n=SUMPRODUCT(A1:A4,C1:C4)' });
  await solve({ of: 'D2', by: 'A1:A4', limits: [['D1', 'atMost', '14'], ['A1:A4', 'binary']] });
  assert.deepEqual(await now('A1', 'A2', 'A3', 'A4', 'D2'), ['0', '1', '1', '1', '21']);
  await back();
  await use('solverClear');
  await button('मेनू बंद करें').tap();
  await fillIn({ F1: '0\t2\t9\t10\n2\t0\t6\t4\n9\t6\t0\t8\n10\t4\t8\t0', K1: '1\n1\n1\n1', L1: '=INDEX(F$1:I$4,K1,K2)\n=INDEX(F$1:I$4,K2,K3)\n=INDEX(F$1:I$4,K3,K4)\n=INDEX(F$1:I$4,K4,K1)\n=SUM(L1:L4)' });
  await openMenu('data');
  await use('solver');
  await solve({ of: 'L5', goal: 'min', by: 'K1:K4', limits: [['K1:K4', 'different']] });
  assert.deepEqual((await now('K1', 'K2', 'K3', 'K4')).sort(), ['1', '2', '3', '4']);
  assert.deepEqual(await now('L5'), ['23']);
});

test('curves: the best price', async () => {
  await begin({ A1: '20\t=1000-8*A1\t=(A1-12)*B1' });
  await solve({ of: 'C1', by: 'A1' });
  assert.match(await notes(), /अच्छा हल मिल गया/);
  assert.equal(Number(await now('A1')), 68.5);
});

test('no answer: nothing is changed, and it says why', async () => {
  await begin({ A1: '5\t=A1*2\t=A1/0' });
  await solve({ of: 'B1', by: 'A1', limits: [['A1', 'atMost', '3'], ['A1', 'atLeast', '4']] });
  assert.match(await notes(), /सब शर्तें/);
  await back();
  await use('limit-0', 'limitRemove');
  await solve();
  assert.match(await notes(), /बढ़ता ही जाता है/);
  await back();
  await enter('solverOf', 'C1');
  await use('solverRun');
  await message('C1 का नतीजा संख्या नहीं है');
  assert.deepEqual(await now('A1', 'B1'), ['5', '10']);
});

test('what is wrong with the question is said', async () => {
  await begin({ A1: '5\t6\t=A1*2+B1\t7' });
  await setUp({ of: 'A1', by: 'A1' });
  for (const [change, text] of [
    [['solverOf', 'A1'], 'A1 में फ़ॉर्मूला नहीं है'], [['solverOf', 'C1', 'solverBy', 'C1'], 'C1 में फ़ॉर्मूला है'], [['solverBy', 'A1:A900'], '200 से ज़्यादा'],
  ]) {
    for (let i = 0; i < change.length; i += 2) await enter(change[i], change[i + 1]);
    await use('solverRun');
    await message(text);
  }
  await enter('solverBy', 'A1:B1');
  for (const [limit, text] of [[['A1:B1', 'atMost', 'D1:D3'], 'बराबर नहीं'], [['D1', 'whole'], 'जो बदलेंगी'], [['A1', 'atMost'], 'संख्या या सेल'], [['zzz', 'atMost', '4'], 'ऐसी कोई सेलें नहीं हैं']]) {
    await setUp({ limits: [limit] });
    await use('solverRun');
    await message(text);
    await use('limit-0', 'limitRemove');
  }
  assert.deepEqual(await now('A1', 'B1', 'C1'), ['5', '6', '16']);
});

test('a long search can be stopped, and gives the best until then', async () => {
  await begin({ A1: Array.from({ length: 20 }, (_, i) => `${i + 1}`).join('\n'), B1: Array.from({ length: 20 }, (_, i) => `=SIN(A${i + 1}*${i + 2})*9-(A${i + 1}-${i})^2/50`).join('\n'), C1: '=SUM(B1:B20)' });
  const before = Number(await now('C1'));
  await setUp({ of: 'C1', by: 'A1:A20', limits: [['A1:A20', 'atMost', '30'], ['A1:A20', 'whole']] });
  await enter('solverTime', '60');
  await inMenu('solverRun').tap();
  await dialog().getByRole('button', { name: 'रोकें' }).waitFor();
  assert.equal(Number(await now('C1')), before, 'the sheet itself is not touched meanwhile');
  await phone.wait(400);
  await dialog().getByRole('button', { name: 'रोकें' }).tap();
  await page.locator('#menu .facts').waitFor();
  assert.match(await notes(), /तब तक/);
  assert.ok(Number(await now('C1')) > before);
});

test('every part of the pages has a test', async () => {
  await write('data', PRODUCTS);
  await use('goalSeek');
  assert.deepEqual(await untested('#menu'), []);
  await back();
  await use('solver', 'solverClear');
  await setUp({ limits: [['D3', 'atMost', '100']] });
  assert.deepEqual(await untested('#menu'), []);
  await use('limit-0');
  assert.deepEqual(await untested('#menu'), []);
});

test('a question from a file, as Excel keeps it, is there again', async () => {
  await begin(PRODUCTS);
  await solve({ of: 'D5', by: 'B2:C2', limits: [['D3', 'atMost', 'E3'], ['B2:C2', 'whole']] });
  await inFile();
  const bytes = await newestFile();
  await openFile('cell', await phone.addFile('question.xlsx', bytes));
  await openMenu('data');
  await use('solver');
  assert.deepEqual([await valueOf('solverOf'), await valueOf('solverBy'), await isOn('solverPositive')], ['D5', 'B2:C2', true]);
  assert.deepEqual((await Promise.all([0, 1].map((i) => inMenu(`limit-${i}`).innerText()))).map((text) => text.replace(/\s+/g, ' ').trim()), ['D3 ≤ E3', 'B2:C2 पूरी संख्या']);
});
