// The menu "home" of a sheet: looks that depend on what is in the cells. What they did is read from the saved file and from
// the screen. The page with the rules stays open while other cells are chosen.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, fill, inMenu, message, oneEditor, openFile, openMenu, page, phone, ready, says, untested, use, valueOf } from '../support/app.mjs';
import { choose, file, fillIn, isOff, isOn, saved, undo, write as writeIn } from '../support/menu-cell.mjs';
import { attribute } from '../support/menu-word.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('cell');

const back = () => page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
/** These values, and the page for rules open for the chosen cells. */
async function write(values, cells) {
  await writeIn('home', values);
  if (cells) await choose(cells);
  await use('rules');
}
/** A part of the menu, and one line of the list that it opens. */
const take = (list, id) => use(list, `${list}-${id}`);
/** Makes a rule of this kind. fields: what is written, by the ids of their lines */
async function make(kind, fields = {}, ...more) {
  await use('ruleNew');
  if (kind !== 'greater') await take('ruleKind', kind);
  for (const [id, text] of Object.entries(fields)) await fill(id, text);
  for (const [list, id] of more) await (id ? take(list, id) : use(list));
  await use('rulePut');
}
const plain = (text) => text.replace(/&(lt|gt|quot|apos|amp);/g, (_, name) => ({ lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' })[name]);
/** The rules in the saved file: {cells, type, operator …, formulas, look} in the order in which they count. */
const rules = async () => rulesOf(await file());
function rulesOf(bytes) {
  const all = unzip(bytes), sheet = all.xml('xl/worksheets/sheet1.xml');
  const looks = all.xml('xl/styles.xml').match(/<dxf>.*?<\/dxf>/gs) ?? []; // programs that are older than Excel 2010 know these
  return [...sheet.matchAll(/<conditionalFormatting([^>]*)>(.*?)<\/conditionalFormatting>/gs)].flatMap(([, head, inside]) =>
    [...inside.matchAll(/<cfRule([^>]*?)(?:\/>|>(.*?)<\/cfRule>)/gs)].map(([, about, body = '']) => ({
      ...Object.fromEntries([...about.matchAll(/([\w:]+)="([^"]*)"/g)].map(([, name, value]) => [name, plain(value)])), cells: head.match(/sqref="([^"]*)"/)[1], body,
      formulas: [...body.matchAll(/<formula>(.*?)<\/formula>/gs)].map(([, formula]) => plain(formula)), look: looks[about.match(/dxfId="(\d+)"/)?.[1]],
    }))).sort((a, b) => a.priority - b.priority);
}
const only = async () => { const all = await rules(); assert.equal(all.length, 1); return all[0]; };
/** The colour of a cell on the screen, so far from its left edge as this part of its width. */
async function seen(cell, across = 0.08) {
  await choose(cell);
  return page.evaluate((across) => {
    const { box: [left, top, right, bottom] } = window.Daftar.selection(window.Asc.editor), canvas = document.querySelector('#ws-canvas');
    const paper = canvas.getBoundingClientRect(), holder = document.querySelector('#holder').getBoundingClientRect(), scale = canvas.width / paper.width;
    const x = holder.left - paper.left + left + (right - left) * across, y = holder.top - paper.top + (top + bottom) / 2;
    return [...canvas.getContext('2d').getImageData(Math.round(x * scale), Math.round(y * scale), 1, 1).data].slice(0, 3).map((part) => part.toString(16).padStart(2, '0')).join('').toUpperCase();
  }, across);
}
/** The lines for the rules that are there. */
const listed = () => page.locator('#menu [data-tool^="rule-"]').evaluateAll((all) => all.map((line) => line.textContent));
const openRule = (number) => page.locator('#menu [data-tool^="rule-"]').nth(number).tap();

// ---- rules with a look ----

test('cells with a larger number get a look', async () => {
  await write({ A1: '5\n12\n20' }, 'A1:A3');
  await make('greater', { ruleFirst: '१०' });
  const rule = await only();
  assert.deepEqual([rule.cells, rule.type, rule.operator, rule.formulas], ['A1:A3', 'cellIs', 'greaterThan', ['10']]);
  assert.match(rule.look, /9C0006.*FFC7CE/s);
  assert.deepEqual([await seen('A1'), await seen('A2'), await seen('A3')], ['FFFFFF', 'FFC7CE', 'FFC7CE']);
  await undo();
  assert.equal(await seen('A2'), 'FFFFFF');
});

test('every way to compare, with numbers, words, days and formulas', async () => {
  await write({ A1: '5\n12\nचाय' }, 'A1:A3');
  await make('between', { ruleFirst: '5', ruleSecond: '=B1' });
  await make('notBetween', { ruleFirst: '1.5', ruleSecond: '7' });
  await make('equal', { ruleFirst: 'चाय "हरी"' });
  await make('notEqual', { ruleFirst: '31/12/2024' });
  await make('greaterEqual', { ruleFirst: '12%' });
  await make('less', { ruleFirst: '=SUM($B$1:$B$3)' });
  await make('lessEqual', { ruleFirst: 'true' });
  const all = await rules();
  assert.deepEqual(all.map(({ operator, formulas }) => [operator, ...formulas]).reverse(), [
    ['between', '5', 'B1'], ['notBetween', '1.5', '7'], ['equal', '"चाय ""हरी"""'], ['notEqual', '45657'], ['greaterThanOrEqual', '0.12'], ['lessThan', 'SUM($B$1:$B$3)'], ['lessThanOrEqual', 'TRUE'],
  ]);
});

test('words that are in a cell, or at one of its ends', async () => {
  await write({ A1: 'हरी चाय\nदूध\nचाय' }, 'A1:A3');
  await make('contains', { ruleText: 'चाय' });
  assert.deepEqual([await seen('A1', 0.95), await seen('A2', 0.95), await seen('A3', 0.95)], ['FFC7CE', 'FFFFFF', 'FFC7CE']);
  await undo();
  await choose('A1:A3');
  await make('begins', { ruleText: 'चा' });
  await make('ends', { ruleText: 'चाय' });
  await make('notContains', { ruleText: '5"' });
  const [without, ends, begins] = await rules();
  assert.deepEqual([without.type, without.text, without.formulas], ['notContainsText', '5"', ['ISERROR(SEARCH("5""",A1))']]);
  assert.deepEqual([ends.type, ends.text, ends.formulas], ['endsWith', 'चाय', ['RIGHT(A1,LEN("चाय"))="चाय"']]);
  assert.deepEqual([begins.type, begins.text, begins.formulas], ['beginsWith', 'चा', ['LEFT(A1,LEN("चा"))="चा"']]);
});

test('days', async () => {
  await write({ A1: '=TODAY()\n=TODAY()-1\n=TODAY()+40' }, 'A1:A3');
  await use('ruleNew');
  await take('ruleKind', 'date');
  await use('ruleWhen');
  const whens = await page.locator('#menu [data-tool^="ruleWhen-"]').evaluateAll((all) => all.map(({ dataset }) => dataset.tool.split('-')[1]));
  assert.deepEqual(whens, ['yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth']);
  await use('ruleWhen-today');
  await use('rulePut');
  const rule = await only();
  assert.deepEqual([rule.type, rule.timePeriod, rule.formulas], ['timePeriod', 'today', ['FLOOR(A1,1)=TODAY()']]);
  assert.deepEqual([await seen('A1'), await seen('A2'), await seen('A3')], ['FFC7CE', 'FFFFFF', 'FFFFFF']);
  for (const when of ['last7Days', 'nextMonth']) await make('date', {}, ['ruleWhen', when]);
  const [next, last] = await rules();
  assert.deepEqual(next.formulas, ['AND(MONTH(A3)=MONTH(EDATE(TODAY(),0+1)),YEAR(A3)=YEAR(EDATE(TODAY(),0+1)))']);
  assert.deepEqual(last.formulas, ['AND(TODAY()-FLOOR(A3,1)<=6,FLOOR(A3,1)<=TODAY())']);
});

test('the first hours of a day belong to it, though it is still the day before in Greenwich', async () => {
  await page.evaluate((from) => { // half past one on the first of January
    const Real = window.realDate = Date, more = Real.parse(from) - Real.now();
    window.Date = class extends Real {
      constructor(...parts) { super(...(parts.length ? parts : [Real.now() + more])); }
      static now() { return Real.now() + more; }
    };
  }, '2026-12-31T20:00:00Z');
  try {
    await write({ A1: '=TODAY()\n=TODAY()-1\n=TODAY()\n=TODAY()-1' }, 'A1:A2');
    await make('date', {}, ['ruleWhen', 'today']);
    await choose('A3:A4');
    await make('date', {}, ['ruleWhen', 'thisMonth']);
    assert.deepEqual([await seen('A1'), await seen('A2'), await seen('A3'), await seen('A4')], ['FFC7CE', 'FFFFFF', 'FFC7CE', 'FFFFFF']);
  } finally {
    await page.evaluate(() => { window.Date = window.realDate; });
  }
});

test('the same ones, the largest and the smallest, and the average', async () => {
  await write({ A1: '1\n2\n2\n9' }, 'A1:A4');
  await make('duplicate');
  assert.deepEqual([await seen('A1'), await seen('A2'), await seen('A4')], ['FFFFFF', 'FFC7CE', 'FFFFFF']);
  await choose('A1:A4');
  await make('unique');
  await make('top', { ruleCount: '2' });
  await make('bottom', { ruleCount: '25' }, ['rulePercent']);
  await make('average');
  await make('average', {}, ['ruleHow', 'below']);
  await make('average', {}, ['ruleHow', 'aboveEqual']);
  await make('average', {}, ['ruleHow', 'below2']);
  const about = ({ type, rank, percent, bottom, aboveAverage, equalAverage, stdDev }) => Object.values({ type, rank, percent, bottom, aboveAverage, equalAverage, stdDev }).filter((value) => value && value !== '0').join(' ');
  const all = (await rules()).reverse();
  assert.deepEqual(all.slice(0, 5).map(about), ['duplicateValues', 'uniqueValues', 'top10 2', 'top10 25 1 1', 'aboveAverage']);
  assert.deepEqual(all.slice(5).map(({ type, aboveAverage, equalAverage, stdDev }) => [type, aboveAverage ?? '1', equalAverage ?? '0', stdDev ?? '0']),
    [['aboveAverage', '0', '0', '0'], ['aboveAverage', '1', '1', '0'], ['aboveAverage', '0', '0', '2']]);
});

test('empty cells and mistakes', async () => {
  await write({ A1: '=1/0', A2: 'ठीक' }, 'A1:A3');
  await make('error');
  assert.deepEqual([await seen('A1'), await seen('A2', 0.95)], ['FFC7CE', 'FFFFFF']);
  await choose('A1:A3');
  for (const kind of ['notError', 'blank', 'notBlank']) await make(kind);
  assert.deepEqual((await rules()).map(({ type, formulas }) => [type, ...formulas]).reverse(), [
    ['containsErrors', 'ISERROR(A1)'], ['notContainsErrors', 'NOT(ISERROR(A1))'], ['containsBlanks', 'LEN(TRIM(A1))=0'], ['notContainsBlanks', 'LEN(TRIM(A1))>0'],
  ]);
});

test('a formula of its own, which goes along with each cell', async () => {
  await write({ A1: 'नाम\t5\nदूध\t60' }, 'A1:A2');
  await use('ruleNew');
  await take('ruleKind', 'formula');
  assert.match(await inMenu('ruleFormula').textContent(), /A1/);
  await fill('ruleFormula', '=SUM(');
  await use('rulePut');
  await message('फ़ॉर्मूल');
  assert.equal(await valueOf('ruleFormula'), '=SUM(');
  await fill('ruleFormula', '=B1:B2');
  await use('rulePut');
  await message('एक ही सेल');
  await fill('ruleFormula', 'B1>10');
  await use('rulePut');
  const rule = await only();
  assert.deepEqual([rule.type, rule.formulas], ['expression', ['B1>10']]);
  assert.deepEqual([await seen('A1', 0.95), await seen('A2', 0.95)], ['FFFFFF', 'FFC7CE']);
});

test('a look of its own', async () => {
  await write({ A1: '5' });
  await use('ruleNew');
  await fill('ruleFirst', '1');
  await use('ruleLook-2');
  assert.equal(await valueOf('ruleFillMore'), '#C6EFCE');
  await use('ruleFill-FFFF00', 'ruleColour-FF0000', 'ruleBold', 'ruleItalic', 'ruleUnderline', 'ruleStrike', 'ruleLine-0070C0');
  assert.ok(await isOn('ruleBold') && await isOn('ruleLine-0070C0'));
  await use('rulePut');
  const { look } = await only();
  for (const part of [/<b\/>|<b val="1"/, /<i\/>|<i val="1"/, /<strike\/>|<strike val="1"/, /<u\/>|<u val="single"/, /<color indexed="2"/, /Color indexed="5"/, /<(left|top) style="thin">.*0070C0/s]) assert.match(look, part);
  assert.equal(await seen('A1'), 'FFFF00');
  await openRule(0);
  await use('ruleFill-none', 'ruleColour-none', 'ruleLine-none', 'ruleBold', 'rulePut');
  const changed = (await only()).look;
  assert.doesNotMatch(changed, /indexed="[25]"|0070C0|<b\/>|<b val="1"/);
  assert.match(changed, /<strike/);
});

test('what is missing or wrong is said, and nothing happens', async () => {
  await write({ A1: '5' });
  await use('ruleNew', 'rulePut');
  await message('जगह में कुछ लिखें');
  await take('ruleKind', 'between');
  await fill('ruleFirst', '5');
  await use('rulePut');
  await message('जगह में कुछ लिखें');
  await take('ruleKind', 'top');
  await fill('ruleCount', '0');
  await use('rulePut');
  await message('1 से 1000');
  await use('rulePercent');
  await fill('ruleCount', '101');
  await use('rulePut');
  await message('1 से 100');
  assert.deepEqual(await rules(), []);
});

// ---- the rules that are there ----

test('a rule is listed with its cells and can be changed', async () => {
  await write({ A1: '5\n12\n20', C1: '1' }, 'A1:A3');
  await make('between', { ruleFirst: '4', ruleSecond: '=B1' });
  assert.deepEqual((await listed()).map((line) => [line.includes('A1:A3'), line.includes('4'), line.includes('=B1')]), [[true, true, true]]);
  await openRule(0);
  assert.deepEqual([await valueOf('ruleFirst'), await valueOf('ruleSecond')], ['4', '=B1']);
  await take('ruleKind', 'less');
  await fill('ruleFirst', '10');
  await use('ruleLook-2', 'ruleStop', 'rulePut');
  const rule = await only();
  assert.deepEqual([rule.operator, rule.formulas, rule.stopIfTrue, rule.priority], ['lessThan', ['10'], '1', '1']);
  assert.deepEqual([await seen('A1'), await seen('A2')], ['C6EFCE', 'FFFFFF']);
  await choose('C1');
  assert.match(await page.locator('#menu .parts').textContent(), /बाकी शीट/);
  assert.equal((await listed()).length, 1);
});

test('the order decides which one wins', async () => {
  await write({ A1: '5' });
  await make('greater', { ruleFirst: '1' });
  await make('greater', { ruleFirst: '2' }, ['ruleLook-2']);
  assert.equal(await seen('A1'), 'C6EFCE');
  await openRule(0);
  assert.ok(await isOff('ruleUp'));
  await use('ruleDown');
  assert.ok(await isOff('ruleDown'));
  assert.deepEqual((await rules()).map(({ formulas }) => formulas[0]), ['1', '2']);
  assert.equal(await seen('A1'), 'FFC7CE');
  await use('ruleUp');
  assert.deepEqual((await rules()).map(({ formulas }) => formulas[0]), ['2', '1']);
  await use('ruleDelete');
  assert.deepEqual((await rules()).map(({ formulas }) => formulas[0]), ['1']);
  assert.equal((await listed()).length, 1);
});

test('a rule goes to other cells, and its formula with it', async () => {
  await write({ A1: '5\n6', B1: '1\n1', C5: '7', D5: '3' }, 'A1:A2');
  await make('formula', { ruleFormula: '=A1>B1' });
  await choose('C5:C6');
  await openRule(0);
  await use('ruleCells');
  const rule = await only();
  assert.deepEqual([rule.cells, rule.formulas], ['C5:C6', ['C5>D5']]);
  assert.deepEqual([await seen('C5'), await seen('A1')], ['FFC7CE', 'FFFFFF']);
});

test('the rules of the chosen cells, of a table or of the sheet are taken away', async () => {
  await write({ A1: 'नाम\tदाम\n5\t1\n7\t9\n8\t2', E1: '5' }, 'E1');
  await make('greater', { ruleFirst: '1' });
  await choose('A2:A4');
  await make('formula', { ruleFormula: '=A2>B2' });
  await choose('A2');
  await take('rulesClear', 'cells');
  let [first, second] = await rules();
  assert.deepEqual([first.cells, first.formulas, second.cells], ['A3:A4', ['A3>B3'], 'E1']);
  assert.deepEqual([await seen('A2'), await seen('A3'), await seen('A4')], ['FFFFFF', 'FFFFFF', 'FFC7CE']);
  await use('rulesClear');
  assert.equal(await inMenu('rulesClear-table').count(), 0);
  await back();
  await back();
  await choose('A2');
  await use('asTable', 'tableDesign-TableStyleLight1');
  await openMenu('home');
  await use('rules');
  await take('rulesClear', 'table');
  assert.equal((await only()).cells, 'E1');
  await take('rulesClear', 'sheet');
  assert.deepEqual(await rules(), []);
});

// ---- bars, colours and signs ----

test('bars that show how large a number is', async () => {
  await write({ A1: '1\n50\n100' }, 'A1:A3');
  await use('ruleBars', 'ruleBar-0');
  let rule = await only();
  assert.equal(rule.type, 'dataBar');
  assert.match(rule.body, /638EC6/);
  assert.notEqual(await seen('A3', 0.05), 'FFFFFF');
  assert.equal(await seen('A1', 0.5), 'FFFFFF');
  await openRule(0);
  await use('barColour-FF0000', 'barIsFaded', 'ruleShowsValue');
  await take('barLow', 'number');
  await fill('barLowValue', '-100');
  await take('barHigh', 'percent');
  await fill('barHighValue', '90');
  await use('barLine-none', 'barNegative-7030A0', 'barNegativeLine-none', 'barAxisColour-0070C0');
  await take('barSide', 'left');
  await take('barAxis', 'middle');
  await use('rulePut');
  rule = await only();
  assert.match(rule.body, /showValue="0"/);
  assert.match(rule.body, /<cfvo +type="num" val="-100"/);
  assert.match(rule.body, /<cfvo +type="percent" val="90"/);
  assert.match(rule.body, /<color indexed="2"/); // red
  const more = (await saved()).match(/<x14:dataBar.*?<\/x14:dataBar>/s)[0];
  for (const part of [/gradient="0"/, /direction="rightToLeft"/, /axisPosition="middle"/, /7030A0/, /0070C0/]) assert.match(more, part);
  assert.doesNotMatch(more, /border="1"/);
  await openRule(0);
  await use('barNegative-none', 'rulePut');
  assert.match((await saved()).match(/<x14:dataBar[^>]*>/)[0], /negativeBarColorSameAsPositive="1"/);
  assert.equal(await seen('A3', 0.45), 'FF0000');
});

test('two or three colours from the smallest to the largest number', async () => {
  await write({ A1: '1\n50\n100' }, 'A1:A3');
  await use('ruleScales', 'ruleScale-6');
  const rule = await only();
  assert.equal(rule.type, 'colorScale');
  assert.deepEqual([...rule.body.matchAll(/rgb="FF(\w{6})"/gi)].map(([, hex]) => hex.toUpperCase()), ['F8696B', 'FCFCFF']);
  assert.deepEqual([await seen('A1'), await seen('A3')], ['F8696B', 'FCFCFF']);
  await openRule(0);
  await use('scaleHasMiddle');
  await take('scaleMiddle', 'percent');
  await fill('scaleMiddleValue', '50');
  await use('scaleMiddleColour-FFFF00', 'scaleHighColour-0070C0');
  await take('scaleLow', 'number');
  await fill('scaleLowValue', '=$A$1');
  await take('scaleHigh', 'percentile');
  await fill('scaleHighValue', '200');
  await use('rulePut');
  await message('0 से 100');
  await fill('scaleHighValue', '100');
  await fill('scaleLowValue', '=A1');
  await use('rulePut');
  await message('$A$1');
  await fill('scaleLowValue', '=$A$1');
  await use('scaleLowColour-FF0000', 'rulePut');
  const { body } = await only();
  assert.match(body, /<cfvo +type="num" val="\$A\$1".*<cfvo +type="percent" val="50".*<cfvo +type="percentile" val="100"/s);
  assert.deepEqual([await seen('A1'), await seen('A3')], ['FF0000', '0070C0']);
});

test('a sign beside each number', async () => {
  await write({ A1: '1\n50\n100' }, 'A1:A3');
  await use('ruleSigns', 'ruleSign-0');
  assert.equal((await only()).type, 'iconSet');
  await openRule(0);
  const pictures = () => page.locator('#menu [data-tool^="sign-"] img').evaluateAll((all) => all.map(({ src }) => src));
  const [first, second, third] = await pictures();
  await use('signsTurned');
  assert.deepEqual(await pictures(), [third, second, first]);
  await use('rulePut');
  assert.match((await only()).body, /reverse="1"/);
  await openRule(0);
  await take('signKind-2', 'number');
  await fill('signFrom-2', '60');
  await use('signMore-2', 'ruleShowsValue');
  await take('signKind-1', 'number');
  await fill('signFrom-1', '70');
  await use('rulePut');
  await message('क्रम');
  await fill('signFrom-1', '20');
  await use('rulePut');
  const { body } = await only();
  assert.match(body, /<cfvo +type="num" val="20"\/?>.*<cfvo +type="num" gte="0" val="60"/s);
  assert.match(body, /showValue="0"/);
  await openRule(0);
  await use('sign-2', 'signPicture-none');
  await use('sign-1', 'signPicture-20');
  await use('sign-0', 'signPicture-3');
  await use('signMore-1', 'rulePut');
  const own = (await saved()).match(/<x14:iconSet.*?<\/x14:iconSet>/s)[0];
  assert.match(own, /custom="1"/);
  assert.match(own, /<x14:cfIcon iconSet="NoIcons"/);
  assert.equal(new Set(own.match(/<x14:cfIcon [^>]*>/g)).size, 3);
  assert.equal(own.match(/ gte="0"/g).length, 2);
  await openRule(0);
  await use('signsSet', 'signsSet-13');
  assert.equal((await pictures()).length, 5);
  await use('rulePut');
  assert.equal((await only()).body.match(/<cfvo/g).length, 5);
});

test('every part of the pages for rules has a test', async () => {
  const left = async () => (await untested('#menu .parts')).filter((id) => !/^rule(Look)?-|-[0-9A-F]{6}$|More$/.test(id));
  await write({ A1: '1' });
  assert.deepEqual(await left(), []);
  for (const [preset, ...lists] of [['ruleNew'], ['ruleBars', 'ruleBar-1'], ['ruleScales', 'ruleScale-0'], ['ruleSigns', 'ruleSign-1']]) {
    await use(preset, ...lists);
    if (lists.length) await openRule(0);
    assert.deepEqual(await left(), []);
    await back();
  }
});

test('all rules are there again when the file is opened, and saving it once more changes nothing', async () => {
  await write({ A1: '5\n12\n20', B1: 'चाय\nदूध\nचाय', C1: '=TODAY()' }, 'A1:A3');
  await make('between', { ruleFirst: '5', ruleSecond: '=C$1' }, ['ruleStop'], ['ruleLine-0070C0']);
  await make('top', { ruleCount: '50' }, ['rulePercent']);
  await make('average', {}, ['ruleHow', 'below2']);
  for (const [page, preset] of [['ruleBars', 'ruleBar-2'], ['ruleBars', 'ruleBar-9'], ['ruleScales', 'ruleScale-0'], ['ruleSigns', 'ruleSign-17'], ['ruleSigns', 'ruleSign-9']]) await use(page, preset);
  await openRule(0);
  await use('signsTurned', 'rulePut');
  await choose('B1:B3');
  await make('ends', { ruleText: '"य' });
  await choose('C1');
  await make('date', {}, ['ruleWhen', 'nextWeek']);
  const now = () => page.evaluate(() => window.Daftar.rules(window.Asc.editor).map(({ id, isHere, ...rule }) => rule));
  const before = await now(), bytes = await file(), said = await rules();
  assert.equal(before.length, 10);
  await openFile('cell', await phone.addFile('शर्तें.xlsx', bytes));
  await ready();
  assert.deepEqual(await now(), before);
  await choose('A1');
  await openMenu('home');
  await use('bold', 'rules');
  assert.equal((await listed()).length, 10);
  await button('सेव').tap();
  await says('सेव है');
  const [again] = Object.entries(await phone.files()).filter(([name]) => name === 'शर्तें.xlsx').map(([, bytes]) => bytes);
  assert.deepEqual(rulesOf(again).map(({ body, ...rule }) => rule), said.map(({ body, ...rule }) => rule));
});
