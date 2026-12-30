// The filter of a column: from the button in the sheet, for a table and for a pivot table. What stays is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, fill, inMenu, oneEditor, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { boxOf, choose, file, fillIn, isOff, isOn, pick, undo, write } from '../support/menu-cell.mjs';
import { cells, unzip } from '../support/office.mjs';

oneEditor('cell');

const LIST = { A1: 'राज्य\tरकम\tतारीख़\nबिहार\t100\t05/01/2026\nकेरल\t200\t20/01/2026\nगोवा\t300\t11/02/2026\nबिहार\t50\t15/02/2026\nपंजाब\t70\t01/03/2027' };
const SALES = { A1: 'राज्य\tमाह\tरकम\nबिहार\tजन\t100\nकेरल\tजन\t200\nगोवा\tफ़र\t300\nकेरल\tफ़र\t50\nबिहार\tमार्च\t70' };
const [STATE, MONEY, DATE] = [0, 1, 2];

/** The rows of the list that can be seen in the file, by their numbers. */
async function rows() {
  const xml = unzip(await file()).xml('xl/worksheets/sheet1.xml');
  return [...xml.matchAll(/<row ([^>]*)>(.*?)<\/row>/gs)].filter(([, row, inside]) => inside.includes('<v>') && !/hidden="(1|true)"/.test(row)).map(([, row]) => Number(row.match(/(?:^| )r="(\d+)"/)[1])).filter((row) => row > 1);
}
const inTable = async (tag) => (unzip(await file()).xml('xl/tables/table1.xml').match(new RegExp(`<${tag}[ >].*?(/>|</${tag}>)`, 's')) ?? [''])[0];
/** The finger touches the button of a cell. Both from 0. */
async function touch(column, row = 0) {
  const [, , right, bottom] = await boxOf(column, row);
  await page.touchscreen.tap(right - 9, bottom - 9);
  await phone.wait(400);
}
/** A list as a table, with the page of one of its filters open. */
async function list(column) {
  await write('home', LIST);
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await touch(column);
  await inMenu('filterClear').waitFor();
}
const title = () => page.locator('#menu h2').textContent();
const values = () => page.locator('#menu [data-tool^=filterValue-]').allTextContents();
async function rule(is, ...more) {
  await use('filterRule');
  await pick('filterIs', `filterIs-${is}`);
  for (const [id, text] of more) await fill(id, text);
  await use('filterApply');
}

test('a touch on the button opens the filter of its column', async () => {
  await list(STATE);
  assert.equal(await title(), 'राज्य');
  assert.deepEqual(await values(), ['केरल', 'गोवा', 'पंजाब', 'बिहार']);
  assert.equal(await isOff('filterClear'), true);
  await touch(MONEY);
  assert.equal(await title(), 'रकम');
  await touch(MONEY); // the cell under it is the chosen one now
  assert.equal(await page.locator('.popup').isVisible(), false);
});

test('it offers what is in the cells now, and not what was there before a step back', async () => {
  await list(STATE);
  await fillIn({ A3: 'असम' });
  await touch(STATE);
  assert.deepEqual(await values(), ['असम', 'गोवा', 'पंजाब', 'बिहार']);
  await button('मेनू बंद करें').tap();
  await undo();
  await fillIn({ A3: 'मणिपुर' });
  await touch(STATE);
  assert.deepEqual(await values(), ['गोवा', 'पंजाब', 'बिहार', 'मणिपुर']);
});

test('single values go and come back', async () => {
  await list(STATE);
  await use('filterValue-1');
  assert.deepEqual(await rows(), [2, 3, 5, 6]);
  assert.equal(await isOn('filterAll'), false);
  await use('filterValue-1');
  assert.deepEqual(await rows(), [2, 3, 4, 5, 6]);
  await use('filterAll');
  assert.deepEqual([await isOn('filterValue-0'), await rows()], [false, [2, 3, 4, 5, 6]]);
  await use('filterValue-3');
  assert.deepEqual(await rows(), [2, 5]);
  assert.match(await inTable('filterColumn'), /<filter val="बिहार"/);
  await use('filterClear');
  assert.deepEqual(await rows(), [2, 3, 4, 5, 6]);
  await undo();
  assert.deepEqual([await rows(), await isOn('filterValue-3'), await isOn('filterValue-0')], [[2, 5], true, false]);
});

test('many values are found by their name', async () => {
  await write('home', { A1: `नाम\n${Array.from({ length: 30 }, (_, i) => `चीज़ ${i + 1}`).join('\n')}` });
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await touch(0);
  await enter('filterSearch', 'ज़ 2');
  assert.deepEqual((await values()).length, 11);
  await use('filterOnly');
  assert.deepEqual(await rows(), [3, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30]);
  await enter('filterSearch', 'हाथी');
  assert.equal(await inMenu('filterAll').count(), 0);
});

test('dates stand in their months, the newest year first', async () => {
  await list(DATE);
  assert.deepEqual(await page.locator('#menu [data-tool^=filterMonth-] > :first-child').allTextContents(), ['मार्च 2027', 'जनवरी 2026', 'फ़रवरी 2026']);
  assert.equal(await valueOf('filterMonth-2026-0'), '2 में से 2');
  await use('filterAll', 'filterMonth-2026-1', 'filterDays');
  assert.deepEqual(await rows(), [4, 5]);
  await use('filterValue-3');
  assert.deepEqual(await rows(), [5]);
  await back();
  assert.equal(await valueOf('filterMonth-2026-1'), '2 में से 1');
});

test('words are filtered by a rule, or by two', async () => {
  await list(STATE);
  for (const [is, text, found] of [['contains', 'र', [2, 3, 5]], ['containsNot', 'र', [4, 6]], ['is', 'गोवा', [4]], ['isNot', 'गोवा', [2, 3, 5, 6]], ['begins', 'के', [3]], ['beginsNot', 'के', [2, 4, 5, 6]], ['ends', 'ब', [6]], ['endsNot', 'ब', [2, 3, 4, 5]]]) {
    await rule(is, ['filterFirst', text]);
    assert.deepEqual(await rows(), found, is);
    assert.equal(await valueOf('filterRule'), 'लगी है');
    await use('filterRule');
    assert.equal(await inMenu('filterFirst').locator('input').inputValue(), text, is);
    await back();
  }
  await use('filterRule');
  await pick('filterIs', 'filterIs-begins');
  await fill('filterFirst', 'के');
  await pick('filterAlso', 'filterAlso-or');
  assert.equal(await isOff('filterApply'), true);
  await pick('filterAlsoIs', 'filterAlsoIs-is');
  await fill('filterAlsoFirst', 'गोवा');
  await use('filterApply');
  assert.deepEqual(await rows(), [3, 4]);
});

test('numbers are filtered by a rule', async () => {
  await list(MONEY);
  for (const [is, more, found] of [['more', ['100'], [3, 4]], ['atLeast', ['100'], [2, 3, 4]], ['less', ['100'], [5, 6]], ['atMost', ['100'], [2, 5, 6]], ['between', ['70', '200'], [2, 3, 6]], ['outside', ['70', '200'], [4, 5]], ['is', ['300'], [4]], ['isNot', ['300'], [2, 3, 5, 6]], ['aboveAverage', [], [3, 4]], ['belowAverage', [], [2, 5, 6]]]) {
    await rule(is, ...more.map((text, i) => [i ? 'filterSecond' : 'filterFirst', text]));
    assert.deepEqual(await rows(), found, is);
    await use('filterRule');
    assert.equal(await valueOf('filterIs'), await page.evaluate(async (is) => (await import('/js/strings.js')).t(`filterIs.${is}`), is));
    await back();
  }
  await use('filterRule');
  await pick('filterIs', 'filterIs-top');
  await inMenu('filterCount').locator('input').fill('2');
  await use('filterApply');
  assert.deepEqual(await rows(), [3, 4]);
  await use('filterRule');
  await pick('filterIs', 'filterIs-bottom');
  await pick('filterUnit', 'filterUnit-percent');
  await inMenu('filterCount').locator('input').fill('40');
  await use('filterApply');
  assert.deepEqual(await rows(), [5, 6]);
  assert.match(await inTable('top10'), /percent="1"/);
});

test('dates are filtered by a rule', async () => {
  await list(DATE);
  for (const [is, more, found] of [['less', ['2026-02-11'], [2, 3]], ['more', ['2026-02-11'], [5, 6]], ['atMost', ['2026-02-11'], [2, 3, 4]], ['atLeast', ['2026-02-11'], [4, 5, 6]], ['between', ['2026-01-20', '2026-02-15'], [3, 4, 5]]]) {
    await rule(is, ...more.map((text, i) => [i ? 'filterSecond' : 'filterFirst', text]));
    assert.deepEqual(await rows(), found, is);
    await use('filterRule');
    assert.equal(await inMenu('filterFirst').locator('input').inputValue(), more[0]);
    await back();
  }
  await use('filterRule');
  await pick('filterIs', 'filterIs-period');
  await pick('filterPeriod', 'filterPeriod-month1');
  await use('filterApply');
  assert.deepEqual(await rows(), [2, 3]);
  await use('filterRule');
  assert.equal(await valueOf('filterPeriod'), 'जनवरी');
});

test('a column is filtered by a colour', async () => {
  await write('home', LIST);
  await page.evaluate(() => {
    const { editor: api } = window.Asc;
    for (const [cell, colour, isFont] of [['A3', [0, 176, 80]], ['A5', [0, 176, 80]], ['A4', [112, 48, 160], true]]) {
      api.asc_findCell(cell);
      const it = new window.Asc.asc_CColor();
      it.asc_putR(colour[0]); it.asc_putG(colour[1]); it.asc_putB(colour[2]);
      isFont ? api.asc_setCellTextColor(it) : api.asc_setCellBackgroundColor(it);
    }
  });
  await choose('A1');
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await touch(STATE);
  await use('filterColour', 'filterCell-00B050');
  assert.deepEqual(await rows(), [3, 5]);
  assert.equal(await isOn('filterCell-00B050'), true);
  await use('filterFont-7030A0');
  assert.deepEqual(await rows(), [4]);
});

test('a list with buttons that is no table has the same page', async () => {
  await write('home', LIST);
  await page.evaluate(() => window.Asc.editor.asc_addAutoFilter());
  await touch(STATE);
  assert.equal(await title(), 'राज्य');
  await use('filterValue-1');
  assert.deepEqual(await rows(), [2, 3, 5, 6]);
  await rule('contains', ['filterFirst', 'र']);
  assert.deepEqual(await rows(), [2, 3, 5]);
  await use('filterClear');
  assert.deepEqual(await rows(), [2, 3, 4, 5, 6]);
});

test('a list is sorted by its column', async () => {
  await list(MONEY);
  await use('filterUp');
  let now = cells(await file());
  assert.deepEqual([now.B2, now.B3, now.B4, now.B5, now.B6, now.A2], [50, 70, 100, 200, 300, 'बिहार']);
  assert.equal(await isOn('filterUp'), true);
  await use('filterDown');
  now = cells(await file());
  assert.deepEqual([now.B2, now.B6], [300, 50]);
});

/** A pivot table with states in rows and their money, and with the page of the field open. */
async function pivot() {
  await write('insert', SALES);
  await use('pivot', 'pivotMake');
  await phone.wait(300);
  await use('pivotFields', 'pivotField-0', 'pivotField-2');
  await back();
}
const names = async () => { const now = cells(await file()); return Object.keys(now).filter((cell) => /^A([4-9]|\d\d)$/.test(cell)).map((cell) => now[cell]); };

test('a field of a pivot table is filtered by its names, by a rule and by its sums', async () => {
  await pivot();
  await use('pivotRows', 'pivotRows-0', 'pivotFilter');
  assert.equal(await title(), 'राज्य');
  await use('filterAll', `filterValue-${(await values()).indexOf('गोवा')}`);
  assert.deepEqual(await names(), ['गोवा', 'कुल']);
  await back();
  assert.equal(await valueOf('pivotFilter'), 'लगा है');
  await use('pivotFilter', 'filterClear');
  await rule('begins', ['filterFirst', 'के']);
  assert.deepEqual(await names(), ['केरल', 'कुल']);
  await use('filterRule');
  await pick('filterBy', 'filterBy-0');
  await pick('filterIs', 'filterIs-more');
  await fill('filterFirst', '200');
  await use('filterApply');
  assert.deepEqual((await names()).sort(), ['केरल', 'गोवा', 'कुल'].sort());
  await use('filterRule');
  assert.equal(await valueOf('filterBy'), 'रकम का जोड़');
  await pick('filterIs', 'filterIs-top');
  await inMenu('filterCount').locator('input').fill('1');
  await use('filterApply');
  assert.deepEqual(await names(), ['गोवा', 'कुल']);
  await undo();
  assert.equal((await names()).length, 3);
});

test('a filter above a pivot table takes one value or several', async () => {
  await pivot();
  await use('pivotFilters');
  await pick('pivotAdd', 'pivotAdd-1');
  await back();
  await touch(1, 0);
  assert.equal(await title(), 'माह');
  await use(`filterValue-${(await values()).indexOf('फ़र')}`);
  assert.deepEqual([cells(await file()).B1, (await names()).length], ['फ़र', 3]);
  await use('filterMany', `filterValue-${(await values()).indexOf('मार्च')}`);
  assert.equal(cells(await file()).B1, '(कई चुने हुए)');
  await use('filterMany', 'filterAll');
  assert.equal(cells(await file()).B1, '(सभी)');
});

test('dates in a pivot table are filtered by a rule', async () => {
  await write('insert', LIST);
  await use('pivot', 'pivotMake');
  await phone.wait(300);
  await use('pivotFields', `pivotField-${DATE}`);
  if (!(await isOn(`pivotField-${MONEY}`))) await use(`pivotField-${MONEY}`);
  await back();
  await use('pivotRows', 'pivotRows-0', 'pivotFilter');
  await rule('between', ['filterFirst', '2026-01-20'], ['filterSecond', '2026-02-15']);
  assert.equal((await names()).length, 4);
  await use('filterRule');
  assert.equal(await inMenu('filterSecond').locator('input').inputValue(), '2026-02-15');
  await pick('filterIs', 'filterIs-period');
  await pick('filterPeriod', 'filterPeriod-quarter1');
  await use('filterApply');
  assert.equal((await names()).length, 6);
});

test('nothing on the page is without a test', async () => {
  await list(MONEY);
  assert.deepEqual((await untested('#menu .parts')).filter((id) => !id.startsWith('filterValue-')), []);
});
