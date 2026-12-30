// Pivot tables: made from a list, filled with fields, counted, shown and changed. What they do is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, dialog, enter, inMenu, message, oneEditor, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { choose, chosen, file, fillIn, isOff, isOn, pick, undo, write } from '../support/menu-cell.mjs';
import { attribute } from '../support/menu-word.mjs';
import { cells, unzip } from '../support/office.mjs';

oneEditor('cell');

const SALES = { A1: 'राज्य\tमाह\tचीज़\tरकम\tकिलो\nबिहार\tजन\tचाय\t100\t2\nकेरल\tजन\tदूध\t200\t4\nबिहार\tफ़र\tदूध\t300\t6\nकेरल\tफ़र\tचाय\t50\t1\nबिहार\tमार्च\tचाय\t70\t3' };

/** The pivot table in the file: {xml, rows, columns, filters: numbers of fields, values: {field, name, by, shown, against, item, format}[], is(name), has(name), field(i)}. */
async function saved(bytes) {
  const xml = unzip(bytes ?? await file()).xml('xl/pivotTables/pivotTable1.xml');
  const inside = (name) => xml.match(new RegExp(`<${name}[ >].*?</${name}>`, 's'))?.[0] ?? '';
  const numbers = (name, tag, key) => [...inside(name).matchAll(new RegExp(`<${tag} [^>]*>`, 'g'))].map(([one]) => Number(attribute(one, tag, key)));
  const has = (name) => attribute(xml, 'pivotTableDefinition', name);
  return {
    xml, has, is: (name, usual = false) => (has(name) === undefined ? usual : ['1', 'true'].includes(has(name))),
    rows: numbers('rowFields', 'field', 'x'), columns: numbers('colFields', 'field', 'x'), filters: numbers('pageFields', 'pageField', 'fld'),
    values: [...inside('dataFields').matchAll(/<dataField [^>]*>/g)].map(([one]) => {
      const get = (name) => attribute(one, 'dataField', name);
      return { field: Number(get('fld')), name: get('name'), by: get('subtotal') ?? 'sum', shown: get('showDataAs') ?? 'normal', against: get('baseField'), item: get('baseItem'), format: get('numFmtId') };
    }),
    look: (name) => attribute(xml, 'pivotTableStyleInfo', name),
    field: (i) => [...xml.matchAll(/<pivotField[ >].*?<\/pivotField>/gs)][i][0],
  };
}
/** What stands in the cells of the first sheet, where a new pivot table comes. */
const table = async (bytes) => cells(bytes ?? await file(), 1);
/** A new pivot table on a sheet of its own, with these fields: states in rows, their money in values. */
async function pivot(...fields) {
  await write('insert', SALES);
  await use('pivot', 'pivotMake');
  await phone.wait(300);
  if (fields.length) {
    await use('pivotFields', ...fields.map((i) => `pivotField-${i}`));
    await back();
  }
}
const [STATE, MONTH, THING, MONEY, KILOS] = [0, 1, 2, 3, 4];
const add = async (area, ...fields) => { await use(area); for (const i of fields) await pick('pivotAdd', `pivotAdd-${i}`); await back(); };

test('it is made from the list around the chosen cell, on a sheet of its own, and its menu comes', async () => {
  await write('insert', SALES);
  await use('pivot');
  assert.equal(await valueOf('pivotData'), 'Sheet1!A1:E6');
  assert.equal(await isOn('pivotApart'), true);
  await use('pivotMake');
  await inMenu('pivotFields').waitFor();
  await use('pivotFields', `pivotField-${STATE}`, `pivotField-${MONEY}`);
  const bytes = await file(), now = await saved(bytes), shown = await table(bytes);
  assert.deepEqual([now.rows, now.columns, now.values.map(({ field }) => field)], [[STATE], [], [MONEY]]);
  assert.deepEqual([shown.A3, shown.B3, shown.A4, shown.B4, shown.A5, shown.B5, shown.A6, shown.B6], ['पंक्तियाँ', 'रकम का जोड़', 'केरल', 250, 'बिहार', 470, 'कुल', 720]);
});

test('it can also stand in the same sheet', async () => {
  await write('insert', SALES);
  await use('pivot', 'pivotApart');
  assert.equal(await isOn('pivotApart'), false);
  assert.equal(await isOff('pivotMake'), true);
  await enter('pivotPlace', 'g2');
  await use('pivotMake', 'pivotFields', `pivotField-${MONTH}`, `pivotField-${KILOS}`);
  const shown = await table();
  assert.deepEqual([shown.G2, shown.G3, shown.H3, shown.G6, shown.H6], ['पंक्तियाँ', 'जन', 6, 'कुल', 16]);
});

test('it says why there can be none', async () => {
  await write('insert', { A1: 'राज्य\t\tरकम\nबिहार\tजन\t100' });
  await use('pivot');
  await enter('pivotData', 'A1:C2');
  await use('pivotMake');
  await message('नाम');
  await enter('pivotData', 'कहीं नहीं');
  await use('pivotMake');
  await message('नहीं मिलीं');
  assert.equal(await inMenu('pivotMake').isVisible(), true);
});

test('fields go into rows, columns, filters and values', async () => {
  await pivot();
  await add('pivotRows', STATE);
  await add('pivotColumns', MONTH);
  await add('pivotFilters', THING);
  await add('pivotValues', MONEY);
  assert.deepEqual(await Promise.all(['pivotRows', 'pivotColumns', 'pivotFilters', 'pivotValues'].map(valueOf)), ['राज्य', 'माह', 'चीज़', 'रकम का जोड़']);
  const bytes = await file(), now = await saved(bytes), shown = await table(bytes);
  assert.deepEqual([now.rows, now.columns, now.filters, now.values.map(({ field }) => field)], [[STATE], [MONTH], [THING], [MONEY]]);
  assert.deepEqual([shown.A1, shown.B1], ['चीज़', '(सभी)']);
  assert.deepEqual([shown.B4, shown.C4, shown.D4, shown.E4], ['जन', 'फ़र', 'मार्च', 'कुल']);
  await undo();
  assert.deepEqual((await saved()).values, []);
});

test('a field moves to another area, up and down, and out', async () => {
  await pivot(STATE, MONTH, MONEY);
  await use('pivotRows', 'pivotRows-1', 'pivotUp');
  assert.deepEqual((await saved()).rows, [MONTH, STATE]);
  assert.equal(await isOff('pivotUp'), true);
  await use('pivotDown');
  assert.deepEqual((await saved()).rows, [STATE, MONTH]);
  await use('pivotTo-columns');
  const now = await saved();
  assert.deepEqual([now.rows, now.columns], [[STATE], [MONTH]]);
  assert.equal(await isOn('pivotTo-columns'), true);
  assert.equal(await page.locator('#menu h2').textContent(), 'माह');
  await use('pivotOut');
  assert.deepEqual((await saved()).columns, []);
  assert.equal(await page.locator('#menu h2').textContent(), 'पंक्तियाँ');
});

test('several values stand beside each other or one below the other', async () => {
  await pivot(STATE, MONEY, KILOS);
  assert.equal(await valueOf('pivotColumns'), 'मानों के नाम');
  await use('pivotColumns', 'pivotColumns-0', 'pivotTo-rows');
  const now = await saved();
  assert.deepEqual([now.rows, now.columns], [[STATE, -2], []]);
  await back();
  await back();
  await use('pivotValues', 'pivotValues-1', 'pivotUp');
  assert.deepEqual((await saved()).values.map(({ field }) => field), [KILOS, MONEY]);
});

test('a value is a sum, a count, an average …, and its name says so', async () => {
  await pivot(STATE, MONEY);
  await use('pivotValues', 'pivotValues-0');
  for (const [id, by, name, number] of [['average', 'average', 'रकम का औसत', 156.666], ['count', 'count', 'रकम की गिनती', 3], ['most', 'max', 'रकम में सबसे ज़्यादा', 300], ['least', 'min', 'रकम में सबसे कम', 70], ['product', 'product', 'रकम का गुणनफल', 2100000], ['numbers', 'countNums', 'रकम की संख्याएँ', 3], ['spread', 'stdDev', 'रकम का मानक विचलन', 125.03], ['spreadAll', 'stdDevp', 'रकम का मानक विचलन (सब)', 102.08], ['variance', 'var', 'रकम का प्रसरण', 15633.3], ['varianceAll', 'varp', 'रकम का प्रसरण (सब)', 10422.2], ['sum', 'sum', 'रकम का जोड़', 470]]) {
    await pick('pivotBy', `pivotBy-${id}`);
    const bytes = await file(), [value] = (await saved(bytes)).values;
    assert.deepEqual([value.by, value.name], [by, name]);
    assert.ok(Math.abs((await table(bytes)).B5 - number) < 1, `${id}: ${(await table(bytes)).B5}`);
  }
  await enter('pivotFieldName', 'कुल बिक्री');
  await pick('pivotBy', 'pivotBy-average');
  assert.equal((await saved()).values[0].name, 'कुल बिक्री');
});

test('a value is shown as a part of others, or beside another one', async () => {
  await pivot(STATE, MONEY);
  await add('pivotColumns', MONTH);
  await use('pivotValues', 'pivotValues-0');
  assert.equal(await inMenu('pivotAgainst').count(), 0);
  await pick('pivotShown', 'pivotShown-ofTotal');
  let bytes = await file();
  assert.equal((await saved(bytes)).values[0].shown, 'percentOfTotal');
  assert.ok(Math.abs((await table(bytes)).E6 - 470 / 720) < 1e-6);
  await pick('pivotShown', 'pivotShown-difference');
  await pick('pivotAgainst', `pivotAgainst-${MONTH}`);
  await pick('pivotItem', 'pivotItem-0');
  bytes = await file();
  const [value] = (await saved(bytes)).values;
  assert.deepEqual([value.shown, value.against, value.item], ['difference', String(MONTH), '0']);
  assert.equal((await table(bytes)).C6, 200);
  await pick('pivotShown', 'pivotShown-running');
  assert.equal(await inMenu('pivotItem').count(), 0);
  assert.equal((await table()).C6, 400);
});

test('the numbers of a value get their own look', async () => {
  await pivot(STATE, MONEY);
  await use('pivotValues', 'pivotValues-0');
  await pick('pivotCode', 'pivotCode-money');
  const bytes = await file();
  assert.notEqual((await saved(bytes)).values[0].format ?? '0', '0');
  assert.match(unzip(bytes).xml('xl/styles.xml'), /formatCode="[^"]*₹/);
});

test('a name that is taken is refused', async () => {
  await pivot(STATE, MONEY);
  await use('pivotValues', 'pivotValues-0');
  await enter('pivotFieldName', 'माह');
  await message('पहले से है');
  assert.equal((await saved()).values[0].name, 'रकम का जोड़');
  assert.equal(await valueOf('pivotFieldName'), 'रकम का जोड़');
});

test('the items of a field are sorted, by their names or by a value', async () => {
  await pivot(MONTH, MONEY);
  await use('pivotRows', 'pivotRows-0');
  await pick('pivotSort', 'pivotSort-0-down');
  let bytes = await file(), shown = await table(bytes);
  assert.deepEqual([shown.A4, shown.A5, shown.A6], ['फ़र', 'जन', 'मार्च']);
  assert.match((await saved(bytes)).field(MONTH), /sortType="descending"/);
  assert.equal(await valueOf('pivotSort'), 'रकम का जोड़: बड़े से छोटा');
  await pick('pivotSort', 'pivotSort-0-up');
  shown = await table();
  assert.deepEqual([shown.A4, shown.A5, shown.A6], ['मार्च', 'जन', 'फ़र']);
  await pick('pivotSort', 'pivotSort-down');
  shown = await table();
  assert.deepEqual([shown.A4, shown.A5, shown.A6], ['मार्च', 'फ़र', 'जन'].sort((a, b) => b.localeCompare(a, 'hi')));
});

test('a field has sums of its own below its items, or none', async () => {
  await pivot(STATE, MONTH, MONEY);
  await use('pivotRows', 'pivotRows-0');
  await pick('pivotSubtotal', 'pivotSubtotal-none');
  assert.match((await saved()).field(STATE), /defaultSubtotal="0"/);
  await pick('pivotSubtotal', 'pivotSubtotal-own');
  assert.equal(await isOn('pivotOwn-sum'), true);
  await use('pivotOwn-most');
  const field = (await saved()).field(STATE);
  assert.match(field, /sumSubtotal="1"/);
  assert.match(field, /maxSubtotal="1"/);
  await pick('pivotSubtotal', 'pivotSubtotal-auto');
  assert.doesNotMatch((await saved()).field(STATE), /Subtotal="/);
});

test('a field opens and closes, stands in its own column, and leaves room', async () => {
  await pivot(STATE, MONTH, MONEY);
  await use('pivotRows', 'pivotRows-0', 'pivotOpen');
  assert.equal(await isOn('pivotOpen'), false);
  assert.match((await saved()).field(STATE), /sd="0"/);
  await use('pivotOpen');
  assert.doesNotMatch((await saved()).field(STATE), /sd="0"/);
  await pick('pivotFieldLayout', 'pivotFieldLayout-table');
  await use('pivotRepeat', 'pivotBlank', 'pivotEmpty');
  const field = (await saved()).field(STATE);
  assert.match(field, /outline="0"/);
  assert.match(field, /insertBlankRow="1"/);
  assert.match(field, /fillDownLabels="1"/);
  assert.doesNotMatch(field, /showAll="0"/);
});

test('the whole table: layout, sums, room and repeated names', async () => {
  await pivot(STATE, MONTH, MONEY);
  await pick('pivotLayout', 'pivotLayout-table');
  let bytes = await file(), shown = await table(bytes);
  assert.deepEqual([shown.A3, shown.B3, shown.A4, shown.B4, shown.A5], ['राज्य', 'माह', 'केरल', 'जन', undefined]);
  await use('pivotRepeats');
  assert.equal((await table()).A5, 'केरल');
  await pick('pivotLayout', 'pivotLayout-outline');
  await pick('pivotSums', 'pivotSums-none');
  shown = await table();
  assert.equal(shown.C4, undefined);
  await pick('pivotSums', 'pivotSums-top');
  assert.equal((await table()).C4, 250);
  await use('pivotBlanks');
  assert.equal(await isOn('pivotBlanks'), true);
  await pick('pivotTotals', 'pivotTotals-none');
  const now = await saved();
  assert.deepEqual([now.is('rowGrandTotals', true), now.is('colGrandTotals', true)], [false, false]);
  await pick('pivotTotals', 'pivotTotals-below');
  assert.deepEqual([(await saved()).is('rowGrandTotals', true), (await saved()).is('colGrandTotals', true)], [false, true]);
});

test('it takes another design', async () => {
  await pivot(STATE, MONEY);
  await use('pivotDesign', 'pivotDesign-PivotStyleMedium9');
  await back();
  await use('pivotBandedRows', 'pivotBandedColumns', 'pivotHeads', 'pivotTopHeads');
  const now = await saved();
  assert.deepEqual(['name', 'showRowStripes', 'showColStripes', 'showRowHeaders', 'showColHeaders'].map(now.look), ['PivotStyleMedium9', '1', '1', '0', '0']);
  await use('pivotDesign', 'pivotDesign-none');
  assert.equal((await saved()).look('name') ?? '', '');
});

test('the names of the fields with their buttons can go, and the whole table can be chosen', async () => {
  await pivot(STATE, MONEY);
  await use('pivotButtons');
  assert.equal((await saved()).is('showHeaders', true), false);
  await use('pivotChoose');
  assert.equal(await chosen(), 'A3:B6');
});

test('it is brought up to date, and takes other cells', async () => {
  await pivot(STATE, MONEY);
  await page.evaluate(() => window.Asc.editor.asc_showWorksheet(1));
  await fillIn({ D2: '1000', A7: 'गोवा\tजन\tचाय\t9\t9' });
  await page.evaluate(() => window.Asc.editor.asc_showWorksheet(0));
  await choose('A4');
  assert.equal((await table()).B5, 470);
  await use('pivotRefresh');
  assert.equal((await table()).B5, 1370);
  await enter('pivotSource', 'Sheet1!A1:E7');
  const shown = await table();
  assert.deepEqual([shown.A6, shown.B6, shown.B7], ['गोवा', 9, 1629]);
  await enter('pivotSource', 'Sheet1!H1:J5');
  await message('नाम');
  assert.equal(await valueOf('pivotSource'), 'Sheet1!A1:E7');
  await use('pivotRefreshAll');
});

test('it has a name and words, can be emptied and goes away', async () => {
  await pivot(STATE, MONEY);
  await enter('pivotName', 'बिक्री');
  await use('pivotWords');
  await enter('wordsTitle', 'राज्यों की बिक्री');
  await enter('wordsText', 'हर राज्य का जोड़');
  await use('wordsMake');
  const now = await saved();
  assert.equal(now.has('name'), 'बिक्री');
  assert.match(now.xml, /altText="राज्यों की बिक्री"/);
  assert.match(now.xml, /altTextSummary="हर राज्य का जोड़"/);
  await use('pivotClear');
  assert.deepEqual([(await saved()).rows, (await saved()).values], [[], []]);
  await use('pivotRemove');
  const bytes = await file();
  assert.deepEqual(unzip(bytes).names.filter((name) => name.includes('pivotTable')), []);
  assert.deepEqual(await table(bytes), {});
  await undo();
  assert.equal((await saved()).has('name'), 'बिक्री');
});

test('it shows the rows behind a number, and closes and opens one item', async () => {
  await pivot(STATE, MONTH, MONEY);
  await choose('A4');
  await use('pivotItemOpen');
  assert.equal((await table()).A5, 'बिहार');
  await use('pivotItemOpen');
  assert.equal((await table()).A5, 'जन');
  await choose('B4');
  await use('pivotDetails');
  await phone.wait(300);
  const shown = Object.values(cells(await file(), 1));
  assert.deepEqual(shown.filter((value) => typeof value === 'number').sort((a, b) => a - b), [1, 4, 50, 200]);
});

test('the field of the chosen cell is there at once', async () => {
  await pivot(STATE, MONEY);
  await choose('A5');
  assert.equal(await valueOf('pivotHere'), 'राज्य');
  await use('pivotHere');
  assert.equal(await page.locator('#menu h2').textContent(), 'राज्य');
  await choose('B5');
  await back();
  assert.equal(await valueOf('pivotHere'), 'रकम का जोड़');
});

test('it asks before it covers other cells', async () => {
  await pivot(STATE, MONEY);
  await fillIn({ C5: 'मेरा' });
  await choose('A4');
  await use('pivotColumns');
  await inMenu('pivotAdd').tap();
  await inMenu(`pivotAdd-${MONTH}`).tap();
  await dialog().getByRole('button', { name: 'रहने दें' }).tap();
  assert.deepEqual([(await saved()).columns, (await table()).C5], [[], 'मेरा']);
  await inMenu('pivotAdd').tap();
  await inMenu(`pivotAdd-${MONTH}`).tap();
  await dialog().getByRole('button').first().tap();
  await phone.wait(200);
  assert.deepEqual((await saved()).columns, [MONTH]);
});

test('nothing in the menu is without a test', async () => {
  await pivot(STATE, MONEY);
  await choose('A5');
  assert.deepEqual((await untested('#menu .parts')).filter((id) => id !== 'newSlicer'), []); // that one is in sheet-slicer
  assert.ok(await chosen());
});
