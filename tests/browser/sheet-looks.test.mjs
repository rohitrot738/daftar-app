// The menu "home" of a sheet: styles of cells and tables with a design, and the menu "table". What they did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, dialog, enter, fill, inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { choose, chosen, file, fillIn, inFile, isOff, isOn, look, pick, saved, undo, write as writeIn } from '../support/menu-cell.mjs';
import { attribute } from '../support/menu-word.mjs';
import { cellLook, unzip } from '../support/office.mjs';

oneEditor('cell');

const write = (values) => writeIn('home', values);
const back = () => page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
const LIST = { A1: 'नाम\tदाम\nचाय\t10\nदूध\t60\nचीनी\t45' };
/** That list as a table, with the menu "table" open. */
async function table(values = LIST) {
  await write(values);
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await inMenu('tableName').waitFor();
}
const tablePart = () => saved('tables/table1');
const tables = async () => unzip(await file()).names.filter((name) => name.startsWith('xl/tables/')).length;
const shows = (id) => valueOf(id);
const tabs = () => page.locator('#menu [data-menu]').evaluateAll((all) => all.map(({ dataset }) => dataset.menu));

// ---- styles of cells ----

test('a style gives a cell its letters, its ground and its lines', async () => {
  await write({ A1: 'ठीक', A2: '5' });
  await pick('cellStyle', 'cellStyle-Good');
  const good = await look('A1');
  assert.match(good.font, /9C6500|006100/i);
  assert.match(good.fill, /C6EFCE/i);
  await back();
  await choose('A2');
  await pick('cellStyle', 'cellStyle-Total');
  const total = await look('A2');
  assert.match(total.font, /<b ?\/>/);
  assert.match(total.border, /<bottom style="double">/);
  assert.match(await saved('styles'), /<cellStyle [^>]*name="Total"/);
});

test('the styles have names that a person can read, and show what they look like', async () => {
  await write({ A1: 'ठीक' });
  assert.equal(await shows('cellStyle'), 'सामान्य');
  await use('cellStyle');
  const names = await page.locator('#menu [data-tool^="cellStyle-"]').evaluateAll((all) => all.map((one) => one.innerText.trim()));
  assert.ok(names.length > 40, String(names.length));
  assert.ok(names.every((name) => /^[\u0900-\u097f\d %[\],]+$/.test(name)), names.join(' | '));
  assert.equal(await inMenu('cellStyle-Normal').getAttribute('aria-pressed'), 'true');
  const ground = await inMenu('cellStyle-Bad').locator('.sample').evaluate((one) => getComputedStyle(one).backgroundColor);
  assert.equal(ground, 'rgb(255, 199, 206)');
  await use('cellStyle-Bad');
  assert.ok(await isOn('cellStyle-Bad'));
  await back();
  assert.equal(await shows('cellStyle'), 'ख़राब');
});

test('a style for numbers, and back to the plain one', async () => {
  await write({ A1: '1234.5' });
  await pick('cellStyle', 'cellStyle-Comma');
  assert.match(String((await look('A1')).format), /#,##0\.00|43/);
  await use('cellStyle-Normal');
  assert.equal((await look('A1')).format, 0);
});

// ---- a table out of cells ----

test('cells become a table with a design, and get a menu of their own', async () => {
  await write(LIST);
  assert.ok(!(await tabs()).includes('table'));
  await use('asTable');
  assert.match(await page.locator('#menu .note').first().innerText(), /A1:B4/);
  assert.ok(await isOn('tableHasHead'));
  await use('tableDesign-TableStyleMedium2');
  assert.deepEqual((await tabs())[0], 'table');
  const part = await tablePart();
  assert.equal(attribute(part, 'table', 'ref'), 'A1:B4');
  assert.equal(attribute(part, 'autoFilter', 'ref'), 'A1:B4');
  assert.equal(attribute(part, 'table', 'displayName'), 'Table1');
  assert.deepEqual([...part.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map(([, name]) => name), ['नाम', 'दाम']);
  assert.equal(attribute(part, 'tableStyleInfo', 'name'), 'TableStyleMedium2');
  assert.deepEqual(await inFile(), { A1: 'नाम', B1: 'दाम', A2: 'चाय', B2: 10, A3: 'दूध', B3: 60, A4: 'चीनी', B4: 45 });
});

test('only the chosen cells, and a row of names above them when there is none', async () => {
  await write({ A1: '1\t2\n3\t4\n5\t6' });
  await choose('A1:B2');
  await use('asTable');
  assert.ok(!await isOn('tableHasHead'));
  await use('tableDesign-TableStyleLight9');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:B3');
  assert.deepEqual(await inFile(), { A1: 'कॉलम1', B1: 'कॉलम2', A2: 1, B2: 2, A3: 3, B3: 4, A4: 5, B4: 6 });
});

test('the person says whether the first row has the names', async () => {
  await write({ A1: '1\t2\n3\t4' });
  await use('asTable', 'tableHasHead', 'tableDesign-TableStyleDark3');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:B2');
  assert.deepEqual(await inFile(), { A1: '1', B1: '2', A2: 3, B2: 4 });
});

test('formulas in the row of names become text only if the person agrees', async () => {
  await write({ A1: '=2+3\tदाम\nचाय\t10' });
  await use('asTable');
  if (!await isOn('tableHasHead')) await use('tableHasHead');
  await use('tableDesign-TableStyleMedium2');
  assert.match(await dialog().innerText(), /फ़ॉर्मूल/);
  await button('रहने दें').tap();
  assert.equal(await tables(), 0);
  assert.equal((await inFile()).A1, '=2+3');
});

test('there is no table within a table', async () => {
  await table();
  await openMenu('home');
  assert.ok(await isOff('asTable'));
  await inMenu('asTable').tap({ force: true });
  await message('पहले से टेबल');
});

// ---- the menu "table" ----

test('a table gets another design and another name', async () => {
  await table();
  assert.equal(await shows('tableDesign'), 'मध्यम 2');
  await pick('tableDesign', 'tableDesign-TableStyleDark1');
  await back();
  assert.equal(await shows('tableDesign'), 'गहरा 1');
  await enter('tableName', 'खर्च');
  await fillIn({ D1: '=SUM(खर्च[दाम])' });
  assert.match(await saved(), /<v>115<\/v>/);
  await choose('B2');
  await openMenu('table');
  const part = await tablePart();
  assert.equal(attribute(part, 'table', 'displayName'), 'खर्च');
  assert.equal(attribute(part, 'tableStyleInfo', 'name'), 'TableStyleDark1');
  await pick('tableDesign', 'tableDesign-none');
  assert.doesNotMatch(await tablePart(), /<tableStyleInfo[^>]* name="[^"]/);
});

test('a name that Excel would not take is refused with a reason', async () => {
  await table();
  await enter('tableName', 'दो शब्द');
  await message('नाम में');
  assert.match(await shows('tableName'), /^Table\d+$/);
  await enter('tableName', 'A1');
  await message('नाम में');
  await enter('tableName', 'ा1');
  await message('नाम में');
  assert.match(attribute(await tablePart(), 'table', 'displayName'), /^Table\d+$/);
});

test('the row of names, stripes, first and last column, and the buttons for filters', async () => {
  await table();
  assert.deepEqual([await isOn('tableHead'), await isOn('tableTotal'), await isOn('lookRows'), await isOn('lookColumns')], [true, false, true, false]);
  await use('lookRows', 'lookColumns', 'lookFirst', 'lookLast', 'tableFilter');
  const part = await tablePart(), info = (name) => attribute(part, 'tableStyleInfo', name);
  assert.deepEqual([info('showRowStripes'), info('showColumnStripes'), info('showFirstColumn'), info('showLastColumn')], ['0', '1', '1', '1']);
  assert.ok(!await isOn('tableFilter'));
  assert.deepEqual([...part.matchAll(/showButton="(\d)"/g)].map(([, shown]) => shown), ['0', '0']);
  await use('tableHead');
  assert.equal(attribute(await tablePart(), 'table', 'headerRowCount'), '0');
});

test('a row with totals, and what it counts', async () => {
  await table();
  await use('tableTotal');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:B5');
  assert.equal(attribute(await tablePart(), 'table', 'totalsRowCount'), '1');
  const { A5, B5 } = await inFile();
  assert.equal(A5, 'कुल');
  assert.match(String(B5), /SUBTOTAL\((109|103),/);
  await choose('B3');
  await openMenu('table');
  await pick('tableCounts', 'tableCounts-average');
  assert.match(String((await inFile()).B5), /SUBTOTAL\(101,/);
  assert.match(await tablePart(), /totalsRowFunction="average"/);
  assert.equal(await shows('tableCounts'), 'औसत');
  await pick('tableCounts', 'tableCounts-none');
  assert.equal((await inFile()).B5, undefined);
  await use('tableTotal');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:B4');
});

test('rows and columns of a table come and go, and cells beside it stay where they are', async () => {
  await table({ ...LIST, D3: 'पास' });
  await choose('A3');
  await openMenu('table');
  await use('rowAbove');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:B5');
  assert.deepEqual([(await inFile()).A4, (await inFile()).D3], ['दूध', 'पास']);
  await use('columnLeft');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:C5');
  assert.deepEqual([(await inFile()).A1, (await inFile()).B1], ['कॉलम1', 'नाम']);
  await undo();
  assert.deepEqual([(await inFile()).A1, attribute(await tablePart(), 'table', 'ref')], ['नाम', 'A1:B5']);
  await choose('A3');
  await openMenu('table');
  await use('columnLeft');
  await use('deleteColumn', 'deleteRow');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:B4');
  await choose('A4');
  await openMenu('table');
  await use('rowBelow');
  assert.equal(await chosen(), 'A5');
  await choose('B4');
  await openMenu('table');
  await use('columnRight');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:C5');
});

test('a row and a column in the middle of a table', async () => {
  await table();
  await choose('A2');
  await openMenu('table');
  await use('rowBelow');
  assert.equal(await chosen(), 'A3');
  assert.deepEqual([(await inFile()).A2, (await inFile()).A3, (await inFile()).A4], ['चाय', undefined, 'दूध']);
  await use('columnRight');
  assert.equal(await chosen(), 'B3');
  const part = await tablePart();
  assert.equal(attribute(part, 'table', 'ref'), 'A1:C5');
  assert.deepEqual([(await inFile()).A1, (await inFile()).C1], ['नाम', 'दाम']);
  await choose('A1');
  await openMenu('table');
  assert.ok(await isOff('rowAbove') && await isOff('deleteRow') && !await isOff('rowBelow'));
});

test('one tap chooses a row, a column with or without its name, or the whole table', async () => {
  await table();
  await choose('B3');
  await openMenu('table');
  await use('chooseColumn');
  assert.equal(await chosen(), 'B1:B4');
  await use('chooseData');
  assert.equal(await chosen(), 'B2:B4');
  await choose('A3');
  await openMenu('table');
  await use('chooseRow');
  assert.equal(await chosen(), 'A3:B3');
  await use('chooseTable');
  assert.equal(await chosen(), 'A1:B4');
});

test('a table grows to the cells that the person names', async () => {
  await write({ ...LIST, A5: 'नमक\t20' });
  await choose('A1:B4');
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await use('tableRange');
  assert.equal(await shows('tableCells'), 'A1:B4');
  await fill('tableCells', 'a1:b5');
  await use('tableResize');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:B5');
  await use('tableRange');
  await fill('tableCells', 'C1:D5');
  await use('tableResize');
  await message('पहली पंक्ति');
  assert.equal(await shows('tableCells'), 'C1:D5');
  assert.equal(attribute(await tablePart(), 'table', 'ref'), 'A1:B5');
});

test('back to plain cells, which keep their looks', async () => {
  await table();
  await use('tableToCells');
  assert.equal(await tables(), 0);
  assert.ok(!(await tabs()).includes('table'));
  const done = await file();
  assert.match(cellLook(done, 'A1').fill, /patternType="solid"/);
  assert.deepEqual((await inFile()).B3, 60);
});

test('a table is taken away with what is in it', async () => {
  await table({ ...LIST, D1: 'पास' });
  await use('deleteTable');
  assert.deepEqual(await inFile(), { D1: 'पास' });
  await undo();
  assert.equal(await tables(), 1);
});

test('words for people who cannot see the table', async () => {
  await table();
  await use('tableWords');
  await fill('wordsTitle', 'खर्च');
  await fill('wordsText', 'महीने का खर्च');
  await use('wordsMake');
  assert.equal(await shows('tableWords'), 'खर्च');
  const done = unzip(await file()), all = done.names.filter((name) => name.startsWith('xl/')).map((name) => (name.endsWith('.xml') ? done.xml(name) : '')).join('');
  assert.match(all, /altText="खर्च" altTextSummary="महीने का खर्च"/);
});

test('every part of the menu "table" has a test', async () => {
  await table();
  assert.deepEqual((await untested('#menu .parts')).filter((id) => id !== 'newSlicer'), []); // that one is in sheet-slicer
  await phone.wait(100);
});
