// The menu "data" of a sheet: rows in order, filters, doubles, a column that becomes several, lists from other files. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { sheetOf } from '../../web/js/converter/table.js';
import { back, button, dialog, enter, fill, inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { choose, chosen, fillIn, inFile, isOff, isOn, look, pick, saved, undo, write } from '../support/menu-cell.mjs';

oneEditor('cell');

const FRUIT = { A1: 'फल\tदाम\tकितने\nसेब\t120\t2\nआम\t60\t5\nकेला\t40\t12\nआम\t70\t3' };
/** The rows of the first sheet, each as one text. */
async function rows(sheet) {
  const found = [];
  for (const [cell, value] of Object.entries(await inFile(sheet))) {
    if (value === undefined) continue;
    const [, column, row] = cell.match(/^([A-Z]+)(\d+)$/);
    (found[row - 1] ??= {})[column] = value;
  }
  return Array.from(found, (row) => (row ? Object.values(row).join(' ') : ''));
}
const notes = () => page.locator('#menu .note').allInnerTexts();
const colour = (cell, hex) => page.evaluate(([cell, hex]) => {
  const { editor: api } = window.Asc;
  api.asc_findCell(cell);
  api.asc_setCellBackgroundColor(new window.Asc.asc_CColor(...hex.match(/../g).map((part) => parseInt(part, 16))));
}, [cell, hex]);
const letters = (cell, hex) => page.evaluate(([cell, hex]) => {
  const { editor: api } = window.Asc;
  api.asc_findCell(cell);
  api.asc_setCellTextColor(new window.Asc.asc_CColor(...hex.match(/../g).map((part) => parseInt(part, 16))));
}, [cell, hex]);
const answer = (name) => dialog().getByRole('button', { name, exact: true }).tap();

// ---- in order ----

test('up and down by the column of the chosen cell, and the whole row goes along', async () => {
  await write('data', FRUIT);
  await choose('B3');
  await use('quickUp');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'केला 40 12', 'आम 60 5', 'आम 70 3', 'सेब 120 2']);
  await openMenu('data');
  await use('quickDown');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'सेब 120 2', 'आम 70 3', 'आम 60 5', 'केला 40 12']);
  assert.equal(await chosen(), 'B3', 'the same cell is chosen as before');
  await undo();
  await undo();
  assert.deepEqual(await rows(), ['फल दाम कितने', 'सेब 120 2', 'आम 60 5', 'केला 40 12', 'आम 70 3']);
});

test('one chosen column with others beside it: the person says whether they go along', async () => {
  await write('data', FRUIT);
  await choose('B2:B5');
  await use('quickUp');
  assert.match(await dialog().innerText(), /साथ/);
  await answer('साथ में बदलें');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'केला 40 12', 'आम 60 5', 'आम 70 3', 'सेब 120 2']);
  await undo();
  await choose('B2:B5');
  await openMenu('data');
  await use('quickUp');
  await answer('सिर्फ़ चुनी हुई सेलें');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'सेब 40 2', 'आम 60 5', 'केला 70 12', 'आम 120 3']);
  await undo();
  await choose('B2:B5');
  await openMenu('data');
  await use('quickUp');
  await answer('अभी नहीं');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'सेब 120 2', 'आम 60 5', 'केला 40 12', 'आम 70 3']);
});

test('by several columns', async () => {
  await write('data', FRUIT);
  await use('sortCells');
  assert.equal(await isOn('sortHeader'), true);
  assert.equal(await valueOf('sortLevel-0'), 'छोटे से बड़ा');
  assert.match(await inMenu('sortLevel-0').innerText(), /फल/);
  await use('sortAdd');
  await pick('levelColumn', 'levelColumn-1');
  await pick('levelWay', 'levelWay-down');
  await back();
  assert.match(await inMenu('sortLevel-1').innerText(), /दाम/);
  await use('sortMake');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'आम 70 3', 'आम 60 5', 'केला 40 12', 'सेब 120 2']);
  assert.equal(await chosen(), 'A1');
  await openMenu('data');
  await use('sortCells');
  assert.match(await inMenu('sortLevel-1').innerText(), /दाम[^]*बड़े से छोटा/, 'the order stays with the sheet');
  await use('sortLevel-1', 'levelUp');
  await back();
  assert.match(await inMenu('sortLevel-0').innerText(), /दाम/);
  await use('sortLevel-0', 'levelDown');
  await back();
  await use('sortLevel-1', 'levelRemove');
  await use('sortMake');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'आम 70 3', 'आम 60 5', 'केला 40 12', 'सेब 120 2']);
});

test('the first row is a heading, or it is not', async () => {
  await write('data', { A1: '3\tc\n1\ta\n2\tb' });
  await use('sortCells');
  assert.equal(await isOn('sortHeader'), false);
  assert.match(await inMenu('sortLevel-0').innerText(), /कॉलम A/);
  await use('sortHeader');
  assert.match(await inMenu('sortLevel-0').innerText(), /3/);
  await use('sortMake');
  assert.deepEqual(await rows(), ['3 c', '1 a', '2 b']);
  await openMenu('data');
  await use('sortCells', 'sortHeader', 'sortMake');
  assert.deepEqual(await rows(), ['1 a', '2 b', '3 c']);
});

test('by the colour of cells and of letters', async () => {
  await write(null, FRUIT);
  await colour('A4', 'FFFF00');
  await letters('B5', 'C00000');
  await choose('A2');
  await openMenu('data');
  await use('sortCells', 'sortLevel-0');
  await pick('levelBy', 'levelBy-fill');
  await use('levelColour-FFFF00');
  await back();
  assert.match(await inMenu('sortLevel-0').innerText(), /ऊपर/);
  await use('sortMake');
  assert.deepEqual((await rows()).slice(0, 2), ['फल दाम कितने', 'केला 40 12']);
  await openMenu('data');
  await use('sortCells', 'sortLevel-0');
  await pick('levelColumn', 'levelColumn-1');
  await pick('levelBy', 'levelBy-letters');
  await use('levelColour-C00000');
  await pick('levelWay', 'levelWay-down');
  await back();
  await use('sortMake');
  assert.equal((await rows()).at(-1), 'आम 70 3');
});

test('the columns in order instead of the rows', async () => {
  await write('data', { B1: 'ग\tक\tख\n3\t1\t2' });
  await choose('B1:D2');
  await use('sortCells', 'sortAcross');
  assert.equal(await isOff('sortHeader'), true);
  assert.match(await inMenu('sortLevel-0').innerText(), /पंक्ति 1/);
  await use('sortMake');
  assert.deepEqual(await rows(), ['क ख ग', '1 2 3']);
});

test('small and capital letters are the same, unless somebody wants it otherwise', async () => {
  await write('data', { A1: 'b\nB\na\nA\nb' });
  await use('sortCells', 'sortCase', 'sortMake');
  assert.deepEqual(await rows(), ['a', 'A', 'b', 'b', 'B']);
});

test('a chosen column can take the others along', async () => {
  await write('data', FRUIT);
  await choose('B2:B5');
  await use('sortCells');
  assert.equal(await isOn('sortWide'), true);
  await use('sortWide');
  await use('sortMake');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'सेब 40 2', 'आम 60 5', 'केला 70 12', 'आम 120 3']);
});

test('of whole rows and columns only what is written counts, however many cells have a colour', async () => {
  await write('data', { A1: 'शहर\tकितने\tदाम\nपटना\t1\t10\nगया\t2\t20' });
  for (const cells of ['D3:CV3', 'B4:B90']) {
    await choose(cells);
    await page.evaluate(() => window.Asc.editor.asc_setCellBackgroundColor(new window.Asc.asc_CColor(255, 242, 204)));
  }
  const list = (isWide) => page.evaluate((isWide) => window.Daftar.listPlan(window.Asc.editor, isWide).cells, isWide);
  for (const [cells, alone, wide] of [['3:3', 'A3:C3', 'A1:C3'], ['B:B', 'B1:B3', 'A1:C3'], ['A1:XFD1048576', 'A1:C3', 'A1:C3'], ['2:3', 'A2:C3', 'A2:C3']]) {
    await choose(cells);
    assert.deepEqual([await list(false), await list(true)], [alone, wide], cells);
  }
});

test('empty cells have nothing to put in order', async () => {
  await write('data', {});
  await choose('E9');
  await use('sortCells');
  assert.match((await notes()).join(' '), /कुछ नहीं/);
});

// ---- filters ----

test('buttons for a filter come and go', async () => {
  await write('data', FRUIT);
  await choose('B2');
  assert.equal(await isOn('filterButtons'), false);
  assert.equal(await isOff('filterHere'), true);
  await use('filterButtons');
  assert.equal(await isOn('filterButtons'), true);
  assert.match(await saved(), /<autoFilter ref="A1:C5"/);
  await openMenu('data');
  await use('filterButtons');
  assert.doesNotMatch(await saved(), /<autoFilter/);
});

test('the filter of the chosen column, how many rows are left, and all again', async () => {
  await write('data', FRUIT);
  await choose('A3');
  await use('filterButtons');
  assert.equal(await isOff('filterAway'), true);
  await use('filterHere');
  assert.equal(await page.locator('#menu h2').innerText(), 'फल');
  await use('filterAll', 'filterValue-0');
  await back();
  assert.equal(await valueOf('filterAway'), '4 में से 2');
  await fillIn({ A2: 'आम' });
  assert.equal(await valueOf('filterAway'), '4 में से 2');
  await use('filterAgain');
  assert.equal(await valueOf('filterAway'), '4 में से 3');
  await use('filterAway');
  assert.equal(await isOff('filterAway'), true);
  assert.equal(await isOn('filterButtons'), true);
});

test('the number of rows that are left is that of now, and not of a step that is taken back', async () => {
  await write('data', FRUIT);
  await use('filterButtons', 'filterHere', 'filterAll', 'filterValue-0');
  await back();
  assert.equal(await valueOf('filterAway'), '4 में से 2');
  await button('मेनू बंद करें').tap();
  await undo();
  await page.evaluate(() => {
    const { Asc: { editor }, Daftar } = window;
    Daftar.takeFilterHere(editor);
    Daftar.filter(editor);
    Daftar.setFilter(editor, { shown: [1] });
  });
  await openMenu('data');
  assert.equal(await valueOf('filterAway'), '4 में से 1');
});

test('a table has the buttons, too', async () => {
  await write(null, FRUIT);
  await choose('A1');
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_addAutoFilter('TableStyleMedium2', api.asc_getAddFormatTableOptions()); });
  await choose('B2');
  await openMenu('data');
  assert.equal(await isOn('filterButtons'), true);
  await use('filterButtons');
  assert.equal(await isOn('filterButtons'), false);
  await use('filterButtons');
  await use('quickDown');
  assert.deepEqual((await rows()).slice(1, 3), ['सेब 120 2', 'आम 70 3']);
});

test('a filter that is applied again keeps the order by several columns', async () => {
  await write('data', FRUIT);
  await use('filterButtons', 'sortCells', 'sortAdd');
  await pick('levelWay', 'levelWay-down');
  await back();
  await use('sortMake', 'filterHere', 'filterAll', 'filterValue-0');
  await back();
  await fillIn({ B2: '50' });
  await use('filterAgain', 'filterAway');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'आम 60 5', 'आम 50 3', 'केला 40 12', 'सेब 120 2']);
});

// ---- doubles ----

const DOUBLES = { A1: 'नाम\tशहर\nराम\tपटना\nगीता\tगया\nराम\tपटना\nराम\tगया' };

test('rows that are there twice go', async () => {
  await write('data', DOUBLES);
  await choose('B3');
  await use('duplicates');
  assert.equal(await isOn('sortHeader'), true);
  await use('duplicatesMake');
  await message('1 दोहराई हुई पंक्ति हटी, 3 बचीं');
  assert.deepEqual(await rows(), ['नाम शहर', 'राम पटना', 'गीता गया', 'राम गया']);
  assert.equal(await chosen(), 'B3');
  await undo();
  assert.equal((await rows()).length, 5);
});

test('a table becomes shorter without them', async () => {
  await write(null, DOUBLES);
  await choose('A1');
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_addAutoFilter('TableStyleMedium2', api.asc_getAddFormatTableOptions()); });
  await openMenu('data');
  await use('duplicates');
  assert.equal(await isOff('sortHeader'), true);
  await use('duplicatesMake');
  await message('1 दोहराई हुई पंक्ति हटी, 3 बचीं');
  assert.deepEqual(await rows(), ['नाम शहर', 'राम पटना', 'गीता गया', 'राम गया']);
  assert.match(await saved('tables/table1'), /ref="A1:B4"/);
});

test('small and capital letters are the same there, and words that the browser knows are only words', async () => {
  await write('data', { A1: 'length\nLength\nlength\nconstructor\nconstructor' });
  await use('duplicates');
  if (await isOn('sortHeader')) await use('sortHeader');
  await use('duplicatesMake');
  await message('3 दोहराई हुई पंक्तियाँ हटीं, 2 बचीं');
  assert.deepEqual(await rows(), ['length', 'constructor']);
});

test('only some columns count for that', async () => {
  await write('data', DOUBLES);
  await use('duplicates', 'column-1');
  await use('duplicatesMake');
  await message('2 दोहराई हुई पंक्तियाँ हटीं, 2 बचीं');
  assert.deepEqual(await rows(), ['नाम शहर', 'राम पटना', 'गीता गया']);
  await openMenu('data');
  await use('duplicates', 'columnsAll');
  assert.equal(await isOff('duplicatesMake'), true);
  await use('columnsAll');
  await use('duplicatesMake');
  await message('कोई पंक्ति दोहराई हुई नहीं है');
});

test('each column can count or not', async () => {
  await write('data', { A1: 'नाम\tशहर\tउम्र\nराम\tपटना\t20\nराम\tगया\t20\nराम\tपटना\t30\nगीता\tपटना\t20' });
  await use('duplicates', 'column-0', 'column-2');
  assert.deepEqual([await isOn('column-0'), await isOn('column-1'), await isOn('column-2'), await isOn('columnsAll')], [false, true, false, false]);
  await use('duplicatesMake');
  await message('2 दोहराई हुई पंक्तियाँ हटीं, 2 बचीं');
  assert.deepEqual(await rows(), ['नाम शहर उम्र', 'राम पटना 20', 'राम गया 20']);
});

test('without a heading, and only the chosen cells', async () => {
  await write('data', { A1: 'क\t1\nक\t2\nख\t3' });
  await choose('A1:A3');
  await use('duplicates');
  assert.equal(await isOn('sortWide'), true);
  await use('sortWide');
  if (await isOn('sortHeader')) await use('sortHeader');
  await use('duplicatesMake');
  await message('1 दोहराई हुई पंक्ति हटी, 2 बचीं');
  assert.deepEqual(await rows(), ['क 1', 'ख 2', '3']);
});

// ---- one column becomes several ----

test('a column is divided at commas', async () => {
  await write('data', { A1: 'राम,पटना,800001\nगीता,"गया, बिहार",5/1/2026' });
  await choose('A1:A2');
  await use('splitText');
  assert.equal(await isOn('splitAt-comma'), true, 'the app sees what divides them');
  assert.deepEqual(await page.locator('#menu .facts tr').allInnerTexts(), ['राम\tपटना\t800001', 'गीता\tगया, बिहार\t5/1/2026']);
  await use('splitMake');
  const found = await inFile();
  assert.deepEqual([found.A1, found.B1, found.C1, found.A2, found.B2], ['राम', 'पटना', 800001, 'गीता', 'गया, बिहार']);
  assert.equal(found.C2, 46027, 'a date as it is written in India');
  await undo();
  assert.equal((await inFile()).A1, 'राम,पटना,800001');
});

test('several signs, one of one\'s own, and many beside each other count as one', async () => {
  await write('data', { A1: 'क  ख|ग\nघ ङ|च' });
  await choose('A1:A2');
  await use('splitText');
  if (!await isOn('splitAt-space')) await use('splitAt-space');
  await fill('splitOwn', '|');
  assert.deepEqual(await page.locator('#menu .facts tr').allInnerTexts(), ['क\tख\tग', 'घ\tङ\tच']);
  await use('splitJoined');
  assert.deepEqual((await page.locator('#menu .facts tr').allInnerTexts())[0], 'क\t\tख\tग');
  await use('splitJoined', 'splitMake');
  assert.deepEqual(await rows(), ['क ख ग', 'घ ङ च']);
});

test('at the same place in each line', async () => {
  await write('data', { A1: 'AB1234\nCD5678' });
  await choose('A1:A2');
  await use('splitText');
  await pick('splitHow', 'splitHow-width');
  await fill('splitWidths', '2, 4');
  assert.deepEqual(await page.locator('#menu .facts tr').allInnerTexts(), ['AB\t12\t34', 'CD\t56\t78']);
  await use('splitMake');
  assert.deepEqual(await rows(), ['AB 12 34', 'CD 56 78']);
});

test('a new column can stay a text, or be left out, and all can go elsewhere', async () => {
  await write('data', { A1: '007,x,5\n008,y,6' });
  await choose('A1:A2');
  await use('splitText');
  await pick('splitKind-0', 'splitKind-0-text');
  await pick('splitKind-1', 'splitKind-1-out');
  await enter('splitTo', 'C4');
  await use('splitMake');
  const found = await inFile();
  assert.deepEqual([found.A1, found.C4, found.D4, found.C5, found.D5], ['007,x,5', '007', 5, '008', 6]);
  assert.equal((await look('C4')).format, 49, 'the format "text"');
});

test('what stands beside is not covered without a question', async () => {
  await write('data', { A1: 'a,b\tmine' });
  await use('splitText', 'splitMake');
  assert.match(await dialog().innerText(), /पहले से कुछ लिखा है/);
  await answer('रहने दें');
  assert.deepEqual(await rows(), ['a,b mine']);
  await use('splitMake');
  await answer('ठीक है');
  assert.deepEqual(await rows(), ['a b']);
});

test('only one column at once', async () => {
  await write('data', { A1: 'a,b\tc,d' });
  await choose('A1:B1');
  assert.equal(await isOff('splitText'), true);
});

// ---- a list from another file ----

async function takeFile(name, bytes) {
  const chooser = page.waitForEvent('filechooser');
  await use('fileIn');
  await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer: Buffer.from(bytes) });
  await inMenu('fileInMake').waitFor();
}

test('the rows of a csv file come to the chosen cell', async () => {
  await write('data', { A1: 'x' });
  await choose('B2');
  await takeFile('लोग.csv', new TextEncoder().encode('नाम;रकम\nराम;1200\nगीता;=1+1\n'));
  assert.equal(await valueOf('fileInTo'), 'B2');
  assert.deepEqual((await page.locator('#menu .facts tr').allInnerTexts())[1], 'राम\t1200');
  await use('fileInMake');
  const found = await inFile();
  assert.deepEqual([found.A1, found.B2, found.B3, found.C3, found.C4], ['x', 'नाम', 'राम', 1200, '=1+1']);
  assert.doesNotMatch(await saved(), /<f[ >]/, 'nothing in another file becomes a formula');
  await undo();
  assert.deepEqual(await rows(), ['x']);
});

test('of a workbook one sheet, and dates stay dates', async () => {
  await write('data', {});
  await takeFile('दाम.xlsx', sheetOf([['दिन', 'दाम'], ['सोमवार', '12']]));
  await enter('fileInTo', 'C3');
  await use('fileInMake');
  assert.deepEqual((await rows()).slice(2), ['दिन दाम', 'सोमवार 12']);
});

test('each sign divides, also several together', async () => {
  await write('data', { A1: '"a;b,c"' });
  await page.evaluate(() => inside.Asc.editor.wbModel.getActiveWs().getCell3(0, 0).setValue('a;b,c\td e'));
  await use('splitText');
  const seen = async () => (await page.locator('#menu .facts tr').allInnerTexts())[0].split('\t').length;
  for (const id of ['tab', 'semicolon', 'comma', 'space']) if (await isOn(`splitAt-${id}`)) await use(`splitAt-${id}`);
  const found = [await seen()];
  for (const id of ['tab', 'semicolon', 'comma', 'space']) {
    await use(`splitAt-${id}`);
    found.push(await seen());
  }
  assert.deepEqual(found, [1, 2, 3, 4, 5]);
  await use('splitMake');
  assert.deepEqual(await rows(), ['a b c d e']);
});

test('merged cells of several sizes cannot change their places, and the app says so', async () => {
  await write(null, FRUIT);
  await choose('A3:B3');
  await page.evaluate(() => window.Asc.editor.asc_mergeCells(window.Asc.c_oAscMergeOptions.Merge));
  await choose('C2');
  await openMenu('data');
  await use('quickUp');
  await message('मिली हुई सेलें');
  await use('duplicates', 'duplicatesMake');
  await message('मिली हुई सेलें');
  assert.deepEqual(await rows(), ['फल दाम कितने', 'सेब 120 2', 'आम 5', 'केला 40 12', 'आम 70 3']);
});

// ---- all of it ----

test('every part of the menu has a test', async () => {
  const elsewhere = ['check', 'pickValue', 'wrongCells', 'groups', 'subtotals', 'goalSeek', 'solver']; // they have tests of their own
  await write('data', FRUIT);
  assert.deepEqual((await untested('#menu')).filter((id) => !elsewhere.includes(id)), []);
  for (const id of ['sortCells', 'duplicates', 'splitText']) {
    await use(id);
    assert.deepEqual(await untested('#menu'), [], id);
    await back();
  }
});
