// The menu "home" of a sheet: cells, rows and columns come in, go, get larger or smaller, and are hidden.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { enter, inMenu, message, oneEditor, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { choose, chosen, file, fillIn, inFile, isOff, saved, undo, write } from '../support/menu-cell.mjs';
import { attribute, near } from '../support/menu-word.mjs';

oneEditor('cell');

const goBack = () => page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
const LIST = { A1: '1\t10\t=A1+B1\n2\t20\t=A2+B2\n3\t30\t=A3+B3', A5: '=SUM(A1:A3)' };
/** The tag of a row in the saved sheet. */
const rowOf = async (number) => (await saved()).match(new RegExp(`<row r="${number}"[^>]*>`))?.[0] ?? '';
/** How the saved sheet has a column. */
async function columnOf(number) {
  const tags = (await saved()).match(/<col [^>]*>/g) ?? [];
  return tags.find((tag) => Number(attribute(tag, 'col', 'min')) <= number && Number(attribute(tag, 'col', 'max')) >= number) ?? '';
}
const isHidden = (tag) => / hidden="(1|true)"/.test(tag);

test('cells come in, and the others move on to the right or down', async () => {
  await write('home', LIST);
  await choose('A2');
  await use('insertCells', 'cellsRight');
  const right = await inFile();
  assert.deepEqual([right.A2, right.B2, right.C2, right.D2, right.B3], [undefined, 2, 20, '=B2+C2', 30]);
  await undo();
  await choose('A1:B2');
  await use('cellsDown');
  const down = await inFile();
  assert.deepEqual([down.A1, down.B2, down.A3, down.B4, down.A7, down.C1], [undefined, undefined, 1, 20, '=SUM(A3:A5)', '=A3+B3']);
});

test('as many rows and columns come in as are chosen, on the side that is wanted', async () => {
  await write('home', LIST);
  await choose('B2:B3');
  await use('insertCells', 'rowAbove');
  const above = await inFile();
  assert.deepEqual([above.A1, above.A2, above.A3, above.A4, above.A7], [1, undefined, undefined, 2, '=SUM(A1:A5)']);
  await undo();
  await choose('A3');
  await use('rowBelow');
  assert.equal(await chosen(), '4:4');
  const below = await inFile();
  assert.deepEqual([below.A3, below.A4, below.A6], [3, undefined, '=SUM(A1:A3)']);
  await undo();
  await choose('A1:B1');
  await use('columnLeft');
  const left = await inFile();
  assert.deepEqual([left.A1, left.B1, left.C1, left.E1], [undefined, undefined, 1, '=C1+D1']);
  await undo();
  await choose('B2');
  await use('columnRight');
  assert.equal(await chosen(), 'C:C');
  const beside = await inFile();
  assert.deepEqual([beside.B1, beside.C1, beside.D1], [10, undefined, '=A1+B1']);
});

test('new rows below the last chosen one look like it', async () => {
  await write('home', { A1: '1' });
  await use('bold', 'insertCells', 'rowBelow');
  await fillIn({ A2: '2' });
  const xml = await saved();
  assert.equal(xml.match(/<c r="A2"[^>]* s="(\d+)"/)[1], xml.match(/<c r="A1"[^>]* s="(\d+)"/)[1]);
});

test('cells, rows and columns go, and the others close up', async () => {
  await write('home', LIST);
  await choose('A2');
  await use('cutCells', 'cellsLeft');
  const left = await inFile();
  assert.deepEqual([left.A2, left.B2, left.A3], [20, '=#REF!+A2', 3]);
  await undo();
  await use('cellsUp');
  const up = await inFile();
  assert.deepEqual([up.A2, up.A3, up.B2, up.A4], [3, undefined, 20, '=SUM(A1:A2)']);
  await undo();
  await choose('A1:A2');
  await use('deleteRow');
  assert.deepEqual(await inFile(), { A1: 3, B1: 30, C1: '=A1+B1', A3: '=SUM(A1:A1)' });
  await undo();
  await choose('B3');
  await use('deleteColumn');
  assert.deepEqual((await inFile()).B1, '=A1+#REF!');
});

test('the height of rows, by number and to what is in them', async () => {
  await write('home', LIST);
  await choose('A2:A3');
  await use('rowSizes');
  await enter('rowHeight', '30');
  assert.equal(await valueOf('rowHeight'), '30');
  for (const row of [2, 3]) near(Number(attribute(await rowOf(row), 'row', 'ht')), 30, 0.5);
  assert.match(await rowOf(2), /customHeight="(1|true)"/);
  assert.doesNotMatch(await rowOf(1), /customHeight="(1|true)"/);
  await inMenu('rowHeight').getByRole('button', { name: /बढ़ाएँ/ }).tap();
  assert.equal(await valueOf('rowHeight'), '30.75');
  await use('rowFit');
  assert.ok(Number(await valueOf('rowHeight')) < 20, await valueOf('rowHeight'));
  assert.doesNotMatch(await rowOf(2), /customHeight="(1|true)"/);
  await choose('A1');
  await enter('rowHeight', '40');
  await choose('A1:A2');
  assert.equal(await valueOf('rowHeight'), ''); // they differ
});

test('the width of columns, by number and to the longest text', async () => {
  await write('home', { A1: 'एक लंबा नाम जो कॉलम में नहीं आता', B1: 'छोटा' });
  await choose('A1:B1');
  await use('columnSizes');
  await enter('columnWidth', '20');
  for (const column of [1, 2]) near(Number(attribute(await columnOf(column), 'col', 'width')), 20.7, 0.5); // the file counts the edges in
  await use('columnFit');
  const [long, short] = [await columnOf(1), await columnOf(2)].map((tag) => Number(attribute(tag, 'col', 'width')));
  assert.ok(long > 25 && short < 10, `${long} ${short}`);
  await choose('A1');
  assert.ok(Number(await valueOf('columnWidth')) > 24, await valueOf('columnWidth'));
});

test('rows are hidden, and come back when a cell beside them is chosen', async () => {
  await write('home', LIST);
  await choose('A1:A2');
  await use('rowSizes');
  assert.ok(await isOff('rowsShow'));
  await use('rowsHide');
  for (const [row, hidden] of [[1, true], [2, true], [3, false]]) assert.equal(isHidden(await rowOf(row)), hidden, row);
  assert.equal((await inFile()).A5, '=SUM(A1:A3)');
  await choose('A5');
  assert.ok(await isOff('rowsShow'));
  await inMenu('rowsShow').tap({ force: true });
  await message('यहाँ कुछ छिपा नहीं है');
  await choose('A3');
  await use('rowsShow');
  assert.ok(!isHidden(await rowOf(1)) && !isHidden(await rowOf(2)));
  await undo();
  assert.ok(isHidden(await rowOf(1)));
  await page.evaluate(() => window.Asc.editor.asc_findCell('A:XFD'));
  await phone.wait(150);
  await use('rowsShow');
  assert.ok(!isHidden(await rowOf(1)));
});

test('columns are hidden, and come back in the same way', async () => {
  await write('home', LIST);
  await choose('A1:B1');
  await use('columnSizes', 'columnsHide');
  assert.deepEqual([isHidden(await columnOf(1)), isHidden(await columnOf(2)), isHidden(await columnOf(3))], [true, true, false]);
  await choose('C2');
  await use('columnsShow');
  assert.deepEqual([isHidden(await columnOf(1)), isHidden(await columnOf(2))], [false, false]);
  assert.ok(await isOff('columnsShow'));
});

test('rows that a filter hides belong to the filter', async () => {
  await write('home', { A1: 'नाम\nचाय\nदूध' });
  await choose('A1:A3');
  await page.evaluate(() => {
    const { Asc } = inside, api = Asc.editor;
    api.asc_addAutoFilter();
    const options = new Asc.AutoFiltersOptions(), filter = new Asc.AutoFilterObj();
    filter.asc_setType(Asc.c_oAscAutoFilterTypes.CustomFilters);
    const custom = new Asc.CustomFilters(), one = new Asc.CustomFilter();
    one.asc_setOperator(Asc.c_oAscCustomAutoFilter.equals);
    one.asc_setVal('दूध');
    custom.asc_setCustomFilters([one]);
    filter.asc_setFilter(custom);
    options.asc_setCellId('A1');
    options.asc_setFilterObj(filter);
    api.asc_applyAutoFilter(options);
  });
  await phone.wait();
  assert.ok(isHidden(await rowOf(2)));
  await choose('A1');
  await use('rowSizes');
  assert.ok(await isOff('rowsShow'));
});

test('every part of these pages has a test', async () => {
  await write('home');
  for (const id of ['insertCells', 'cutCells', 'rowSizes', 'columnSizes']) {
    await use(id);
    assert.deepEqual(await untested('#menu .parts'), []);
    await goBack();
  }
});
