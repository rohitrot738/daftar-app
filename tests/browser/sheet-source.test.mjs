// The numbers of a chart on a sheet are in cells: which ones is told by typing, or by the finger on the sheet. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { boxOf, choose, chosen, file, isOff, isOn, pick, pull, undo, write } from '../support/menu-cell.mjs';
import { attribute, number } from '../support/menu-word.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('cell');

const COSTS = { A1: 'माह\tख़र्च\tबचत\nजन\t5\t9\nफ़र\t7\t4\nमार्च\t6\t8', E1: 'किराया\n3\n2\n1' };
/** A sheet with a chart of A1:C4, and the page about its numbers. */
async function source(type = 0, before = () => {}) {
  await write('insert', COSTS);
  await before();
  await choose('A1:C4');
  await use('chart', `chart-${type}`);
  await phone.wait(200);
  await openMenu('chart');
  await use('chartSource');
}
const xml = async () => { const { names, xml } = unzip(await file()); return xml(names.find((name) => /^xl\/charts\/chart\d+\.xml$/.test(name))); };
const all = (xml, tag) => xml.match(new RegExp(`<${tag}[ >].*?</${tag}>`, 'gs')) ?? [];
const cellsOf = (part) => part?.match(/<c:f>([^<]*)<\/c:f>/)?.[1].replace(/^Sheet1!/, '').replaceAll('$', '');
/** Its series as they are in the file: [name, names of the rows, numbers], as cells. */
const series = async () => all(await xml(), 'c:ser').map((one) => [
  cellsOf(all(one, 'c:tx')[0]) ?? all(one, 'c:tx')[0]?.match(/<c:v>([^<]*)</)?.[1], cellsOf(all(one, 'c:cat')[0] ?? all(one, 'c:xVal')[0]), cellsOf(all(one, 'c:val')[0] ?? all(one, 'c:yVal')[0]),
]);
const picks = (id) => inMenu(id).getByRole('button', { name: 'शीट पर चुनें' });
const field = (id) => inMenu(id).locator('input');

const FIRST = ['B1', 'A2:A4', 'B2:B4'], SECOND = ['C1', 'A2:A4', 'C2:C4'];

test('other cells are typed, and it is one step to undo', async () => {
  await source();
  assert.equal(await valueOf('sourceCells'), 'Sheet1!A1:C4');
  assert.deepEqual(await series(), [FIRST, SECOND]);
  await enter('sourceCells', 'a1:b4');
  assert.deepEqual(await series(), [FIRST]);
  assert.equal(await valueOf('sourceCells'), 'Sheet1!A1:B4');
  await undo();
  assert.deepEqual(await series(), [FIRST, SECOND]);
  assert.equal(await valueOf('sourceCells'), 'Sheet1!A1:C4');
  await enter('sourceCells', 'कुछ भी');
  await message('सेलें');
  assert.deepEqual(await series(), [FIRST, SECOND]);
});

test('other cells are chosen with the finger', async () => {
  await source();
  await picks('sourceCells').tap();
  await message('उँगली');
  assert.equal(await picks('sourceCells').getAttribute('aria-pressed'), 'true');
  const [left, top, right, bottom] = await boxOf(4, 0);
  await page.touchscreen.tap((left + right) / 2, (top + bottom) / 2);
  await phone.wait(200);
  assert.equal(await field('sourceCells').inputValue(), 'Sheet1!E1');
  await pull([4, 0], [4, 3]);
  assert.equal(await field('sourceCells').inputValue(), 'Sheet1!E1:E4');
  assert.equal(await page.locator('.popup').isVisible(), false, 'nothing can be cut or deleted now');
  await phone.doubleTap((left + right) / 2, (top + bottom) / 2);
  await phone.wait(300);
  assert.equal(await page.evaluate(() => inside.Asc.editor.wb.getCellEditMode()), false);
  await pull([4, 0], [4, 3]);
  await picks('sourceCells').tap();
  assert.equal(await picks('sourceCells').getAttribute('aria-pressed'), 'false');
  assert.deepEqual((await series()).map(([name, , values]) => [name, values]), [['E1', 'E2:E4']]);
  assert.equal(await valueOf('sourceCells'), 'Sheet1!E1:E4');
  await undo();
  assert.deepEqual(await series(), [FIRST, SECOND]);
});

test('they may be on another sheet, and the chart stays on its own', async () => {
  await source(0, () => page.evaluate(() => { const { editor: api } = window.Asc; api.asc_addWorksheet('और ख़र्च'); api.asc_showWorksheet(0); }));
  await picks('sourceCells').tap();
  await page.getByRole('tab', { name: 'और ख़र्च' }).tap();
  await phone.wait(300);
  await pull([0, 0], [1, 4]);
  assert.equal(await field('sourceCells').inputValue(), "'और ख़र्च'!A1:B5");
  await picks('sourceCells').tap();
  assert.equal(await page.evaluate(() => window.Asc.editor.asc_getActiveWorksheetIndex()), 0);
  assert.match(await xml(), /&apos;और ख़र्च&apos;!\$B\$2|'और ख़र्च'!\$B\$2/);
});

test('whatever is touched next, the chosen cells count, and the sheet is as it was', async () => {
  const end = { back, 'another part': () => use('dataSwap'), undo: () => button('पहले जैसा करें').tap(), close: () => button('मेनू बंद करें').tap() };
  for (const [what, act] of Object.entries(end)) {
    await source();
    await picks('sourceCells').tap();
    await pull([4, 0], [4, 3]);
    await act();
    await phone.wait(200);
    assert.equal(await page.evaluate(() => inside.Asc.editor.wb.selectionDialogMode), false, what);
    assert.equal(await page.evaluate(() => window.Daftar.drawings(window.Asc.editor)[0].isChosen), true, what);
    if (what === 'undo') assert.deepEqual(await series(), [FIRST, SECOND]);
    else assert.match(await xml(), /\$E\$2/, what);
    await page.evaluate(() => window.Daftar.chooseDrawings(window.Asc.editor, []));
    assert.equal(await chosen(), 'A1:C4', what);
  }
});

test('the rows become the series', async () => {
  await source();
  await use('dataSwap');
  assert.deepEqual(await series(), [['A2', 'B1:C1', 'B2:C2'], ['A3', 'B1:C1', 'B3:C3'], ['A4', 'B1:C1', 'B4:C4']]);
  await use('dataSwap');
  assert.deepEqual(await series(), [FIRST, SECOND]);
});

test('the names of the rows are other cells', async () => {
  await source();
  assert.equal(await valueOf('sourceNames'), 'Sheet1!A2:A4');
  await enter('sourceNames', 'E2:E4');
  assert.deepEqual((await series()).map(([, names]) => names), ['E2:E4', 'E2:E4']);
  await undo();
  assert.deepEqual(await series(), [FIRST, SECOND]);
});

test('a series gets a name, and other numbers', async () => {
  await source();
  await use('source-1');
  assert.deepEqual([await page.locator('#menu h2').innerText(), await valueOf('sourceName'), await valueOf('sourceValues')], ['बचत', '=Sheet1!C1', 'Sheet1!C2:C4']);
  await enter('sourceName', 'जो बचा');
  assert.deepEqual((await series()).map(([name]) => name), ['B1', 'जो बचा']);
  assert.deepEqual([await page.locator('#menu h2').innerText(), await valueOf('sourceName')], ['जो बचा', 'जो बचा']);
  await enter('sourceName', '=E1');
  await enter('sourceValues', 'E2:E4');
  assert.deepEqual((await series())[1], ['E1', 'A2:A4', 'E2:E4']);
  assert.equal(await page.locator('#menu h2').innerText(), 'किराया');
  await enter('sourceValues', '');
  await message('सेलें');
  assert.deepEqual((await series())[1], ['E1', 'A2:A4', 'E2:E4']);
});

test('series come, go, and change places', async () => {
  await source();
  await use('source-0');
  assert.equal(await isOff('sourceUp'), true);
  await use('sourceDown');
  assert.deepEqual(await series(), [SECOND, FIRST]);
  assert.equal(await page.locator('#menu h2').innerText(), 'ख़र्च');
  assert.equal(await isOff('sourceDown'), true);
  await use('sourceUp');
  assert.deepEqual(await series(), [FIRST, SECOND]);
  await back();
  await use('sourceAdd');
  await enter('sourceName', '=E1');
  await enter('sourceValues', 'E2:E4');
  assert.deepEqual((await series()).map(([name, , values]) => [name, values]), [['B1', 'B2:B4'], ['C1', 'C2:C4'], ['E1', 'E2:E4']]);
  await use('sourceRemove');
  assert.equal(await inMenu('sourceAdd').isVisible(), true);
  assert.deepEqual(await series(), [FIRST, SECOND]);
  await use('source-0', 'sourceRemove');
  assert.deepEqual(await series(), [SECOND]);
  await use('source-0');
  assert.equal(await isOff('sourceRemove'), true);
});

test('the points of a scatter chart have places of their own', async () => {
  await source(33);
  assert.equal(await inMenu('sourceNames').count(), 0);
  await use('source-0');
  assert.equal(await valueOf('sourcePlaces'), 'Sheet1!A2:A4');
  await enter('sourcePlaces', 'E2:E4');
  assert.deepEqual((await series())[0], ['B1', 'E2:E4', 'B2:B4']);
});

test('empty and hidden cells are shown as the file says', async () => {
  await source(10);
  await pick('sourceGaps', 'gaps-zero');
  assert.equal(attribute(await xml(), 'c:dispBlanksAs', 'val'), 'zero');
  await pick('sourceGaps', 'gaps-line');
  assert.equal(attribute(await xml(), 'c:dispBlanksAs', 'val'), 'span');
  await pick('sourceGaps', 'gaps-gap');
  assert.equal(attribute(await xml(), 'c:dispBlanksAs', 'val') ?? 'gap', 'gap');
  assert.equal(await isOn('sourceHidden'), false);
  await use('sourceHidden');
  assert.equal(number(await xml(), 'c:plotVisOnly', 'val'), 0);
  assert.equal(await isOn('sourceHidden'), true);
});

test('the names of the rows are there when a point gets a look of its own', async () => {
  await source();
  await back();
  await use('chartSeries', 'series-0', 'seriesPoints');
  assert.match(await inMenu('point-0').innerText(), /जन/);
});

test('every part of these pages is tested here', async () => {
  await source();
  assert.deepEqual(await untested('#menu .parts'), []);
  await use('source-0');
  assert.deepEqual(await untested('#menu .parts'), []);
});
