// The buttons under a sheet, its formula line and its tabs. All tests work in the same new sheet, and
// each begins with empty cells. What a button did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { FILE, at, button, dialog, everyToolHasATest, isOn, middle, oneEditor, page, phone, save, tap, tool } from '../support/app.mjs';
import { pull } from '../support/menu-cell.mjs';
import { cellLook, cells, unzip } from '../support/office.mjs';

oneEditor('cell');

const choose = async (range) => { await page.evaluate((range) => window.Asc.editor.asc_findCell(range), range); await phone.wait(150); };
const formula = () => page.locator('#formula');
const isEditing = () => button('ठीक है').isVisible();
/** Empty cells, then these values, typed one after the other. A1 is chosen after that. */
async function sheet1(values = {}) {
  await page.evaluate(() => {
    const { editor: api, c_oAscCleanOptions: clean, c_oAscMergeOptions: merge } = window.Asc;
    api.asc_closeCellEditor(true);
    api.asc_showWorksheet(0);
    api.asc_findCell('A1:J20');
    api.asc_mergeCells(merge.None);
    api.asc_emptyCells(clean.All);
  });
  for (const [cell, value] of Object.entries(values)) await enter(cell, value);
  await choose('A1');
}
async function enter(cell, value) {
  await edit(cell);
  await phone.type(value);
  await button('ठीक है').tap();
}
/** Opens a cell the way a finger does: two taps on it. */
async function edit(cell) {
  await choose(cell);
  const [column, row] = [cell.charCodeAt(0) - 65, Number(cell.slice(1)) - 1];
  await phone.doubleTap(...await at(-147 + column * 67, 29 + row * 20));
  await phone.wait(200);
}
/** What the chosen cell shows. */
const shown = () => page.evaluate(() => window.Daftar.copy(window.Asc.editor, false).text.trim());
const file = async () => { await save('cell'); return (await phone.files())[FILE.cell]; };
const inFile = async () => cells(await file());
const look = async (cell) => cellLook(await file(), cell);

for (const [id, mark] of [['bold', '<b/>'], ['italic', '<i/>'], ['underline', '<u']])
  test(`${id} for the chosen cells, until the second tap`, async () => {
    await sheet1({ A1: 'नाम' });
    await choose('A1:B1');
    await tap(id);
    assert.equal(await isOn(id), true);
    const saved = await file();
    for (const cell of ['A1', 'B1']) assert.ok(cellLook(saved, cell).font.includes(mark), cell);
    assert.ok(!cellLook(saved, 'A2').font.includes(mark));
    await tap(id);
    assert.equal(await isOn(id), false);
    assert.ok(!(await look('A1')).font.includes(mark));
  });

test('the buttons show how the chosen cell looks', async () => {
  await sheet1({ A1: 'नाम' });
  await tap('bold');
  await choose('B1');
  assert.equal(await isOn('bold'), false);
  await choose('A1');
  assert.equal(await isOn('bold'), true);
});

test('the size and the colour of the letters, and the colour of the cell', async () => {
  await sheet1({ A1: 'रंग' });
  assert.equal(await tool('size').innerText(), '11');
  await tap('size', 'size-24');
  assert.equal(await tool('size').innerText(), '24');
  await tap('colour');
  assert.equal(await isOn('colour-auto'), true);
  await tap('colour-0070C0', 'fill');
  assert.equal(await isOn('fill-none'), true);
  await tap('fill-FFC000');
  assert.equal(await isOn('fill-FFC000'), true);
  const { font, fill } = await look('A1');
  assert.match(font, /<sz val="24[.0]*"\/>/);
  assert.match(font, /<color rgb="FF0070C0"\/>/i);
  assert.match(fill, /<fgColor rgb="FFFFC000"\/>/i);
  await tap('fill-none', 'colour', 'colour-auto');
  assert.equal(await isOn('colour-auto'), true);
  const plain = await look('A1');
  assert.doesNotMatch(plain.font, /0070C0/i);
  assert.match(plain.fill, /patternType="none"/);
});

test('where the text stands in its cell', async () => {
  await sheet1({ A1: 'बीच' });
  await tap('align');
  for (const id of ['center', 'right', 'left']) {
    await tap(id);
    assert.equal(await isOn(id), true);
    assert.match((await look('A1')).align, new RegExp(`horizontal="${id}"`));
  }
  await tap('left'); // the second tap: texts left and numbers right again
  assert.equal(await isOn('left'), false);
  assert.doesNotMatch((await look('A1')).align, /horizontal/);
});

test('numbers as money, percent and date, and plain again', async () => {
  await sheet1({ A1: '46380' });
  await tap('format');
  for (const [id, code, text] of [['money', '[$₹-4009]\\ #,##0.00', '₹ 46,380.00'], ['percent', 9, '4638000%'], ['date', 'dd/mm/yyyy', '24-12-2026'], ['general', 0, '46380']]) {
    await tap(id);
    assert.equal(await isOn(id), true);
    assert.equal((await look('A1')).format, code);
    assert.equal(await shown(), text);
  }
});

test('a date is typed with the day first, and large amounts are grouped in lakhs', async () => {
  await sheet1({ A1: '05/04/2026', A2: '1234567' });
  assert.equal((await inFile()).A1, 46117); // 5 April
  await choose('A2');
  await tap('format', 'money');
  assert.equal(await shown(), '₹ 12,34,567.00');
});

test('a panel closes with a tap on the sheet', async () => {
  await sheet1();
  await tap('format');
  await phone.tap(...await at(0, 160));
  await phone.wait(500);
  assert.equal(await tool('money').count(), 0);
});

test('lines around the cells', async () => {
  const lines = async (cell) => [...(await look(cell)).border.matchAll(/<(left|right|top|bottom) style="thin"/g)].map(([, side]) => side).join(' ');
  await sheet1();
  await choose('A1:B2');
  await tap('borders', 'allBorders');
  assert.equal(await lines('B2'), 'left right top bottom');
  await tap('noBorders');
  assert.equal(await lines('B2'), '');
  await tap('outerBorders');
  assert.equal(await lines('A1'), 'left top');
  assert.equal(await lines('B2'), 'right bottom');
});

test('cells become one and separate again, after a question when a text would be lost', async () => {
  const merged = async () => unzip(await file()).xml('xl/worksheets/sheet1.xml').match(/<mergeCell ref="([^"]*)"/)?.[1];
  await sheet1({ A1: 'एक', B1: 'दो' });
  assert.equal(await tool('merge').getAttribute('aria-disabled'), 'true');
  await phone.tap(...await middle(tool('merge')));
  assert.equal(await page.locator('.toast').innerText(), 'पहले वे सेल चुनें जिन्हें मिलाना है।');
  await choose('A1:C1');
  await tap('merge');
  await dialog().getByRole('button', { name: 'रहने दें' }).tap();
  assert.equal(await merged(), undefined);
  await tap('merge');
  await dialog().getByRole('button', { name: 'मिलाएँ' }).tap();
  assert.equal(await merged(), 'A1:C1');
  assert.equal(await isOn('merge'), true);
  assert.deepEqual(await inFile(), { A1: 'एक' });
  await tap('merge');
  assert.equal(await isOn('merge'), false);
  assert.equal(await merged(), undefined);
});

test('a long text goes on in the next line of its cell', async () => {
  await sheet1({ A1: 'यह एक लंबा वाक्य है' });
  await tap('wrap');
  assert.equal(await isOn('wrap'), true);
  assert.match((await look('A1')).align, /wrapText="1"/);
  await tap('wrap');
  assert.doesNotMatch((await look('A1')).align, /wrapText="1"/);
});

test('the sum of the numbers above', async () => {
  await sheet1({ A1: '10', A2: '20' });
  await choose('A3');
  await tap('sum');
  assert.equal(await formula().inputValue(), '=SUM(A1:A2)');
  await button('ठीक है').tap();
  assert.equal(await isEditing(), false);
  assert.deepEqual(await inFile(), { A1: 10, A2: 20, A3: '=SUM(A1:A2)' });
});

test('rows and columns', async () => {
  await sheet1({ A1: 'क', B2: 'ख' });
  await choose('B2');
  await tap('rowsColumns', 'rowAbove');
  assert.deepEqual(await inFile(), { A1: 'क', B3: 'ख' });
  await tap('columnLeft');
  assert.deepEqual(await inFile(), { A1: 'क', C3: 'ख' });
  await tap('deleteRow', 'deleteColumn');
  assert.deepEqual(await inFile(), { A1: 'क', B2: 'ख' });
});

test('while a cell is being edited its buttons mean the whole cell, or the letters that are chosen in it', async () => {
  await sheet1();
  await edit('A1');
  await phone.compose('मोटा');
  await tap('bold');
  assert.equal(await isEditing(), false);
  assert.ok((await look('A1')).font.includes('<b/>'));
  assert.deepEqual(await inFile(), { A1: 'मोटा' });

  await sheet1();
  await edit('A1');
  await phone.type('एक दो');
  const { x, y, height } = await page.locator('#ce-cursor').boundingBox();
  await phone.doubleTap(x - 8, y + height / 2);
  await phone.wait(200);
  await tap('bold');
  assert.equal(await isEditing(), true);
  await button('ठीक है').tap();
  const strings = unzip(await file()).xml('xl/sharedStrings.xml');
  assert.match(strings, /<r><rPr>(?:(?!<\/rPr>).)*<b\/>.*?<t[^>]*>दो<\/t>/s);
  assert.doesNotMatch(strings, /<b\/>(?:(?!<\/r>).)*एक/s);
});

test('a cell is left with ✓ or, without a change, with ✗', async () => {
  await sheet1({ A1: 'पुराना' });
  assert.equal(await isEditing(), false);
  await edit('A1');
  assert.equal(await isEditing(), true);
  await phone.type('नया');
  await button('बदलाव छोड़ें').tap();
  assert.equal(await isEditing(), false);
  assert.equal(await page.evaluate(() => document.activeElement.matches('textarea, input')), false);
  assert.deepEqual(await inFile(), { A1: 'पुराना' });
});

test('writing in the line above the cells', async () => {
  await sheet1();
  await formula().tap();
  await phone.compose('नमस्ते');
  assert.equal(await formula().inputValue(), 'नमस्ते');
  await button('ठीक है').tap();
  assert.deepEqual(await inFile(), { A1: 'नमस्ते' });
  await formula().tap();
  await phone.type(' जी');
  await phone.tap(...await at(-80, 29)); // B1
  assert.deepEqual(await inFile(), { A1: 'नमस्ते जी' });
});

for (const [where, begin] of [
  ['the line above', () => formula().tap()],
  ['the cell itself', () => edit('A1')],
]) test(`the caret can be set with a tap after writing in ${where}`, async () => {
  await sheet1();
  await begin();
  await phone.type('कख');
  await phone.wait(500); // else it is one tap of several, which choose the word
  await phone.tap(...await at(-175, 29)); // the left end of the cell
  await phone.wait(300);
  await phone.compose('ग');
  await button('ठीक है').tap();
  assert.deepEqual(await inFile(), { A1: 'गकख' });
});

for (const [where, begin] of [
  ['the line above', () => formula().tap()],
  ['the cell itself', () => edit('B4')],
]) test(`a tap on other cells puts them into the formula in ${where}`, async () => {
  await sheet1({ A1: '4', A2: '5' });
  await choose('B4');
  await begin();
  await phone.type('=');
  await phone.tap(...await at(-147, 29)); // A1
  await phone.wait(300);
  await phone.type('+');
  await phone.tap(...await at(-147, 49)); // A2
  await phone.wait(300);
  await phone.type('*2');
  await button('ठीक है').tap();
  assert.deepEqual(await inFile(), { A1: 4, A2: 5, B4: '=A1+A2*2' });
});

test('the finger pulls more cells into the formula', async () => {
  await sheet1({ A1: '4', A2: '5', A3: '6' });
  await edit('D4');
  await phone.type('=SUM(');
  await page.locator('#hint').waitFor(); // it moves the cells down
  await pull([0, 0], [0, 2]);
  assert.equal(await formula().inputValue(), '=SUM(A1:A3');
  await button('ठीक है').tap();
  assert.deepEqual(await inFile(), { A1: 4, A2: 5, A3: 6, D4: '=SUM(A1:A3)' });
});

test('a formula with a mistake stays open, and the app says what is wrong', async () => {
  const message = () => page.locator('.toast').innerText();
  for (const [text, says] of [['=(1))', /कोष्ठक पूरे नहीं/], ['=IF()', /कम या ज़्यादा/], ['=1+', /अधूरा/], ['=1 2', /गलती/]]) {
    await sheet1();
    await edit('A1');
    await phone.type(text);
    await button('ठीक है').tap();
    assert.match(await message(), says);
    assert.equal(await isEditing(), true);
  }
  await tap('bold');
  assert.equal(await isEditing(), true, 'a button does not get past it');
  await button('बदलाव छोड़ें').tap();
  await sheet1({ A1: '=A1+1' });
  assert.match(await message(), /अपने ही सेल/);
  await sheet1({ A1: '=SUM(4' }); // the engine adds the bracket
  assert.equal(await shown(), '4');
});

test('the engine asks before it changes more than it was told to', async () => {
  const makeTable = () => page.evaluate(() => {
    const { editor: api } = window.Asc;
    const options = api.asc_getAddFormatTableOptions();
    options.asc_setIsTitle(true);
    api.asc_addAutoFilter('TableStyleMedium2', options);
  });
  await sheet1({ A1: '=1+1', A2: '5' }); // a table's heading cannot be a formula
  await choose('A1:A2');
  await makeTable();
  await dialog().getByRole('button', { name: 'रहने दें' }).tap();
  assert.deepEqual(await inFile(), { A1: '=1+1', A2: 5 });
  await makeTable();
  await dialog().getByRole('button', { name: 'ठीक है' }).tap();
  assert.deepEqual(await inFile(), { A1: '2', A2: 5 });
});

test('the buttons do not bring the keyboard up', async () => {
  await sheet1({ A1: 'नाम' });
  await tap('bold', 'format', 'percent');
  assert.equal(await page.evaluate(() => document.activeElement.matches('textarea, input')), false);
});

test('every button has a name and a test', () => everyToolHasATest());
