// The tabs of the sheets below the cells. All tests work in the same new file.
import assert from 'node:assert/strict';
import { beforeEach, test } from 'node:test';
import { FILE, back, button, dialog, enter, inMenu, message, oneEditor, openMenu, page, phone, save, start, untested, use, valueOf } from '../support/app.mjs';
import { fillIn } from '../support/menu-cell.mjs';
import { attribute, isOff, pick } from '../support/menu-word.mjs';
import { cells, unzip } from '../support/office.mjs';

oneEditor('cell');

const tab = (name) => page.getByRole('tab', { name, exact: true });
const names = () => page.getByRole('tab').allInnerTexts();
const chosen = () => page.locator('[role=tab][aria-selected=true]').innerText();
const add = () => button('नई शीट जोड़ें').tap();
const file = async () => { await save('cell'); return (await phone.files())[FILE.cell]; };
const inFile = async () => [...unzip(await file()).xml('xl/workbook.xml').matchAll(/<sheet name="([^"]*)"/g)].map(([, name]) => name);
async function write(text) {
  await start.cell();
  await phone.wait();
  await phone.type(text);
  await button('ठीक है').tap();
}
/** Opens the page about the open sheet. */
const about = async (name) => { await tab(name).tap(); await phone.wait(100); };
const title = () => page.locator('#menu h2').innerText();
const close = async () => { if (await page.locator('#menu').isVisible()) await button('मेनू बंद करें').tap(); };
async function rename(from, to) {
  await about(from);
  await enter('sheetName', to);
  await close();
}
/** The sheets in the saved file: 'name' or 'name (hidden)'. */
const states = async () => [...unzip(await file()).xml('xl/workbook.xml').matchAll(/<sheet [^>]*>/g)].map(([tag]) => `${attribute(tag, 'sheet', 'name')}${/ state="hidden"/.test(tag) ? ' (hidden)' : ''}`);

/** Only the first sheet, with its first name. */
beforeEach(async () => {
  await close();
  await page.evaluate(() => {
    const { editor: api } = window.Asc;
    api.asc_closeCellEditor(true);
    api.asc_getHiddenWorksheets().forEach(({ index }) => api.asc_showWorksheet(index));
    api.asc_setWorksheetTabColor(null, [0]);
    for (let i = api.asc_getWorksheetsCount() - 1; i > 0; i--) api.asc_deleteWorksheet([i]);
    api.asc_renameWorksheet('Sheet1');
    api.asc_findCell('A1:C3');
    api.asc_emptyCells(window.Asc.c_oAscCleanOptions.All);
  });
  await phone.wait(200);
});

test('a new sheet, and from one to the other', async () => {
  await write('पहली');
  await add();
  assert.deepEqual([await names(), await chosen()], [['Sheet1', 'Sheet2'], 'Sheet2']);
  await write('दूसरी');
  await tab('Sheet1').tap();
  assert.equal(await chosen(), 'Sheet1');
  assert.equal(await page.locator('#formula').inputValue(), 'पहली');
  const saved = await file();
  assert.deepEqual([cells(saved, 1), cells(saved, 2)], [{ A1: 'पहली' }, { A1: 'दूसरी' }]);
});

test('a finger at the edge of a tab is for the tab, also when the cells reach on below it', async () => {
  await write('पहली');
  await add();
  await write('दूसरी');
  const { x, y } = await tab('Sheet1').boundingBox();
  await phone.tap(x + 20, y + 5);
  assert.equal(await chosen(), 'Sheet1');
});

test('a sheet gets another name, but none that Excel would not open', async () => {
  await rename('Sheet1', 'खर्च');
  assert.deepEqual(await names(), ['खर्च']);
  assert.deepEqual(await inFile(), ['खर्च']);
  await add();
  await about('Sheet2');
  assert.equal(await title(), 'शीट: Sheet2');
  await enter('sheetName', 'खर्च');
  await message('यह नाम पहले से लिया हुआ है');
  await enter('sheetName', 'आय/व्यय');
  await message('नाम से ये निशान हटाएँ');
  assert.equal(await valueOf('sheetName'), 'Sheet2');
  await enter('sheetName', 'आय');
  assert.equal(await title(), 'शीट: आय');
  assert.deepEqual(await names(), ['खर्च', 'आय']);
});

test('a sheet is deleted after a question, and comes back with undo; the only one stays', async () => {
  await about('Sheet1');
  assert.ok(await isOff('sheetDelete'));
  await inMenu('sheetDelete').tap({ force: true });
  await message('फ़ाइल में कम से कम एक शीट');
  await back();
  await add();
  await fillIn({ A1: '7' });
  await tab('Sheet1').tap();
  await fillIn({ A1: '=Sheet2!A1' });
  await tab('Sheet2').tap();
  await about('Sheet2');
  await use('sheetDelete');
  await dialog().getByRole('button', { name: 'रहने दें' }).tap();
  assert.deepEqual(await names(), ['Sheet1', 'Sheet2']);
  await use('sheetDelete');
  await dialog().getByRole('button', { name: 'हटाएँ', exact: true }).tap();
  await phone.wait();
  assert.deepEqual([await names(), await title()], [['Sheet1'], 'शीट: Sheet1']);
  assert.match(cells(await file(), 1).A1, /#REF!/);
  await button('पहले जैसा करें').tap();
  await phone.wait();
  assert.deepEqual(await names(), ['Sheet1', 'Sheet2']);
  assert.equal(cells(await file(), 1).A1, '=Sheet2!A1');
});

test('a copy has all that the sheet has, and its formulas stay in it', async () => {
  await rename('Sheet1', 'जनवरी');
  await fillIn({ A1: '1\n2', B1: '=A1+जनवरी!A2' });
  await page.evaluate(() => {
    const { Asc, Daftar } = window, api = Asc.editor;
    api.asc_findCell('A1:A2');
    api.asc_setCellBold(true);
    api.asc_setColumnWidth(20);
    Daftar.putRulePreset(api, 'bar', 0);
    const comment = new Asc.asc_CCommentData(null);
    comment.asc_putText('देखें');
    comment.asc_putDocumentFlag(false);
    api.asc_addComment(comment);
  });
  await about('जनवरी');
  await use('sheetCopy');
  assert.deepEqual([await names(), await title()], [['जनवरी', 'जनवरी (2)'], 'शीट: जनवरी (2)']);
  const saved = await file(), all = unzip(saved), [one, two] = [1, 2].map((number) => all.xml(`xl/worksheets/sheet${number}.xml`));
  assert.deepEqual(cells(saved, 2), { A1: 1, A2: 2, B1: "=A1+'जनवरी (2)'!A2" });
  assert.deepEqual(cells(saved, 1), { A1: 1, A2: 2, B1: '=A1+जनवरी!A2' });
  for (const what of [/<col [^>]*>/, /<cfRule type="dataBar"/, /<c r="A1"[^>]*>/, /<sheetData>/]) assert.equal(two.match(what)?.[0], one.match(what)[0]);
  assert.equal(all.names.filter((name) => /^xl\/comments\d*\.xml$/.test(name)).length, 2);
  await use('sheetCopy');
  assert.deepEqual(await names(), ['जनवरी', 'जनवरी (2)', 'जनवरी (3)']);
  await button('पहले जैसा करें').tap();
  await phone.wait();
  assert.deepEqual(await names(), ['जनवरी', 'जनवरी (2)']);
});

test('a sheet goes to another place, and formulas go on pointing to it', async () => {
  await fillIn({ A1: '1' });
  for (const value of ['2', '=Sheet1!A1+Sheet2!A1']) { await add(); await fillIn({ A1: value }); }
  await about('Sheet3');
  assert.equal(await valueOf('sheetPlace'), '3 में से 3');
  await pick('sheetPlace', 'sheetPlace-0');
  assert.deepEqual(await inFile(), ['Sheet3', 'Sheet1', 'Sheet2']);
  assert.equal(cells(await file(), 1).A1, '=Sheet1!A1+Sheet2!A1');
  assert.equal(await valueOf('sheetPlace'), '3 में से 1');
  await pick('sheetPlace', 'sheetPlace-2');
  assert.deepEqual(await names(), ['Sheet1', 'Sheet3', 'Sheet2']);
  await pick('sheetPlace', 'sheetPlace-end');
  assert.deepEqual([await names(), await chosen()], [['Sheet1', 'Sheet2', 'Sheet3'], 'Sheet3']);
  await button('पहले जैसा करें').tap();
  await phone.wait();
  assert.deepEqual(await names(), ['Sheet1', 'Sheet3', 'Sheet2']);
});

test('a tab has a colour, in the row and in the file', async () => {
  const colour = () => tab('Sheet1').evaluate((element) => getComputedStyle(element).borderBottomColor);
  await about('Sheet1');
  await use('sheetColour-FF0000');
  assert.equal(await colour(), 'rgb(255, 0, 0)');
  assert.match(unzip(await file()).xml('xl/worksheets/sheet1.xml'), /<tabColor (rgb="FFFF0000"|indexed="2")/);
  await use('sheetColourMore');
  await inMenu('sheetColourCode').locator('input').fill('#336699');
  await phone.wait(150);
  assert.equal(await colour(), 'rgb(51, 102, 153)');
  await back();
  await use('sheetColour-none');
  assert.equal(await colour(), 'rgba(0, 0, 0, 0)');
  assert.doesNotMatch(unzip(await file()).xml('xl/worksheets/sheet1.xml'), /<tabColor/);
  await button('पहले जैसा करें').tap();
  await phone.wait();
  assert.equal(await colour(), 'rgb(51, 102, 153)');
});

test('a sheet is hidden, still counts, and is shown again', async () => {
  await add();
  await fillIn({ A1: '5' });
  await tab('Sheet1').tap();
  await fillIn({ A1: '=Sheet2!A1*2' });
  await tab('Sheet2').tap();
  await about('Sheet2');
  assert.ok(await isOff('sheetShow'));
  await use('sheetHide');
  assert.deepEqual([await names(), await title()], [['Sheet1'], 'शीट: Sheet1']);
  assert.ok(await isOff('sheetHide'));
  await inMenu('sheetHide').tap({ force: true });
  await message('फ़ाइल में कम से कम एक शीट');
  assert.deepEqual(await states(), ['Sheet1', 'Sheet2 (hidden)']);
  assert.equal(await valueOf('sheetShow'), '1');
  await pick('sheetShow', 'sheetShow-1');
  assert.deepEqual([await names(), await title()], [['Sheet1', 'Sheet2'], 'शीट: Sheet2']);
  await page.locator('#status', { hasText: 'सेव नहीं हुई' }).waitFor(); // it is a change
  assert.deepEqual(await states(), ['Sheet1', 'Sheet2']);
  await button('पहले जैसा करें').tap();
  await phone.wait();
  assert.deepEqual([await names(), await states()], [['Sheet1'], ['Sheet1', 'Sheet2 (hidden)']]);
});

test('from the page to another sheet, to a new one, and every part of it has a test', async () => {
  await openMenu('home');
  await use('sheet', 'sheetNew');
  assert.deepEqual([await names(), await title()], [['Sheet1', 'Sheet2'], 'शीट: Sheet2']);
  await close();
  await button('पहले जैसा करें').tap();
  await phone.wait();
  await about('Sheet1');
  await use('sheetNew');
  assert.deepEqual([await names(), await title()], [['Sheet1', 'Sheet2'], 'शीट: Sheet2']);
  await pick('sheetGo', 'sheetGo-0');
  assert.deepEqual([await chosen(), await title()], ['Sheet1', 'शीट: Sheet1']);
  await tab('Sheet2').tap(); // the page stays, and is about the other one
  assert.equal(await title(), 'शीट: Sheet2');
  assert.deepEqual((await untested('#menu .parts')).filter((id) => !/-[0-9A-F]{6}$/.test(id)), []);
});

test('the tabs make room for the keyboard, and an open cell is finished before another sheet comes', async () => {
  await start.cell();
  await phone.wait();
  await phone.compose('अधूरा');
  assert.equal(await page.locator('#tabs').isVisible(), false);
  await button('ठीक है').tap();
  await add();
  assert.deepEqual(cells(await file(), 1), { A1: 'अधूरा' });
});

test('many sheets: the chosen tab comes into view', async () => {
  for (let i = 0; i < 6; i++) await add();
  const { x, width } = await tab('Sheet7').boundingBox();
  assert.ok(x >= 0 && x + width <= page.viewportSize().width, `${x} + ${width}`);
});
