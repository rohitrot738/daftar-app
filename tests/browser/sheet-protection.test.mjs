// The menu "review" of sheets: what stops people from changing a sheet, its cells and the order of the sheets. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { test } from 'node:test';
import { back, button, dialog, enter, fill, inMenu, message, oneEditor, openMenu, page, phone, status, tool, untested, use, valueOf } from '../support/app.mjs';
import { boxOf, buttonOf, cellAt, choose, chosen, file, fillIn, inFile, isOff, isOn, look, pick, undo, write } from '../support/menu-cell.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('cell');

const EVERY = ['selectLockedCells', 'selectUnlockedCells', 'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables', 'objects', 'scenarios'];
const NOT_AT_FIRST = EVERY.slice(2);
const DATA = { A1: 'शहर\tकितने\nपटना\t12\nगया\t7\nदिल्ली\t30' };

const attributes = (tag) => Object.fromEntries([...tag.matchAll(/\s([\w:]+)="([^"]*)"/g)].map(([, name, value]) => [name, value.replaceAll('&quot;', '"')]));
const tagOf = (xml, name) => { const tag = xml.match(new RegExp(`<${name}\\s[^>]*>`))?.[0]; return tag && attributes(tag); };
const partOf = async (name) => unzip(await file()).xml(name);
/** What the saved file says of a sheet. The words for "yes" of the converter and of Excel differ. */
const ofSheet = async (number = 1) => tagOf(await partOf(`xl/worksheets/sheet${number}.xml`), 'sheetProtection');
const isYes = (value) => value === '1' || value === 'true';
/** What the file forbids. Without a word most is forbidden, but not to choose cells, objects and scenarios. */
const forbidden = (tag) => EVERY.filter((name) => (tag[name] === undefined ? !['selectLockedCells', 'selectUnlockedCells', 'objects', 'scenarios'].includes(name) : isYes(tag[name])));
const ofBook = async () => tagOf(await partOf('xl/workbook.xml'), 'workbookProtection');
const openCells = async () => [...(await partOf('xl/worksheets/sheet1.xml')).matchAll(/<protectedRange\s[^>]*>/g)].map(([tag]) => attributes(tag));

/** Whether this password opens it, worked out as Excel does: SHA-512 of the salt and the password, and that again and again with the number of the round. */
function opens(password, algorithm, salt, hash, count) {
  assert.equal(algorithm, 'SHA-512');
  const sha = (...parts) => parts.reduce((all, part) => all.update(part), createHash('sha512')).digest();
  let now = sha(Buffer.from(salt, 'base64'), Buffer.from(password, 'utf16le'));
  for (let i = 0; i < Number(count); i++) {
    const round = Buffer.alloc(4);
    round.writeUInt32LE(i);
    now = sha(now, round);
  }
  return now.toString('base64') === hash;
}

const sheetPage = async () => { if (!await page.locator('#menu').isVisible()) await openMenu('review'); await use('protectSheet'); };
/** Protects the open sheet. @param {string} [password] @param {string[]} [allow]  what stays possible beside choosing cells */
async function protect(password, allow = []) {
  await sheetPage();
  for (const id of allow) await use(`allow-${id}`);
  await use('protectSheetMake');
  await answer(password, 'पासवर्ड के साथ रोक लगाएँ', 'बिना पासवर्ड रोक लगाएँ');
  await message('रोक लग गई');
  await back();
}
async function answer(password, withIt, without) {
  if (password) await dialog().getByRole('textbox').fill(password);
  await button(password ? withIt : without).tap();
}
async function end(id, ...passwords) {
  await use(id);
  for (const password of passwords) {
    await dialog().getByRole('textbox').fill(password);
    await button('रोक हटाएँ').last().tap();
    await phone.wait(300);
  }
}
/** Writes in a cell if it opens. This closes the menu. */
const type = async (cell, text) => {
  await choose(cell);
  const [x, y] = await cellAt(cell);
  await phone.tap(x, y);
  await phone.wait(100);
  await phone.doubleTap(x, y);
  await phone.wait(300);
  if (await page.evaluate(() => document.documentElement.dataset.editing) !== 'true') return;
  await page.locator('#formula').fill(text);
  await button('ठीक है').tap();
  await phone.wait(100);
};

test('a sheet without a password: its cells stay as they are, and the file says what is forbidden', async () => {
  await write('review', DATA);
  assert.equal(await valueOf('protectSheet'), '');
  await protect();
  assert.equal(await valueOf('protectSheet'), 'लगी है');
  assert.match(await status(), /शीट पर रोक/);
  const tag = await ofSheet();
  assert.equal(isYes(tag.sheet), true);
  assert.deepEqual(forbidden(tag), NOT_AT_FIRST);
  assert.deepEqual([tag.hashValue, tag.password, tag.algorithmName], [undefined, undefined, undefined]);
  await type('B2', '99');
  await message('रोक');
  assert.equal((await inFile()).B2, 12);
});

test('to end it: at once without a password, otherwise only with the right one', async () => {
  await write('review', DATA);
  await protect();
  await sheetPage();
  await end('protectSheetEnd');
  await message('रोक हट गई');
  assert.equal(isYes((await ofSheet())?.sheet), false);
  await back();
  assert.equal(await valueOf('protectSheet'), '');

  await protect('राम123');
  const { algorithmName, saltValue, hashValue, spinCount } = await ofSheet();
  assert.equal(opens('राम123', algorithmName, saltValue, hashValue, spinCount), true);
  assert.equal(opens('राम124', algorithmName, saltValue, hashValue, spinCount), false);
  await sheetPage();
  await end('protectSheetEnd', 'राम124');
  await dialog().getByText('यह पासवर्ड सही नहीं है').waitFor();
  assert.equal(isYes((await page.evaluate(() => window.Daftar.sheetProtection(window.Asc.editor).isOn)) ? '1' : '0'), true);
  await dialog().getByRole('textbox').fill('राम123');
  await button('रोक हटाएँ').last().tap();
  await message('रोक हट गई');
  await back();
  await type('B2', '99');
  assert.equal((await inFile()).B2, 99);
});

test('what stays possible is chosen before, and the page says it afterwards', async () => {
  await write('review', DATA);
  await sheetPage();
  assert.deepEqual(await Promise.all(EVERY.map((id) => isOn(`allow-${id}`))), EVERY.map((id) => !NOT_AT_FIRST.includes(id)));
  await back();
  await protect(undefined, ['formatCells', 'insertRows', 'sort', 'selectLockedCells']);
  assert.deepEqual(forbidden(await ofSheet()), ['selectLockedCells', ...NOT_AT_FIRST.filter((id) => !['formatCells', 'insertRows', 'sort'].includes(id))]);
  await sheetPage();
  assert.match(await page.locator('#menu .note').first().innerText(), /सेलों का रूप बदलना, पंक्तियाँ जोड़ना, खुली सेलों को क्रम से लगाना/);
  await use('protectSheetEnd');
  await message('रोक हट गई');
  for (const id of EVERY) await use(`allow-${id}`); // it begins with what was chosen the last time
  await use('protectSheetMake');
  await answer(undefined, '', 'बिना पासवर्ड रोक लगाएँ');
  await message('रोक लग गई');
  assert.deepEqual(forbidden(await ofSheet()), ['selectLockedCells', 'selectUnlockedCells', 'formatCells', 'insertRows', 'sort']);
});

test('cells that are not locked can be changed on a protected sheet', async () => {
  await write('review', DATA);
  await choose('B2:B4');
  assert.equal(await isOn('cellLocked'), true);
  await use('cellLocked');
  assert.equal(await isOn('cellLocked'), false);
  assert.equal((await look('B3')).protection?.includes('locked="0"') ?? null, true);
  await choose('B4');
  await use('cellLocked');
  await protect();
  await type('B3', '70');
  await type('B4', '99');
  await message('रोक');
  const { B3, B4 } = await inFile();
  assert.deepEqual([B3, B4], [70, 30]);
});

test('hidden formulas are only seen when the sheet is not protected', async () => {
  await write('review', { ...DATA, C2: '=B2*2' });
  await choose('C2');
  assert.equal(await isOn('formulasHidden'), false);
  await use('formulasHidden');
  assert.equal(await isOn('formulasHidden'), true);
  const field = () => page.locator('#formula').inputValue();
  assert.equal(await field(), '=B2*2');
  await protect();
  await choose('B2');
  await choose('C2');
  assert.equal(await field(), '');
  assert.match((await look('C2')).protection, /hidden="1"/);
  assert.equal((await inFile()).C2, '=B2*2');
});

test('cells that stay open, with a password of their own', async () => {
  await write('review', DATA);
  await choose('B2:B3');
  await use('openCells', 'openNew');
  assert.equal(await valueOf('openRange'), 'B2:B3');
  assert.equal(await isOff('openMake'), true);
  await fill('openName', '2 गलत');
  await use('openMake');
  await message('नाम अक्षर से शुरू');
  await fill('openName', 'मार्च की एंट्री');
  await use('openMake');
  await use('openNew');
  await fill('openName', 'मार्च की एंट्री');
  await enter('openRange', 'B4');
  await use('openMake');
  await message('यह नाम पहले से है');
  await fill('openName', 'दिल्ली');
  await enter('openRange', 'राम');
  await use('openMake');
  await message('ऐसी कोई सेलें नहीं हैं');
  await enter('openRange', 'B4');
  await use('openPassword');
  await dialog().getByRole('textbox').fill('दि ल्ली');
  await button('यह पासवर्ड लगाएँ').tap();
  await phone.wait(100);
  assert.equal(await valueOf('openPassword'), 'लगा है');
  await use('openMake');
  const [first, second] = await openCells();
  assert.deepEqual([first.name, first.sqref, first.hashValue], ['मार्च की एंट्री', 'B2:B3', undefined]);
  assert.deepEqual([second.name, second.sqref], ['दिल्ली', 'B4']);
  assert.equal(opens('दि ल्ली', second.algorithmName, second.saltValue, second.hashValue, second.spinCount), true);
  await back();
  await protect();

  await type('B2', '70');
  assert.equal((await inFile()).B2, 70);
  await type('B4', '99');
  await dialog().getByRole('textbox').fill('और कुछ');
  await button('खोलें').tap();
  await dialog().getByText('यह पासवर्ड सही नहीं है').waitFor();
  await button('अभी नहीं').tap();
  assert.equal((await inFile()).B4, 30);
  await type('B4', '99');
  await dialog().getByRole('textbox').fill('दि ल्ली');
  await button('खोलें').tap();
  await phone.wait(300);
  await type('B4', '99');
  assert.equal((await inFile()).B4, 99);
});

test('a range that stays open is changed and taken away', async () => {
  await write('review', DATA);
  await choose('B2:B3');
  await use('openCells', 'openNew');
  await fill('openName', 'एक');
  await use('openMake');
  await use('open-0');
  await enter('openName', 'दो');
  await enter('openRange', 'B2, C4:C5');
  await use('openPassword');
  await dialog().getByRole('textbox').fill('1234');
  await button('यह पासवर्ड लगाएँ').tap();
  await phone.wait(400);
  let [one] = await openCells();
  assert.deepEqual([one.name, one.sqref, opens('1234', one.algorithmName, one.saltValue, one.hashValue, one.spinCount)], ['दो', 'B2 C4:C5', true]);
  await use('openPassword');
  await button('पासवर्ड हटाएँ').tap();
  await phone.wait(100);
  [one] = await openCells();
  assert.deepEqual([one.name, one.hashValue], ['दो', undefined]);
  await use('openRemove');
  assert.deepEqual(await openCells(), []);
  await undo();
  assert.deepEqual((await openCells()).map(({ name }) => name), ['दो']);
});

test('the names and the order of the sheets', async () => {
  await write('review', DATA);
  await use('protectBook', 'protectBookMake');
  await answer('शीट', 'पासवर्ड के साथ रोक लगाएँ');
  await message('रोक लग गई');
  await back();
  assert.equal(await valueOf('protectBook'), 'लगी है');
  const tag = await ofBook();
  assert.equal(isYes(tag.lockStructure), true);
  assert.equal(opens('शीट', tag.workbookAlgorithmName, tag.workbookSaltValue, tag.workbookHashValue, tag.workbookSpinCount), true);
  await button('नई शीट जोड़ें').tap();
  await message('शीटों के नाम और क्रम पर रोक है');
  assert.equal(await page.locator('.tab').count(), 1);
  await openMenu('home');
  await use('sheet');
  assert.equal(await inMenu('sheetName').getByRole('textbox').isDisabled(), true);
  for (const id of ['sheetNew', 'sheetCopy', 'sheetHide', 'sheetDelete']) assert.equal(await isOff(id), true, id);
  await back();
  await choose('B2');
  assert.equal(await isOff('bold'), false); // the cells are open
  await openMenu('review');
  await use('protectBook');
  await end('protectBookEnd', 'शीट');
  await message('रोक हट गई');
  assert.equal(isYes((await ofBook())?.lockStructure), false);
  await button('नई शीट जोड़ें').tap();
  assert.equal(await page.locator('.tab').count(), 2);
});

test('each step can be undone', async () => {
  await write('review', DATA);
  await protect('1234');
  assert.equal(await valueOf('protectSheet'), 'लगी है');
  await undo();
  assert.equal(await valueOf('protectSheet'), '');
  assert.equal(await isOff('cellLocked'), false);
  await use('cellLocked');
  await undo();
  assert.equal(await isOn('cellLocked'), true);
  await use('protectBook', 'protectBookMake');
  await answer(undefined, '', 'बिना पासवर्ड रोक लगाएँ');
  await message('रोक लग गई');
  await undo();
  await back();
  assert.equal(await valueOf('protectBook'), '');
});

/** What can be used in the menu that is open, on its page or in the row of buttons. */
const usable = (place = '#menu') => page.locator(`${place} [data-tool]`).evaluateAll((all) => all
  .filter((one) => !one.closest('[aria-disabled=true]') && !one.querySelector('input:disabled, textarea:disabled, .stepper [aria-disabled=true]')).map(({ dataset }) => dataset.tool));

test('on a protected sheet every button that would do nothing is off, and says why', async () => {
  await write('review', DATA);
  await protect();
  const found = {};
  for (const menu of await page.locator('#menu [data-menu]').evaluateAll((all) => all.map(({ dataset }) => dataset.menu))) {
    await openMenu(menu);
    found[menu] = await usable();
  }
  assert.deepEqual(found, {
    file: ['fileSave', 'fileCopy', 'fileAs', 'fileInspect', 'fileSend', 'fileSendPdf', 'filePrint', 'fileNew', 'fileOpen', 'fileClose', 'fileAbout', 'filePassword'],
    home: ['copy', 'copyLook', 'sheet', 'search', 'selectAll', 'drawingsList'],
    insert: ['pageWords'],
    pageLayout: ['margins', 'marginsOwn', 'upright', 'sideways', 'pageSize', 'pageWords', 'printArea', 'pageBreaks', 'printTitles', 'pageOrder', 'firstPage', 'fitPages', 'pagesAcross', 'pagesDown', 'printScale', 'gridShown', 'gridPrinted', 'namesShown', 'namesPrinted', 'blackPrinted'],
    formulas: ['names', 'nameNew', 'arrowsTo', 'arrowsFrom', 'showFormulas', 'errorCells', 'watches', 'byHand', 'calcNow', 'calcSheet', 'iterate'],
    data: ['wrongCells', 'goalSeek', 'solver'],
    review: ['writerName', 'protectSheet', 'protectBook'],
    view: ['viewSheet', 'viewPages', 'freeze', 'zoom', 'zoom100', 'zoomChosen', 'formulaLine', 'gridShown', 'namesShown', 'zerosShown', 'sheetMirror'],
  });
  assert.deepEqual(await usable('#toolbar'), ['menu', 'search']);
  await openMenu('home');
  await inMenu('bold').tap({ force: true });
  await message('“इस शीट पर रोक” से हटती है');
  await openMenu('pageLayout');
  await inMenu('theme').tap({ force: true });
  await message('थीम नहीं बदल सकती');
  await tool('bold').tap({ force: true });
  await message('“इस शीट पर रोक” से हटती है');
});

test('what the protection leaves open works', async () => {
  await write('review', { ...DATA, D1: 'क\tख\n3\tतीन\n1\tएक\n2\tदो' });
  await choose('D1:E4');
  await use('cellLocked');
  await protect(undefined, ['formatCells', 'formatColumns', 'formatRows', 'insertRows', 'insertColumns', 'deleteRows', 'sort', 'autoFilter', 'insertHyperlinks', 'objects']);
  await choose('B2');
  await openMenu('home');
  await use('bold', 'fill-FFFF00');
  assert.equal(await isOff('clearCells'), true);
  await use('insertCells', 'rowBelow');
  assert.equal(await isOff('cellsDown'), true);
  await back();
  await use('columnSizes', 'columnFit');
  await back();
  await use('rowSizes', 'rowFit');
  await back();
  const { font, fill } = await look('B2');
  assert.match(font, /<b\b/);
  assert.match(fill, /FFFF00|indexed="5"/);
  assert.deepEqual([(await inFile()).B3, (await inFile()).B4], [undefined, 7]);
  await choose('D2:E5');
  await openMenu('data');
  await use('quickUp');
  let now = await inFile();
  assert.deepEqual([now.D2, now.D3, now.D4], [1, 2, 3]);
  await choose('A2:B5');
  assert.equal(await isOff('quickUp'), true);
  await openMenu('insert');
  assert.deepEqual([await isOff('shape'), await isOff('link')], [false, true]);
  await use('shape');
  await page.locator('#menu [data-tool^="shape-"]').first().tap();
  await phone.wait(200);
  assert.match(await partOf('xl/drawings/drawing1.xml'), /<xdr:(sp|cxnSp)\b/);
  await openMenu('shape');
  for (const id of ['turnLeft', 'toFront', 'drawingsList']) assert.equal(await isOff(id), false, id);
});

test('links to cells do not reach beyond the open ones', async () => {
  await write('review', { A1: '1\t2\n3\t4', D1: 'क\tख' });
  await choose('D2:D3');
  await use('cellLocked');
  await protect();
  await openMenu('home');
  await choose('A1:B2');
  await use('copy');
  await choose('D2');
  if (!await page.locator('#menu').isVisible()) await openMenu('home');
  await pick('pasteAs', 'pasteAs-links');
  await message('इस शीट पर रोक है');
  let now = await inFile();
  assert.deepEqual([now.D2, now.E2, now.D3], [undefined, undefined, undefined]);
  await choose('A1:A2');
  if (!await page.locator('#menu').isVisible()) await openMenu('home');
  await use('copy');
  await choose('D2');
  if (!await page.locator('#menu').isVisible()) await openMenu('home');
  await pick('pasteAs', 'pasteAs-links');
  now = await inFile();
  assert.deepEqual([now.D2, now.D3], ['=A1', '=A2']);
});

test('comments and drawings on a protected sheet', async () => {
  await write('review', DATA);
  await use('commentNew');
  await fill('commentText', 'पहले से');
  await use('commentMake');
  await protect();
  assert.equal(await isOff('commentNew'), false); // it only shows the one that is there
  await use('commentNew');
  assert.deepEqual([await isOff('commentDone'), await isOff('commentRemove')], [true, true]);
  await back();
  await choose('B2');
  assert.equal(await isOff('commentNew'), true);
  await sheetPage();
  await end('protectSheetEnd');
  await use('allow-objects', 'protectSheetMake');
  await answer(undefined, '', 'बिना पासवर्ड रोक लगाएँ');
  await message('रोक लग गई');
  await back();
  await use('commentNew');
  await fill('commentText', 'बाद में');
  await use('commentMake');
  assert.equal(await page.evaluate(() => window.Daftar.comments(window.Asc.editor).length), 2);
});

test('the menu beside the cells of a protected sheet', async () => {
  await write('review', DATA);
  const locked = await cellAt('B2'), open = await cellAt('B3');
  await choose('B3');
  await use('cellLocked');
  await protect();
  await button('मेनू बंद करें').tap();
  const buttons = () => page.locator('.popup:not([hidden]) button').allInnerTexts();
  /** The first tap only chooses the cell when another one was chosen. */
  async function touch(place) {
    for (let i = 0; i < 2 && (!i || !(await buttons()).length); i++) {
      await phone.tap(...place);
      await phone.wait(500);
    }
  }
  await touch(locked);
  assert.deepEqual(await buttons(), ['कॉपी']);
  await touch(open);
  assert.deepEqual(await buttons(), ['काटें', 'कॉपी', 'पेस्ट', 'मिटाएँ']);
});

test('the button of a filter and those of a slicer say why they do nothing', async () => {
  const LIST = { A1: 'राज्य\tरकम\nबिहार\t100\nकेरल\t200\nबिहार\t300' };
  await write('home', LIST);
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await openMenu('insert');
  await use('newSlicer', 'slicerField-0', 'slicerMake');
  await phone.wait(300);
  await openMenu('slicer');
  await use('drawingLocked'); // it is no longer locked
  await choose('B2');
  await openMenu('review');
  await protect();
  await button('मेनू बंद करें').tap();
  const [, , right, bottom] = await boxOf(0, 0);
  await phone.tap(right - 9, bottom - 9);
  await message('इस शीट पर रोक है');
  assert.equal(await page.locator('#menu').isVisible(), false);
  await phone.wait(3500); // the first message has gone
  await phone.tap(...await buttonOf(0, 0));
  await message('इस शीट पर रोक है');
  const chosen = () => page.evaluate(() => inside.Asc.editor.wb.getWorksheet().objectRender.controller.getDrawingArray()[0].buttonsContainer.buttons.map((one) => one.isSelected()));
  assert.deepEqual(await chosen(), [true, true]);
});

test('a formula that is hidden stays hidden everywhere', async () => {
  await write('review', { ...DATA, C2: '=B2*2' });
  await choose('C2');
  await use('formulasHidden');
  await protect();
  await openMenu('formulas');
  await use('showFormulas');
  await phone.wait(200);
  assert.equal(await page.evaluate(() => inside.Asc.editor.wb.getWorksheet().model.getCell2('C2').getValueForEdit()), '');
  await use('showFormulas');
});

test('every part of the group has a test', async () => {
  await write('review', DATA);
  const elsewhere = ['writerName', 'comments', 'commentsList', 'commentPrevious', 'commentNext', 'commentsDone', 'commentsRemove']; // sheet-review.test.mjs
  assert.deepEqual((await untested('#menu')).filter((id) => !elsewhere.includes(id)), []);
  for (const id of ['protectSheet', 'openCells', 'protectBook']) {
    await use(id);
    assert.deepEqual(await untested('#menu'), [], id);
    await back();
  }
});
