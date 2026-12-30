// Slicers: buttons on the sheet that show only some rows of a table, or some items of pivot tables. All is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, fill, inMenu, message, oneEditor, openFile, openMenu, page, phone, ready, untested, use, valueOf } from '../support/app.mjs';
import { buttonOf, choose, drawn, file, fillIn, isOff, isOn, pick, undo, write } from '../support/menu-cell.mjs';
import { attribute, near } from '../support/menu-word.mjs';
import { cells, unzip } from '../support/office.mjs';

oneEditor('cell');

const SALES = { A1: 'राज्य\tमहीना\tरकम\nबिहार\tजन\t100\nकेरल\tजन\t200\nगोवा\tफ़र\t300\nबिहार\tफ़र\t50\nपंजाब\tमार्च\t70' };
const STATES = ['केरल', 'गोवा', 'पंजाब', 'बिहार']; // in the order of the alphabet

/** A table, and slicers for some of its columns, counted from 0. */
async function table(...fields) {
  await write('home', SALES);
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  if (fields.length) await add(...fields);
}
async function add(...fields) {
  await openMenu('insert');
  await use('newSlicer', ...fields.map((i) => `slicerField-${i}`), 'slicerMake');
  await phone.wait(300);
}
const menu = () => openMenu('slicer');
async function parts(what = /^xl\/slicers\/slicer\d+\.xml$/, tag = /<slicer\s[^>]*>/g) {
  const zip = unzip(await file());
  return zip.names.filter((name) => what.test(name)).flatMap((name) => zip.xml(name).match(tag) ?? []);
}
const slicer = async (name, i = 0) => attribute((await parts())[i], 'slicer', name);
const cache = async (tag, name) => attribute((await parts(/^xl\/slicerCaches\//, new RegExp(`<(?:x15:)?${tag}[\\s>][^>]*`, 'g')))[0], `(?:x15:)?${tag}`, name);
/** The rows of the first sheet that are seen, from its saved file. */
async function rows(bytes) {
  const xml = unzip(bytes ?? await file()).xml('xl/worksheets/sheet1.xml');
  return [...xml.matchAll(/<row r="(\d+)"([^>]*)>(.*?)<\/row>/gs)].filter(([, row, more, inside]) => row > 1 && inside.includes('<v>') && !/hidden="(1|true)"/.test(more)).map(([, row]) => Number(row));
}
const close = () => button('मेनू बंद करें').tap();
const items = async () => (await page.locator('#menu [data-tool^=slicerItem-] > :first-child').allTextContents());

test('a slicer stands on the sheet for each chosen column of a table', async () => {
  await write('insert', SALES);
  assert.equal(await isOff('newSlicer'), true);
  await inMenu('newSlicer').tap({ force: true });
  await message('टेबल');
  await openMenu('home');
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await openMenu('insert');
  await use('newSlicer');
  assert.equal(await isOff('slicerMake'), true);
  assert.deepEqual(await page.locator('#menu [data-tool^=slicerField-]').allTextContents(), ['राज्य', 'महीना', 'रकम']);
  await use('slicerField-0', 'slicerField-1', 'slicerMake');
  await phone.wait(300);
  assert.equal(await page.locator('#menu').isVisible(), false);
  assert.deepEqual([await slicer('name'), await slicer('caption', 1)], ['राज्य', 'महीना']);
  const [one, two] = await drawn();
  assert.match(one.xml, /<sle:slicer [^>]*name="राज्य"/);
  assert.match(one.xml, /<xdr:cNvPr [^>]*name="राज्य"/);
  const x = ({ xml }) => attribute(xml, 'xdr:pos', 'x') / 36000, y = ({ xml }) => attribute(xml, 'xdr:pos', 'y') / 36000;
  assert.ok(x(two) >= x(one) + one.width, 'they lie side by side');
  assert.ok(x(two) + two.width < 105, 'and both are in sight');
  assert.ok(y(one) > 6 * 5, 'below the table');
  await openMenu('slicer');
  await undo();
  assert.deepEqual([await parts(), await drawn()], [[], []]);
  assert.doesNotMatch(unzip(await file()).xml('xl/workbook.xml'), /D0CA8CA8/i, 'nor does it say that there are timelines');
});

test('a tap on its buttons shows only these rows, and the small bar does not come over them', async () => {
  await table(0);
  await page.touchscreen.tap(...await buttonOf(0, 3));
  await phone.wait(700);
  assert.deepEqual(await rows(), [2, 5]);
  assert.equal(await page.locator('.popup').isVisible(), false);
  await page.touchscreen.tap(...await buttonOf(0, 0));
  await phone.wait(300);
  assert.deepEqual(await rows(), [3]);
  await phone.hold(...await buttonOf(0, -1));
  await phone.wait(300);
  assert.equal(await page.locator('.popup').isVisible(), true);
  await page.locator('.popup [data-tool=delete]').tap();
  await phone.wait(200);
  assert.deepEqual([await parts(), await rows()], [[], [3]]);
});

test('the menu has large buttons for the same values', async () => {
  await table(0, 1);
  await menu();
  assert.equal(await valueOf('slicerItems'), 'सब');
  await use('slicerItems');
  assert.deepEqual(await items(), ['जन', 'फ़र', 'मार्च']);
  await use('slicerItem-0');
  assert.deepEqual(await rows(), [4, 5, 6]);
  await use('slicerItem-1');
  assert.deepEqual(await rows(), [6]);
  assert.deepEqual([await isOn('slicerItem-2'), await isOn('slicerAll')], [true, false]);
  await back();
  assert.equal(await valueOf('slicerItems'), '3 में से 1');
  await use('drawingsList', 'drawing-1', 'drawing-2');
  await back();
  await use('slicerItems');
  // the others have no rows now
  assert.deepEqual(await items(), ['पंजाब', 'केरल (अभी कोई पंक्ति नहीं)', 'गोवा (अभी कोई पंक्ति नहीं)', 'बिहार (अभी कोई पंक्ति नहीं)']);
  await back();
  await use('drawingsList', 'drawing-2', 'drawing-1');
  await back();
  await use('slicerItems', 'slicerAll');
  assert.deepEqual(await rows(), [2, 3, 4, 5, 6]);
  await use('slicerAll');
  assert.deepEqual([await isOn('slicerItem-0'), await rows()], [false, [2, 3, 4, 5, 6]]);
  await use('slicerItem-1');
  assert.deepEqual(await rows(), [4, 5]);
  await back();
  await use('slicerClear');
  assert.deepEqual([await rows(), await isOff('slicerClear')], [[2, 3, 4, 5, 6], true]);
  await undo();
  assert.deepEqual(await rows(), [4, 5]);
});

test('they are those of now, and not of a step that is taken back', async () => {
  await table(0);
  await fillIn({ A3: 'असम' });
  await menu();
  await use('slicerItems');
  assert.ok((await items()).includes('असम'));
  await close();
  await undo();
  await fillIn({ A3: 'मणिपुर' });
  await menu();
  await use('slicerItems');
  assert.deepEqual([(await items()).includes('असम'), (await items()).includes('मणिपुर')], [false, true]);
});

test('a button for a date means this day and not its whole year', async () => {
  await write('home', { A1: 'तारीख़\tरकम\n5/1/2026\t1\n9/1/2026\t2\n5/3/2026\t3\n5/1/2027\t4' });
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await add(0);
  await page.touchscreen.tap(...await buttonOf(0, 1));
  await phone.wait(300);
  assert.deepEqual(await rows(), [3]);
  await menu();
  await use('slicerItems');
  assert.deepEqual((await items()).map((date) => date.slice(-4)), ['2026', '2026', '2026', '2027']);
  await use('slicerItem-2');
  assert.deepEqual(await rows(), [3, 4]);
  await back();
  await pick('slicerSort', 'slicerSort-down');
  await use('slicerItems');
  assert.deepEqual((await items()).map((date) => date.slice(-4)), ['2027', '2026', '2026', '2026']);
});

test('many values are found by their name', async () => {
  await write('home', { A1: `नाम\n${Array.from({ length: 30 }, (_, i) => `चीज़ ${i + 1}`).join('\n')}` });
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await add(0);
  await menu();
  await use('slicerItems');
  await enter('slicerSearch', 'ज़ 2');
  assert.equal((await items()).length, 11);
  await use('slicerOnly');
  assert.equal((await rows()).length, 11);
});

test('a finger draws a long list up and down, and chooses nothing', async () => {
  await write('home', { A1: `नाम\tरकम\n${Array.from({ length: 30 }, (_, i) => `नाम ${i + 1}\t${i}`).join('\n')}` });
  await pick('asTable', 'tableDesign-TableStyleMedium2');
  await add(0);
  const top = () => page.evaluate(() => inside.Asc.editor.wb.getWorksheet().objectRender.controller.getDrawingArray()[0].buttonsContainer.scrollTop);
  const [x, y] = await buttonOf(0, 5), lines = (count) => [[x, y - count * 30]];
  await phone.drag(lines(0), lines(1), lines(2), lines(3), lines(4), 200);
  await phone.wait(200);
  const down = await top();
  assert.ok(down >= 3 && down <= 5, `${down} lines`);
  await phone.drag(lines(4), lines(3), lines(2), lines(1), lines(-4), 200);
  await phone.wait(200);
  assert.equal(await top(), 0);
  assert.equal((await rows()).length, 30);
});

test('it has a title, columns and a size', async () => {
  await table(0);
  await menu();
  await enter('slicerTitle', 'कौन सा राज्य');
  assert.equal(await slicer('caption'), 'कौन सा राज्य');
  await use('slicerHasTitle');
  assert.equal(await slicer('showCaption'), '0');
  await enter('slicerColumns', '2');
  assert.equal(await slicer('columnCount'), '2');
  await enter('slicerButtonHeight', '1');
  near(await slicer('rowHeight'), 360000, 400);
  await enter('drawingWidth', '8');
  near((await drawn())[0].width, 80, 0.1);
  await enter('drawingHeight', '6');
  near((await drawn())[0].height, 60, 0.1);
  await enter('slicerButtonWidth', '2');
  const { width } = (await drawn())[0];
  assert.ok(width > 40 && width < 50, String(width));
  near(Number(await inMenu('slicerButtonWidth').locator('input').inputValue()), 2, 0.02);
});

test('its look is chosen from pictures', async () => {
  await table(0);
  await menu();
  await use('slicerDesign', 'slicerDesign-SlicerStyleDark3');
  assert.equal(await slicer('style'), 'SlicerStyleDark3');
  assert.equal(await isOn('slicerDesign-SlicerStyleDark3'), true);
  assert.equal(await page.locator('#menu [data-tool^=slicerDesign-] img').count(), 14);
  await undo();
  assert.equal(await isOn('slicerDesign-SlicerStyleLight1'), true);
  await back();
  await use('slicerSource');
  assert.match(await page.locator('#menu .parts').textContent(), /राज्य.*Slicer_राज्य/);
});

test('its buttons come in another order, and those without rows go, or stay as they are', async () => {
  await table(0);
  await menu();
  await use('slicerItems');
  assert.deepEqual(await items(), STATES);
  await back();
  await pick('slicerSort', 'slicerSort-down');
  assert.equal(await cache('tableSlicerCache', 'sortOrder'), 'descending');
  await use('slicerItems');
  assert.deepEqual(await items(), [...STATES].reverse());
  await back();
  await use('slicerEmptyLast');
  assert.equal(await cache('tableSlicerCache', 'crossFilter'), 'showItemsWithNoData');
  await use('slicerEmptyPale');
  assert.equal(await cache('tableSlicerCache', 'crossFilter'), 'none');
  await use('slicerEmptyGone');
  assert.equal((await parts(/^xl\/slicerCaches\//, /<x15:slicerCacheHideItemsWithNoData/g)).length, 1);
  assert.deepEqual([await isOff('slicerEmptyLast'), await isOff('slicerEmptyPale')], [true, true]);
});

test('it can be made fast, and has a name of its own', async () => {
  await table(0, 1);
  await menu();
  await use('slicerFixed');
  assert.equal(await slicer('lockedPosition', 1), '1');
  assert.equal(await isOn('slicerFixed'), true);
  await enter('slicerName', 'राज्य');
  await message('नाम');
  assert.equal(await slicer('name', 1), 'महीना');
  await enter('slicerName', 'मौसम');
  assert.deepEqual([await slicer('name', 1), await slicer('caption', 1)], ['मौसम', 'महीना']);
  assert.match((await drawn())[1].xml, /<xdr:cNvPr [^>]*name="मौसम".*<sle:slicer [^>]*name="मौसम"/s);
  await pick('goesWith', 'goesWith-place');
  assert.equal((await drawn())[1].goesWith, 'oneCell');
  await use('drawingPrints');
  assert.equal((await drawn())[1].prints, false);
  await use('drawingWords');
  await fill('wordsTitle', 'महीने के बटन');
  await use('wordsMake');
  assert.match((await drawn())[1].xml, /<xdr:cNvPr [^>]*title="महीने के बटन"/);
});

test('it is removed, and the rows stay as they are', async () => {
  await table(0, 1);
  await menu();
  await use('slicerItems', 'slicerItem-0');
  await back();
  await use('slicerRemove');
  assert.deepEqual([(await parts()).length, (await drawn()).length, await rows()], [1, 1, [4, 5, 6]]);
  await undo();
  assert.deepEqual([(await parts()).length, (await drawn()).length], [2, 2]);
});

test('several are changed together', async () => {
  await table(0, 1);
  await menu();
  await use('drawingsList', 'drawing-1');
  await back();
  await use('slicerHasTitle');
  assert.deepEqual([await slicer('showCaption'), await slicer('showCaption', 1)], ['0', '0']);
  assert.deepEqual([await isOff('slicerItems'), await inMenu('slicerTitle').locator('input').inputValue()], [true, '']);
  assert.deepEqual([await slicer('caption'), await slicer('caption', 1)], ['राज्य', 'महीना']);
  await undo();
  assert.deepEqual([await slicer('showCaption'), await slicer('showCaption', 1)], ['1', '1']);
});

/** {name: sum} of the pivot table on a sheet of the saved file, whose number is counted from 1. */
async function sums(sheet, column = 'A', next = 'B') {
  const now = cells(await file(), sheet);
  return Object.fromEntries(Object.keys(now).filter((cell) => new RegExp(`^${column}([4-9]|\\d\\d)$`).test(cell)).map((cell) => [now[cell], now[cell.replace(column, next)]]));
}

test('one for a pivot table shows some of its items, also for a field that is not in it', async () => {
  await write('insert', SALES);
  await use('pivot', 'pivotMake');
  await phone.wait(300);
  await use('pivotFields', 'pivotField-0', 'pivotField-2');
  await back();
  assert.equal(await isOff('newSlicer'), false);
  await use('newSlicer', 'slicerField-1', 'slicerMake');
  await phone.wait(300);
  assert.deepEqual(await sums(1), { केरल: 200, गोवा: 300, पंजाब: 70, बिहार: 150, कुल: 720 });
  await menu();
  await use('slicerItems', 'slicerItem-0');
  assert.deepEqual(await sums(1), { गोवा: 300, पंजाब: 70, बिहार: 50, कुल: 420 });
  await back();
  const zip = unzip(await file()), cacheXml = zip.xml('xl/slicerCaches/slicerCache1.xml');
  assert.match(cacheXml, /<pivotTable [^>]*name="/);
  const id = attribute(cacheXml, 'tabular', 'pivotCacheId');
  assert.match(zip.xml('xl/pivotCache/pivotCacheDefinition1.xml'), new RegExp(`pivotCacheDefinition pivotCacheId="${id}"`));
  await pick('slicerSort', 'slicerSort-down');
  assert.equal(await cache('tabular', 'sortOrder'), 'descending');
  await use('slicerClear');
  assert.equal((await sums(1)).कुल, 720);
});

test('it can rule over several pivot tables', async () => {
  await write('insert', SALES);
  await use('pivot', 'pivotMake');
  await phone.wait(300);
  await use('pivotFields', 'pivotField-0', 'pivotField-2');
  await back();
  await page.evaluate(() => window.Asc.editor.asc_showWorksheet(1));
  await choose('A1');
  await openMenu('insert');
  await use('pivot', 'pivotMake');
  await phone.wait(300);
  await use('pivotFields', 'pivotField-1', 'pivotField-2');
  await back();
  await use('newSlicer', 'slicerField-0', 'slicerMake');
  await phone.wait(300);
  await menu();
  await use('slicerPivots');
  const ticks = async () => [await isOn('slicerPivot-0'), await isOn('slicerPivot-1')];
  assert.deepEqual(await ticks(), [false, true]);
  await back();
  await use('slicerItems', 'slicerAll', 'slicerItem-1');
  assert.deepEqual([(await sums(1)).कुल, (await sums(2)).कुल], [720, 300]);
  await back();
  await use('slicerPivots', 'slicerPivot-0');
  assert.deepEqual([await ticks(), (await sums(1)).कुल, (await sums(2)).कुल], [[true, true], 300, 300]);
  await back();
  await use('slicerClear');
  assert.deepEqual([(await sums(1)).कुल, (await sums(2)).कुल], [720, 720]);
  await use('slicerPivots', 'slicerPivot-1');
  await back();
  await use('slicerItems', 'slicerItem-0');
  assert.deepEqual([(await sums(1)).कुल, (await sums(2)).कुल], [520, 720]);
});

test('nothing in the menu is without a test', async () => {
  await table(0);
  await menu();
  const elsewhere = ['toFront', 'forward', 'backward', 'toBack', 'drawingLocked', 'drawingTextLocked', 'group', 'ungroup', 'mergeShapes', 'alignLeft', 'alignCentre', 'alignRight', 'alignTop', 'alignMiddle', 'alignBottom', 'evenAcross', 'evenDown']; // sheet-drawings
  assert.deepEqual((await untested('#menu .parts')).filter((id) => !elsewhere.includes(id)), []);
});

test('it is still there after the file was opened again', async () => {
  await table(0, 1);
  await menu();
  await use('slicerItems', 'slicerItem-0');
  await back();
  await use('slicerDesign', 'slicerDesign-SlicerStyleDark3');
  const bytes = await file();
  await openFile('cell', await phone.addFile('स्लाइसर.xlsx', bytes));
  await ready();
  await page.touchscreen.tap(...await buttonOf(1, 2));
  await phone.wait(300);
  await page.touchscreen.tap(...await buttonOf(1, -1)); // its title: chooses it
  await phone.wait(300);
  await menu();
  assert.equal(await valueOf('slicerItems'), '3 में से 1');
  await button('सेव').tap();
  await page.waitForFunction(() => document.getElementById('file').dataset.status === 'saved');
  const again = (await phone.files())['स्लाइसर.xlsx'], zip = unzip(again);
  assert.deepEqual([await rows(again), (await drawn(again)).length, (zip.xml('xl/slicers/slicer1.xml').match(/<slicer\s/g)).length], [[6], 2, 2]);
  assert.equal(attribute(zip.xml('xl/slicers/slicer1.xml').match(/<slicer\s[^>]*महीना[^>]*>/)[0], 'slicer', 'style'), 'SlicerStyleDark3');
});
