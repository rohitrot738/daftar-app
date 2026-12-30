// The menu "view" of sheets, and the finger on sheets from right to left and with rows and columns that stay in place. What is kept is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { replaceEntries } from '../../web/js/converter/zip.js';
import { back, button, dialog, enter, inMenu, message, oneEditor, openFile, openMenu, page, phone, ready, restart, startNew, untested, use, valueOf } from '../support/app.mjs';
import { boxOf, choose, chosen, file, isOff, isOn, undo, write } from '../support/menu-cell.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('cell');

const DATA = { A1: 'शहर\tकितने\tकब\tकहाँ\nपटना\t12\t0\t4\nगया\t7\t1\t0' };
const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
const inPage = (action, value) => page.evaluate(action, value);
const close = () => button('मेनू बंद करें').tap();
const partOf = async (name) => unzip(await file()).xml(name);
const viewTag = async () => (await partOf('xl/worksheets/sheet1.xml')).match(/<sheetView\b[^>]*>/)[0];
const says = (tag, name) => { const value = tag.match(new RegExp(`\\s${name}="([^"]*)"`))?.[1]; return value === undefined ? undefined : value === '1' || value === 'true' ? true : value === '0' || value === 'false' ? false : value; };
/** What stays in place in the saved file: [columns, rows], or null. */
async function pane() {
  const tag = (await partOf('xl/worksheets/sheet1.xml')).match(/<pane\b[^>]*>/)?.[0];
  if (!tag) return null;
  assert.equal(says(tag, 'state'), 'frozen');
  return ['xSplit', 'ySplit'].map((name) => Number(tag.match(new RegExp(`${name}="([\\d.]+)"`))?.[1] ?? 0));
}
/** The box of what is chosen, on the screen. */
const here = () => inPage(() => {
  const now = window.Daftar.selection(window.Asc.editor), { x, y } = document.querySelector('#holder').getBoundingClientRect();
  return now && [x + now.box[0], y + now.box[1], x + now.box[2], y + now.box[3]];
});
const holder = () => inPage(() => { const { x, y, right, bottom } = document.querySelector('#holder').getBoundingClientRect(); return [x, y, right, bottom]; });
/** The first cell that is seen of the part that moves. */
const first = () => inPage(() => { const { c1, r1 } = inside.Asc.editor.wb.getWorksheet().getVisibleRange(); return [c1, r1]; });
const near = (a, b, by) => Math.abs(a - b) <= by;
const isNear = (now, wanted) => assert.ok(now.every((x, i) => near(x, wanted[i], 2)), `${now} is not ${wanted}`);
async function addCircle() {
  await openMenu('insert');
  await use('shape');
  await inMenu('shape-ellipse').tap();
  await phone.wait(300);
}
const isShape = () => inPage(() => inside.Asc.editor.wb.getWorksheet().objectRender.selectedGraphicObjectsExists());
/** A finger on the drawing at one side chooses it, and one beside it does not: so it is where our menu thinks. */
async function isWhereItSeems([left, top, right, bottom], isLeft) {
  const y = (top + bottom) / 2;
  for (const [x, hits] of isLeft ? [[left + 8, true], [left - 8, false]] : [[right - 8, true], [right + 8, false]]) {
    await phone.tap((left + right) / 2, Math.min(bottom + 150, 620)); // away from it: the handles of a chosen one reach further, and its popup may lie below it
    await phone.wait(300);
    assert.equal(await isShape(), false);
    await phone.tap(x, y);
    await phone.wait(300);
    assert.equal(await isShape(), hits, `at ${x} of ${left} to ${right}`);
  }
}

// ---- a sheet from right to left ----

test('a sheet from right to left: the finger, the handles and what is beside the cells', async () => {
  await write('home', DATA);
  const plain = await boxOf(2, 9), [left, , right] = await holder(), turned = ([x, y, end, bottom]) => [left + right - end, y, left + right - x, bottom];
  await openMenu('view');
  assert.equal(await isOn('sheetMirror'), false);
  await use('sheetMirror');
  assert.equal(await isOn('sheetMirror'), true);
  await close();
  const wanted = turned(plain);
  await phone.tap((wanted[0] + wanted[2]) / 2, (wanted[1] + wanted[3]) / 2);
  await phone.wait(300);
  assert.equal(await chosen(), 'C10');
  isNear(await here(), wanted);

  await phone.drag([[wanted[0], wanted[3]]], [[wanted[0], wanted[3] + 20]], [[wanted[0] - 40, wanted[3] + 50]], [[wanted[0] - 40, wanted[3] + 50]], 200);
  await phone.wait(200);
  assert.match(await chosen(), /^C10:D1[23]$/);

  await phone.drag([[100, 600]], [[220, 600]], 400); // the sheet comes with the finger
  await phone.wait(300);
  assert.ok((await first())[0] >= 1, String(await first()));
  await phone.drag([[220, 600]], [[60, 600]], 400);
  await phone.wait(300);
  assert.equal((await first())[0], 0);
  assert.equal(says(await viewTag(), 'rightToLeft'), true);
});

test('one step back turns the sheet again, with what is on it', async () => {
  await write('home', DATA);
  await close();
  await addCircle();
  const places = async () => (await partOf('xl/drawings/drawing1.xml')).match(/<xdr:from>.*<\/xdr:to>/s)[0];
  await openMenu('view'); // the sheet comes so far that the circle is seen above it, and stays there
  await close();
  const before = await places(), box = await here();
  await openMenu('view');
  await use('sheetMirror');
  assert.equal(await places(), before);
  await close();
  const [left, , right] = await holder(), turned = await here();
  isNear([turned[0], turned[2]], [left + right - box[2], left + right - box[0]]);
  await isWhereItSeems(turned, true);
  await undo();
  await phone.wait(200);
  assert.notEqual(says(await viewTag(), 'rightToLeft'), true);
  assert.equal(await places(), before);
  await phone.tap((box[0] + box[2]) / 2, (box[1] + box[3]) / 2);
  await phone.wait(300);
  isNear(await here(), box);
  await inPage(() => window.Asc.editor.asc_Redo());
  await phone.wait(300);
  assert.equal(says(await viewTag(), 'rightToLeft'), true);
});

for (const isTurned of [false, true])
  test(`a drawing and a column that is half gone${isTurned ? ', from right to left' : ''}`, async () => {
    await write('home', DATA);
    if (isTurned) {
      await openMenu('view');
      await use('sheetMirror');
    }
    await close();
    await addCircle();
    const before = await here();
    await phone.tap(isTurned ? 350 : 60, 720); // away from it
    await phone.wait(200);
    await phone.drag([[200, 700]], [[isTurned ? 240 : 160, 658]], 400);
    await phone.wait(300);
    const moved = isTurned ? 40 : -40;
    await phone.tap((before[0] + before[2]) / 2 + moved, (before[1] + before[3]) / 2 - 40);
    await phone.wait(300);
    const now = await here();
    assert.ok(near(now[0], before[0] + moved, 14), `${now} from ${before}`);
    assert.ok(now[1] < before[1] - 10, `${now} from ${before}`);
    await isWhereItSeems(now, true);
    await isWhereItSeems(now, false);
  });

// ---- what stays in place ----

test('rows and columns that stay in place', async () => {
  await write('home', DATA);
  await choose('B3');
  await openMenu('view');
  assert.equal(await valueOf('freeze'), 'नहीं');
  await use('freeze');
  assert.equal(await isOn('freezeNone'), true);
  assert.equal(await inMenu('freezeHere').innerText(), 'B3 से पहले की पंक्तियाँ और कॉलम');
  await use('freezeHere');
  assert.equal(await isOn('freezeHere'), true);
  assert.deepEqual(await pane(), [1, 2]);
  await use('freezeRow');
  assert.equal(await isOn('freezeRow'), true);
  assert.deepEqual(await pane(), [0, 1]);
  await use('freezeColumn');
  assert.deepEqual(await pane(), [1, 0]);
  await back();
  assert.equal(await valueOf('freeze'), 'कॉलम A');
  await close();
  await phone.drag([[300, 600]], [[120, 600]], 400);
  await phone.wait(300);
  assert.ok((await first())[0] >= 2, String(await first()));
  const [x, , , bottom] = await boxOf(0, 1);
  await phone.tap(x + 20, bottom - 5);
  await phone.wait(300);
  assert.match(await chosen(), /^A\d$/); // still there
  isNear([(await here())[0]], [x]);
  await openMenu('view');
  await use('freeze', 'freezeNone');
  assert.equal(await isOn('freezeNone'), true);
  assert.equal(await pane(), null);
});

test('the room that the menu takes for a while counts for the rest of the sheet', async () => {
  await write('home', DATA);
  await choose('B17');
  await openMenu('view');
  await use('freeze', 'freezeHere');
  assert.deepEqual(await pane(), [1, 16]);
});

test('what stays in place goes back one step', async () => {
  await write('view', DATA);
  await use('freeze', 'freezeRow');
  assert.deepEqual(await pane(), [0, 1]);
  await undo();
  assert.equal(await pane(), null);
});

test('on a protected sheet, too', async () => {
  await write('review', DATA);
  await use('protectSheet', 'protectSheetMake');
  await dialog().getByRole('button', { name: 'बिना पासवर्ड रोक लगाएँ' }).tap();
  await message('रोक लग गई');
  await back();
  await openMenu('view');
  await use('freeze', 'freezeColumn');
  await back();
  await use('zerosShown');
  assert.deepEqual(await pane(), [1, 0]);
  assert.equal(says(await viewTag(), 'showZeros'), false);
});

test('no part of the sheet stays in place that would leave no room for the rest', async () => {
  await write('home', DATA);
  await choose('A1');
  await openMenu('view');
  await use('freeze');
  assert.equal(await isOff('freezeHere'), true);
  await inMenu('freezeHere').tap({ force: true });
  await message('पहले वह सेल चुनें');
  await back();
  await choose('B80');
  await openMenu('view');
  await use('freeze');
  await phone.wait(3100);
  await inMenu('freezeHere').tap({ force: true });
  await message('जगह नहीं बचेगी');
  assert.equal(await pane(), null);
});

// ---- what is seen ----

test('where the pages end is seen all the time', async () => {
  await write('view', DATA);
  assert.equal(await isOn('viewSheet'), true);
  await use('viewPages');
  assert.equal(await isOn('viewPages'), true);
  assert.equal(says(await viewTag(), 'view'), 'pageBreakPreview');
  await use('viewSheet');
  assert.notEqual(says(await viewTag(), 'view'), 'pageBreakPreview');
  await undo();
  assert.equal(says(await viewTag(), 'view'), 'pageBreakPreview');
});

test('the lines, the names of rows and columns, and zeros', async () => {
  await write('view', DATA);
  const pixels = () => inPage(() => { // how many dark points a cell with a zero has
    const canvas = document.querySelector('#ws-canvas'), view = inside.Asc.editor.wb.getWorksheet();
    const x = view.getCellLeft(2, 0), y = view.getCellTop(1, 0), { data } = canvas.getContext('2d').getImageData(x + 4, y + 4, view.getColumnWidth(2, 0) - 8, view.getRowHeight(1, 0) - 8);
    return data.filter((value, i) => i % 4 === 0 && value < 100 && data[i + 3] > 200).length;
  });
  assert.ok(await pixels() > 5);
  for (const id of ['gridShown', 'namesShown', 'zerosShown']) {
    assert.equal(await isOn(id), true, id);
    await use(id);
    assert.equal(await isOn(id), false, id);
  }
  const tag = await viewTag();
  assert.deepEqual(['showGridLines', 'showRowColHeaders', 'showZeros'].map((name) => says(tag, name)), [false, false, false]);
  await use('namesShown');
  assert.equal(await pixels(), 0);
  for (let step = 0; step < 4; step++) await undo();
  assert.notEqual(says(await viewTag(), 'showGridLines'), false);
});

test('the line above the cells', async () => {
  await write('view', DATA);
  const line = page.locator('#formula-row');
  assert.equal(await isOn('formulaLine'), true);
  const before = (await holder())[1];
  await use('formulaLine');
  assert.equal(await isOn('formulaLine'), false);
  await close();
  assert.equal(await line.isVisible(), false);
  assert.ok((await holder())[1] < before - 40);
  const [x, y, right, bottom] = await boxOf(1, 4);
  await phone.doubleTap((x + right) / 2, (y + bottom) / 2);
  await phone.wait(300);
  assert.equal(await line.isVisible(), true); // to write in the cell, with what ends that
  await phone.type('25');
  await button('ठीक है').tap();
  await phone.wait(300);
  assert.equal(await line.isVisible(), false);
  assert.equal(await inPage(() => inside.Asc.editor.wbModel.getActiveWs().getCell2('B5').getValue()), '25');
});

// ---- how large ----

test('larger and smaller', async () => {
  await write('view', DATA);
  assert.equal(await valueOf('zoom'), '100');
  await inMenu('zoom').getByRole('button', { name: 'ज़ूम: बढ़ाएँ' }).tap();
  assert.equal(await valueOf('zoom'), '110');
  assert.equal(await inPage(() => window.Asc.editor.asc_getZoom()), 1.1);
  await enter('zoom', '75');
  assert.equal(await inPage(() => window.Asc.editor.asc_getZoom()), 0.75);
  await use('zoom100');
  assert.equal(await valueOf('zoom'), '100');
  await choose('B2:C3');
  await openMenu('view');
  await use('zoomChosen');
  await phone.wait(300);
  const [left, top, right, bottom] = await holder(), now = await here();
  assert.ok(now[0] >= left && now[1] >= top && now[2] <= right && now[3] <= bottom, `${now} in ${[left, top, right, bottom]}`);
  assert.ok((now[2] - now[0]) / (right - left) > 0.7, `${now}`);
  await phone.tap((now[0] * 3 + now[2]) / 4, (now[1] + now[3] * 3) / 4);
  await phone.wait(300);
  assert.equal(await chosen(), 'B3');
  await choose('A1:M90');
  await openMenu('view');
  await use('zoomChosen');
  await phone.wait(300);
  const small = await here(), [, , end, foot] = await holder();
  assert.ok(small[2] <= end && small[3] <= foot, String(small));
  await openMenu('view');
  await use('zoom100');
});

test('the zoom of whole columns ends where something is written', async () => {
  await write('home', DATA);
  await choose('A:C');
  await openMenu('view');
  await use('zoomChosen');
  await phone.wait(300);
  const zoom = await inPage(() => window.Asc.editor.asc_getZoom());
  assert.ok(zoom > 1 && zoom < 3, String(zoom));
  await openMenu('view');
  await use('zoom100');
});

test('every part has a test', async () => {
  await write('view', DATA);
  assert.deepEqual(await untested('#menu'), []);
  await use('freeze');
  assert.deepEqual(await untested('#menu'), []);
});

// ---- other files, and the next start: these come last ----

test('the line above the cells stays away the next time', async () => {
  await write('view', DATA);
  if (await isOn('formulaLine')) await use('formulaLine');
  await restart();
  await startNew('cell');
  assert.equal(await page.locator('#formula-row').isVisible(), false);
  await openMenu('view');
  assert.equal(await isOn('formulaLine'), false);
  await use('formulaLine');
  assert.equal(await page.locator('#formula-row').isVisible(), true);
});

test('a sheet of a large screen where nearly all stays in place says how to see the rest', async () => {
  await write('home', { A1: Array.from({ length: 60 }, (one, row) => [...LETTERS].map((letter) => letter + (row + 1)).join('\t')).join('\n') });
  const bytes = await file(), sheet = 'xl/worksheets/sheet1.xml';
  const xml = unzip(bytes).xml(sheet).replace(/<sheetView\b([^>]*?)\/?>(?:.*?<\/sheetView>)?/s, '<sheetView$1><pane xSplit="9" ySplit="3" topLeftCell="J4" activePane="bottomRight" state="frozen"/></sheetView>');
  await openFile('cell', await phone.addFile('चौड़ी.xlsx', replaceEntries(bytes, { [sheet]: new TextEncoder().encode(xml) })));
  await ready();
  await message('फ़्रीज़ किया हुआ हिस्सा');
  await openMenu('view');
  assert.equal(await valueOf('freeze'), 'पंक्तियाँ 1:3, कॉलम A:I');
});
