// Rows and columns in groups that fold, by the menu and by a finger on their margin, and sums for each part of a list. What is asked is what stands in the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, inMenu, message, oneEditor, openFile, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { boxOf, choose, inFile, isOff, isOn, look, pick, saved, undo, write } from '../support/menu-cell.mjs';

oneEditor('cell');

const NUMBERS = { A1: Array.from({ length: 10 }, (_, i) => `${i + 1}\t${i + 1}\t${i + 1}\t${i + 1}`).join('\n') };
/** The rows of the saved file with something about groups: '2:1' is row 2 on the first level, '-' behind it: hidden, '+': the one that says that a group is folded. */
async function rowsOf(xml) {
  return [...(xml ?? await saved()).matchAll(/<row ([^>]*)>/g)].map(([, tag]) => Object.fromEntries([...tag.matchAll(/([\w:]+)="([^"]*)"/g)].map(([, name, value]) => [name, value])))
    .filter(({ outlineLevel, hidden, collapsed }) => Number(outlineLevel) || Number(hidden) || Number(collapsed))
    .map(({ r, outlineLevel = 0, hidden, collapsed }) => `${r}:${outlineLevel}${Number(hidden) ? '-' : ''}${Number(collapsed) ? '+' : ''}`).join(' ');
}
async function columnsOf(xml) {
  return [...(xml ?? await saved()).matchAll(/<col ([^>]*?)\/?>/g)].map(([, tag]) => Object.fromEntries([...tag.matchAll(/([\w:]+)="([^"]*)"/g)].map(([, name, value]) => [name, value])))
    .filter(({ outlineLevel, hidden, collapsed }) => Number(outlineLevel) || Number(hidden) || Number(collapsed))
    .flatMap(({ min, max, outlineLevel = 0, hidden, collapsed }) => Array.from({ length: max - min + 1 }, (_, i) => `${Number(min) + i}:${outlineLevel}${Number(hidden) ? '-' : ''}${Number(collapsed) ? '+' : ''}`)).join(' ');
}
/** Goes to the page of the groups with these cells chosen. */
async function groups(cells) {
  await choose(cells);
  await openMenu('data');
  await use('groups');
}
const headings = () => page.locator('#menu .parts h3').allInnerTexts();

// ---- groups ----

test('rows become a group, fold and come back', async () => {
  await write('data', NUMBERS);
  await groups('B2:C4');
  assert.deepEqual((await headings()).slice(0, 2), ['पंक्तियाँ 2–4', 'कॉलम B–C']);
  assert.equal(await isOff('rowsFold'), true);
  assert.equal(await isOff('rowsUngroup'), true);
  await use('rowsGroup');
  assert.equal(await rowsOf(), '2:1 3:1 4:1');
  await use('rowsFold');
  assert.equal(await rowsOf(), '2:1- 3:1- 4:1- 5:0+');
  assert.equal(await isOff('rowsFold'), true);
  await use('rowsOpen');
  assert.equal(await rowsOf(), '2:1 3:1 4:1');
  await use('rowsUngroup');
  assert.equal(await rowsOf(), '');
});

test('columns do the same', async () => {
  await write('data', NUMBERS);
  await groups('B2:C4');
  await use('columnsGroup');
  assert.equal(await columnsOf(), '2:1 3:1');
  await use('columnsFold');
  assert.equal(await columnsOf(), '2:1- 3:1- 4:0+');
  await use('columnsOpen');
  assert.equal(await columnsOf(), '2:1 3:1');
  await use('columnsUngroup');
  assert.equal(await columnsOf(), '');
  assert.equal(await rowsOf(), '');
});

test('a group in a group: the inner one folds first', async () => {
  await write('data', NUMBERS);
  await groups('A2:A7');
  await use('rowsGroup');
  await button('मेनू बंद करें').tap();
  await groups('A3:A4');
  await use('rowsGroup');
  assert.equal(await rowsOf(), '2:1 3:2 4:2 5:1 6:1 7:1');
  await use('rowsFold');
  assert.equal(await rowsOf(), '2:1 3:2- 4:2- 5:1+ 6:1 7:1');
  await use('rowsFold');
  assert.equal(await rowsOf(), '2:1- 3:2- 4:2- 5:1-+ 6:1- 7:1- 8:0+');
  await button('मेनू बंद करें').tap();
  await groups('A8');
  await use('rowsOpen');
  assert.equal(await rowsOf(), '2:1 3:2- 4:2- 5:1+ 6:1 7:1', 'the inner one stays folded');
});

test('all groups at once, down to a level', async () => {
  await write('data', NUMBERS);
  await groups('A2:A7');
  await use('rowsGroup');
  await button('मेनू बंद करें').tap();
  await groups('A3:A4');
  await use('rowsGroup');
  assert.equal(await inMenu('columnsLevel').count(), 0);
  assert.equal(await valueOf('rowsLevel'), 'सब खुले');
  await pick('rowsLevel', 'rowsLevel-1');
  assert.equal(await valueOf('rowsLevel'), 'सब सिमटे');
  assert.equal(await rowsOf(), '2:1- 3:2- 4:2- 5:1- 6:1- 7:1- 8:0+');
  await pick('rowsLevel', 'rowsLevel-2');
  assert.equal(await valueOf('rowsLevel'), 'स्तर 2 तक');
  assert.equal(await rowsOf(), '2:1 3:2- 4:2- 5:1+ 6:1 7:1');
  await pick('rowsLevel', 'rowsLevel-3');
  assert.equal(await rowsOf(), '2:1 3:2 4:2 5:1 6:1 7:1');
});

test('columns have levels, too', async () => {
  await write('data', NUMBERS);
  await groups('B2:C4');
  await use('columnsGroup');
  await pick('columnsLevel', 'columnsLevel-1');
  assert.equal(await columnsOf(), '2:1- 3:1- 4:0+');
});

test('several places are grouped in one step, and one step back takes all of it away', async () => {
  await write('data', NUMBERS);
  await groups('A2:A3,A5:A6,B6:B7');
  assert.equal((await headings())[0], 'पंक्तियाँ 2–3, 5–7');
  await use('rowsGroup');
  assert.equal(await rowsOf(), '2:1 3:1 5:1 6:1 7:1');
  await use('rowsFold');
  assert.equal(await rowsOf(), '2:1- 3:1- 4:0+ 5:1- 6:1- 7:1- 8:0+');
  await undo();
  assert.equal(await rowsOf(), '2:1 3:1 5:1 6:1 7:1');
  await undo();
  assert.equal(await rowsOf(), '');
});

test('rows of a folded group are seen again when the group goes', async () => {
  await write('data', NUMBERS);
  await groups('A2:A4');
  await use('rowsGroup', 'rowsFold', 'rowsUngroup');
  assert.equal(await rowsOf(), '');
});

test('the sums can stand above their group, and left of it', async () => {
  await write('data', NUMBERS);
  await groups('B3:B4');
  assert.equal(await isOn('sumsBelow'), true);
  assert.equal(await isOn('sumsRight'), true);
  await use('sumsBelow', 'sumsRight', 'rowsGroup', 'columnsGroup', 'rowsFold');
  const xml = await saved();
  assert.match(xml, /<outlinePr [^>]*summaryBelow="0"/);
  assert.match(xml, /<outlinePr [^>]*summaryRight="0"/);
  assert.equal(await rowsOf(xml), '2:0+ 3:1- 4:1-');
  await use('columnsFold');
  assert.equal(await columnsOf(), '1:0+ 2:1-');
  await undo();
  await undo();
  await undo();
  await undo();
  await undo();
  assert.deepEqual([await isOn('sumsBelow'), await isOn('sumsRight')], [false, true]);
  await undo();
  assert.deepEqual([await isOn('sumsBelow'), await isOn('sumsRight')], [true, true]);
});

test('all groups go at once', async () => {
  await write('data', NUMBERS);
  await groups('B2:C4');
  assert.equal(await isOff('groupsClear'), true);
  await use('rowsGroup', 'columnsGroup', 'rowsFold', 'groupsClear');
  const xml = await saved();
  assert.equal(await rowsOf(xml), '');
  assert.equal(await columnsOf(xml), '');
  assert.equal(await isOff('groupsClear'), true);
});

test('a whole column makes no group of rows, and a whole row none of columns', async () => {
  await write('data', NUMBERS);
  await groups('B:C');
  assert.deepEqual([await isOff('rowsGroup'), await isOff('columnsGroup')], [true, false]);
  await inMenu('rowsGroup').tap({ force: true });
  await message('पंक्तियाँ चुनें');
  await use('columnsGroup');
  assert.equal(await columnsOf(), '2:1 3:1');
  await button('मेनू बंद करें').tap();
  await groups('4:4');
  assert.deepEqual([await isOff('rowsGroup'), await isOff('columnsGroup')], [false, true]);
  assert.equal((await headings())[0], 'पंक्ति 4');
});

test('a finger on the margin folds a group and opens it, also when it is not exact', async () => {
  await write('data', NUMBERS);
  await groups('A2:A4');
  await use('rowsGroup');
  await button('मेनू बंद करें').tap();
  const place = async () => { const [left, top, , bottom] = await boxOf(0, 4), edge = await page.evaluate(() => document.getElementById('holder').getBoundingClientRect().left); return [edge + 4, (top + bottom) / 2, left]; };
  const [x, y] = await place();
  await phone.tap(x, y);
  await phone.wait(300);
  assert.equal(await rowsOf(), '2:1- 3:1- 4:1- 5:0+');
  const [, now] = await place();
  await phone.tap(x + 20, now + 6);
  await phone.wait(300);
  assert.equal(await rowsOf(), '2:1 3:1 4:1');
});

test('the numbers of the levels at the edge are for a finger, too', async () => {
  await write('data', NUMBERS);
  await groups('A2:A4');
  await use('rowsGroup');
  await button('मेनू बंद करें').tap();
  const [, top] = await boxOf(0, 0), edge = await page.evaluate(() => document.getElementById('holder').getBoundingClientRect().left);
  await phone.tap(edge + 4, top - 12);
  await phone.wait(300);
  assert.equal(await rowsOf(), '2:1- 3:1- 4:1- 5:0+');
});

test('the file says how deep its groups go, for the buttons at the edge in Excel', async () => {
  await write('data', NUMBERS);
  await groups('B2:C4');
  await use('rowsGroup', 'columnsGroup', 'rowsGroup');
  const about = async () => (await saved()).match(/<sheetFormatPr [^>]*>/)[0];
  assert.match(await about(), /outlineLevelRow="2"/);
  assert.match(await about(), /outlineLevelCol="1"/);
  await use('groupsClear');
  assert.doesNotMatch(await about(), /outlineLevel(Row|Col)="[1-9]"/);
});

// ---- all of it ----

test('every part of the page has a test', async () => {
  await write('data', NUMBERS);
  await groups('B2:C4');
  await use('rowsGroup', 'columnsGroup');
  assert.deepEqual(await untested('#menu'), []);
});
