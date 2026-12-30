// A sum for each part of a list, like one for each town, and one for all of it: rows with SUBTOTAL that the app puts between the others, in groups that fold.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { choose, file, inFile, isOff, isOn, look, pick, saved, undo, write } from '../support/menu-cell.mjs';

oneEditor('cell');

const TOWNS = { A1: 'शहर\tमाल\tकितने\tदाम\nपटना\tआम\t2\t10\nपटना\tसेब\t3\t20\nदिल्ली\tआम\t4\t30\nदिल्ली\tसेब\t5\t40\nदिल्ली\tसेब\t6\t50' };
/** The rows of the sheet, their cells side by side, and behind them the level of their group. */
async function rows() {
  const cells = await inFile(), xml = await saved(), levels = {};
  for (const [, tag] of xml.matchAll(/<row ([^>]*)>/g)) levels[tag.match(/\br="(\d+)"/)[1]] = Number(tag.match(/outlineLevel="(\d)"/)?.[1] ?? 0);
  const last = Math.max(0, ...Object.keys(cells).map((cell) => Number(cell.match(/\d+/)[0])));
  return Array.from({ length: last }, (_, i) => `${['A', 'B', 'C', 'D', 'E'].map((column) => cells[column + (i + 1)] ?? '').join('|').replace(/\|+$/, '')} ${levels[i + 1] ?? 0}`);
}
const subtotals = async (cell = 'A2') => { await choose(cell); await openMenu('data'); await use('subtotals'); };

test('one touch: a sum below each town, and one below all', async () => {
  await write('data', TOWNS);
  await subtotals();
  assert.equal(await valueOf('sumsBy'), 'शहर');
  assert.equal(await valueOf('sumsHow'), 'जोड़');
  assert.deepEqual([await isOn('sumsOf-0'), await isOn('sumsOf-2'), await isOn('sumsOf-3')], [false, false, true]);
  assert.equal(await isOn('sumsSort'), false, 'the towns are together already');
  assert.equal(await inMenu('sumsReplace').count(), 0);
  await use('sumsMake');
  assert.deepEqual(await rows(), [
    'शहर|माल|कितने|दाम 0', 'पटना|आम|2|10 2', 'पटना|सेब|3|20 2', 'पटना का जोड़|||=SUBTOTAL(9,D2:D3) 1',
    'दिल्ली|आम|4|30 2', 'दिल्ली|सेब|5|40 2', 'दिल्ली|सेब|6|50 2', 'दिल्ली का जोड़|||=SUBTOTAL(9,D5:D7) 1', 'कुल जोड़|||=SUBTOTAL(9,D2:D8) 0',
  ]);
  assert.equal(await page.evaluate(() => { const sheet = inside.Asc.editor.wbModel.getActiveWs(); return [4, 8, 9].map((row) => sheet.getCell3(row - 1, 3).getValue()).join(); }), '30,120,150');
  assert.match((await look('A4')).font, /<b\b/);
  assert.match((await look('D9')).font, /<b\b/);
  assert.doesNotMatch((await look('D7')).font, /<b\b/);
  await undo();
  assert.deepEqual((await rows()).length, 6, 'one step back');
});

test('another function for several columns, above the parts', async () => {
  await write('data', TOWNS);
  await subtotals();
  await pick('sumsHow', 'sumsHow-average');
  await use('sumsOf-2', 'sumsUnder', 'sumsMake');
  assert.deepEqual(await rows(), [
    'शहर|माल|कितने|दाम 0', 'सब: औसत||=SUBTOTAL(1,C3:C9)|=SUBTOTAL(1,D3:D9) 0', 'पटना: औसत||=SUBTOTAL(1,C4:C5)|=SUBTOTAL(1,D4:D5) 1', 'पटना|आम|2|10 2', 'पटना|सेब|3|20 2',
    'दिल्ली: औसत||=SUBTOTAL(1,C7:C9)|=SUBTOTAL(1,D7:D9) 1', 'दिल्ली|आम|4|30 2', 'दिल्ली|सेब|5|40 2', 'दिल्ली|सेब|6|50 2',
  ]);
  assert.match(await saved(), /summaryBelow="0"/);
  assert.match((await look('A2')).font, /<b\b/);
});

test('what is not together is put in order first', async () => {
  await write('data', TOWNS);
  await subtotals();
  await pick('sumsBy', 'sumsBy-1');
  assert.equal(await isOn('sumsSort'), true);
  await use('sumsMake');
  assert.deepEqual((await rows()).map((row) => row.split('|')[1]), ['माल', 'आम', 'आम', 'आम का जोड़', 'सेब', 'सेब', 'सेब', 'सेब का जोड़', 'कुल जोड़ 0'].map((text, i) => (i === 8 ? 'कुल जोड़' : text)));
});

test('without that every place where the word changes gets its own sum', async () => {
  await write('data', TOWNS);
  await subtotals();
  await pick('sumsBy', 'sumsBy-1');
  await use('sumsSort', 'sumsMake');
  assert.deepEqual((await rows()).map((row) => row.split('|')[1]).filter((text) => /जोड़/.test(text)), ['आम का जोड़', 'सेब का जोड़', 'आम का जोड़', 'सेब का जोड़', 'कुल जोड़']);
});

test('new sums take the place of the old ones, or stand inside them', async () => {
  await write('data', TOWNS);
  await subtotals();
  await use('sumsMake');
  await subtotals();
  assert.equal(await isOn('sumsReplace'), true);
  await pick('sumsHow', 'sumsHow-count');
  await use('sumsMake');
  let found = await rows();
  assert.equal(found.length, 9);
  assert.equal(found[3], 'पटना: गिनती|||=SUBTOTAL(3,D2:D3) 1');
  await subtotals();
  await use('sumsReplace');
  await pick('sumsBy', 'sumsBy-1');
  await pick('sumsHow', 'sumsHow-count');
  await use('sumsMake');
  found = await rows();
  assert.deepEqual(found, [
    'शहर|माल|कितने|दाम 0', 'पटना|आम|2|10 3', '|आम: गिनती||=SUBTOTAL(3,D2:D2) 2', 'पटना|सेब|3|20 3', '|सेब: गिनती||=SUBTOTAL(3,D4:D4) 2', 'पटना: गिनती|||=SUBTOTAL(3,D2:D4) 1',
    'दिल्ली|आम|4|30 3', '|आम: गिनती||=SUBTOTAL(3,D7:D7) 2', 'दिल्ली|सेब|5|40 3', 'दिल्ली|सेब|6|50 3', '|सेब: गिनती||=SUBTOTAL(3,D9:D10) 2', 'दिल्ली: गिनती|||=SUBTOTAL(3,D7:D10) 1', 'सब: गिनती|||=SUBTOTAL(3,D2:D12) 0',
  ]);
});

test('all sums go again, and their groups with them', async () => {
  await write('data', TOWNS);
  const before = await rows();
  await subtotals();
  assert.equal(await isOff('sumsRemove'), true);
  await use('sumsMake');
  await subtotals('D5');
  await use('sumsRemove');
  assert.deepEqual(await rows(), before);
  await undo();
  assert.equal((await rows()).length, 9);
});

test('what stands below the list goes down and is not lost', async () => {
  await write('data', { ...TOWNS, A8: 'नोट', D8: '=D6*2' });
  await subtotals();
  await use('sumsMake');
  const cells = await inFile();
  assert.deepEqual([cells.A9, cells.A11, cells.D11], ['कुल जोड़', 'नोट', '=D7*2']);
});

test('comments, shapes, checks and ends of pages below go down with their rows', async () => {
  await write('data', TOWNS);
  await page.evaluate(() => {
    const { editor: api } = window.Asc, comment = new window.Asc.asc_CCommentData(null);
    api.asc_findCell('A10');
    comment.asc_putText('नीचे'); comment.asc_putDocumentFlag(false);
    api.asc_addComment(comment);
    window.Daftar.addPageBreak(api);
    window.Daftar.addShape(api, 'rect');
  });
  const where = () => page.evaluate(() => {
    const { wbModel, wb } = inside.Asc.editor, sheet = wbModel.getActiveWs(), [drawing] = wb.getWorksheet().objectRender.getDrawingObjects();
    return { comment: sheet.aComments[0].nRow, end: sheet.rowBreaks.breaks[0].id, drawing: drawing.from.row };
  });
  const before = await where();
  await subtotals();
  await use('sumsMake');
  const after = await where();
  assert.deepEqual([after.comment - before.comment, after.end - before.end], [3, 3]);
  assert.ok(after.drawing > before.drawing, JSON.stringify([before, after]));
});

test('numbers keep their look in the sums, and a count is a plain number', async () => {
  await write('data', TOWNS);
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_findCell('D2:D6'); api.asc_setCellFormat('0.00'); });
  await subtotals();
  await use('sumsMake');
  const { format } = await look('D2');
  assert.deepEqual([(await look('D4')).format, (await look('D9')).format], [format, format]);
  await subtotals();
  await pick('sumsHow', 'sumsHow-count');
  await use('sumsMake');
  assert.notEqual((await look('D4')).format, format);
});

test('each part begins on a new page when that is wanted', async () => {
  await write('data', TOWNS);
  await subtotals();
  await use('sumsBreaks', 'sumsMake');
  const breaks = async () => [...(await saved()).matchAll(/<brk [^>]*?id="(\d+)"/g)].map(([, id]) => id);
  assert.deepEqual(await breaks(), ['4']);
  await subtotals();
  await use('sumsRemove');
  assert.deepEqual(await breaks(), []);
});

test('a list without names of its columns, and one with an empty place', async () => {
  await write('data', { A1: 'क\t1\nक\t2\n\t3\nख\t4' });
  await subtotals('A1');
  assert.equal(await isOn('sortHeader'), false);
  assert.equal(await valueOf('sumsBy'), 'कॉलम A');
  await use('sumsMake');
  assert.deepEqual(await rows(), ['क|1 2', 'क|2 2', 'क का जोड़|=SUBTOTAL(9,B1:B2) 1', '|3 2', '(ख़ाली) का जोड़|=SUBTOTAL(9,B4:B4) 1', 'ख|4 2', 'ख का जोड़|=SUBTOTAL(9,B6:B6) 1', 'कुल जोड़|=SUBTOTAL(9,B1:B7) 0']);
});

test('a table, hidden rows of a filter and an empty place say what to do instead', async () => {
  await write('data', TOWNS);
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_findCell('A1:D6'); api.asc_addAutoFilter('TableStyleMedium2', api.asc_getAddFormatTableOptions()); });
  await subtotals();
  assert.match(await page.locator('#menu .note').innerText(), /टेबल/);
  assert.equal(await inMenu('sumsMake').count(), 0);
  await write('data', TOWNS);
  await subtotals('F20');
  assert.match(await page.locator('#menu .note').innerText(), /कुछ नहीं लिखा/);
  await write('data', TOWNS);
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_findCell('A1:D6'); api.asc_addAutoFilter(); inside.Asc.editor.wb.getWorksheet().model.setRowHidden(true, 3, 3); });
  await subtotals();
  assert.match(await page.locator('#menu .note').innerText(), /फ़िल्टर|छिपी/);
});

test('nothing is made while no column is chosen', async () => {
  await write('data', TOWNS);
  await subtotals();
  await use('sumsOf-3');
  assert.equal(await isOff('sumsMake'), true);
  await inMenu('sumsMake').tap({ force: true });
  await message('कॉलम चुनें');
});

test('a long list does not take long', async () => {
  await write('data', { A1: Array.from({ length: 2000 }, (_, i) => `${Math.floor(i / 5)}\t${i}`).join('\n') });
  await subtotals('A1');
  const began = Date.now();
  await use('sumsMake');
  await phone.wait(50);
  const took = Date.now() - began;
  assert.equal(await page.evaluate(() => inside.Asc.editor.wbModel.getActiveWs().getCell3(2400, 1).getValue()), String(1999 * 1000));
  assert.ok(took < 15000, `${took} ms`);
});

test('every part of the page has a test', async () => {
  await write('data', TOWNS);
  await subtotals();
  await use('sumsMake');
  await subtotals();
  assert.deepEqual((await untested('#menu')).filter((id) => !/^sumsOf-|^sortHeader$/.test(id)), []);
  await use('sumsHow');
  assert.ok((await untested('#menu')).every((id) => /^sumsHow-/.test(id)));
});
