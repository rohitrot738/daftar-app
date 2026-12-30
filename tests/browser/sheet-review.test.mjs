// The menu "review" of sheets: comments on cells. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, choose as chooseInPopup, enter, fill, inMenu, message, newestFile, offers, oneEditor, openFile, openMenu, page, phone, saveFile, untested, use, valueOf } from '../support/app.mjs';
import { cellAt, choose, chosen, file, fillIn, isOff, isOn, undo, write } from '../support/menu-cell.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('cell');

const lines = (id) => page.locator(`#menu [data-tool^="${id}"]`);
const words = (id) => lines(id).evaluateAll((all) => all.map(({ innerText }) => innerText.split(/\n+/).map((text) => text.trim()).filter(Boolean)));
const attribute = (tag, name) => tag.match(new RegExp(`\\s${name}="([^"]*)"`))?.[1];

/** The comments of a sheet in the saved file: {cell, by, text, to: the text that it answers, done}. Like Excel, the converter puts one more line end behind each text. */
const comments = async (sheet) => commentsOf(await file(), sheet);
function commentsOf(bytes, sheet = 1) {
  const { names, xml } = unzip(bytes), rels = `xl/worksheets/_rels/sheet${sheet}.xml.rels`;
  const part = names.includes(rels) && xml(rels).match(/threadedComments\/[^"]+/)?.[0];
  if (!part) return [];
  const people = Object.fromEntries([...xml(names.find((name) => /^xl\/persons\//.test(name))).matchAll(/<person\s[^>]*>/g)].map(([tag]) => [attribute(tag, 'id'), attribute(tag, 'displayName')]));
  const all = [...xml(`xl/${part}`).matchAll(/(<threadedComment\s[^>]*>)(.*?)<\/threadedComment>/gs)].map(([, tag, inside]) => ({
    id: attribute(tag, 'id'), parent: attribute(tag, 'parentId'), cell: attribute(tag, 'ref'), by: people[attribute(tag, 'personId')], text: inside.match(/<text[^>]*>([^<]*)/)[1].replaceAll('&#xA;', '\n').replace(/\n$/, ''), done: attribute(tag, 'done') === '1',
  }));
  return all.map(({ id, parent, ...one }) => ({ ...one, to: all.find((other) => other.id === parent)?.text }));
}
const said = async (sheet) => (await comments(sheet)).map(({ cell, text }) => `${cell} ${text}`);

async function comment(cell, text) {
  if (cell) {
    await choose(cell);
    if (!await page.locator('#menu').isVisible()) await openMenu('review');
  }
  await use('commentNew');
  await fill('commentText', text);
  await use('commentMake');
  await phone.wait(100);
}
const DATA = { A1: 'शहर\tकितने\nपटना\t12\nगया\t7\nदिल्ली\t30' };

test('a comment on the chosen cell, with the name that the person gives once', async () => {
  await write('review', DATA);
  await comment('B2', 'बिना नाम');
  assert.deepEqual(await comments(), [{ cell: 'B2', by: 'लेखक', text: 'बिना नाम', done: false, to: undefined }]);
  await choose('B3');
  await use('commentNew');
  assert.equal(await isOff('commentMake'), true);
  await inMenu('commentMake').tap({ force: true });
  await message('पहले टिप्पणी लिखें।');
  await fill('commentText', 'यह ठीक है?\nहाँ');
  await fill('writerName', 'राम शर्मा');
  await use('commentMake');
  assert.deepEqual((await comments())[1], { cell: 'B3', by: 'राम शर्मा', text: 'यह ठीक है?\nहाँ', done: false, to: undefined });
  await enter('writerName', 'सीता');
  await comment('B4', 'तीसरी');
  assert.deepEqual((await comments()).map(({ by }) => by), ['लेखक', 'राम शर्मा', 'सीता']);
  await enter('writerName', '');
});

test('a cell has one comment: the button leads to it, and the answer goes there', async () => {
  await write('review', DATA);
  await comment('B2', 'सही है?');
  await use('commentNew');
  assert.deepEqual((await words('said-')).map(([, text]) => text), ['सही है?']);
  assert.match(await page.locator('#menu .note').first().innerText(), /B2.*12/, 'what it is about');
  assert.equal(await isOff('answerMake'), true);
  await fill('answerText', 'हाँ');
  await use('answerMake');
  await fill('answerText', 'पक्का');
  await use('answerMake');
  assert.deepEqual((await words('said-')).map(([, text]) => text), ['सही है?', 'हाँ', 'पक्का']);
  await use('commentDone');
  assert.equal(await isOn('commentDone'), true);
  assert.deepEqual((await comments()).map(({ text, to, done }) => [text, to, done]), [['सही है?', undefined, true], ['हाँ', 'सही है?', false], ['पक्का', 'सही है?', false]]);
  await use('commentDone');
  assert.equal((await comments())[0].done, false);
});

test('a comment and an answer get other words, and an answer goes', async () => {
  await write('review', DATA);
  await comment('B2', 'सही है?');
  await use('commentNew');
  await fill('answerText', 'हाँ');
  await use('answerMake', 'said-0');
  assert.equal(await valueOf('saidText'), 'सही है?');
  await fill('saidText', 'क्या यह सही है?');
  await use('saidChange', 'said-1');
  await fill('saidText', 'नहीं');
  await use('saidChange');
  assert.deepEqual(await said(), ['B2 क्या यह सही है?', 'B2 नहीं']);
  await use('said-1', 'saidRemove');
  assert.deepEqual(await said(), ['B2 क्या यह सही है?']);
  await undo();
  assert.deepEqual(await said(), ['B2 क्या यह सही है?', 'B2 नहीं']);
});

test('all comments in the order of the sheets, and a tap goes to the cell of one', async () => {
  await write('review', DATA);
  await comment('B4', 'नीचे');
  await comment('A2', 'ऊपर');
  await comment('B2', 'बीच में');
  await page.evaluate(() => window.Asc.editor.asc_addWorksheet('Bill'));
  await fillIn({ C3: '5' });
  await comment('C3', 'दूसरी शीट');
  assert.equal(await valueOf('comments'), '4');
  await use('comments');
  assert.deepEqual((await words('comment-')).map((one) => one.at(-1)), ['ऊपर', 'बीच में', 'नीचे', 'दूसरी शीट']);
  await use('comment-2');
  assert.equal(await chosen(), 'B4');
  assert.equal(await page.evaluate(() => window.Asc.editor.asc_getWorksheetName(window.Asc.editor.asc_getActiveWorksheetIndex())), 'Sheet1');
  assert.deepEqual([await said(1), await said(2)], [['A2 ऊपर', 'B2 बीच में', 'B4 नीचे'], ['C3 दूसरी शीट']]);
});

test('from one comment to the next and to the one before', async () => {
  await write('review', DATA);
  for (const cell of ['A2', 'B2', 'B4']) await comment(cell, cell);
  await choose('A3');
  const here = async () => (await words('said-'))[0][1];
  await use('commentNext');
  assert.equal(await here(), 'B4');
  await use('commentNext');
  assert.equal(await here(), 'A2', 'after the last one the first');
  await use('commentPrevious', 'commentPrevious');
  assert.deepEqual([await here(), await chosen()], ['B2', 'B2']);
  await back();
  await use('commentNext');
  assert.equal(await here(), 'B4', 'the one of this cell is not the next one');
  await back();
  await use('commentPrevious');
  assert.equal(await here(), 'B2');
});

test('a comment goes with its answers and comes back with undo', async () => {
  await write('review', DATA);
  await comment('B2', 'सही है?');
  await use('commentNew');
  await fill('answerText', 'हाँ');
  await use('answerMake', 'commentRemove');
  assert.deepEqual(await comments(), []);
  assert.equal(await isOff('comments'), true);
  await undo();
  assert.deepEqual(await said(), ['B2 सही है?', 'B2 हाँ']);
});

test('all are done, and all go, on every sheet and each in one step', async () => {
  await write('review', DATA);
  await comment('B2', 'एक');
  await comment('B3', 'दो');
  await page.evaluate(() => window.Asc.editor.asc_addWorksheet('Bill'));
  await comment('A1', 'तीन');
  await use('commentsDone');
  assert.deepEqual([...await comments(1), ...await comments(2)].map(({ done }) => done), [true, true, true]);
  await undo();
  assert.deepEqual([...await comments(1), ...await comments(2)].map(({ done }) => done), [false, false, false]);
  await use('commentsRemove');
  assert.deepEqual([await said(1), await said(2)], [[], []]);
  await undo();
  assert.deepEqual([await said(1), await said(2)], [['B2 एक', 'B3 दो'], ['A1 तीन']]);
});

test('the menu beside a cell opens its comment', async () => {
  await write('review', DATA);
  await comment('B2', 'सही है?');
  await button('मेनू बंद करें').tap();
  const [there, other] = [await cellAt('B2'), await cellAt('B3')];
  await phone.tap(...other);
  assert.equal((await offers()).includes('टिप्पणी'), false);
  await phone.tap(...there);
  assert.equal((await offers()).includes('टिप्पणी'), true, 'at once, so that it is seen');
  await chooseInPopup('comment');
  assert.deepEqual((await words('said-')).map(([, text]) => text), ['सही है?']);
});

test('before a file goes to somebody else its comments can be taken out', async () => {
  await write('review', DATA);
  await comment('B2', 'सही है?');
  await button('मेनू बंद करें').tap();
  await openMenu('file');
  await use('fileInspect');
  assert.equal(await valueOf('inspectComments'), '1');
  await use('inspectComments');
  assert.equal(await isOff('inspectComments'), true);
  assert.deepEqual(await comments(), []);
});

test('every part for comments has a test', async () => {
  await write('review', DATA);
  const elsewhere = ['protectSheet', 'cellLocked', 'formulasHidden', 'openCells', 'protectBook']; // sheet-protection.test.mjs
  assert.deepEqual((await untested('#menu')).filter((id) => !elsewhere.includes(id)), []);
  await comment('B2', 'एक');
  await use('commentNew');
  assert.deepEqual(await untested('#menu'), []);
});

test('comments, answers and what is done are there again when the file is opened', async () => {
  await write('review', DATA);
  await comment('B2', 'सही है?\nबताओ');
  await use('commentNew');
  await fill('answerText', 'हाँ');
  await use('answerMake', 'commentDone');
  const before = await comments();
  await openFile('cell', await phone.addFile('comments.xlsx', await newestFile()));
  await openMenu('review');
  await choose('B2');
  await use('commentNew');
  assert.deepEqual((await words('said-')).map(([, ...text]) => text), [['सही है?', 'बताओ'], ['हाँ']]);
  assert.equal(await isOn('commentDone'), true);
  await fill('answerText', 'और');
  await use('answerMake');
  await saveFile();
  assert.deepEqual((await commentsOf(await newestFile())), [...before, { ...before[1], text: 'और' }]);
});
