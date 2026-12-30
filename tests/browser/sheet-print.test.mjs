// The menu "page layout" of a sheet. What it does is read from the saved file, and from the PDF by another program (poppler).
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { back, button, enter, fill, inMenu, message, oneEditor, openFile, openMenu, page, phone, ready, says, untested, use, valueOf } from '../support/app.mjs';
import { choose, choosePhoto, chosen, file, fillIn, isOff, isOn, pick, pull, saved, undo, write as writeIn } from '../support/menu-cell.mjs';

oneEditor('cell');
const folder = mkdtempSync(join(tmpdir(), 'daftar-print-'));
let count = 0; // of the PDFs made
after(() => rmSync(folder, { recursive: true }));

const MENU = 'pageLayout';
const write = (values) => writeIn(MENU, values);
const attributes = (tag) => tag && Object.fromEntries([...tag.matchAll(/\s([\w:]+)="([^"]*)"/g)].map(([, key, value]) => [key, isNaN(value) ? value : Number(value)]));
/** The attributes of an element of the first sheet in the saved file, or undefined. */
const look = async (name, part) => attributes((await saved(part)).match(new RegExp(`<${name}\\s[^>]*>`))?.[0]);
/** What a name like Print_Area stands for in the saved file. */
const named = async (name) => (await saved('workbook')).match(new RegExp(`<definedName [^>]*name="_xlnm\\.${name}"[^>]*>([^<]*)<`))?.[1].replaceAll('&apos;', "'");
const near = (value, wanted, name = '') => assert.ok(Math.abs(value - wanted) < 0.01, `${name} ${value}, not ${wanted}`);
const inch = (cm) => cm / 2.54;
const closed = async () => { if (await page.locator('#menu').isVisible()) await button('मेनू बंद करें').tap(); };
/** Numbers in as many rows and columns: 'r1c1', 'r1c2' … */
const table = (rows, columns) => ({ A1: Array.from({ length: rows }, (_, r) => Array.from({ length: columns }, (_, c) => `r${r + 1}c${c + 1}`).join('\t')).join('\n') });

/** The pages as they are printed: {pages: [text], size: [width, height] in mm of the first one, words: [{text, x, y, page}] in mm, colours()}. */
async function printed() {
  await closed();
  await page.evaluate(() => { delete window.daftarSent; });
  await page.locator('#file').tap();
  await button('PDF भेजें').tap();
  await page.waitForFunction(() => window.daftarSent);
  await page.getByRole('dialog').waitFor({ state: 'detached' });
  const path = join(folder, `${++count}.pdf`), MM = 25.4 / 72;
  writeFileSync(path, Buffer.from(await page.evaluate(() => window.daftarSent.bytes.toBase64()), 'base64'));
  const read = (...command) => execFileSync(command[0], command.slice(1), { encoding: 'utf8', maxBuffer: 1e8 });
  const [, width, height] = read('pdfinfo', path).match(/Page size:\s+([\d.]+) x ([\d.]+)/);
  const words = read('pdftotext', '-bbox', path, '-').split('<page ').slice(1).flatMap((xml, i) => [...xml.matchAll(/xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">([^<]*)</g)]
    .map(([, x, y, right, bottom, text]) => ({ text, x: x * MM, y: y * MM, right: right * MM, bottom: bottom * MM, page: i + 1 })));
  return { path, pages: read('pdftotext', '-layout', path, '-').split('\f').slice(0, -1), size: [width * MM, height * MM], words };
}
/** The colours of the first page of the PDF, as 'r,g,b', and how many dots have them. */
function coloursOf({ path }) {
  const picture = execFileSync('pdftoppm', ['-r', '50', '-l', '1', path], { maxBuffer: 1e8 });
  const [head] = picture.toString('latin1').match(/^P6\s+\d+\s+\d+\s+255\s/), found = new Map();
  for (let at = head.length; at < picture.length; at += 3) {
    const colour = `${picture[at]},${picture[at + 1]},${picture[at + 2]}`;
    found.set(colour, (found.get(colour) ?? 0) + 1);
  }
  return found;
}
const whiteOf = (pdf) => coloursOf(pdf).get('255,255,255');

// ---- the pages ----

test('margins: the usual ones, their name, and one step to undo', async () => {
  await write({ A1: 'a' });
  assert.equal(await valueOf('margins'), 'सामान्य');
  await pick('margins', 'margins-wide');
  assert.equal(await valueOf('margins'), 'चौड़े');
  const wide = await look('pageMargins');
  for (const side of ['left', 'right', 'top', 'bottom']) near(wide[side], 1, side);
  near(wide.header, 0.5);
  near(wide.footer, 0.5);
  await openMenu(MENU);
  await undo();
  assert.equal(await valueOf('margins'), 'सामान्य');
  const usual = await look('pageMargins');
  near(usual.left, 0.7);
  near(usual.top, 0.75);
  near(usual.header, 0.3);
});

test('margins of one\'s own, and the table in the middle of the page', async () => {
  await write({ A1: 'middle' });
  await use('marginsOwn');
  for (const [id, value] of [['marginTop', '3'], ['marginBottom', '2.5'], ['marginLeft', '4'], ['marginRight', '2'], ['headerTop', '1'], ['headerBottom', '1.25']]) await enter(id, value);
  await use('middleAcross', 'middleDown');
  assert.ok(await isOn('middleAcross') && await isOn('middleDown'));
  await back();
  assert.equal(await valueOf('margins'), 'अपना');
  const now = await look('pageMargins');
  for (const [side, cm] of Object.entries({ top: 3, bottom: 2.5, left: 4, right: 2, header: 1, footer: 1.25 })) near(now[side], inch(cm), side);
  const { horizontalCentered, verticalCentered } = await look('printOptions');
  assert.deepEqual([horizontalCentered, verticalCentered], [1, 1]);
  const { words: [word], size: [width, height] } = await printed();
  assert.ok(word.x > 4 + width * 0.3 && word.x < width * 0.7 && word.y > height * 0.35 && word.y < height * 0.65, JSON.stringify([word, width, height]));
});

test('the page lies on its side, and has another size', async () => {
  await write({ A1: 'a' });
  assert.ok(await isOn('upright'));
  await use('sideways');
  assert.ok(await isOn('sideways'));
  assert.equal((await look('pageSetup')).orientation, 'landscape');
  await openMenu(MENU);
  assert.equal(await valueOf('pageSize'), 'A4');
  await pick('pageSize', 'size-A5');
  assert.equal(await valueOf('pageSize'), 'A5');
  assert.equal((await look('pageSetup')).paperSize, 11);
  const { size: [width, height] } = await printed();
  assert.deepEqual([Math.round(width), Math.round(height)], [210, 148]);
  await openMenu(MENU);
  await use('upright');
  await pick('pageSize', 'size-Legal');
  assert.equal((await look('pageSetup')).paperSize, 5);
});

test('every size in the list is one that the file can keep', async () => {
  await write({ A1: 'a' });
  await use('pageSize');
  const ids = await page.locator('#menu [data-tool^="size-"]').evaluateAll((lines) => lines.map((line) => line.dataset.tool));
  assert.ok(ids.length > 12);
  await back();
  const numbers = new Set();
  for (const id of ids) {
    await openMenu(MENU);
    await pick('pageSize', id);
    numbers.add((await look('pageSetup')).paperSize);
  }
  assert.equal(numbers.size, ids.length, [...numbers].join());
});

test('only a part of the sheet goes on paper, and another part on a page of its own', async () => {
  await write(table(6, 4));
  assert.equal(await valueOf('printArea'), 'पूरी शीट');
  await choose('B2:C3');
  await use('printArea');
  assert.ok(await isOff('printAreaAdd') && await isOff('printAreaClear'));
  await use('printAreaSet');
  assert.equal(await valueOf('printAreaCells'), 'B2:C3');
  assert.match(await named('Print_Area'), /!\$B\$2:\$C\$3$/);
  let { pages } = await printed();
  assert.deepEqual(pages.map((text) => text.split(/\s+/).filter(Boolean)), [['r2c2', 'r2c3', 'r3c2', 'r3c3']]);
  await choose('A6');
  await openMenu(MENU);
  await use('printArea', 'printAreaAdd');
  ({ pages } = await printed());
  assert.deepEqual(pages.map((text) => text.split(/\s+/).filter(Boolean)), [['r2c2', 'r2c3', 'r3c2', 'r3c3'], ['r6c1']]);
  await openMenu(MENU);
  await use('printArea');
  await enter('printAreaCells', 'a1:b2');
  assert.match(await named('Print_Area'), /!\$A\$1:\$B\$2$/);
  await enter('printAreaCells', 'nothing');
  await message('ये सेल');
  assert.equal(await valueOf('printAreaCells'), 'A1:B2');
  await use('printAreaClear');
  assert.equal(await named('Print_Area'), undefined);
  await undo();
  assert.equal(await valueOf('printAreaCells'), 'A1:B2');
});

test('the finger chooses what goes on paper', async () => {
  await write(table(6, 4));
  await use('printArea');
  await inMenu('printAreaCells').getByRole('button', { name: 'शीट पर चुनें' }).tap();
  await pull([1, 1], [2, 3]);
  await inMenu('printAreaCells').getByRole('button', { name: 'शीट पर चुनें' }).tap();
  assert.match(await named('Print_Area'), /!\$B\$2:\$C\$4$/);
  assert.equal(await chosen(), 'A1');
});

test('the end of a page goes with its row and its column', async () => {
  await write(table(12, 6));
  const ends = async () => [...(await saved()).matchAll(/<brk [^>]*?id="(\d+)"/g)].map(([, id]) => id).join();
  const change = (cells, what, way) => page.evaluate(([cells, what, way]) => { const { editor: api } = window.Asc; api.asc_findCell(cells); api[what](way); }, [cells, what, way]);
  for (const cell of ['D5', 'A9']) {
    await choose(cell);
    await use('pageBreaks', 'break-add');
    await openMenu(MENU);
  }
  assert.equal(await ends(), '4,8,3');
  await change('A2:A3', 'asc_insertCells', 4);
  assert.equal(await ends(), '6,10,3');
  await change('B1', 'asc_insertCells', 3);
  assert.equal(await ends(), '6,10,4');
  await undo();
  await undo();
  assert.equal(await ends(), '4,8,3');
  await change('A2', 'asc_deleteCells', 4);
  assert.equal(await ends(), '3,7,3');
  await change('A6:A9', 'asc_deleteCells', 4);
  assert.equal(await ends(), '3,3', 'the one within them goes with them');
  await change('B1', 'asc_deleteCells', 3);
  assert.equal(await ends(), '3,2');
  await undo();
  await undo();
  assert.equal(await ends(), '3,7,3');
});

test('a page ends where the person wants it', async () => {
  await write(table(4, 3));
  await choose('B3');
  assert.equal(await valueOf('pageBreaks'), '');
  await use('pageBreaks', 'break-add');
  assert.match(await saved(), /<rowBreaks[^>]*>\s*<brk [^>]*id="2"[\s\S]*<colBreaks[^>]*>\s*<brk [^>]*id="1"/);
  assert.equal((await printed()).pages.length, 4);
  await openMenu(MENU);
  assert.equal(await valueOf('pageBreaks'), '2');
  await use('pageBreaks', 'break-remove');
  assert.doesNotMatch(await saved(), /<brk /);
  await openMenu(MENU);
  await choose('A2');
  await use('pageBreaks', 'break-add');
  await choose('A3');
  await use('pageBreaks', 'break-add');
  assert.equal(await valueOf('pageBreaks'), '2');
  await use('pageBreaks', 'break-reset');
  assert.equal(await valueOf('pageBreaks'), '');
  await use('pageBreaks');
  assert.ok(await isOff('break-remove') && await isOff('break-reset'));
  await back();
});

test('in the corner of the sheet no page can end', async () => {
  await write({ A1: 'a' });
  await use('pageBreaks');
  assert.ok(await isOff('break-add'));
  await back();
});

test('the first row and column stand on every page', async () => {
  await write(table(120, 14));
  await use('printTitles', 'titleFirstRow', 'titleFirstColumn');
  assert.deepEqual([await valueOf('titleRows'), await valueOf('titleColumns')], ['1:1', 'A:A']);
  assert.match(await named('Print_Titles'), /!\$A:\$A,.*!\$1:\$1$/);
  const { pages } = await printed();
  assert.ok(pages.length > 4, `${pages.length}`);
  for (const text of pages) assert.match(text, /^\s*r1c\d+/);
  assert.match(pages.at(-1), /r120c1\b/);
  await openMenu(MENU);
  await use('printTitles');
  await enter('titleRows', '2:3');
  await enter('titleColumns', '');
  assert.match(await named('Print_Titles'), /^[^,]*!\$2:\$3$/);
  await enter('titleRows', 'b4');
  assert.equal(await valueOf('titleRows'), '4:4');
  await enter('titleRows', 'xyz9999999');
  await message('ये सेल');
  assert.equal(await valueOf('titleRows'), '4:4');
  assert.ok(await isOff('titleFrozen'));
  await back();
  await page.evaluate(() => window.Asc.editor.asc_freezePane(window.Asc.c_oAscFrozenPaneAddType.firstRow));
  await use('printTitles', 'titleFrozen');
  assert.equal(await valueOf('titleRows'), '1:1');
  await back();
});

// ---- as large as the page ----

test('all columns on one page, all rows, or the whole sheet', async () => {
  await write(table(60, 16));
  assert.equal(await valueOf('fitPages'), 'जैसा है वैसा');
  const before = await printed();
  assert.ok(before.pages.length >= 4);
  await openMenu(MENU);
  await pick('fitPages', 'fit-columns');
  assert.equal(await valueOf('fitPages'), 'सब कॉलम एक पन्ने पर');
  assert.match(await saved(), /<pageSetUpPr[^>]*fitToPage="1"/);
  const { fitToHeight, fitToWidth = 1 } = await look('pageSetup');
  assert.deepEqual([fitToWidth, fitToHeight], [1, 0]);
  const columns = await printed();
  assert.match(columns.pages[0], /r1c1\b.*r1c16/);
  await openMenu(MENU);
  await pick('fitPages', 'fit-one');
  await saved();
  assert.equal((await printed()).pages.length, 1);
  await says('सेव है'); // to print is no change
  await openMenu(MENU);
  await pick('fitPages', 'fit-rows');
  assert.match((await printed()).pages[0], /r1c1\b[\s\S]*r60c1\b/);
  await openMenu(MENU);
  await pick('fitPages', 'fit-none');
  assert.doesNotMatch(await saved(), /fitToPage="1"/);
  assert.equal((await printed()).pages.length, before.pages.length);
});

test('as wide as two pages, and a size in percent', async () => {
  await write(table(60, 30));
  await enter('pagesAcross', '2');
  assert.equal(await valueOf('fitPages'), 'अपना');
  assert.equal((await look('pageSetup')).fitToWidth, 2);
  const { pages } = await printed();
  assert.match(pages.join('\n'), /r1c30/);
  const rows = pages.filter((text) => /r1c\d/.test(text));
  assert.equal(rows.length, 2);
  await openMenu(MENU);
  await enter('pagesDown', '3');
  assert.equal((await look('pageSetup')).fitToHeight, 3);
  await enter('printScale', '50');
  assert.equal((await look('pageSetup')).scale, 50);
  assert.doesNotMatch(await saved(), /fitToPage="1"/);
  assert.equal(await valueOf('pagesAcross'), '');
  await undo();
  assert.equal(await valueOf('pagesAcross'), '2');
});

// ---- what goes on paper ----

test('lines and the names of rows and columns on paper and on the screen', async () => {
  await write(table(3, 2));
  const plain = await printed();
  assert.doesNotMatch(plain.pages[0], /\bA\b/);
  await openMenu(MENU);
  assert.deepEqual([await isOn('gridShown'), await isOn('namesShown'), await isOn('gridPrinted'), await isOn('namesPrinted')], [true, true, false, false]);
  await use('gridPrinted', 'namesPrinted');
  const { gridLines, headings } = await look('printOptions');
  assert.deepEqual([gridLines, headings], [1, 1]);
  const now = await printed();
  assert.match(now.pages[0], /\bA\b\s+\bB\b/);
  assert.ok(whiteOf(now) < whiteOf(plain) - 300, `${whiteOf(now)} ${whiteOf(plain)}`);
  await openMenu(MENU);
  await use('gridShown', 'namesShown');
  const { showGridLines, showRowColHeaders } = await look('sheetView');
  assert.deepEqual([showGridLines, showRowColHeaders], [0, 0]);
  await use('gridShown', 'namesShown');
  assert.ok(await isOn('gridShown') && await isOn('namesShown'));
});

test('black and white', async () => {
  await write({ A1: 'red' });
  await page.evaluate(() => {
    const { editor: api, asc_CColor: Colour } = window.Asc;
    api.asc_setCellBackgroundColor(new Colour(255, 0, 0));
    api.asc_setCellTextColor(new Colour(0, 0, 255));
  });
  assert.ok(coloursOf(await printed()).has('255,0,0'));
  await openMenu(MENU);
  await use('blackPrinted');
  assert.equal((await look('pageSetup')).blackAndWhite, 1);
  const { pages, ...now } = await printed();
  assert.match(pages[0], /red/);
  assert.ok([...coloursOf(now).keys()].every((colour) => new Set(colour.split(',')).size === 1), [...coloursOf(now).keys()].join(' '));
  await openMenu(MENU);
  await undo();
  assert.ok(!await isOn('blackPrinted'));
});

test('which page comes first, and what number it has', async () => {
  await write(table(60, 12));
  await use('pageWords');
  await pick('wordsReady', 'ready-page');
  await back();
  const firsts = ({ pages }) => pages.map((text) => text.match(/r(\d+)c(\d+)/).slice(1).map(Number));
  const down = firsts(await printed());
  assert.ok(down[1][0] > 1 && down[1][1] === 1, JSON.stringify(down)); // like Excel: down, then to the right
  await openMenu(MENU);
  assert.equal(await valueOf('pageOrder'), 'पहले नीचे, फिर दाईं ओर');
  await pick('pageOrder', 'order-over');
  assert.equal((await look('pageSetup')).pageOrder, 'overThenDown');
  const over = firsts(await printed());
  assert.ok(over[1][0] === 1 && over[1][1] > 1, JSON.stringify(over));
  await openMenu(MENU);
  await enter('firstPage', '7');
  const { firstPageNumber, useFirstPageNumber } = await look('pageSetup');
  assert.deepEqual([firstPageNumber, useFirstPageNumber], [7, 1]);
  assert.match((await printed()).pages[1], /पन्ना 8/);
  await openMenu(MENU);
  await enter('firstPage', '');
  assert.ok(!(await look('pageSetup')).useFirstPageNumber);
});

test('the pages of several sheets are counted on, and each has its own first page', async () => {
  await write({ A1: 'one' });
  await use('pageWords');
  await enter('words-footer-middle', '[पन्ना] / [कुल पन्ने]');
  await back();
  await page.evaluate(() => window.Asc.editor.asc_addWorksheet('Second'));
  await fillIn({ A1: 'two' });
  await openMenu(MENU);
  await use('pageWords');
  await enter('words-footer-middle', 'page [पन्ना]');
  await back();
  const { pages } = await printed();
  assert.match(pages[0], /one[\s\S]*1 ?\/ ?2/);
  assert.match(pages[1], /two[\s\S]*page 2/);
});

test('a change for all sheets', async () => {
  await write({ A1: 'one' });
  assert.ok(await isOff('allSheets'));
  await page.evaluate(() => window.Asc.editor.asc_addWorksheet('Second'));
  await phone.wait(200);
  await use('allSheets', 'sideways', 'gridPrinted');
  await pick('margins', 'margins-narrow');
  for (const sheet of ['worksheets/sheet1', 'worksheets/sheet2']) {
    assert.equal((await look('pageSetup', sheet)).orientation, 'landscape', sheet);
    assert.equal((await look('printOptions', sheet)).gridLines, 1, sheet);
    near((await look('pageMargins', sheet)).left, 0.25, sheet);
  }
  await undo();
  await undo();
  await undo();
  assert.ok(await isOn('upright'));
  await use('allSheets');
});

// ---- above and below the pages ----

const words = async (name) => (await saved()).match(new RegExp(`<${name}>([^<]*)</${name}>`))?.[1].replaceAll('&quot;', '"').replaceAll('&amp;', '&');

test('words above and below the pages, with what the app fills in', async () => {
  await write({ A1: 'a' });
  await use('pageWords');
  await enter('words-header-left', 'R&D');
  await use('words-header-middle-page');
  await fill('wordsHere', 'शीट');
  await use('field-sheet');
  assert.equal(await valueOf('wordsHere'), 'शीट [शीट]');
  await back();
  assert.equal(await valueOf('words-header-middle'), 'शीट [शीट]');
  await enter('words-header-right', '[तारीख़]');
  await use('words-footer-right-page', 'field-file', 'field-time', 'field-page', 'field-pages', 'field-date');
  await back();
  await back();
  assert.equal(await words('oddHeader'), '&LR&&D&Cशीट &A&R&D');
  assert.equal(await words('oddFooter'), '&R&F &T &P &N &D');
  const { pages: [text] } = await printed();
  assert.match(text, /R&D +शीट \S+ +\d+/);
  assert.match(text, /नई शीट\.xlsx/);
  await openMenu(MENU);
  await undo();
  await use('pageWords');
  assert.equal(await valueOf('words-footer-right'), '[फ़ाइल] [समय] [पन्ना] [कुल पन्ने]');
  await back();
});

test('each of the three places at the foot has its own words', async () => {
  await write({ A1: 'a' });
  await use('pageWords');
  for (const place of ['left', 'middle', 'right']) {
    await enter(`words-footer-${place}`, place);
    await use(`words-footer-${place}-page`, 'field-page');
    await back();
    assert.equal(await valueOf(`words-footer-${place}`), `${place} [पन्ना]`);
  }
  await back();
  assert.equal(await words('oddFooter'), '&Lleft &P&Cmiddle &P&Rright &P');
});

test('ready ones, and none', async () => {
  await write({ A1: 'a' });
  await use('pageWords');
  for (const [id, header, footer] of [
    ['page', undefined, '&Cपन्ना &P'], ['pages', undefined, '&Cपन्ना &P, कुल &N'], ['sheet', '&C&A', '&Cपन्ना &P'], ['file', '&L&F&R&D', '&Cपन्ना &P, कुल &N'], ['none', undefined, undefined],
  ]) {
    await pick('wordsReady', `ready-${id}`);
    assert.deepEqual([await words('oddHeader'), await words('oddFooter')], [header, footer], id);
  }
  await back();
});

test('other words on the first page and on every second one', async () => {
  await write(table(150, 1));
  await use('pageWords');
  assert.ok(await isOff('wordsFor'));
  await enter('words-header-middle', 'all');
  await use('firstOther', 'evenOther');
  await pick('wordsFor', 'for-first');
  assert.equal(await valueOf('words-header-middle'), '');
  await enter('words-header-middle', 'first');
  await pick('wordsFor', 'for-even');
  await enter('words-header-middle', 'even');
  await back();
  const { differentFirst, differentOddEven } = await look('headerFooter');
  assert.deepEqual([differentFirst, differentOddEven], [1, 1]);
  const { pages } = await printed();
  assert.deepEqual(pages.slice(0, 3).map((text) => text.match(/all|first|even/)[0]), ['first', 'even', 'all']);
  await openMenu(MENU);
  await use('pageWords', 'firstOther');
  assert.equal(await valueOf('wordsFor'), 'सब पन्ने');
  await back();
});

test('the words follow the margins and the size of the sheet, or not', async () => {
  await write({ A1: 'a' });
  await use('marginsOwn');
  await enter('marginLeft', '5');
  await back();
  await use('pageWords');
  await enter('words-header-left', 'left');
  assert.ok(await isOn('wordsWithMargins') && await isOn('wordsWithScale'));
  near((await printed()).words.find(({ text }) => text === 'left').x / 10, 5, 'with');
  await openMenu(MENU);
  await use('pageWords', 'wordsWithMargins', 'wordsWithScale');
  await back();
  const { alignWithMargins, scaleWithDoc } = await look('headerFooter');
  assert.deepEqual([alignWithMargins, scaleWithDoc], [0, 0]);
  const { x } = (await printed()).words.find(({ text }) => text === 'left');
  assert.ok(x < 20, `${x}`);
});

test('the look of the words', async () => {
  await write({ A1: 'a' });
  await use('pageWords');
  await enter('words-header-left', 'योग 2027');
  await use('words-header-left-page', 'wordsBold', 'wordsItalic', 'wordsUnderline', 'wordsStrike');
  assert.ok(await isOn('wordsBold') && await isOn('wordsUnderline'));
  await enter('wordsSize', '16');
  await use('wordsColour-C00000');
  await pick('wordsFont', 'wordsFont-Arial');
  assert.equal(await valueOf('wordsFont'), 'Arial');
  await back();
  await back();
  assert.equal(await words('oddHeader'), '&L&16&KC00000&U&S&"Arial,Bold Italic"योग 2027');
  const now = await printed();
  assert.match(now.pages[0], /योग 2027/);
  assert.ok([...coloursOf(now).keys()].some((colour) => { const [r, g, b] = colour.split(','); return r > 150 && g < 60 && b < 60; }));
  await openMenu(MENU);
  await use('pageWords', 'words-header-left-page', 'wordsBold', 'wordsHigh');
  await use('wordsLow');
  assert.ok(!await isOn('wordsHigh'));
  await use('wordsDouble');
  assert.ok(!await isOn('wordsUnderline'));
  await use('wordsColourMore');
  await enter('wordsColourCode', '#1A2B3C');
  await back();
  assert.equal(await valueOf('wordsColourMore'), '#1A2B3C');
  await use('wordsColour-none');
  assert.equal(await valueOf('wordsColourMore'), '');
  await pick('wordsFont', 'wordsFont-usual');
  await back();
  await back();
  assert.equal(await words('oddHeader'), '&L&16&E&S&Y&"-,Italic"योग 2027');
});

test('an underline ends where it ends in the file', async () => {
  await write({ A1: 'a' });
  await page.evaluate(() => window.Daftar.setPageWords(window.Asc.editor, { all: { header: '&L&Uunder&U plain &KFF0000&"-,Bold"x', footer: '' } }));
  await use('pageWords');
  assert.equal(await valueOf('words-header-left'), 'under plain x');
  await enter('words-header-left', 'under plain xy');
  assert.equal(await words('oddHeader'), '&L&Uunder&U plain &KFF0000&"-,Bold"xy');
  const lines = await page.evaluate(() => {
    const { wbModel } = inside.Asc.editor, parser = new inside.AscCommonExcel.HeaderFooterParser();
    parser.parse(wbModel.getActiveWs().headerFooter.oddHeader.str);
    return parser.tokens[0].map(({ textField, format }) => [textField, format.getUnderline()]);
  });
  assert.deepEqual(lines.map(([text, line]) => [text, line !== lines.at(-1)[1]]), [['under', true], [' plain ', false], ['xy', false]]);
});

test('too many words are not cut off without a word', async () => {
  await write({ A1: 'a' });
  await use('pageWords');
  await enter('words-header-left', 'x'.repeat(200));
  await enter('words-header-right', 'y'.repeat(100));
  await message('255');
  assert.equal(await valueOf('words-header-right'), '');
  assert.equal(await words('oddHeader'), `&L${'x'.repeat(200)}`);
});

test('a picture above the page', async () => {
  await write({ A1: 'a' });
  const before = whiteOf(await printed());
  await openMenu(MENU);
  await use('pageWords', 'words-header-right-page');
  await choosePhoto(() => use('field-picture'));
  await page.waitForFunction(() => document.querySelector('#menu [data-tool=wordsHere] textarea').value);
  assert.equal(await valueOf('wordsHere'), '[तस्वीर]');
  await back();
  await back();
  assert.equal(await words('oddHeader'), '&R&G');
  assert.match(await saved(), /<legacyDrawingHF /);
  const dots = before - whiteOf(await printed()); // 30 by 20 mm
  assert.ok(Math.abs(dots / (50 / 25.4) ** 2 - 600) < 40, `${dots}`);
  await openMenu(MENU);
  await use('pageWords', 'words-header-right-page');
  assert.equal(await valueOf('wordsPicture'), '2');
  await enter('wordsPicture', '1');
  assert.equal(await valueOf('wordsPicture'), '1');
  await back();
  await use('words-header-left-page');
  assert.ok(await inMenu('wordsPicture').locator('input').evaluate((input) => input.readOnly));
  await back();
  await enter('words-header-right', '');
  assert.doesNotMatch(await saved(), /<legacyDrawingHF /);
  await undo();
  assert.match(await saved(), /<legacyDrawingHF /);
});

// ---- the theme ----

test('a theme: its colours and its fonts', async () => {
  await write({ A1: 'a' });
  assert.equal(await valueOf('themeColours'), 'Office 2013–2022');
  await page.evaluate(() => window.Asc.editor.asc_setCellStyle('Accent1'));
  const before = (await saved('theme/theme1')).match(/<a:accent1>.*?<\/a:accent1>/s)[0];
  await use('themeColours');
  await page.locator('#menu [data-tool^="scheme-"]').nth(5).tap();
  assert.notEqual(await valueOf('themeColours'), 'Office 2013–2022');
  const after = (await saved('theme/theme1')).match(/<a:accent1>.*?<\/a:accent1>/s)[0];
  assert.notEqual(after, before);
  const [, accent] = after.match(/val="(\w{6})"/), rgb = accent.match(/../g).map((part) => parseInt(part, 16)).join();
  assert.ok(coloursOf(await printed()).has(rgb), rgb);
  await openMenu(MENU);
  await undo();
  assert.equal(await valueOf('themeColours'), 'Office 2013–2022');
});

test('other fonts of the theme reach the cells that have them, and those that are written later', async () => {
  await write({ A1: 'theme', A2: 'own' });
  const fontOf = (cell) => page.evaluate((cell) => { const { editor: api } = window.Asc; api.asc_findCell(cell); return api.asc_getCellInfo().asc_getXfs().asc_getFontName(); }, cell);
  await choose('A2');
  await page.evaluate(() => window.Asc.editor.asc_setCellFontName('Courier New'));
  await phone.wait(400);
  await choose('A1');
  const usual = await fontOf('A1');
  await pick('themeFonts', 'fonts-4');
  await phone.wait(400);
  assert.deepEqual([await fontOf('A1'), await fontOf('A2'), await fontOf('C9')], ['Arial', 'Courier New', 'Arial']);
  assert.match(await saved('theme/theme1'), /<a:minorFont>\s*<a:latin typeface="Arial"/);
  const styles = await saved('styles');
  assert.match(styles, /<font>(?:(?!<\/font>)[\s\S])*<name val="Arial"\s*\/>(?:(?!<\/font>)[\s\S])*<scheme val="minor"/);
  assert.doesNotMatch(styles, new RegExp(`<name val="${usual}"\\s*/>(?:(?!</font>)[\\s\\S])*<scheme val="minor"`));
  await openMenu(MENU);
  await undo();
  await phone.wait(400);
  assert.deepEqual([await fontOf('A1'), await fontOf('A2')], [usual, 'Courier New']);
  assert.match(await saved('theme/theme1'), new RegExp(`<a:minorFont>\\s*<a:latin typeface="${usual}"`));
});

test('a theme as a whole, and a font of one\'s own', async () => {
  await write({ A1: 'a' });
  await pick('theme', 'theme-leaf');
  await phone.wait(400);
  assert.equal(await valueOf('theme'), 'पत्ती');
  assert.match(await saved('theme/theme1'), /<a:minorFont>\s*<a:latin typeface="Arial"/);
  await openMenu(MENU);
  await use('themeFontsOwn');
  await pick('themeFont-heading', 'themeFont-heading-Cambria');
  await phone.wait(300);
  assert.equal(await valueOf('themeFont-heading'), 'Cambria');
  await pick('themeFont-text', 'themeFont-text-Arial');
  await pick('themeFont-headingHindi', 'themeFont-headingHindi-Kokila');
  await pick('themeFont-textHindi', 'themeFont-textHindi-Aparajita');
  assert.equal(await valueOf('themeFont-textHindi'), 'Aparajita');
  await back();
  const theme = await saved('theme/theme1');
  assert.match(theme, /<a:majorFont>\s*<a:latin typeface="Cambria"[^]*?<a:cs typeface="Kokila"[^]*?<a:minorFont>\s*<a:latin typeface="Arial"[^]*?<a:cs typeface="Aparajita"/);
});

test('every part of the menu has a test', async () => {
  await write({ A1: 'a' });
  assert.deepEqual(await untested('#menu'), []);
  for (const id of ['marginsOwn', 'printArea', 'pageBreaks', 'printTitles', 'pageWords', 'themeFontsOwn']) {
    await use(id);
    assert.deepEqual(await untested('#menu'), [], id);
    if (id === 'pageWords') {
      await use('words-header-left-page');
      assert.deepEqual(await untested('#menu'), []);
      await back();
    }
    await back();
  }
});

test('a picture that was read from a file can go and come back', async () => {
  await write({ A1: 'a' });
  await use('pageWords', 'words-header-right-page');
  await choosePhoto(() => use('field-picture'));
  await page.waitForFunction(() => document.querySelector('#menu [data-tool=wordsHere] textarea').value);
  await back();
  await back();
  const id = await phone.addFile('picture.xlsx', await file());
  await openFile('cell', id);
  await ready();
  await openMenu(MENU);
  await use('pageWords');
  assert.equal(await valueOf('words-header-right'), '[तस्वीर]');
  await enter('words-header-right', '');
  await undo();
  assert.match(await saved(), /<legacyDrawingHF /);
});
