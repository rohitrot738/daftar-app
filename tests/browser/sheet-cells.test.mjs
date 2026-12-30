// The menu "home" of a sheet: ways to paste, lines around cells, clearing and filling. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fill, inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { choose, file, inFile, isOff, isOn, look, pick, saved, undo, write as writeIn } from '../support/menu-cell.mjs';
import { cellLook, cells, unzip } from '../support/office.mjs';

oneEditor('cell');

const write = (values) => writeIn('home', values);
const back = () => page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
async function copy(range) {
  await choose(range);
  await use('copy');
}
/** Copies cells, then pastes them in this way at another one. */
async function paste(from, way, to) {
  await copy(from);
  await choose(to);
  await pick('pasteAs', `pasteAs-${way}`);
}
/** Writes a comment at the chosen cell. */
const comment = (text) => page.evaluate((text) => {
  const { Asc } = window, comment = new Asc.asc_CCommentData(null);
  comment.asc_putText(text);
  comment.asc_putDocumentFlag(false);
  Asc.editor.asc_addComment(comment);
}, text);
/** The cells that have a comment in the saved file. */
function commented(done) {
  const { names, xml } = unzip(done), name = names.find((name) => /comments\d*\.xml$/.test(name));
  return name ? [...xml(name).matchAll(/<comment ref="(\w+)"/g)].map(([, ref]) => ref).sort() : [];
}
const YELLOW = /FFFFFF00|indexed="5"/;

// ---- ways to paste ----

test('only the values, the formulas or the looks of copied cells', async () => {
  await write({ A1: '5', B1: '=A1*2' });
  await choose('A1:B1');
  await use('fill-FFFF00', 'bold');
  await paste('A1:B1', 'values', 'A3');
  await paste('A1:B1', 'formulas', 'A4');
  await paste('A1:B1', 'looks', 'A5');
  await paste('A1:B1', 'valuesLooks', 'A6');
  const done = await file(), fillOf = (cell) => YELLOW.test(cellLook(done, cell).fill);
  assert.deepEqual(cells(done), { A1: 5, B1: '=A1*2', A3: 5, B3: 10, A4: 5, B4: '=A4*2', A6: 5, B6: 10 });
  assert.deepEqual(['B3', 'B4', 'B5', 'B6'].map(fillOf), [false, false, true, true]);
});

test('values and formulas with the form of their numbers', async () => {
  await write({ A1: '0.25', B1: '=A1*2' });
  await choose('A1:B1');
  await use('percent', 'fill-FFFF00');
  await paste('A1:B1', 'valuesNumbers', 'A3');
  await paste('A1:B1', 'formulasNumbers', 'A4');
  const done = await file(), { B3, B4 } = cells(done);
  assert.deepEqual([B3, B4], [0.5, '=A4*2']);
  for (const cell of ['B3', 'B4']) {
    assert.equal(cellLook(done, cell).format, 9); // 0%
    assert.doesNotMatch(cellLook(done, cell).fill, YELLOW);
  }
});

test('everything but the lines, and everything with the widths of the columns', async () => {
  await write({ A1: 'राम' });
  await use('cellBorders', 'cellBorder-all');
  await back();
  await page.evaluate(() => window.Asc.editor.asc_setColumnWidth(30));
  await paste('A1', 'noBorders', 'C3');
  await paste('A1', 'widths', 'D5');
  await paste('A1', 'columnWidths', 'F7');
  const done = await file(), widths = [...(await saved()).matchAll(/<col [^>]*>/g)].map(([col]) => [/min="(\d+)"/, /width="([\d.]+)"/].map((part) => Math.round(Number(col.match(part)[1]))));
  assert.deepEqual(cells(done), { A1: 'राम', C3: 'राम', D5: 'राम' });
  assert.deepEqual(linesOf(done, 'C3'), {});
  assert.equal(linesOf(done, 'D5').top, 'thin');
  const [[, wide]] = widths;
  assert.deepEqual(widths.filter(([, width]) => width === wide).map(([column]) => column), [1, 4, 6]);
});

test('rows become columns', async () => {
  await write({ A1: 'जनवरी\t10', A2: 'फ़रवरी\t20' });
  await paste('A1:B2', 'turned', 'D1');
  const { D1, E1, D2, E2 } = await inFile();
  assert.deepEqual([D1, E1, D2, E2], ['जनवरी', 'फ़रवरी', 10, 20]);
});

test('cells that show what is in the copied ones', async () => {
  await write({ A1: '5\t6' });
  await paste('A1:B1', 'links', 'A3');
  await paste('A1', 'links', 'D3:D4');
  assert.deepEqual(await inFile(), { A1: 5, B1: 6, A3: '=A1', B3: '=B1', D3: '=$A$1', D4: '=$A$1' });
  await undo();
  assert.equal((await inFile()).D3, undefined);
  await choose('A1');
  await use('copy', 'bold'); // the copied cells are not marked any more
  await use('pasteAs');
  assert.equal(await page.locator('[data-tool="pasteAs-links"]').count(), 0);
  await back();
});

test('a link to a cell of another sheet has its name', async () => {
  await write({ A1: '7' });
  await copy('A1');
  await page.evaluate(() => window.Asc.editor.asc_addWorksheet('जोड़ का पन्ना'));
  await choose('B2');
  await pick('pasteAs', 'pasteAs-links');
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_showWorksheet(api.asc_getActiveWorksheetIndex() ? 0 : 1); });
  const names = [...(await saved('workbook')).matchAll(/<sheet [^>]*name="([^"]*)"/g)].map(([, name]) => name);
  const own = names.indexOf('जोड़ का पन्ना') + 1, other = names.find((name) => name !== 'जोड़ का पन्ना');
  assert.equal((await inFile(own)).B2, `=${/^\w+$/.test(other) ? other : `'${other}'`}!$A$1`);
});

test('comments of copied cells come alone', async () => {
  await write({ A1: 'राम' });
  await comment('कल पूछना है');
  await paste('A1', 'comments', 'C4');
  assert.deepEqual(await inFile(), { A1: 'राम' });
  assert.deepEqual(commented(await file()), ['A1', 'C4']);
});

test('pasted numbers are added to those that are there, or taken from them, multiplied or divided', async () => {
  await write({ A1: '4', C1: '12\t12\t12\t12' });
  for (const [cell, count] of [['C1', 'add'], ['D1', 'subtract'], ['E1', 'multiply'], ['F1', 'divide']]) {
    await copy('A1');
    await choose(cell);
    await use('pasteOwn');
    await pick('pasteWhat', 'pasteWhat-values');
    await pick('pasteCount', `pasteCount-${count}`);
    assert.deepEqual([await valueOf('pasteWhat'), await valueOf('pasteCount')], ['मान, फ़ॉर्मूले नहीं', { add: 'जोड़ें', subtract: 'घटाएँ', multiply: 'गुणा करें', divide: 'भाग दें' }[count]]);
    await use('pasteNow');
  }
  const { C1, D1, E1, F1 } = await inFile();
  assert.deepEqual([C1, D1, E1, F1], [16, 8, 48, 3]);
});

test('empty copied cells leave what is there, and cells are turned while they are counted', async () => {
  await write({ A1: '1\t\t3', A3: '10\t20\t30', E1: '100', E2: '200', E3: '300' });
  await copy('A1:C1');
  await choose('A3');
  await use('pasteOwn', 'pasteSkips', 'pasteNow');
  await copy('A1:C1');
  await choose('E1');
  await use('pasteOwn');
  assert.deepEqual([await isOn('pasteSkips'), await isOn('pasteTurned')], [false, false]); // each time from the beginning
  await use('pasteTurned');
  await pick('pasteCount', 'pasteCount-add');
  await use('pasteNow');
  const { A3, B3, C3, E1, E2, E3 } = await inFile();
  assert.deepEqual([A3, B3, C3, E1, E2, E3], [1, 20, 3, 101, 200, 303]);
});

// ---- lines ----

/** {left: 'thin', diagonal: 'thin down'} of a cell in the saved file. */
function linesOf(done, cell) {
  const { border } = cellLook(done, cell);
  const ways = ['diagonalDown', 'diagonalUp'].filter((way) => new RegExp(`${way}="(1|true)"`).test(border)).map((way) => ` ${way.slice(8).toLowerCase()}`).join('');
  return Object.fromEntries([...border.matchAll(/<(left|right|top|bottom|diagonal) [^>]*style="(\w+)"/g)].filter(([, , style]) => style !== 'none').map(([, side, style]) => [side, style + (side === 'diagonal' ? ways : '')]));
}

test('lines around cells and between them, one side after the other', async () => {
  await write();
  await choose('B2:C3');
  await use('cellBorders', 'cellBorder-outer');
  let done = await file();
  assert.deepEqual([linesOf(done, 'B2'), linesOf(done, 'C3')], [{ left: 'thin', top: 'thin' }, { right: 'thin', bottom: 'thin' }]);
  assert.deepEqual([await isOn('cellBorder-outer'), await isOn('cellBorder-all'), await isOn('cellBorder-top'), await isOn('cellBorder-rows')], [true, false, true, false]);
  await use('cellBorder-inner');
  assert.equal(await isOn('cellBorder-all'), true);
  await use('cellBorder-top', 'cellBorder-columns'); // those that are there go
  done = await file();
  assert.deepEqual([linesOf(done, 'B2'), linesOf(done, 'C2'), linesOf(done, 'B3')], [{ left: 'thin', bottom: 'thin' }, { right: 'thin', bottom: 'thin' }, { left: 'thin', top: 'thin', bottom: 'thin' }]);
  await undo();
  assert.equal(await isOn('cellBorder-columns'), true);
  for (const side of ['top', 'bottom', 'left', 'right', 'rows', 'columns']) if (!await isOn(`cellBorder-${side}`)) await use(`cellBorder-${side}`);
  assert.equal(await isOn('cellBorder-all'), true);
  await use('cellBorder-none');
  assert.deepEqual(linesOf(await file(), 'B2'), {});
  assert.equal(await isOn('cellBorder-none'), true);
  await back();
});

test('a line goes also when the cell beside has it', async () => {
  await write();
  await choose('B2');
  await use('cellBorders', 'cellBorder-all');
  await choose('C2');
  assert.equal(await isOn('cellBorder-left'), true);
  await use('cellBorder-left');
  assert.deepEqual(linesOf(await file(), 'B2'), { left: 'thin', top: 'thin', bottom: 'thin' });
  await choose('A1');
  assert.deepEqual([await isOff('cellBorder-rows'), await isOff('cellBorder-columns'), await isOff('cellBorder-inner')], [true, true, true]);
  await back();
});

test('lines across a cell', async () => {
  await write();
  await use('cellBorders', 'cellBorder-down', 'cellBorder-up');
  assert.deepEqual(linesOf(await file(), 'A1'), { diagonal: 'thin down up' });
  await use('cellBorder-down');
  assert.deepEqual(linesOf(await file(), 'A1'), { diagonal: 'thin up' });
  await use('cellBorder-up');
  assert.deepEqual(linesOf(await file(), 'A1'), {});
  await back();
});

test('every kind of line that Excel has, and its colour', async () => {
  await write();
  await use('cellBorders', 'cellBorder-outer');
  const KINDS = ['hair', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'thin', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot', 'medium', 'thick', 'double'];
  const seen = [];
  for (const kind of KINDS) {
    await pick('cellLine', `cellLine-${kind}`);
    seen.push(linesOf(await file(), 'A1').top);
  }
  assert.deepEqual(seen, KINDS);
  assert.equal(await valueOf('cellLine'), 'दो लाइनें');
  await use('cellLineColour-FF0000');
  assert.match((await look('A1')).border, /FFFF0000|indexed="2"/);
  await use('cellLineColourMore');
  await fill('cellLineColourCode', '#7030a0');
  await back();
  assert.match((await look('A1')).border, /7030A0/i);
  await choose('C3');
  await use('cellBorder-bottom'); // the next cell gets the same line
  assert.equal(linesOf(await file(), 'C3').bottom, 'double');
  await back();
});

test('the lines of a whole column', async () => {
  await write({ B1: '1\t2' });
  await choose('B:C');
  await use('cellBorders');
  await pick('cellLine', 'cellLine-medium'); // before the first line is drawn
  await use('cellBorder-columns');
  const done = await file();
  assert.deepEqual([linesOf(done, 'B1').right, linesOf(done, 'C1').left], ['medium', 'medium']);
  assert.match(await saved(), /<col [^>]*style=/); // the cells below, too
  assert.equal(await isOn('cellBorder-columns'), true);
  await use('cellBorder-columns');
  assert.equal(await isOn('cellBorder-columns'), false);
  await back();
});

// ---- clearing ----

test('a look at the series makes no cells, however much is chosen', async () => {
  await write({ A1: 'दिन\n3\n5\n7', C1: '2\t4' });
  const size = () => page.evaluate(() => { const sheet = inside.Asc.editor.wbModel.getActiveWs(); return [sheet.getColsCount(), sheet.getRowsCount()]; });
  const before = await size(); // cells of earlier tests count, too
  for (const [cells, down, step] of [['1:1', false, '1'], ['A:A', true, '1'], ['C1:XFD1', false, '2'], ['A2:A1048576', true, '2']]) {
    await choose(cells);
    await openMenu('home');
    await use('series');
    assert.equal(await isOn('seriesIn-columns'), down, cells);
    assert.equal(await inMenu('seriesStep').getByRole('textbox').inputValue(), step, cells);
    await back();
    assert.deepEqual(await size(), before, cells);
  }
});

test('in a whole column or row a series goes as far as the sheet is written, or to its last number', async () => {
  const make = async (values, cells, stop) => {
    await write(values);
    await choose(cells);
    await use('series');
    await fill('seriesStep', '2');
    if (stop) await fill('seriesStop', stop);
    await use('seriesMake');
  };
  const made = async (...how) => {
    await make(...how);
    return Object.fromEntries(Object.entries(await inFile()).filter(([cell]) => /^[BC]|^\w1$/.test(cell)));
  };
  assert.deepEqual(await made({ A2: 'क\nख\nग', B1: '5' }, 'B:B'), { B1: 5, B2: 7, B3: 9, B4: 11 });
  assert.deepEqual(await made({ A1: '5', D3: 'क' }, '1:1'), { A1: 5, B1: 7, C1: 9, D1: 11 });
  assert.deepEqual(await made({ A2: 'क\nख\nग', B1: '5' }, 'B:B', '16'), { B1: 5, B2: 7, B3: 9, B4: 11, B5: 13, B6: 15 });
  await make({ B1: '5' }, 'B:B');
  await message('आख़िरी नंबर लिखें, या सिर्फ़ वे सेलें चुनें जो भरनी हैं');
});

test('content, looks, comments and links are cleared one by one, or all', async () => {
  await write({ A1: 'राम', A2: 'राम', A3: 'राम' });
  await choose('A1:A3');
  await use('bold');
  await choose('A1');
  await pick('clearCells', 'clearCells-content');
  await choose('A2');
  await pick('clearCells', 'clearCells-looks');
  let done = await file();
  assert.deepEqual(cells(done), { A2: 'राम', A3: 'राम' });
  assert.deepEqual(['A1', 'A2', 'A3'].map((cell) => /<b ?\/>/.test(cellLook(done, cell).font)), [true, false, true]);
  await choose('A3');
  await pick('clearCells', 'clearCells-all');
  done = await file();
  assert.deepEqual(cells(done), { A2: 'राम' });
  assert.doesNotMatch(cellLook(done, 'A3').font, /<b ?\/>/);
});

test('a comment or a link goes, the text stays', async () => {
  await write({ A1: 'राम' });
  await page.evaluate(() => {
    const { Asc } = window, { editor: api } = Asc, link = new Asc.asc_CHyperlink();
    link.asc_setType(Asc.c_oAscHyperlinkType.WebLink);
    link.asc_setHyperlinkUrl('https://example.org/');
    link.asc_setText('राम');
    api.asc_insertHyperlink(link);
  });
  await comment('कल पूछना है');
  assert.match(await saved(), /<hyperlink /);
  await pick('clearCells', 'clearCells-links');
  assert.doesNotMatch(await saved(), /<hyperlink /);
  assert.deepEqual(commented(await file()), ['A1']);
  await pick('clearCells', 'clearCells-comments');
  assert.deepEqual(commented(await file()), []);
  assert.deepEqual(await inFile(), { A1: 'राम' });
});

// ---- filling ----

test('the first of the chosen cells fills the others, in all directions', async () => {
  await write({ B2: '=A2+1' });
  await choose('B2:B4');
  await use('fillDown');
  await choose('B2:C2');
  await use('fillRight');
  await choose('B1:B2');
  await use('fillUp');
  await choose('A2:B2');
  await use('fillLeft');
  const { B1, B3, B4, C2 } = await inFile();
  assert.deepEqual([B1, B3, B4, C2], ['=A1+1', '=A3+1', '=A4+1', '=B2+1']);
});

test('numbers that go on by a step, up to an end', async () => {
  await write({ A1: '10', C1: '2' });
  await choose('A1:A6');
  await use('series');
  assert.deepEqual([await isOn('seriesIn-columns'), await valueOf('seriesKind')], [true, 'बराबर बढ़ते नंबर']);
  await fill('seriesStep', '5');
  await fill('seriesStop', '30');
  await use('seriesMake');
  await choose('C1:G1');
  await use('series');
  assert.equal(await isOn('seriesIn-rows'), true);
  await pick('seriesKind', 'seriesKind-growth');
  await fill('seriesStep', '3');
  await use('seriesMake');
  assert.deepEqual(await inFile(), { A1: 10, A2: 15, A3: 20, A4: 25, A5: 30, C1: 2, D1: 6, E1: 18, F1: 54, G1: 162 });
});

test('dates by days, weekdays, months and years', async () => {
  const DAY = 45292; // Monday, 1 January 2024
  for (const [unit, expected] of [['day', [DAY, DAY + 2, DAY + 4, DAY + 6]], ['weekday', [DAY, DAY + 2, DAY + 4, DAY + 8]], ['month', [DAY, 45352, 45413, 45474]], ['year', [DAY, 46023, 46753, 47484]]]) {
    await write({ A1: '01/01/2024' });
    await choose('A1:A4');
    await use('series');
    assert.equal(await valueOf('seriesKind'), 'तारीख़ें');
    await pick('seriesUnit', `seriesUnit-${unit}`);
    await fill('seriesStep', '2');
    await use('seriesMake');
    const { A1, A2, A3, A4 } = await inFile();
    assert.deepEqual([A1, A2, A3, A4], expected, unit);
  }
  await write({ A1: '01/01/2024' });
  await choose('A1:A9');
  await use('series');
  await fill('seriesStop', '2024-01-03');
  await use('seriesMake');
  assert.deepEqual(Object.values(await inFile()), [DAY, DAY + 1, DAY + 2]);
});

test('names of months go on, and numbers go on as they have begun', async () => {
  await write({ A1: 'January', C1: '3', C2: '5' });
  await choose('A1:A3');
  await use('series');
  await pick('seriesKind', 'seriesKind-autoFill');
  assert.deepEqual([await isOff('seriesUnit'), await isOff('seriesTrend')], [true, true]);
  await use('seriesMake');
  await choose('C1:C5');
  await use('series', 'seriesTrend', 'seriesMake');
  assert.deepEqual(await inFile(), { A1: 'January', A2: 'February', A3: 'March', C1: 3, C2: 5, C3: 7, C4: 9, C5: 11 });
});

test('a step that is no number says so', async () => {
  await write({ A1: '1' });
  await choose('A1:A3');
  await use('series');
  await fill('seriesStep', '');
  await use('seriesMake');
  await message('हर बार कितना बढ़े');
});
