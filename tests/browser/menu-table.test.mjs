// The menu "table" of a document, which is there as long as the caret is in a table. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, enter, inMenu, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { chosenText, isOff, isOn, pick, saved, undo, write } from '../support/menu-word.mjs';
import { tableText } from '../support/office.mjs';

oneEditor('word');

const press = async (key, times = 1) => { for (let i = 0; i < times; i++) await page.keyboard.press(key); await phone.wait(100); };
/** A new document with a table of these texts. The caret goes into the cell [row, column], and the menu "table" is open. */
async function table(rows, [row, column] = [0, 0]) {
  await write('home');
  await button('मेनू बंद करें').tap();
  const columns = rows[0].length;
  await page.evaluate(([columns, rows]) => window.Asc.editor.put_Table(columns, rows), [columns, rows.length]);
  for (const [i, text] of rows.flat().entries()) {
    if (i) await press('Tab');
    if (text) await phone.type(text);
  }
  await press('Shift+Tab', rows.length * columns - 1 - (row * columns + column));
  await press('End');
  await openMenu('table');
}
const SMALL = [['एक', 'दो'], ['तीन', 'चार']];
const BILL = [['चीज़', 'दाम'], ['चाय', '120'], ['आटा', '45'], ['दूध', '66']];

const attributes = (tag = '') => Object.fromEntries([...tag.matchAll(/w:(\w+)="([^"]*)"/g)].map(([, name, value]) => [name, value]));
const tagIn = (xml, name) => { const [tag] = xml?.match(new RegExp(`<w:${name}(?=[ />])[^>]*>`)) ?? []; return tag && attributes(tag); };
const partIn = (xml, name) => xml.match(new RegExp(`<w:${name}(?=[ >])[^>]*>.*?</w:${name}>`, 's'))?.[0];
const all = (xml, name) => [...xml.matchAll(new RegExp(`<w:${name}(?=[ >])[^>]*>.*?</w:${name}>`, 'gs'))].map(([part]) => part);
const tableXml = async () => partIn(await saved(), 'tbl');
const tableLook = async () => partIn(await tableXml(), 'tblPr');
const rows = async () => all(await tableXml(), 'tr');
const cell = async (row, column) => all((await rows())[row], 'tc')[column];
const texts = async () => tableText(await saved());
const near = (a, b, by = 12) => assert.ok(Math.abs(a - b) <= by, `${a} is not about ${b}`);
const CM = 567; // twentieths of a point

// ---- the menu itself ----

test('the menu is there in a table only, and it is the first to be seen there', async () => {
  await write('home', 'पाठ');
  assert.equal(await page.locator('[data-menu=table]').count(), 0);
  await table(SMALL);
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'टेबल');
  await page.locator('[data-menu=home]').tap();
  await button('मेनू बंद करें').tap();
  await tap('menu');
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'होम', 'the person has chosen another one here');
  await openMenu('table');
  await use('deleteTable');
  assert.equal(await page.locator('[data-menu=table]').count(), 0);
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'होम');
  await button('मेनू बंद करें').tap();
  await tap('table');
  await tap('menu');
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'टेबल');
});

// ---- rows, columns, cells ----

test('a cell, a row, a column and all of the table are chosen', async () => {
  await table(SMALL, [0, 1]);
  const chosen = async (id) => { await use(id); return (await chosenText()).split(/\s+/); };
  assert.deepEqual(await chosen('chooseCell'), ['दो']);
  assert.deepEqual(await chosen('chooseRow'), ['एक', 'दो']);
  await table(SMALL, [0, 1]);
  assert.deepEqual(await chosen('chooseColumn'), ['दो', 'चार']);
  assert.deepEqual(await chosen('chooseTable'), ['एक', 'दो', 'तीन', 'चार']);
});

test('rows and columns come on every side and go again', async () => {
  await table(SMALL, [0, 1]);
  await use('rowAbove');
  assert.deepEqual(await texts(), [['', ''], ...SMALL]);
  await undo();
  await use('rowBelow');
  assert.deepEqual(await texts(), [SMALL[0], ['', ''], SMALL[1]]);
  await use('deleteRow');
  assert.deepEqual(await texts(), SMALL);
  await table(SMALL, [0, 1]);
  await use('columnLeft');
  assert.deepEqual(await texts(), [['एक', '', 'दो'], ['तीन', '', 'चार']]);
  await use('deleteColumn');
  assert.deepEqual(await texts(), SMALL);
  await use('columnRight');
  assert.equal((await texts())[0].length, 3);
});

test('a single cell goes, and the others of its row move', async () => {
  await table(SMALL, [0, 0]);
  await use('deleteCells');
  assert.deepEqual(await texts(), [['दो'], ['तीन', 'चार']]);
});

test('cells become one, and one becomes several', async () => {
  await table(SMALL);
  assert.equal(await isOff('mergeCells'), true);
  await use('chooseRow');
  await use('mergeCells');
  assert.equal((await texts())[0].length, 1);
  assert.equal(tagIn(await cell(0, 0), 'gridSpan').val, '2');
  await use('splitCells');
  await enter('splitColumns', '3');
  await enter('splitRows', '2');
  await use('splitMake');
  assert.deepEqual((await texts()).map((row) => row.length), [3, 3, 2]);
});

test('a table becomes two, from the row at the caret on', async () => {
  await table(BILL, [2, 0]);
  await use('splitTable');
  const xml = await saved();
  assert.deepEqual(all(xml, 'tbl').map((part) => tableText(part)), [BILL.slice(0, 2), BILL.slice(2)]);
  assert.match(xml, /<\/w:tbl><w:p[ >](?:(?!<\/w:p>).)*<\/w:p><w:tbl>/s, 'Word joins tables without a paragraph between them');
  await undo();
  assert.deepEqual(await texts(), BILL);
  await table(BILL, [0, 1]);
  assert.equal(await isOff('splitTable'), true, 'there is nothing above the first row');
});

// ---- how it looks ----

test('the styles are shown as little pictures', async () => {
  await table(BILL);
  const name = async () => { const { val } = tagIn(await tableLook(), 'tblStyle'); return (await saved('styles')).match(new RegExp(`<w:style [^>]*w:styleId="${val}".*?<w:name w:val="([^"]*)"`, 's'))[1]; };
  assert.equal((await name()).toLowerCase(), 'table grid');
  assert.equal(await valueOf('tableStyle'), 'सादी जाली');
  await use('tableStyle');
  const styles = page.locator('#menu [data-tool^=tableStyle-]');
  assert.ok(await styles.count() > 90);
  await page.waitForFunction(() => { const [first] = document.querySelectorAll('#menu [data-tool^=tableStyle-] img'); return first.complete && first.naturalWidth > 0; });
  assert.equal(await page.locator('#menu [data-tool^=tableStyle-][aria-pressed=true]').count(), 1);
  const chosen = page.getByRole('button', { name: 'जाली 4, रंग 2', exact: true });
  await chosen.scrollIntoViewIfNeeded();
  await chosen.tap();
  await phone.wait(150);
  assert.equal((await name()).toLowerCase(), 'grid table 4 - accent 2');
});

test('a style keeps the letters of the text: the engine has some of its own in it', async () => {
  await table(BILL);
  await use('tableStyle');
  const chosen = page.getByRole('button', { name: 'जाली 4, रंग 2', exact: true });
  await chosen.scrollIntoViewIfNeeded();
  await chosen.tap();
  const { val } = tagIn(await tableLook(), 'tblStyle'), style = (await saved('styles')).match(new RegExp(`<w:style [^>]*w:styleId="${val}".*?</w:style>`, 's'))[0];
  assert.match(style, /<w:b ?\/>/, 'the first row is bold');
  assert.doesNotMatch(style, /<w:rFonts|<w:sz |404040/i);
  await undo();
  assert.doesNotMatch(await saved(), /Accent/);
});

test('what the style does with the first row, the last one and the others', async () => {
  await table(BILL);
  const flags = async () => { const { firstRow, lastRow, firstColumn, lastColumn, noHBand, noVBand } = tagIn(await tableLook(), 'tblLook'); return [firstRow, lastRow, firstColumn, lastColumn, noHBand, noVBand].join(''); };
  assert.equal(await flags(), '101001');
  for (const [id, before, after] of [
    ['lookHeader', true, '001001'], ['lookTotal', false, '011001'], ['lookFirst', true, '010001'], ['lookLast', false, '010101'], ['lookRows', true, '010111'], ['lookColumns', false, '010110'],
  ]) {
    assert.equal(await isOn(id), before, id);
    await use(id);
    assert.equal(await isOn(id), !before, id);
    assert.equal(await flags(), after, id);
  }
});

test('a colour for the cell at the caret, and for the chosen ones', async () => {
  await table(SMALL, [0, 1]);
  await use('cellShade-FFFF00');
  const fills = async () => (await rows()).map((row) => all(row, 'tc').map((part) => tagIn(part, 'shd')?.fill?.toUpperCase()));
  assert.deepEqual(await fills(), [[undefined, 'FFFF00'], [undefined, undefined]]);
  assert.equal(await isOn('cellShade-FFFF00'), true);
  await use('chooseColumn', 'cellShade-92D050');
  assert.deepEqual(await fills(), [[undefined, '92D050'], [undefined, '92D050']]);
  await use('cellShade-none');
  assert.ok((await fills()).flat().every((fill) => !fill || fill === 'AUTO'));
  for (const colour of ['FF0000', 'FFC000', '00B050', '00B0F0', '0070C0', '7030A0', 'C00000', '002060', 'FFFFFF', 'BFBFBF', '7F7F7F', '404040', '000000']) {
    await use(`cellShade-${colour}`);
    assert.deepEqual((await fills()).map(([, fill]) => fill), [colour, colour]);
  }
  await use('cellShadeMore');
  await enter('cellShadeCode', '#12AB34');
  assert.deepEqual((await fills()).map(([, fill]) => fill), ['12AB34', '12AB34']);
});

test('borders: which ones, and what lines they are', async () => {
  await table(SMALL, [0, 0]);
  const borders = async (row, column) => {
    const part = partIn(await cell(row, column), 'tcBorders') ?? '';
    return Object.fromEntries(['top', 'left', 'bottom', 'right'].map((side) => [side, tagIn(part, side)]).filter(([, tag]) => tag));
  };
  await use('chooseTable', 'cellBorders');
  for (const side of ['top', 'bottom', 'left', 'right', 'rows', 'columns']) assert.equal(await isOn(`cellBorder-${side}`), true, side);
  assert.equal(await isOn('cellBorder-all'), true);
  await use('cellBorder-none');
  assert.equal(await isOn('cellBorder-none'), true);
  assert.equal((await borders(0, 0)).top.val, 'none');
  await pick('lineKind', 'line-double');
  await enter('lineSize', '1.5');
  await use('lineColour-FF0000');
  await use('cellBorder-outer');
  assert.deepEqual([await isOn('cellBorder-outer'), await isOn('cellBorder-all'), await isOn('cellBorder-rows')], [true, false, false]);
  const { top, left, bottom, right } = await borders(0, 0);
  assert.deepEqual([top.val, top.sz, top.color.toUpperCase(), left.val], ['double', '12', 'FF0000', 'double']);
  assert.deepEqual([bottom.val, right.val], ['none', 'none']);
  await use('cellBorder-inner');
  assert.equal((await borders(0, 0)).right.val, 'double');
  assert.equal(await isOn('cellBorder-all'), true);
  // Another line for the borders that are there.
  await pick('lineKind', 'line-dashed');
  assert.equal(await valueOf('lineKind'), 'टुकड़े');
  assert.equal((await borders(1, 1)).bottom.val, 'dashed');
  await use('cellBorder-rows', 'cellBorder-top');
  assert.equal((await borders(0, 0)).top.val, 'none');
  assert.equal((await borders(0, 0)).bottom.val, 'none');
  assert.equal((await borders(1, 0)).bottom.val, 'dashed');
  await use('cellBorder-all');
  assert.equal((await borders(0, 0)).top.val, 'dashed');
  await use('cellBorder-columns', 'cellBorder-left', 'cellBorder-right', 'cellBorder-bottom');
  assert.deepEqual(Object.values(await borders(1, 1)).map(({ val }) => val), ['dashed', 'none', 'none', 'none']);
  await use('lineColourMore');
  await enter('lineColourCode', '00AA11');
  assert.equal((await borders(1, 1)).top.color.toUpperCase(), '00AA11');
});

test('at the caret the borders are those of its cell', async () => {
  await table(SMALL, [0, 0]);
  await use('cellBorders', 'cellBorder-none');
  const [first, , , last] = (await rows()).flatMap((row) => all(row, 'tc'));
  assert.equal(tagIn(partIn(first, 'tcBorders'), 'top').val, 'none');
  assert.equal(tagIn(partIn(last, 'tcBorders') ?? '', 'top'), undefined);
  assert.equal(await isOff('cellBorder-rows'), true, 'a single cell has none within it');
  assert.equal((await chosenText()), '', 'nothing is chosen that the next letter would replace');
});

// ---- its size ----

test('the width of a column and the height of a row', async () => {
  await table(SMALL, [0, 1]);
  await enter('columnWidth', '4');
  near(Number(tagIn(await cell(0, 1), 'tcW').w), 4 * CM);
  near(Number(tagIn(await cell(1, 1), 'tcW').w), 4 * CM);
  assert.equal(await valueOf('columnWidth'), '4');
  assert.equal(await valueOf('rowHeight'), '', 'as high as its text');
  await enter('rowHeight', '2');
  const height = async (row) => tagIn((await rows())[row], 'trHeight');
  near(Number((await height(0)).val), 2 * CM);
  assert.notEqual((await height(0)).hRule, 'exact');
  assert.equal(await height(1), undefined);
  assert.equal(await valueOf('rowHeight'), '2');
  await use('rowExact');
  assert.equal((await height(0)).hRule, 'exact');
  assert.equal(await isOn('rowExact'), true);
  await use('rowExact');
  assert.notEqual((await height(0)).hRule, 'exact');
  await enter('rowHeight', '0');
  assert.equal(await height(0), undefined);
  await undo();
  await undo();
  assert.equal((await height(0)).hRule, 'exact');
});

test('columns and rows that are all the same', async () => {
  await table(SMALL, [0, 1]);
  await enter('columnWidth', '3');
  await enter('rowHeight', '3');
  await use('evenColumns');
  const widths = all((await rows())[0], 'tc').map((part) => Number(tagIn(part, 'tcW').w));
  near(widths[0], widths[1], 2);
  await use('evenRows');
  const heights = (await rows()).map((row) => Number(tagIn(row, 'trHeight').val));
  near(heights[0], heights[1], 2);
});

test('the table fits its text, the page, or stays as it is', async () => {
  await table(SMALL);
  await use('fitText');
  const look = async () => { const xml = await tableLook(); return [tagIn(xml, 'tblW').type, tagIn(xml, 'tblLayout')?.type ?? 'autofit']; };
  assert.deepEqual(await look(), ['auto', 'autofit']);
  assert.equal(tagIn(await cell(0, 0), 'tcW').type, 'auto');
  assert.equal(await isOn('fitText'), true);
  await use('fitPage');
  assert.deepEqual([...await look(), tagIn(await tableLook(), 'tblW').w], ['pct', 'autofit', '5000']);
  assert.equal(await isOn('fitPage'), true);
  await use('fitFixed');
  assert.equal((await look())[1], 'fixed');
  assert.deepEqual([await isOn('fitFixed'), await isOn('fitPage')], [true, false]);
});

// ---- the text in the cells ----

test('where the text stands in its cell, and in which direction it runs', async () => {
  await table(SMALL, [0, 1]);
  for (const [id, value] of [['right', ['right', 'end']], ['justify', ['both']], ['center', ['center']], ['left', [undefined, 'left', 'start']], ['center', ['center']]]) {
    await use(id);
    assert.ok(value.includes(tagIn(await cell(0, 1), 'jc')?.val), id);
    assert.equal(tagIn(await cell(0, 0), 'jc'), undefined);
  }
  assert.equal(await isOn('cellTop'), true);
  await use('cellMiddle');
  assert.equal(tagIn(await cell(0, 1), 'vAlign').val, 'center');
  assert.equal(tagIn(await cell(0, 0), 'vAlign'), undefined);
  await use('cellBottom');
  assert.equal(tagIn(await cell(0, 1), 'vAlign').val, 'bottom');
  assert.deepEqual([await isOn('cellTop'), await isOn('cellBottom')], [false, true]);
  await use('cellTop');
  await use('cellDown');
  assert.equal(tagIn(await cell(0, 1), 'textDirection').val, 'tbRl');
  await use('cellUp');
  assert.equal(tagIn(await cell(0, 1), 'textDirection').val, 'btLr');
  assert.equal(await isOn('cellUp'), true);
  await use('cellAcross');
  assert.ok([undefined, 'lrTb'].includes(tagIn(await cell(0, 1), 'textDirection')?.val));
  assert.equal(await isOn('cellWraps'), true);
  await use('cellWraps');
  assert.match(await cell(0, 1), /<w:noWrap/);
});

test('the room around the text, in all cells or in some', async () => {
  await table(SMALL, [0, 1]);
  await use('cellMargins');
  assert.equal(await valueOf('cellMargin-left'), '0.19');
  await enter('cellMargin-left', '0.5');
  await enter('cellMargin-top', '0.3');
  const margins = partIn(await tableLook(), 'tblCellMar');
  near(Number(tagIn(margins, 'left').w), 0.5 * CM, 2);
  near(Number(tagIn(margins, 'top').w), 0.3 * CM, 2);
  assert.equal(await isOn('cellMarginsHere'), false);
  await use('cellMarginsHere');
  await enter('cellMargin-bottom', '1');
  await enter('cellMargin-right', '0.7');
  const own = partIn(await cell(0, 1), 'tcMar');
  near(Number(tagIn(own, 'bottom').w), CM, 2);
  near(Number(tagIn(own, 'left').w), 0.5 * CM, 2);
  assert.equal(partIn(await cell(0, 0), 'tcMar'), undefined);
  assert.equal(await isOn('cellMarginsHere'), true);
  await use('cellMarginsHere');
  assert.equal(partIn(await cell(0, 1), 'tcMar'), undefined);
  assert.equal(await valueOf('cellSpacing'), '0');
  await enter('cellSpacing', '0.1');
  assert.match(await tableXml(), /<w:tblCellSpacing [^>]*w:w="(2[789]|3\d)"/, 'the file has half of it on each side');
  await enter('cellSpacing', '0');
  assert.doesNotMatch(await tableXml(), /tblCellSpacing/);
});

// ---- its place ----

test('the table stands left, in the middle or right, and text runs around it', async () => {
  await table(SMALL);
  await use('fitText');
  await use('tableCentre');
  assert.equal(tagIn(await tableLook(), 'jc').val, 'center');
  assert.equal(await isOff('tableIndent'), true);
  await use('tableRight');
  assert.ok(['right', 'end'].includes(tagIn(await tableLook(), 'jc').val));
  await use('tableLeft');
  await enter('tableIndent', '1.5');
  near(Number(tagIn(await tableLook(), 'tblInd').w), 1.5 * CM);
  assert.equal(await isOff('tablePlace'), true);
  await use('tableWraps');
  assert.equal(await isOn('tableWraps'), true);
  assert.notEqual(tagIn(await tableLook(), 'tblpPr'), undefined);
  assert.equal(await isOff('tableCentre'), true, 'its place is said another way now');
  await use('tablePlace');
  await use('placeX-page', 'placeX-center');
  await use('placeY-page');
  await enter('placeY', '5');
  let place = tagIn(await tableLook(), 'tblpPr');
  assert.deepEqual([place.horzAnchor, place.tblpXSpec, place.vertAnchor], ['page', 'center', 'page']);
  near(Number(place.tblpY), 5 * CM);
  await enter('placeX', '2');
  await use('placeX-margin', 'placeY-margin', 'placeY-bottom');
  await enter('placeGap-left', '1');
  await enter('placeGap-bottom', '0.5');
  await enter('placeGap-top', '0.4');
  await enter('placeGap-right', '0.6');
  place = tagIn(await tableLook(), 'tblpPr');
  assert.deepEqual([place.horzAnchor, place.tblpXSpec, place.vertAnchor, place.tblpYSpec], ['margin', undefined, 'margin', 'bottom']);
  near(Number(place.tblpX), 2 * CM);
  assert.deepEqual([place.leftFromText, place.bottomFromText, place.topFromText, place.rightFromText].map((n) => Math.round(n / CM * 10) / 10), [1, 0.5, 0.4, 0.6]);
  assert.deepEqual([await isOn('placeX-margin'), await isOn('placeY-bottom'), await valueOf('placeX')], [true, true, '2']);
  for (const id of ['placeX-text', 'placeX-left', 'placeX-right', 'placeY-top', 'placeY-center', 'placeY-text']) {
    await use(id);
    assert.equal(await isOn(id), true, id);
  }
});

// ---- its content ----

test('rows in order', async () => {
  await table(BILL, [1, 0]);
  await use('tableSort');
  assert.equal(await valueOf('sortBy-1'), 'चीज़');
  assert.equal(await isOn('sortHeader'), true);
  await use('sortMake');
  assert.deepEqual((await texts()).map(([name]) => name), ['चीज़', 'आटा', 'चाय', 'दूध']);
  await undo();
  assert.deepEqual(await texts(), BILL);
  await openMenu('table');
  await use('tableSort');
  await pick('sortBy-1', 'sortBy-1-1');
  assert.equal(await isOn('sortKind-1-number'), true, 'they are numbers');
  await use('sortDown-1', 'sortMake');
  assert.deepEqual((await texts()).map(([, price]) => price), ['दाम', '120', '66', '45']);
});

test('rows in order: the second column decides where the first is the same, and the heading is none', async () => {
  await table([['ब', '10'], ['अ', '9'], ['ब', '9'], ['अ', '10']], [1, 0]);
  await use('tableSort');
  assert.equal(await isOn('sortHeader'), false, 'the first row looks like the others');
  assert.equal(await valueOf('sortBy-1'), 'कॉलम 1');
  assert.equal(await isOff('sortKind-2-text'), true);
  await pick('sortBy-2', 'sortBy-2-1');
  await use('sortKind-2-text', 'sortKind-2-number', 'sortKind-2-date', 'sortKind-2-number', 'sortMake');
  assert.deepEqual(await texts(), [['अ', '9'], ['अ', '10'], ['ब', '9'], ['ब', '10']]);
});

test('rows with joined cells stay', async () => {
  await table(BILL);
  await use('chooseColumn', 'mergeCells');
  assert.equal(await isOff('tableSort'), true);
});

test('the first row is on every page, and rows stay whole', async () => {
  await table(BILL, [0, 0]);
  await use('tableHeader');
  assert.match((await rows())[0], /<w:tblHeader/);
  assert.equal(await isOn('tableHeader'), true);
  await use('tableHeader');
  assert.doesNotMatch((await rows())[0], /<w:tblHeader(?! w:val="(?:0|false)")/);
  await use('chooseTable');
  assert.equal(await isOn('rowsWhole'), false);
  await use('rowsWhole');
  assert.equal((await rows()).filter((row) => /<w:cantSplit/.test(row)).length, 4);
  assert.equal(await isOn('rowsWhole'), true);
  await undo();
  assert.equal(await isOn('rowsWhole'), false);
});

test('a row that stays whole goes to the next page as a whole', async () => {
  await table(SMALL, [0, 0]);
  await button('मेनू बंद करें').tap();
  const pageOfCaret = () => page.evaluate(() => window.Asc.editor.getCurrentPage());
  await tap('page');
  await press('Enter', 40); // the first row takes nearly all of the first page
  await press('ArrowDown');
  await press('Enter', 14);
  assert.equal(await pageOfCaret(), 1, 'the end of the second row');
  await press('ArrowUp', 14);
  assert.equal(await pageOfCaret(), 0, 'its beginning');
  await openMenu('table');
  await use('rowsWhole');
  assert.equal(await pageOfCaret(), 1);
  assert.equal(await page.evaluate(() => window.Asc.editor.getCountPages()), 2);
  await undo();
  assert.equal(await pageOfCaret(), 0);
});

test('a formula in a cell', async () => {
  await table([['चाय', '120'], ['आटा', '45.5'], ['कुल', '']], [2, 1]);
  await use('tableFormula');
  assert.equal(await valueOf('formulaText'), 'SUM(ABOVE)');
  await use('formulaMake');
  const result = async () => (await texts())[2][1];
  assert.match(await saved(), /<w:instrText[^>]*> ?=SUM\(ABOVE\)/);
  assert.equal(await result(), '165.5');
  await use('tableFormula');
  await pick('formulaKind', 'formula-AVERAGE');
  assert.equal(await valueOf('formulaText'), 'AVERAGE(ABOVE)');
  await pick('formulaPart', 'formulaPart-LEFT');
  assert.equal(await valueOf('formulaText'), 'AVERAGE(LEFT)');
  const written = async (formula, look) => {
    await inMenu('formulaText').locator('input').fill(formula);
    await pick('formulaLook', `formulaLook-${look}`);
    await use('formulaMake');
    const text = await result();
    await use('tableFormula');
    return text;
  };
  assert.equal(await written('B1*2', ',0.00'), '240.00');
  assert.equal(await inMenu('formulaText').locator('input').inputValue(), 'B1*2', 'the formula that is there already');
  assert.equal(await valueOf('formulaLook'), '1,234.50');
  assert.equal(await written('B1*20', ',0.00'), '2,400.00');
  assert.equal(await written('B1*20000', '\u20b9,0.00'), '\u20b92,400,000.00');
  assert.equal(await written('B1', '0'), '120');
});

test('what the table is about, for people who cannot see it', async () => {
  await table(SMALL);
  await use('tableWords');
  await inMenu('wordsTitle').locator('input').fill('हिसाब');
  await inMenu('wordsText').locator('input').fill('चार खाने');
  await use('wordsMake');
  const xml = await tableLook();
  assert.deepEqual([tagIn(xml, 'tblCaption').val, tagIn(xml, 'tblDescription').val], ['हिसाब', 'चार खाने']);
  assert.equal(await valueOf('tableWords'), 'हिसाब');
});

test('the table becomes text', async () => {
  await table(SMALL);
  await pick('tableToText', 'toText-comma');
  const xml = await saved();
  assert.doesNotMatch(xml, /<w:tbl>/);
  assert.match(xml.replace(/<[^>]*>/g, ''), /एक,दो.*तीन,चार/s);
});

// ---- a table within a table ----

test('in a table within a table the menu is about the inner one', async () => {
  await table(SMALL, [0, 1]);
  await page.evaluate(() => window.Asc.editor.put_Table(2, 2));
  await phone.wait(200);
  await use('cellShade-FFFF00');
  const xml = await saved(), inner = xml.slice(xml.lastIndexOf('<w:tbl>'));
  assert.equal(tagIn(partIn(inner, 'tc'), 'shd').fill.toUpperCase(), 'FFFF00');
  assert.equal(xml.match(/FFFF00/gi).length, 1);
  await use('deleteTable');
  assert.equal(all(await saved(), 'tbl').length, 1);
});

test('every part of the menu has a test', async () => {
  await table(BILL);
  assert.deepEqual(await untested('#menu'), []);
});
