// The menu "table" of a presentation, which is there as long as a table is chosen or the caret is in one. What it does is
// read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, caret, choosePhoto, enter, fixture, inMenu, oneEditor, openFile, openMenu, page, phone, ready, save, untested, use, valueOf } from '../support/app.mjs';
import { attribute, drawn, emptySlide, file, isOff, isOn, near, number, pick, saved, undo } from '../support/menu-slide.mjs';
import { unzip } from '../support/office.mjs';
import { replaceEntries } from '../../web/js/converter/zip.js';

oneEditor('slide');

const press = async (key, times = 1) => { for (let i = 0; i < times; i++) await page.keyboard.press(key); await phone.wait(100); };
/** An empty slide with a table of these texts. The caret goes into the cell [row, column], and the menu "table" is open. */
async function table(rows, [row, column] = [0, 0]) {
  await emptySlide();
  const columns = rows[0].length;
  await page.evaluate(([columns, rows]) => window.Asc.editor.put_Table(columns, rows), [columns, rows.length]);
  await phone.wait(300);
  const first = await caret();
  await phone.tap(first.x + 4, first.y + first.height / 2);
  for (const [i, text] of rows.flat().entries()) {
    if (i) await press('Tab');
    if (text) await phone.type(text);
  }
  await press('Shift+Tab', rows.length * columns - 1 - (row * columns + column));
  await press('End');
  await openMenu('table');
}
/** The same, but the table is chosen as a whole, and no cell of it. */
async function whole(rows) {
  await table(rows);
  await button('मेनू बंद करें').tap();
  await press('Escape');
  await openMenu('table');
}
const SMALL = [['एक', 'दो'], ['तीन', 'चार']];
const BILL = [['चीज़', 'दाम'], ['चाय', '120'], ['आटा', '45'], ['दूध', '66']];
const CM = 360000;

const partsOf = (xml, name) => [...xml.matchAll(new RegExp(`<a:${name}(?=[ >])(?:[^>]*[^/])?>.*?</a:${name}>|<a:${name}(?=[ /])[^>]*/>`, 'gs'))].map(([part]) => part);
const frame = async () => { const [one] = (await drawn('slides/slide2')).filter(({ kind }) => kind === 'graphicFrame'); return one; };
const tableXml = async () => partsOf((await frame()).xml, 'tbl')[0];
const cells = async () => partsOf(await tableXml(), 'tr').map((row) => partsOf(row, 'tc'));
const cell = async (row, column) => partsOf((await cells())[row][column], 'tcPr')[0] ?? '';
const textOf = (xml) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(([, text]) => text).join('');
const texts = async () => (await cells()).map((row) => row.map(textOf));
/** The first colour in a piece of XML, or null. */
const colourIn = (xml) => attribute(xml ?? '', 'a:srgbClr', 'val')?.toUpperCase() ?? null;
/** What a cell is filled with: a colour, the name of another kind, or undefined for the look of the design. */
const fillOf = (look) => { const rest = look.replace(/<a:ln[A-Z].*?<\/a:ln\w+>/gs, ''), kind = rest.match(/<a:(noFill|solidFill|gradFill|pattFill|blipFill)/)?.[1]; return kind === 'solidFill' ? colourIn(rest) : kind; };
/** The lines around a cell: {L, R, T, B}, each null for none, or {colour, width, dash}. A side that the design decides is not there. */
const linesOf = (look) => Object.fromEntries([...look.matchAll(/<a:ln([LRTB])[ >].*?<\/a:ln\1>/gs)].map(([line, side]) => [side, line.includes('<a:noFill') ? null : {
  colour: colourIn(line), width: Math.round(number(line, `a:ln${side}`, 'w') / 1270) / 10, dash: attribute(line, 'a:prstDash', 'val') ?? 'solid',
}]));

// ---- the menu itself ----

test('the menu is there for a table only, whether it is chosen or written in', async () => {
  await emptySlide();
  await openMenu('home');
  assert.equal(await page.locator('[data-menu=table]').count(), 0);
  await table(SMALL);
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'टेबल');
  assert.equal(await page.locator('[data-menu=shape]').count(), 0);
  await whole(SMALL);
  assert.deepEqual(await texts(), SMALL);
  await use('deleteTable');
  assert.equal(await page.locator('[data-menu=table]').count(), 0);
  assert.equal(await frame(), undefined);
  await undo();
  assert.deepEqual(await texts(), SMALL);
});

// ---- rows, columns, cells ----

test('a cell, a row, a column and all of the table are chosen', async () => {
  const chosen = async (id) => { await use(id); return (await page.evaluate(() => window.Asc.editor.asc_GetSelectedText())).trim().split(/\s+/); };
  await table(SMALL, [0, 1]);
  assert.deepEqual(await chosen('chooseRow'), ['एक', 'दो']);
  await table(SMALL, [0, 1]);
  assert.deepEqual(await chosen('chooseColumn'), ['दो', 'चार']);
  assert.deepEqual(await chosen('chooseTable'), ['एक', 'दो', 'तीन', 'चार']);
  await table(SMALL, [1, 0]);
  await use('chooseCell', 'cellShade-FFFF00');
  assert.deepEqual((await Promise.all([[0, 0], [1, 0], [1, 1]].map(([row, column]) => cell(row, column)))).map(fillOf), [undefined, 'FFFF00', undefined]);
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
  assert.deepEqual(await texts(), [['एक', 'दो', ''], ['तीन', 'चार', '']]);
});

test('cells become one, and one becomes several', async () => {
  await table(SMALL);
  assert.equal(await isOff('mergeCells'), true);
  await use('chooseRow');
  await use('mergeCells');
  const [first, second] = (await cells())[0];
  assert.equal(attribute(first, 'a:tc', 'gridSpan'), '2');
  assert.match(second, /<a:tc [^>]*hMerge="(1|true)"/);
  await use('splitCells');
  await enter('splitColumns', '3');
  await enter('splitRows', '2');
  await use('splitMake');
  assert.equal((await cells()).length, 3);
  assert.equal((await cells())[0].filter((one) => !/hMerge/.test(one)).length, 3);
});

// ---- how it looks ----

test('the designs are shown as little pictures', async () => {
  await table(BILL);
  const design = async () => { const id = (await tableXml()).match(/<a:tableStyleId>([^<]*)</)[1]; return (await saved('tableStyles')).match(new RegExp(`styleId="\\${id}"[^>]*styleName="([^"]*)"`))[1]; };
  assert.equal(await design(), 'Medium Style 2 - Accent 1');
  assert.equal(await valueOf('tableStyle'), 'मध्यम 2, रंग 1');
  await use('tableStyle');
  const designs = page.locator('#menu [data-tool^=tableStyle-]');
  assert.ok(await designs.count() > 70);
  await page.waitForFunction(() => { const [first] = document.querySelectorAll('#menu [data-tool^=tableStyle-] img'); return first.complete && first.naturalWidth > 0; });
  assert.equal(await page.locator('#menu [data-tool^=tableStyle-][aria-pressed=true]').count(), 1);
  const names = await designs.evaluateAll((all) => all.map((one) => one.getAttribute('aria-label')));
  assert.deepEqual(names.filter((name) => /[A-Za-z]/.test(name)), []);
  assert.equal(new Set(names).size, names.length, 'no two have the same name');
  const chosen = page.getByRole('button', { name: 'गहरी 1, रंग 3', exact: true });
  await chosen.scrollIntoViewIfNeeded();
  await chosen.tap();
  await phone.wait(150);
  assert.equal(await design(), 'Dark Style 1 - Accent 3');
  await undo();
  assert.equal(await design(), 'Medium Style 2 - Accent 1');
});

test('what the design does with the first row, the last one and the others', async () => {
  await table(BILL);
  const flags = async () => ['firstRow', 'lastRow', 'firstCol', 'lastCol', 'bandRow', 'bandCol'].map((name) => ({ 1: 1, true: 1 }[attribute(partsOf(await_, 'tblPr')[0], 'a:tblPr', name)] ?? 0)).join('');
  let await_ = await tableXml();
  assert.equal(await flags(), '100010');
  for (const [id, before, after] of [
    ['lookHeader', true, '000010'], ['lookTotal', false, '010010'], ['lookFirst', false, '011010'], ['lookLast', false, '011110'], ['lookRows', true, '011100'], ['lookColumns', false, '011101'],
  ]) {
    assert.equal(await isOn(id), before, id);
    await use(id);
    assert.equal(await isOn(id), !before, id);
    await_ = await tableXml();
    assert.equal(await flags(), after, id);
  }
});

test('a colour for the cell at the caret, for the chosen ones, and for all of a chosen table', async () => {
  const fills = async () => (await cells()).map((row) => row.map((one) => fillOf(partsOf(one, 'tcPr')[0] ?? '')));
  await table(SMALL, [0, 1]);
  assert.equal(await isOn('cellShade-none'), false, 'the design has a colour for the first row');
  await use('cellShade-FFFF00');
  assert.deepEqual(await fills(), [[undefined, 'FFFF00'], [undefined, undefined]]);
  assert.equal(await isOn('cellShade-FFFF00'), true);
  await use('chooseColumn', 'cellShade-92D050');
  assert.deepEqual(await fills(), [[undefined, '92D050'], [undefined, '92D050']]);
  await use('cellShade-none');
  assert.deepEqual(await fills(), [[undefined, 'noFill'], [undefined, 'noFill']]);
  assert.equal(await isOn('cellShade-none'), true);
  for (const colour of ['FF0000', 'FFC000', '00B050', '00B0F0', '0070C0', '7030A0', 'C00000', '002060', 'FFFFFF', 'BFBFBF', '7F7F7F', '404040', '000000']) {
    await use(`cellShade-${colour}`);
    assert.deepEqual((await fills()).map(([, fill]) => fill), [colour, colour]);
  }
  await use('cellShadeMore');
  await enter('cellShadeCode', '#12AB34');
  assert.deepEqual((await fills()).map(([, fill]) => fill), ['12AB34', '12AB34']);
  await whole(SMALL);
  await use('cellShade-FFC000');
  assert.deepEqual(await fills(), [['FFC000', 'FFC000'], ['FFC000', 'FFC000']]);
  await undo();
  assert.deepEqual(await fills(), [[undefined, undefined], [undefined, undefined]], 'one step for all of them');
});

test('cells are filled with two colours, a pattern or a picture, and something shines through', async () => {
  await table(SMALL, [1, 1]);
  await use('cellShade-FF0000', 'cellFill');
  assert.equal(await valueOf('fillKind'), 'एक रंग');
  await enter('fillFaint', '40');
  assert.equal(number(await cell(1, 1), 'a:alpha', 'val'), 60000);
  await pick('fillKind', 'fill-gradient');
  await use('fillWay-0');
  assert.equal(fillOf(await cell(1, 1)), 'gradFill');
  assert.equal(number(await cell(1, 1), 'a:lin', 'ang'), 0);
  await pick('fillKind', 'fill-pattern');
  assert.equal(fillOf(await cell(1, 1)), 'pattFill');
  await choosePhoto(() => pick('fillKind', 'fill-picture'), 40, 30);
  assert.equal(await valueOf('fillKind'), 'तस्वीर');
  const name = attribute(await cell(1, 1), 'a:blip', 'r:embed'), { xml, names } = unzip(await file());
  const target = xml('ppt/slides/_rels/slide2.xml.rels').match(new RegExp(`<Relationship [^>]*Id="${name}"[^>]*>`))[0].match(/Target="\.\.\/([^"]*)"/)[1];
  assert.ok(names.includes(`ppt/${target}`), 'the picture is in the file');
  assert.equal(fillOf(await cell(0, 0)), undefined);
  await undo();
  assert.equal(fillOf(await cell(1, 1)), 'pattFill');
  await pick('fillKind', 'fill-none');
  assert.equal(fillOf(await cell(1, 1)), 'noFill');
});

test('borders: which ones, and what lines they are', async () => {
  await table(SMALL, [0, 0]);
  await use('chooseTable', 'cellBorders');
  await use('cellBorder-none');
  assert.equal(await isOn('cellBorder-none'), true);
  assert.deepEqual(linesOf(await cell(0, 0)), { L: null, R: null, T: null, B: null });
  await pick('lineKind', 'line-dash');
  await enter('lineSize', '1.5');
  await use('lineColour-FF0000');
  await use('cellBorder-outer');
  assert.deepEqual([await isOn('cellBorder-outer'), await isOn('cellBorder-all'), await isOn('cellBorder-rows')], [true, false, false]);
  const red = { colour: 'FF0000', width: 1.5, dash: 'dash' };
  assert.deepEqual(linesOf(await cell(0, 0)), { L: red, R: null, T: red, B: null });
  await use('cellBorder-inner');
  assert.deepEqual(linesOf(await cell(0, 0)), { L: red, R: red, T: red, B: red });
  assert.equal(await isOn('cellBorder-all'), true);
  // Another line for the borders that are there.
  const DASHES = { solid: 'solid', roundDots: 'sysDot', squareDots: 'sysDash', dashDot: 'dashDot', longDash: 'lgDash', longDashDot: 'lgDashDot', longDashDotDot: 'lgDashDotDot' };
  for (const [id, dash] of Object.entries(DASHES)) {
    await pick('lineKind', `line-${id}`);
    assert.deepEqual(linesOf(await cell(1, 1)).B, { ...red, dash }, id);
  }
  assert.equal(await valueOf('lineKind'), 'लंबा टुकड़ा और दो बिंदु');
  const { dash } = linesOf(await cell(1, 1)).B, line = { ...red, dash };
  await use('cellBorder-rows', 'cellBorder-top');
  assert.deepEqual([linesOf(await cell(0, 0)), linesOf(await cell(1, 0))], [{ L: line, R: line, T: null, B: null }, { L: line, R: line, T: null, B: line }]);
  await use('cellBorder-all');
  assert.deepEqual(linesOf(await cell(0, 0)).T, line);
  await use('cellBorder-columns', 'cellBorder-left', 'cellBorder-right', 'cellBorder-bottom');
  assert.deepEqual(linesOf(await cell(1, 1)), { L: null, R: null, T: line, B: null });
  await use('lineColourMore');
  await enter('lineColourCode', '00AA11');
  assert.equal(linesOf(await cell(1, 1)).T.colour, '00AA11');
});

test('at the caret the borders are those of its cell, and those of the design are told as well', async () => {
  await table(SMALL, [1, 0]);
  await use('cellBorders');
  assert.equal(await isOn('cellBorder-top'), true, 'the design has a white line here');
  assert.equal(await page.evaluate(() => window.Daftar.table(window.Asc.editor).borders.top.colour), '#ffffff');
  await use('cellBorder-none');
  assert.deepEqual(linesOf(await cell(1, 0)), { L: null, R: null, T: null, B: null });
  assert.deepEqual(linesOf(await cell(0, 0)), { B: null }, 'its neighbour has the same line');
  assert.deepEqual(linesOf(await cell(0, 1)), {});
  assert.equal(await isOff('cellBorder-rows'), true, 'a single cell has none within it');
});

// ---- its size ----

test('the width of a column and the height of a row', async () => {
  await table(SMALL, [0, 1]);
  const widths = async () => partsOf(await tableXml(), 'gridCol').map((column) => number(column, 'a:gridCol', 'w')), heights = async () => partsOf(await tableXml(), 'tr').map((row) => number(row, 'a:tr', 'h'));
  const [first] = await widths(), [, last] = await heights();
  await enter('columnWidth', '4');
  near((await widths())[1], 4 * CM, 400);
  near((await widths())[0], first, 400);
  assert.equal(await valueOf('columnWidth'), '4');
  await enter('rowHeight', '3');
  near((await heights())[0], 3 * CM, 400);
  near((await heights())[1], last, 400);
  assert.equal(await valueOf('rowHeight'), '3');
  near(number((await frame()).xml, 'a:ext', 'cy'), 3 * CM + last, 800);
  await use('evenColumns');
  { const [one, other] = await widths(); near(one, other, 400); near(one + other, first + 4 * CM, 800); }
  await use('evenRows');
  { const [one, other] = await heights(); near(one, other, 400); near(one + other, 3 * CM + last, 800); }
});

test('how large the table is as a whole', async () => {
  await whole(SMALL);
  const size = async () => { const { width, height } = await frame(); return [width, height]; };
  await enter('drawingWidth', '10');
  near((await size())[0], 100, 0.1);
  await enter('drawingHeight', '6');
  near((await size())[1], 60, 0.1);
  near((await size())[0], 100, 0.1);
  await use('keepsRatio');
  assert.equal(await isOn('keepsRatio'), true);
  await enter('drawingWidth', '20');
  near((await size())[0], 200, 0.1);
  near((await size())[1], 120, 0.1);
  assert.match((await frame()).xml, /noChangeAspect="(1|true)"/);
  await undo();
  near((await size())[1], 60, 0.1);
});

// ---- the text in the cells ----

test('where the text stands in its cell, and which way it runs', async () => {
  await table(SMALL, [0, 0]);
  for (const [id, algn] of [['center', 'ctr'], ['right', 'r'], ['justify', 'just'], ['left', 'l']]) {
    await use(id);
    assert.equal(attribute((await cells())[0][0], 'a:pPr', 'algn') ?? 'l', algn, id);
  }
  for (const [id, anchor] of [['cellMiddle', 'ctr'], ['cellBottom', 'b'], ['cellTop', 't']]) {
    await use(id);
    assert.equal(attribute(await cell(0, 0), 'a:tcPr', 'anchor') ?? 't', anchor, id);
    assert.equal(await isOn(id), true, id);
  }
  for (const [id, way] of [['cellDown', 'vert'], ['cellUp', 'vert270'], ['cellAcross', 'horz']]) {
    await use(id);
    assert.equal(attribute(await cell(0, 0), 'a:tcPr', 'vert') ?? 'horz', way, id);
    assert.equal(await isOn(id), true, id);
  }
  assert.equal(attribute(await cell(0, 1), 'a:tcPr', 'vert'), undefined);
  await whole(SMALL);
  await use('cellMiddle');
  for (const [row, column] of [[0, 0], [0, 1], [1, 0], [1, 1]]) assert.equal(attribute(await cell(row, column), 'a:tcPr', 'anchor'), 'ctr');
});

test('the room around the text', async () => {
  await table(SMALL, [0, 0]);
  await use('cellMargins');
  assert.equal(await valueOf('cellMargin-left'), '0.25');
  for (const [side, name, cm] of [['top', 'marT', '0.3'], ['bottom', 'marB', '0.4'], ['left', 'marL', '0.5'], ['right', 'marR', '0.6']]) {
    await enter(`cellMargin-${side}`, cm);
    near(number(await cell(0, 0), 'a:tcPr', name), Number(cm) * CM, 200);
    assert.equal(await valueOf(`cellMargin-${side}`), cm);
  }
  near(number(await cell(0, 0), 'a:tcPr', 'marT'), 0.3 * CM, 200);
  near(Number(attribute(await cell(0, 1), 'a:tcPr', 'marL') ?? 91440), 91440, 200);
});

// ---- its place ----

test('where it lies on the slide, and what it is called', async () => {
  await table(SMALL);
  await enter('drawingX', '2');
  await enter('drawingY', '3');
  { const { x, y } = await frame(); near(x, 20, 0.1); near(y, 30, 0.1); }
  assert.equal(await valueOf('drawingX'), '2');
  const [slideWidth, slideHeight] = await page.evaluate(() => [window.Asc.editor.get_PresentationWidth(), window.Asc.editor.get_PresentationHeight()].map((size) => size / 36000));
  const { width, height } = await frame();
  for (const [id, key, mm] of [
    ['alignLeft', 'x', 0], ['alignCentre', 'x', (slideWidth - width) / 2], ['alignRight', 'x', slideWidth - width],
    ['alignTop', 'y', 0], ['alignMiddle', 'y', (slideHeight - height) / 2], ['alignBottom', 'y', slideHeight - height],
  ]) {
    await use(id);
    near((await frame())[key], mm, 0.1);
  }
  const { name } = await frame();
  await use('drawingWords');
  await inMenu('wordsTitle').locator('input').fill('हिसाब');
  await inMenu('wordsText').locator('input').fill('दिसंबर की बिक्री');
  await use('wordsMake');
  const { xml } = await frame();
  assert.deepEqual(['title', 'descr', 'name'].map((key) => attribute(xml, 'p:cNvPr', key) ?? ''), ['हिसाब', 'दिसंबर की बिक्री', name ?? '']);
  await use('cellShade-FFFF00');
  assert.equal(attribute((await frame()).xml, 'p:cNvPr', 'title'), 'हिसाब', 'another change keeps it');
});

/** Chooses the drawings of the slide that have these kinds. */
const chooseKinds = (...kinds) => page.evaluate((kinds) => {
  const { Asc: { editor: api }, Daftar } = window;
  Daftar.chooseDrawings(api, Daftar.drawings(api).filter(({ kind }) => kinds.includes(kind)).map(({ id }) => id));
}, kinds);

test('it lies above or below the others', async () => {
  await table(SMALL);
  await button('मेनू बंद करें').tap();
  await page.evaluate(() => { window.Asc.editor.AddShapeOnCurrentPage('rect'); window.Asc.editor.AddShapeOnCurrentPage('ellipse'); });
  await chooseKinds('table');
  await openMenu('table');
  const kinds = async () => (await drawn('slides/slide2')).map(({ kind, preset }) => preset ?? kind);
  assert.deepEqual(await kinds(), ['graphicFrame', 'rect', 'ellipse']);
  for (const [id, now] of [['forward', ['rect', 'graphicFrame', 'ellipse']], ['toFront', ['rect', 'ellipse', 'graphicFrame']], ['backward', ['rect', 'graphicFrame', 'ellipse']], ['toBack', ['graphicFrame', 'rect', 'ellipse']]]) {
    await use(id);
    assert.deepEqual(await kinds(), now, id);
  }
});

test('several tables have a menu of their own, and beside a shape a table goes along with it', async () => {
  await table(SMALL);
  await button('मेनू बंद करें').tap();
  await page.evaluate(() => { window.Asc.editor.put_Table(3, 1); window.Asc.editor.AddShapeOnCurrentPage('rect'); });
  await phone.wait(200);
  const middles = async () => (await drawn('slides/slide2')).map(({ y, height }) => y + height / 2);
  await chooseKinds('table', 'shape');
  await openMenu('home');
  const menus = await page.locator('#menu [data-menu]').evaluateAll((tabs) => tabs.map((tab) => tab.dataset.menu));
  assert.deepEqual(menus.slice(0, menus.indexOf('file')), ['shape']); // those that are always there come after it
  await chooseKinds('table');
  await openMenu('tables');
  assert.equal(await page.locator('[data-menu=table]').count(), 0);
  assert.equal(await valueOf('drawingsList'), '2');
  await use('alignToSlide');
  assert.equal(await isOn('alignToSlide'), true);
  await use('evenDown', 'evenAcross', 'alignMiddle');
  { const [one, other, shape] = await middles(); near(one, other, 0.1); assert.ok(Math.abs(shape - one) > 1); }
});

test('every part is large enough for a finger, has a name, and was used here', async () => {
  await table(SMALL);
  assert.deepEqual(await phone.tooTight(), []);
  const elsewhere = ['drawingsList', 'group', 'ungroup', 'mergeShapes']; // see slide-drawings.test.mjs
  assert.deepEqual((await untested('#menu')).filter((id) => !elsewhere.includes(id)), []);
});

test('the file says how large the table is: as it was, until somebody changes it', async () => {
  const name = 'ppt/slides/slide1.xml', bytes = fixture('rare.pptx'), before = unzip(bytes).xml(name), HEIGHT = 1000000; // more than its rows have together
  const xml = before.replace(/(<p:xfrm>.*?<a:ext cx="\d+" cy=")\d+/s, `$1${HEIGHT}`);
  assert.notEqual(xml, before);
  await openFile('slide', await phone.addFile('हिसाब.pptx', replaceEntries(bytes, { [name]: new TextEncoder().encode(xml) })));
  await ready();
  const size = async () => { await save('slide'); return unzip((await phone.files())['हिसाब.pptx']).xml(name).match(/<p:xfrm.*?<a:ext cx="(\d+)" cy="(\d+)"/s).slice(1).map(Number); };
  await chooseKinds('table');
  await openMenu('table');
  await use('cellShade-FFFF00');
  assert.deepEqual(await size(), [3657600, HEIGHT]);
  await enter('columnWidth', '4');
  { const [width, height] = await size(); near(width, 8 * CM, 400); near(height, 914400, 400); }
});
