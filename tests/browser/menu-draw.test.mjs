// The menu "draw" of a document: writing and drawing with the finger or a pen, as fingers do it. What came of it is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, enter, inMenu, message, oneEditor, openMenu, page, phone, ready, save, tap, tool, untested, use, valueOf } from '../support/app.mjs';
import { wordText } from '../support/office.mjs';
import { attribute, file, isOff, isOn, near, number, saved, undo, write } from '../support/menu-word.mjs';

oneEditor('word');

/** Places on the file, in parts of its width and height, as those of the screen. */
async function at(...places) {
  const { x, y, width, height } = await page.locator('#holder').boundingBox();
  return places.map(([across, down]) => [x + across * width, y + down * height]);
}
/** The way of a finger from corner to corner. */
const way = (corners, count = 8) => corners.flatMap(([x, y], i) => {
  const [toX, toY] = corners[i + 1] ?? [];
  return i === corners.length - 1 ? [[x, y]] : Array.from({ length: count }, (_, j) => [x + (toX - x) * j / count, y + (toY - y) * j / count]);
});
/** It rests for a moment before it goes up: after a finger that goes in full speed Chromium takes the next tap for one that stops the scrolling. */
async function stroke(...corners) {
  const [first, ...steps] = await at(...way(corners));
  await phone.drag([first], ...steps.map((place) => [place]), 100);
  await phone.wait(100);
}
/** The same for a pen of the kind that some phones have. */
async function penStroke(...corners) {
  const device = await page.context().newCDPSession(page), places = await at(...way(corners));
  const send = (type, [x, y], buttons) => device.send('Input.dispatchMouseEvent', { type, x, y, button: 'left', buttons, clickCount: 1, pointerType: 'pen' });
  await send('mousePressed', places[0], 1);
  for (const place of places) await send('mouseMoved', place, 1);
  await send('mouseReleased', places.at(-1), 0);
  await phone.wait(100);
}
const tapAt = async (...places) => { for (const [x, y] of await at(...places)) { await phone.tap(x, y); await phone.wait(100); } };
const round = (x, y, wide, high, turns = 1) => Array.from({ length: 30 }, (_, i) => { const angle = i / 29 * turns * 2 * Math.PI; return [x + wide * Math.sin(angle), y - high * Math.cos(angle)]; });

const mode = () => page.evaluate(() => window.Daftar.inkMode(window.Asc.editor));
const isPageView = () => page.evaluate(() => !window.Daftar.isPhoneView());
/** The drawings in the saved file, in the order in which they were made: where they are and how large, in mm, and their xml. */
async function drawings() {
  const xml = await saved();
  return [...xml.matchAll(/<wp:anchor.*?<\/wp:anchor>/gs)].map(([one]) => {
    const place = (axis) => Number(one.match(new RegExp(`<wp:position${axis}.*?<wp:posOffset>(-?\\d+)`, 's'))[1]) / 36000;
    return { xml: one, at: number(one, 'wp:anchor', 'relativeHeight'), x: place('H'), y: place('V'), width: number(one, 'wp:extent', 'cx') / 36000, height: number(one, 'wp:extent', 'cy') / 36000 };
  }).sort((a, b) => a.at - b.at);
}
const line = ({ xml }) => xml.match(/<a:ln.*?<\/a:ln>/s)[0];
const colour = (one) => attribute(line(one), 'a:srgbClr', 'val').toUpperCase();
const width = (one) => number(line(one), 'a:ln', 'w') / 36000;
const preset = ({ xml }) => attribute(xml, 'a:prstGeom', 'prst') ?? null;
const steps = ({ xml }) => [...xml.matchAll(/<a:(moveTo|lnTo|cubicBezTo|close)\b/g)].map(([, name]) => name);

/** The pen as it is when nobody has changed it, and the file empty. */
async function begin(...ids) {
  if (await mode()) await tap('drawEnd');
  await write('draw', 'नमस्ते');
  await use(...ids);
}
const end = async () => { if (await mode()) await tap('drawEnd'); await phone.wait(100); };

test('a pen writes where the finger goes, in its colour and as thick as it is', async () => {
  await begin('pen2');
  assert.equal(await isPageView(), true);
  assert.equal(await page.locator('#menu').isVisible(), false);
  await message('दो उँगलियाँ');
  await stroke([0.3, 0.3], [0.5, 0.4], [0.7, 0.3]);
  await stroke([0.3, 0.5], [0.7, 0.5]);
  await end();
  assert.equal(await mode(), null);
  const [one, two] = await drawings();
  assert.equal(colour(one), 'FF0000');
  near(width(one), 0.5, 0.01);
  near(one.width, 84, 8); // of 210 mm of paper
  near(two.width, 84, 8);
  near(two.y - one.y, one.height * 2, 6);
  assert.match(one.xml, /<a:noFill/);
  assert.ok(steps(one).length < 14, `${steps(one)}`);
  await tapAt([0.6, 0.1]);
  await page.keyboard.type('!'); // now a finger does again what it always does
  assert.deepEqual(wordText(await file()), ['नमस्ते!']);
});

test('the pen writes on after a stroke, and a tap makes a dot', async () => {
  await begin('pen1');
  await tapAt([0.5, 0.4]);
  await stroke([0.3, 0.5], [0.4, 0.6]);
  await end();
  const [dot, more] = await drawings();
  near(dot.width, 0.5, 0.01); // as long as wide
  assert.equal(colour(dot), '000000');
  assert.equal(attribute(line(dot), 'a:ln', 'cap'), 'flat');
  assert.equal(attribute(line(more), 'a:ln', 'cap'), 'rnd');
  assert.ok(more.height > 10);
});

test('a corner stays sharp, and a curve does not swing out', async () => {
  await begin('pen1');
  await stroke([0.3, 0.3], [0.6, 0.3], [0.6, 0.4]);
  await stroke(...round(0.5, 0.6, 0.2, 0.1));
  await stroke([0.2, 0.8], [0.5, 0.85], [0.6, 0.8]); // the bend is a smaller one
  await end();
  const [angle, ring, bent] = await drawings();
  const ends = [...bent.xml.matchAll(/<a:cubicBezTo>.*?<\/a:cubicBezTo>/gs)].map(([one]) => [...one.matchAll(/<a:pt x="(\d+)" y="(\d+)"/g)].at(-1).slice(1).map(Number)), size = Math.max(...ends.map(([x]) => x));
  assert.ok(ends.some(([x]) => x > size * 0.68 && x < size * 0.75) && ends.some(([x]) => x > size * 0.75 && x < size * 0.82), `${ends}`); // it goes straight until just before the bend
  near(angle.width, ring.width * 3 / 4, 1.2);
  near(angle.height, ring.height / 2, 1.2);
  assert.ok(steps(ring).length < 40, `${steps(ring).length}`); // it does not go from dot to dot of the screen
});

test('a finger that the phone takes away writes nothing, and the next one does', async () => {
  await begin('pen1');
  const device = await page.context().newCDPSession(page), send = (type, ...places) => device.send('Input.dispatchTouchEvent', { type, touchPoints: places.map(([x, y]) => ({ x, y })) });
  const [first, ...more] = await at(...way([[0.3, 0.3], [0.7, 0.3]]));
  await send('touchStart', first);
  for (const place of more) await send('touchMove', place);
  await send('touchCancel');
  await stroke([0.3, 0.5], [0.4, 0.5]);
  await end();
  const all = await drawings();
  assert.equal(all.length, 1);
  assert.ok(all[0].width < 30, `${all[0].width}`);
});

test('the look of a pen: its colour, how thick it is and how much shines through', async () => {
  await begin('pen3');
  await stroke([0.3, 0.3], [0.7, 0.3]);
  await tap('penLook');
  await use('penColour-7030A0');
  await enter('penWidth', '2');
  await enter('penFaint', '40');
  assert.equal(await mode(), 'pen');
  await stroke([0.3, 0.2], [0.7, 0.2]);
  await end();
  const [before, after] = await drawings();
  assert.equal(colour(before), '0070C0');
  assert.equal(colour(after), '7030A0');
  near(width(after), 2, 0.01);
  near(number(line(after), 'a:alpha', 'val'), 60000, 500);
});

test('the highlighter lets the text shine through', async () => {
  await begin('highlighter');
  await stroke([0.1, 0.12], [0.4, 0.12]);
  await end();
  const [one] = await drawings();
  assert.equal(colour(one), 'FFFF00');
  near(width(one), 4, 0.01);
  near(number(line(one), 'a:alpha', 'val'), 50000, 500);
  assert.equal(attribute(line(one), 'a:ln', 'cap'), 'flat');
});

test('the pencil is thin and grey', async () => {
  await begin('pencil');
  await stroke([0.3, 0.3], [0.7, 0.3]);
  await end();
  const [one] = await drawings();
  assert.equal(colour(one), '404040');
  near(width(one), 0.35, 0.01);
});

test('the eraser takes away the strokes that it touches, and nothing else', async () => {
  await begin('pen1');
  for (const down of [0.3, 0.4, 0.5]) await stroke([0.3, down], [0.7, down]);
  await tap('inkEraser');
  await stroke([0.5, 0.35], [0.5, 0.45]);
  await tap('pen1');
  await stroke([0.3, 0.2], [0.7, 0.2]);
  await end();
  assert.equal((await drawings()).length, 3);
  await openMenu('draw');
  await use('inkRemoveAll');
  assert.equal((await drawings()).length, 0);
  assert.equal(await isOff('inkRemoveAll'), true);
  assert.match(await saved(), /नमस्ते/);
  await undo();
  assert.equal((await drawings()).length, 3);
});

test('undo takes back a stroke, and the pen stays', async () => {
  await begin('pen1');
  await stroke([0.3, 0.3], [0.7, 0.3]);
  await stroke([0.3, 0.4], [0.7, 0.4]);
  await undo();
  assert.equal(await mode(), 'pen');
  await stroke([0.3, 0.5], [0.7, 0.6]);
  await undo();
  await button('फिर से करें').tap();
  await stroke([0.3, 0.2], [0.7, 0.2]);
  await end();
  assert.equal((await drawings()).length, 3);
});

test('with the ruler every stroke is a straight line', async () => {
  await begin('inkStraight', 'pen1');
  await stroke([0.3, 0.3], [0.5, 0.45], [0.7, 0.305]);
  await stroke([0.3, 0.3], [0.2, 0.45], [0.6, 0.5]);
  await end();
  const [flat, leaning] = await drawings();
  assert.deepEqual(steps(flat), ['moveTo', 'lnTo']);
  assert.equal(flat.height, 0);
  assert.deepEqual(steps(leaning), ['moveTo', 'lnTo']);
  assert.ok(leaning.height > 20);
  await openMenu('draw');
  await use('inkStraight');
});

test('drawn forms become real shapes', async () => {
  await begin('inkShapes', 'pen2');
  await stroke(...round(0.5, 0.25, 0.25, 0.08));
  await stroke([0.2, 0.4], [0.7, 0.4], [0.7, 0.5], [0.2, 0.5], [0.2, 0.4]);
  await stroke([0.2, 0.6], [0.5, 0.65], [0.3, 0.75], [0.2, 0.6]);
  await end();
  const [ellipse, rect, triangle] = await drawings();
  assert.equal(preset(ellipse), 'ellipse');
  near(ellipse.width, 105, 5);
  assert.equal(preset(rect), 'rect');
  assert.equal(colour(rect), 'FF0000');
  assert.deepEqual(steps(triangle), ['moveTo', 'lnTo', 'lnTo', 'lnTo', 'close']);
  await openMenu('draw');
  await use('inkShapes');
  assert.equal(await isOn('inkShapes'), false);
});

test('the lasso chooses what it goes around, and strokes become shapes later, too', async () => {
  await begin('pen1');
  await stroke(...round(0.3, 0.3, 0.1, 0.05));
  await stroke([0.2, 0.4], [0.4, 0.4], [0.4, 0.48], [0.2, 0.48], [0.2, 0.4]);
  await stroke([0.8, 0.6], [0.9, 0.7]);
  await end();
  await openMenu('draw');
  assert.equal(await isOff('inkToShape'), true);
  await use('inkLasso');
  await stroke(...round(0.3, 0.38, 0.25, 0.2));
  assert.equal(await mode(), null);
  assert.equal(await page.evaluate(() => window.Daftar.drawings(window.Asc.editor).filter(({ isChosen }) => isChosen).length), 2);
  await openMenu('draw');
  await use('inkToShape');
  assert.deepEqual((await drawings()).map(preset), ['ellipse', 'rect', null]);
  await undo();
  assert.deepEqual((await drawings()).map(preset), [null, null, null]);
});

test('a lasso around nothing says so', async () => {
  await begin('inkLasso');
  await stroke(...round(0.5, 0.5, 0.2, 0.1));
  await message('इस घेरे में');
  assert.equal(await mode(), null);
});

/** How far the caret has gone up on the screen. */
const scrolled = () => page.evaluate(() => -document.getElementById('id_target_cursor').getBoundingClientRect().y);

test('two fingers move the page or make it larger, and write nothing', async () => {
  await begin('pen1');
  const [[x, y]] = await at([0.4, 0.7]);
  const zoom = () => page.evaluate(() => window.Daftar.zoom(window.Asc.editor)), was = await zoom();
  await phone.drag([[x, y - 100], [x + 60, y - 100]], ...Array.from({ length: 10 }, (_, i) => [[x - 10 * i, y - 100], [x + 60 + 10 * i, y - 100]]), 200);
  await phone.wait(500);
  assert.ok(await zoom() > was * 1.3, `${was} → ${await zoom()}`);
  const before = await scrolled();
  await phone.drag([[x, y], [x + 90, y]], ...Array.from({ length: 10 }, (_, i) => [[x, y - 20 * (i + 1)], [x + 90, y - 20 * (i + 1)]]), 200);
  await phone.wait(800);
  assert.ok(await scrolled() > before + 100, `${before} → ${await scrolled()}`);
  assert.equal(await mode(), 'pen');
  await stroke([0.3, 0.5], [0.7, 0.5]);
  await end();
  assert.equal((await drawings()).length, 1);
});

test('when only a real pen may write, a finger moves the page', async () => {
  await begin('inkFinger', 'pen1');
  await message('सिर्फ़ पेन');
  await page.evaluate(() => window.Asc.editor.zoom(100));
  const before = await scrolled();
  await stroke([0.5, 0.7], [0.5, 0.3]);
  await phone.wait(800);
  assert.ok(await scrolled() > before + 100, `${before} → ${await scrolled()}`);
  await tapAt([0.5, 0.5]);
  await penStroke([0.3, 0.5], [0.7, 0.5]);
  await penStroke([0.3, 0.6], [0.7, 0.6]);
  await end();
  assert.equal((await drawings()).length, 2);
  await openMenu('draw');
  assert.equal(await isOn('inkFinger'), false);
  await use('inkFinger');
});

test('a finger that rests while it draws opens no menu', async () => {
  await begin('pen1');
  const [[x, y]] = await at([0.5, 0.4]);
  await phone.drag([[x, y]], 700, [[x + 60, y]], 600);
  await phone.wait(500);
  assert.equal(await page.locator('.popup').isVisible(), false);
  await end();
  assert.equal((await drawings()).length, 1);
});

test('a shape by hand is one like the others, and chosen', async () => {
  await begin('drawFree');
  await message('आकृति का घेरा');
  await stroke([0.3, 0.3], [0.6, 0.25], [0.7, 0.5], [0.35, 0.45]);
  assert.equal(await mode(), null);
  await page.locator('#menu, #toolbar').first().waitFor({ state: 'attached' });
  const [one] = await drawings();
  assert.equal(steps(one).at(-1), 'close');
  assert.ok(steps(one).includes('cubicBezTo'));
  assert.doesNotMatch(one.xml, /<wps:spPr.*<a:noFill.*<\/wps:spPr>/s);
  await openMenu('shape');
  assert.equal(await isOff('shapeFill'), false);
});

test('a shape from corner to corner is closed by a tap on the first one', async () => {
  await begin('drawCorners');
  await tapAt([0.3, 0.3], [0.7, 0.3], [0.8, 0.45], [0.5, 0.6]);
  assert.equal((await page.evaluate(() => window.Daftar.drawings(window.Asc.editor))).length, 0);
  await tapAt([0.3, 0.3]);
  assert.equal(await mode(), null);
  const [one] = await drawings();
  assert.deepEqual(steps(one), ['moveTo', 'lnTo', 'lnTo', 'lnTo', 'lnTo', 'close']);
  near(one.width, 105, 5);
});

test('undo takes back the last corner, and a shape may stay open', async () => {
  await begin('pen1');
  await stroke([0.1, 0.8], [0.2, 0.8]);
  await end();
  await openMenu('draw');
  await use('drawCorners');
  await tapAt([0.3, 0.3], [0.7, 0.3], [0.9, 0.7]);
  await undo();
  await tapAt([0.5, 0.5]);
  await tap('drawEnd');
  const [, one] = await drawings();
  assert.deepEqual(steps(one), ['moveTo', 'lnTo', 'lnTo']);
  near(one.width, 84, 5);
});

test('a curve goes through every place', async () => {
  await begin('drawCurve');
  await tapAt([0.2, 0.5], [0.4, 0.3], [0.6, 0.5], [0.8, 0.3]);
  await tap('drawEnd');
  const [one] = await drawings();
  assert.deepEqual(steps(one), ['moveTo', 'cubicBezTo', 'cubicBezTo', 'cubicBezTo']);
  near(one.width, 126, 6);
});

/** Those that go down over several rows count once. */
const cells = (xml) => xml.match(/<w:tc>/g).length - (xml.match(/<w:vMerge(?! w:val="restart")[^>]*>/g) ?? []).length;

test('the pen for tables makes one, and lines in it; its eraser takes them away', async () => {
  await begin('tablePen');
  await stroke([0.2, 0.3], [0.8, 0.6]);
  assert.equal(cells(await saved()), 1);
  assert.equal(await mode(), 'tablePen');
  await stroke([0.5, 0.31], [0.5, 0.59]);
  await stroke([0.21, 0.45], [0.79, 0.45]);
  await end();
  assert.equal(cells(await saved()), 4);
  await openMenu('draw');
  await use('tableEraser');
  await stroke([0.35, 0.42], [0.35, 0.48]);
  await end();
  assert.equal(cells(await saved()), 3);
});

test('the phone view and reading put the pen away', async () => {
  await begin('pen1');
  await tap('page');
  assert.equal(await mode(), null);
  assert.equal(await tool('drawEnd').isVisible(), false);
  await openMenu('draw');
  await use('pen1');
  await openMenu('view');
  await use('reading');
  assert.equal(await mode(), null);
  await tap('write');
  assert.equal(await isPageView(), true);
});

test('closing a menu with a tap on the file writes nothing', async () => {
  await begin('pen1');
  await tap('penLook');
  await tapAt([0.5, 0.2]);
  assert.equal(await page.locator('#menu').isVisible(), false);
  await stroke([0.3, 0.2], [0.7, 0.2]);
  await end();
  assert.equal((await drawings()).length, 1);
});

// Last, for what is saved from now on is another file.
test('a pen keeps its look for the next file', async () => {
  await begin('pen3');
  await tap('penLook');
  await use('penColour-7030A0');
  await enter('penWidth', '2');
  await page.goto('/ui/editor/page/main/index.html?type=word&new=1');
  await ready();
  await openMenu('draw');
  assert.equal(await isOn('pen3'), true);
  await use('penLook');
  assert.equal(await isOn('penColour-7030A0'), true);
  assert.equal(await valueOf('penWidth'), '2');
  await use('penColourMore');
  await enter('penColourCode', '#0070C0');
  await button('मेनू बंद करें').tap();
});

test('every part of the menu "draw" has a test', async () => {
  await begin();
  await use('penLook');
  const colours = (await untested('#menu')).filter((id) => !/^penColour-/.test(id));
  await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  assert.deepEqual([...colours, ...await untested('#menu')], []);
  await save('word');
});
