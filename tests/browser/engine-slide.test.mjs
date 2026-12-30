import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { afterEach, beforeEach, test } from 'node:test';
import { engineTexts } from '../../web/js/strings.js';
import { pictures, slideText, tableText, unzip } from '../support/office.mjs';
import { openEditor } from '../support/editor.mjs';
import { png } from '../support/picture.mjs';

let editor, page;
beforeEach(async () => {
  editor = await openEditor('slide');
  page = editor.page;
});
afterEach(async () => {
  assert.deepEqual(editor.problems, []);
  await editor.close();
});

const run = (code, ...args) => page.evaluate(code, ...args);

/** A place on the slide, in parts of its width and height. Looks for the first and last white point. */
async function place(x, y) {
  const slide = await run(() => {
    const canvas = document.getElementById('id_viewer'), box = canvas.getBoundingClientRect(), scale = canvas.width / box.width;
    const { data, width } = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height);
    const white = (at) => data[at * 4] === 255 && data[at * 4 + 1] === 255 && data[at * 4 + 2] === 255;
    const points = Array.from({ length: data.length / 4 }, (_, at) => at);
    const first = points.find(white), last = points.findLast(white);
    return { left: box.left + (first % width) / scale, top: box.top + Math.floor(first / width) / scale,
      right: box.left + (last % width) / scale, bottom: box.top + Math.floor(last / width) / scale };
  });
  return [slide.left + (slide.right - slide.left) * x, slide.top + (slide.bottom - slide.top) * y];
}
async function fill(x, y, text) {
  await editor.doubleTap(...await place(x, y));
  await editor.wait();
  await editor.type(text);
}

test('title and list text, in Hindi', async () => {
  await fill(0.5, 0.35, 'नमस्ते भारत');
  await fill(0.5, 0.6, 'पहली प्रस्तुति');
  await run(() => window.engine.api.AddSlide(1));
  await editor.wait();
  await fill(0.5, 0.15, 'सूची');
  await fill(0.3, 0.3, 'एक');
  await editor.insert('\n');
  await editor.type('दो');
  assert.deepEqual(slideText(await editor.save()), [['नमस्ते भारत', 'पहली प्रस्तुति'], ['सूची', 'एक', 'दो']]);
});

test('the place of the caret is known as soon as it has moved', async () => {
  await fill(0.5, 0.35, 'नमस्ते भारत');
  await editor.wait(300);
  const [before, now, later] = await editor.placesAroundHome();
  assert.ok(later < before - 20, `${before} → ${later}`);
  assert.equal(now, later);
});

test('a tap anywhere in a box goes to its text, not only a tap on a line of it', async () => {
  await fill(0.5, 0.35, 'मेरा');
  await editor.tap(...await place(0.5, 0.97)); // outside every box
  await editor.wait();
  await editor.tap(...await place(0.75, 0.22)); // the text stands at the bottom of its box
  await editor.wait();
  await editor.type(' भारत');
  assert.deepEqual(slideText(await editor.save()), [['मेरा भारत', '']]);
});

test('the prompts in empty boxes follow the language', async () => {
  const picture = (page) => page.evaluate(() => document.getElementById('id_viewer').toDataURL());
  const english = await openEditor('slide', undefined, { language: 'en' });
  assert.notEqual(await picture(page), await picture(english.page));
  await english.close();
  const engine = ['word', 'cell', 'slide'].flatMap((type) => ['sdk-all-min.js', 'sdk-all.js'].map((file) => readFileSync(`build/www/sdkjs/${type}/${file}`, 'utf8'))).join('');
  const ends = ['"', "'", ';']; // the compiler writes a list of texts as "one;two;three".split(";")
  for (const text of Object.values(engineTexts).flatMap(Object.keys)) assert.ok(ends.some((from) => ends.some((to) => engine.includes(from + text + to))), `the engine still says "${text}"`);
});

test('the list of slides is below the open slide, beside it or away, and the slide is in the middle of the room that is left', async () => {
  const list = page.locator('#id_panel_thumbnails'), holder = await page.locator('#holder').boundingBox();
  for (const [where, across, down] of [['below', 0, 92], ['beside', 124, 0], [null, 0, 0], ['below', 0, 92]]) {
    await run((where) => window.engine.showSlides(where), where);
    await editor.wait();
    const [left, top] = await place(0, 0), [right, bottom] = await place(1, 1);
    const margins = [left - holder.x - across, holder.x + holder.width - right, top - holder.y, holder.y + holder.height - down - bottom];
    assert.ok(Math.abs(margins[0] - margins[1]) < 8 && Math.abs(margins[2] - margins[3]) < 8, `${where}: ${margins}`);
    assert.ok(Math.min(...margins) > 0 && Math.min(...margins) < 30, `${where}: the slide could be bigger, ${margins}`);
    assert.equal(await list.isVisible(), where !== null);
    if (!where) continue;
    const { x, y, width, height } = await list.boundingBox();
    assert.ok(Math.abs((across ? width : height) - (across || down)) <= 1 && x === holder.x, `${where}: ${width} × ${height}`);
    assert.ok(Math.abs(y + height - holder.y - holder.height) <= 1);
  }
});

test('the list of slides: a tap opens a slide, a finger that waits moves it', async () => {
  await run(() => { window.engine.showSlides('below'); window.engine.api.AddSlide(); window.engine.api.AddSlide(); });
  await editor.wait();
  await editor.doubleTap(...await place(0.5, 0.15));
  await editor.wait();
  await editor.type('तीसरी');
  const { x, y } = await page.locator('#id_panel_thumbnails').boundingBox();
  await editor.tap(x + 60, y + 50);
  await editor.wait();
  assert.equal(await run(() => window.engine.api.getCurrentPage()), 0);
  const device = await page.context().newCDPSession(page);
  const touch = async (type, ...at) => {
    await device.send('Input.dispatchTouchEvent', { type, touchPoints: at.map((across) => ({ x: x + across, y: y + 50 })) });
    await editor.wait(60);
  };
  await touch('touchStart', 60);
  await editor.wait(900);
  for (const across of [61, 100, 160, 220, 280, 330]) await touch('touchMove', across);
  await touch('touchEnd');
  await editor.wait();
  assert.deepEqual(slideText(await editor.save()).map(([title]) => title), ['', 'तीसरी', '']);
});

test('a handle follows a finger that drags it, not one that trembles', async () => {
  const height = async () => unzip(await editor.save()).xml('ppt/slides/slide1.xml').match(/<p:sp>.*?<p:txBody>/s)[0].match(/<a:ext cx="\d+" cy="(\d+)"/)?.[1];
  await editor.doubleTap(...await place(0.5, 0.35));
  await editor.wait();
  const [x, y] = await place(0.5, (1122363 + 2387600) / 6858000);
  await editor.drag([[x, y]], [[x + 3, y + 4]]);
  await editor.wait();
  assert.equal(await height(), undefined, 'still the height of the layout');
  await editor.drag([[x, y]], [[x, y + 20]], [[x, y + 40]]);
  await editor.wait();
  assert.ok(Math.abs(await height() - (2387600 + 40 * 6858000 / 208.7)) < 100000, `the box is ${await height()} high`);
});

test('a finger on a table goes into its text, moves no border and chooses no cells', async () => {
  const slide = async () => unzip(await editor.save()).xml('ppt/slides/slide2.xml');
  const columns = (xml) => [...xml.matchAll(/<a:gridCol w="(\d+)"/g)].map(([, width]) => width);
  await run(() => window.engine.api.AddSlide(1));
  await editor.wait(600);
  await run(() => window.engine.api.put_Table(2, 2));
  await editor.wait(500);
  const before = columns(await slide());
  assert.equal(before.length, 2);
  const { x, y, height } = await editor.caret();
  await run(() => window.engine.focusText());
  await editor.type('चाय');
  for (const [across, down] of [[20, -12], [20, -2], [40, 2], [125, 1], [-3, height / 2]]) {
    await editor.tap(x + across, y + down);
    await editor.wait(600);
  }
  await editor.drag([[x + 40, y - 10]], [[x + 60, y - 10]], [[x + 80, y - 10]]);
  await editor.wait(600);
  assert.deepEqual(columns(await slide()), before);
  await editor.doubleTap(x + 6, y + height / 2);
  await editor.wait();
  await editor.type('दूध');
  const after = await slide();
  assert.deepEqual(tableText(after), [['दूध', ''], ['', '']]);
  assert.deepEqual(columns(after), before);
});

test('two fingers zoom, also when the first one is at a handle', async () => {
  const zoom = () => run(() => window.engine.api.WordControl?.m_nZoomValue ?? window.zoom);
  await run(() => window.engine.on('asc_onZoomChange', (value) => { window.zoom = value; }));
  await editor.doubleTap(...await place(0.5, 0.35));
  await editor.wait();
  const before = await zoom();
  const [x, y] = await place(0.5, (1122363 + 2387600) / 6858000);
  await editor.drag([[x, y], [x, y + 60]], [[x, y - 30], [x, y + 90]], [[x, y - 60], [x, y + 120]]);
  await editor.wait();
  assert.ok(await zoom() > (before ?? 29) * 2, `zoom ${before} became ${await zoom()}`);
});

// The buttons in it stand in two rows: table and chart, picture and SmartArt.
test('an empty slide box offers a table, a chart, a picture and SmartArt', async () => {
  await run(() => { window.asked = []; window.engine.onEmptyBox((kind, place) => window.asked.push([kind, typeof place])); window.engine.api.AddSlide(1); });
  await editor.wait();
  const [x, y] = await place(0.5, (1825625 + 4351338 / 2) / 6858000);
  for (const [across, down] of [[-25, -25], [25, -25], [-25, 25], [25, 25]]) {
    await editor.tap(x + across, y + down);
    await editor.wait();
  }
  assert.deepEqual(await run(() => window.asked), [['table', 'object'], ['chart', 'object'], ['picture', 'object'], ['smartArt', 'object']]);
});

test('a picture fills the empty box that asked for it', async () => {
  await run((data) => {
    window.engine.onEmptyBox((kind, place) => window.engine.addPicture(new Blob([Uint8Array.fromBase64(data)], { type: 'image/png' }), place));
    window.engine.api.AddSlide(1);
  }, png(8, 6).toString('base64'));
  await editor.wait();
  const [x, y] = await place(0.5, (1825625 + 4351338 / 2) / 6858000);
  await editor.tap(x - 25, y + 25);
  await editor.wait(500);
  const saved = await editor.save();
  assert.equal(pictures(saved).length, 1);
  assert.match(unzip(saved).xml('ppt/slides/slide2.xml'), /<p:pic>.*<p:ph [^>]*idx="1"/s);
});

test('copy, paste and the word at the caret', async () => {
  await fill(0.5, 0.35, 'मेरा भारत');
  await run(() => window.engine.selectWord());
  const copied = await run(() => window.engine.copy(false));
  assert.equal(copied.text.trim(), 'भारत');
  await editor.doubleTap(...await place(0.5, 0.6));
  await editor.wait();
  await run(({ text, html }) => window.engine.paste(text, html), copied);
  await editor.wait();
  assert.deepEqual(slideText(await editor.save()), [['मेरा भारत', 'भारत']]);
});

test('text of a web page takes the size of the box it is pasted into', async () => {
  await editor.doubleTap(...await place(0.5, 0.35));
  await editor.wait();
  await run(() => window.engine.paste('x', '<p>वेब से <b>मोटा</b></p>'));
  await editor.wait(400);
  const xml = unzip(await editor.save()).xml('ppt/slides/slide1.xml');
  assert.match(xml, /<a:rPr [^>]*sz="6000"[^>]*>(?:(?!<\/a:r>).)*वेब/s);
  assert.match(xml, /<a:rPr [^>]*b="1"[^>]*>(?:(?!<\/a:r>).)*मोटा/s);
});

test('every change is reported', async () => {
  await run(() => { window.calls = 0; window.engine.onChange(() => ++window.calls); });
  for (const change of [() => fill(0.5, 0.35, 'एक'), () => editor.type(' दो'), () => run(() => window.engine.api.AddSlide(1)), () => run(() => window.engine.api.Undo())]) {
    const before = await run(() => window.calls);
    await change();
    await editor.wait();
    assert.ok(await run(() => window.calls) > before, String(change));
  }
});

test('undo after a save counts as unsaved again', async () => {
  const changed = () => run(() => window.engine.isModified());
  assert.equal(await changed(), false);
  await run(() => window.engine.api.AddSlide(1));
  assert.equal(await changed(), true);
  await run(() => window.engine.markSaved());
  assert.equal(await changed(), false);
  await run(() => window.engine.api.Undo());
  assert.equal(await changed(), true);
});

test('what bytes() returns opens again with the same content', async () => {
  await fill(0.5, 0.35, 'हिंदी');
  await editor.addPicture();
  await editor.wait(500);
  const again = await openEditor('slide', await editor.content());
  await again.wait(500);
  assert.ok(await again.picture());
  const saved = await again.save();
  assert.deepEqual(slideText(saved), [['हिंदी', '']]);
  assert.equal(pictures(saved).length, 1);
  assert.deepEqual(again.problems, []);
  await again.close();
});
