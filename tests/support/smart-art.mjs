// SmartArt: made from a small picture, written as a list, in other forms and colours. The same in all three editors. What comes of it is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, inMenu, message, openMenu, page, phone, untested, use, valueOf } from './app.mjs';
import { attribute, chosenBox, isOff, isOn, pick, undo } from './menu-word.mjs';
import { unzip } from './office.mjs';
import { findPicture, sizeOf } from './picture.mjs';

const LINES = [52, 89, 156]; // the colour of those between the boxes
const ORDER = ['parOf', '']; // how the links between an entry and what is below it are written
const plain = (text) => text.replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&quot;', '"').replaceAll('&apos;', "'").replaceAll('&amp;', '&');
const wordsIn = (xml) => plain([...xml.matchAll(/<a:t>([^<]*)<\/a:t>|<\/a:p>(?=<a:p)/g)].map(([, text]) => text ?? '\n').join('')).trim();

/**
 * A SmartArt in the file, as another program finds it: {form, colours, entries, shapes, lines, width, height}, or null.
 * entries: like ['1 owner', '2 helper*', '2 shop'], the level, the words, and * for a helper. shapes: {words, x, y, width, height, fill}, in mm. lines: how many connect them
 * @param {number} number  of those in the file
 */
export function smartArt(bytes, number = 1) {
  const { names, xml } = unzip(bytes), part = (name) => names.find((one) => one.endsWith(`/diagrams/${name}${number}.xml`));
  if (!part('data')) return null;
  const data = xml(part('data')), points = {}, below = {};
  for (const [point] of data.matchAll(/<dgm:pt .*?<\/dgm:pt>/gs)) points[attribute(point, 'dgm:pt', 'modelId')] = { type: attribute(point, 'dgm:pt', 'type') || 'node', words: wordsIn(point) };
  for (const [link] of data.matchAll(/<dgm:cxn [^>]*>/g)) {
    const of = (key) => attribute(link, 'dgm:cxn', key);
    if (ORDER.includes(of('type') ?? '')) (below[of('srcId')] ??= []).push({ id: of('destId'), order: Number(of('srcOrd')) });
  }
  const walk = (id, level) => (below[id] ?? []).sort((a, b) => a.order - b.order).flatMap((one) => [`${level} ${points[one.id].words}${points[one.id].type === 'asst' ? '*' : ''}`, ...walk(one.id, level + 1)]);
  const [root] = Object.entries(points).find(([, { type }]) => type === 'doc'), drawing = xml(part('drawing')), mm = (one, tag, key) => Number(attribute(one, tag, key)) / 36000;
  const all = [...drawing.matchAll(/<dsp:sp .*?<\/dsp:sp>/gs)].map(([one]) => {
    const place = one.match(/<a:xfrm.*?<\/a:xfrm>/s)[0];
    return { words: wordsIn(one), fill: one.match(/<dsp:spPr.*?<\/dsp:spPr>/s)[0].match(/<a:solidFill><a:srgbClr val="(\w+)"/)?.[1] ?? one.match(/<a:fillRef [^>]*><a:schemeClr val="(\w+)"/)?.[1], isLine: /<a:custGeom>/.test(one) && !wordsIn(one), x: mm(place, 'a:off', 'x'), y: mm(place, 'a:off', 'y'), width: mm(place, 'a:ext', 'cx'), height: mm(place, 'a:ext', 'cy') };
  });
  const kind = data.match(/loTypeId="([^"]*)"/)[1].split('/').at(-1), colours = data.match(/csTypeId="([^"]*)"/)?.[1].split('/').at(-1);
  assert.equal(attribute(xml(part('layout')), 'dgm:layoutDef', 'uniqueId').split('/').at(-1), kind, 'the plan is that of the form');
  return { form: kind, colours, isReversed: /<dgm:dir val="rev"/.test(data), branches: [...data.matchAll(/<dgm:hierBranch val="(\w+)"/g)].map(([, way]) => way), entries: walk(root, 1), shapes: all.filter(({ isLine }) => !isLine), lines: all.filter(({ isLine }) => isLine).length };
}

const fields = () => page.locator('#menu .entry textarea');
export const field = (number) => fields().nth(number - 1);
/** What the list in the menu shows, like entries of smartArt(). */
export const shown = () => page.locator('#menu .entry').evaluateAll((all) => all.map((one) => `${one.dataset.level} ${one.querySelector('textarea').value}${one.dataset.helper ? '*' : ''}`));
/** Writes into the entry with this number and goes on to something else. */
export async function put(number, text) {
  await field(number).tap();
  await field(number).fill(text);
  await page.locator('#menu h2').tap();
  await phone.wait(250);
}
/** Which entry is being written, from 1. 0: none. */
const at = () => page.locator('#menu .entry').evaluateAll((all) => all.findIndex((one) => one.contains(document.activeElement)) + 1);
export async function openText() {
  await openMenu('smartArt');
  await use('smartText');
}

/**
 * @param {object} the
 * @param {() => Promise<void>} the.begin  a new file with the menu "insert" open
 * @param {() => Promise<Uint8Array>} the.file  the saved file
 * @param {number} [the.edge]  how many px below the top of the drawing the edge of its first box is, where a tap chooses that box. Without it a key does, which in a document leaves the drawing
 */
export function makesSmartArt({ begin, file, edge }) {
  const saved = async () => smartArt(await file());
  async function make(kind, ...group) {
    await begin();
    await use('smartArt', ...group, `smart-${kind}`);
    await phone.wait(600);
  }
  const chart = () => make('OrganizationChart', 'smart.hierarchy');
  /** An organization chart with the owner, a helper, and three below. */
  async function family() {
    await chart();
    await openText();
    for (const [i, name] of ['मालिक', 'मदद', 'दुकान', 'गोदाम', 'हिसाब'].entries()) await put(i + 1, name);
  }

  test('a form is chosen by its picture, and it is SmartArt in the file', async () => {
    await chart();
    const { form, entries, shapes, lines } = await saved();
    assert.equal(form, 'orgChart1');
    assert.deepEqual(entries.map((entry) => entry.replace(/ .*?(\*?)$/, '$1')), ['1', '2*', '2', '2', '2']);
    assert.deepEqual([shapes.length, lines], [5, 4]);
    await undo();
    assert.equal(await saved(), null);
  });

  test('what stands in it is written in a list, and Enter makes the next line', async () => {
    await chart();
    await openText();
    await put(1, 'मालिक');
    await field(5).tap();
    await field(5).fill('हिसाब');
    await page.keyboard.press('Enter');
    await phone.wait(400);
    assert.equal(await at(), 6, 'the new line is written now');
    await page.keyboard.type('माल');
    await page.locator('#menu h2').tap();
    await phone.wait(300);
    const { entries, shapes, lines } = await saved();
    assert.deepEqual(entries, ['1 मालिक', '2 *', '2 ', '2 ', '2 हिसाब', '2 माल']);
    assert.deepEqual([shapes.filter(({ words }) => words).map(({ words }) => words).sort(), lines], [['माल', 'मालिक', 'हिसाब'].sort(), 5]);
  });

  test('lines come, go, and move to other places and levels', async () => {
    await family();
    assert.deepEqual(await shown(), ['1 मालिक', '2 मदद*', '2 दुकान', '2 गोदाम', '2 हिसाब']);
    await field(3).tap();
    await use('smartAddBelow');
    await phone.wait(300);
    await page.keyboard.type('राम');
    await page.locator('#menu h2').tap();
    await phone.wait(300);
    await field(4).tap();
    await use('smartAdd');
    await phone.wait(300);
    await page.keyboard.type('गीता');
    await page.locator('#menu h2').tap();
    await phone.wait(300);
    assert.deepEqual((await saved()).entries, ['1 मालिक', '2 मदद*', '2 दुकान', '3 राम', '3 गीता', '2 गोदाम', '2 हिसाब']);
    await field(6).tap();
    await use('smartDemote');
    assert.deepEqual((await saved()).entries, ['1 मालिक', '2 मदद*', '2 दुकान', '3 राम', '3 गीता', '3 गोदाम', '2 हिसाब']);
    await use('smartUp');
    assert.deepEqual((await saved()).entries, ['1 मालिक', '2 मदद*', '2 दुकान', '3 राम', '3 गोदाम', '3 गीता', '2 हिसाब'], 'the same line goes on');
    await use('smartDown');
    await use('smartPromote');
    assert.deepEqual((await saved()).entries, ['1 मालिक', '2 मदद*', '2 दुकान', '3 राम', '3 गीता', '2 गोदाम', '2 हिसाब']);
    await use('smartAddHelper');
    assert.deepEqual((await saved()).entries, ['1 मालिक', '2 मदद*', '2 दुकान', '3 राम', '3 गीता', '2 गोदाम', '3 *', '2 हिसाब']);
    await field(3).tap();
    await use('smartRemove');
    const { entries, shapes, lines } = await saved();
    assert.deepEqual(entries, ['1 मालिक', '2 मदद*', '2 राम', '2 गीता', '2 गोदाम', '3 *', '2 हिसाब'], 'those below it stay');
    assert.deepEqual([shapes.length, lines], [7, 6]);
  });

  test('a line that is empty goes with the key that deletes', async () => {
    await family();
    await put(4, '');
    await field(4).tap();
    await page.keyboard.press('Backspace');
    await phone.wait(300);
    assert.equal(await at(), 3, 'the one before it is written now');
    assert.deepEqual((await saved()).entries, ['1 मालिक', '2 मदद*', '2 दुकान', '2 हिसाब']);
  });

  test('a button is off where it can do nothing', async () => {
    await family();
    await field(1).tap();
    assert.deepEqual([await isOff('smartPromote'), await isOff('smartDemote'), await isOff('smartUp'), await isOff('smartDown'), await isOff('smartRemove'), await isOff('smartAdd')], [true, true, true, true, false, false]);
    await field(4).tap();
    assert.deepEqual([await isOff('smartPromote'), await isOff('smartDemote'), await isOff('smartUp'), await isOff('smartDown')], [false, false, false, false]);
  });

  test('each change is one step to undo', async () => {
    await family();
    const before = await saved();
    await field(4).tap();
    await use('smartDemote');
    await undo();
    assert.deepEqual(await saved(), before);
    assert.deepEqual(await shown(), before.entries);
    await undo();
    assert.deepEqual((await saved()).entries, ['1 मालिक', '2 मदद*', '2 दुकान', '2 गोदाम', '2 ']);
  });

  test('the branches hang in another way', async () => {
    await family();
    await field(3).tap();
    await use('smartAddBelow', 'smartAddBelow');
    const place = async () => { const { shapes, branches } = await saved(), [shop, one, other] = [4, 5, 6].map((i) => shapes[i]); return { shop, one, other, branches }; };
    await field(3).tap();
    for (const [way, value] of [['left', 'l'], ['right', 'r'], ['standard', 'std'], ['both', 'init'], ['hanging', 'hang']]) {
      await pick('smartBranches', `branches-${way}`);
      const { branches } = await place();
      assert.ok(branches.includes(value), `${way}: ${branches}`);
      await field(3).tap();
      assert.equal(await inMenu('smartBranches').locator('.value').textContent(), { left: 'बाईं ओर', right: 'दाईं ओर', standard: 'एक कतार में', both: 'दोनों ओर', hanging: 'एक के नीचे एक' }[way]);
    }
  });

  test('the same list in another form, with other colours and from the other side', async () => {
    await family();
    await back();
    assert.equal(await valueOf('smartForm'), 'संगठन चार्ट');
    await use('smartForm', 'smart.process', 'smart-BasicProcess');
    await phone.wait(300);
    const flat = await saved();
    assert.deepEqual([flat.form, flat.entries], ['process1', ['1 मालिक', '2 मदद*', '2 दुकान', '2 गोदाम', '2 हिसाब']]);
    await undo();
    assert.equal((await saved()).form, 'orgChart1');
    await button('मेनू बंद करें').tap();
    await openMenu('smartArt');
    await pick('smartColours', 'colours-accent2_2');
    assert.equal(await valueOf('smartColours'), 'थीम का रंग 2');
    const painted = await saved();
    assert.deepEqual([painted.colours, new Set(painted.shapes.map(({ fill }) => fill))], ['accent2_2', new Set(['accent2'])]);
    await pick('smartColours', 'colours-accent3_1');
    assert.deepEqual(new Set((await saved()).shapes.map(({ fill }) => fill)), new Set(['lt1']));
    const middle = ({ shapes }) => shapes.filter(({ words }) => ['दुकान', 'गोदाम', 'हिसाब'].includes(words)).sort((a, b) => a.x - b.x).map(({ words }) => words);
    assert.equal(await isOn('smartReversed'), false);
    await use('smartReversed');
    assert.equal(await isOn('smartReversed'), true);
    const turned = await saved();
    assert.deepEqual([turned.isReversed, middle(painted), middle(turned)], [true, ['दुकान', 'गोदाम', 'हिसाब'], ['हिसाब', 'गोदाम', 'दुकान']]);
  });

  test('it becomes shapes that stand for themselves', async () => {
    await family();
    await back();
    await use('smartToShapes');
    await phone.wait(300);
    assert.equal(await saved(), null);
    const { names, xml } = unzip(await file()), all = names.filter((name) => /\/(document|slide2|drawing1)\.xml$/.test(name)).map(xml).join('');
    for (const name of ['मालिक', 'मदद', 'दुकान', 'गोदाम', 'हिसाब']) assert.ok(wordsIn(all.replaceAll('w:t>', 'a:t>').replaceAll('<w:t ', '<a:t><i ')).includes(name) || all.includes(name), name);
    await undo();
    assert.equal((await saved()).entries.length, 5, 'it is one step');
  });

  test('a form that can only be written in says so, and becomes one that has a list', async () => {
    await make('SnapshotPictureList', 'smart.picture');
    await openText();
    assert.match(await page.locator('#menu .note').textContent(), /दूसरा रूप चुनें/);
    assert.deepEqual([await inMenu('smartAdd').count(), await field(1).evaluate((its) => its.readOnly)], [0, true]);
    await back();
    assert.deepEqual([await isOff('smartColours'), await isOff('smartReversed')], [true, true]);
    await use('smartForm', 'smart.picture');
    assert.equal(await inMenu('smart-SnapshotPictureList').count(), 0, 'only what the list can be made into');
    await back();
    await use('smart.list', 'smart-BasicBlockList');
    await phone.wait(300);
    await button('मेनू बंद करें').tap();
    await openText();
    await put(1, 'नाम');
    assert.match((await saved()).entries.join(), /नाम/);
  });

  /** The finger on the box of the owner, which is the uppermost one, in the middle. */
  async function touchFirst(below = 34) {
    const [left, top, right] = await chosenBox();
    await phone.tap((left + right) / 2, top + below);
    await phone.wait(600);
  }

  test('what is written in the drawing itself is in the list, too', async () => {
    await chart();
    await touchFirst();
    await phone.type('राजा');
    await phone.wait(300);
    await openText();
    assert.deepEqual(await shown(), ['1 राजा', '2 *', '2 ', '2 ', '2 ']);
    assert.deepEqual((await saved()).entries, ['1 राजा', '2 *', '2 ', '2 ', '2 ']);
  });

  test('the parts in it have their own menu, and that of the whole is there, too', async () => {
    await family();
    await button('मेनू बंद करें').tap();
    await phone.wait(400);
    await touchFirst(edge);
    if (!edge) await page.keyboard.press('Escape');
    await phone.wait(200);
    await openMenu('shape');
    await use('shapeFill', 'fillColour-FF0000');
    assert.equal((await saved()).shapes.find(({ words }) => words === 'मालिक').fill, 'FF0000');
    await button('मेनू बंद करें').tap();
    await openMenu('smartArt');
    await use('smartText');
    assert.equal(await isOff('smartAddBelow'), false, 'the line of the chosen part is meant');
    await use('smartAddBelow');
    await phone.wait(300);
    assert.deepEqual(await shown(), ['1 मालिक', '2 मदद*', '2 दुकान', '2 गोदाम', '2 हिसाब', '2 ']);
    assert.equal((await saved()).shapes.find(({ words }) => words === 'मालिक').fill, 'FF0000', 'it keeps its colour');
  });

  test('the drawing, or as much of it as there is room for, can be seen while its menu is open, with all its lines in it', async () => {
    await chart();
    await openText();
    await phone.wait(300);
    const [left, top, right, bottom] = await chosenBox(), place = await page.locator('#holder').boundingBox(), lines = await findPicture(page, LINES);
    assert.ok(top >= place.y && (bottom <= place.y + place.height + 1 || top < place.y + 40), `${top}–${bottom} in ${place.y}–${place.y + place.height}`);
    assert.ok(lines.left >= left && lines.top >= top && lines.right <= right && lines.bottom <= bottom, JSON.stringify([lines, left, top, right, bottom]));
    assert.match(await page.evaluate(() => window.Daftar.smartArt(window.Asc.editor).entries.map(({ text }) => text).join()), /^,*$/, 'what stands there for a start is no text');
  });

  test('it is a thing of its own in the list of drawings, and can be kept as a picture', async () => {
    await family();
    await back();
    await use('drawingsList');
    assert.match(await page.locator('#menu').textContent(), /SmartArt/);
    await back();
    await use('drawingSave');
    await message('सेव हो गई');
    const made = Object.entries(await phone.files()).find(([name]) => name.endsWith('.png'));
    const [width, height] = await sizeOf(page, made[1]);
    assert.ok(width > height && width > 300, `${width} × ${height}`);
  });

  test('nothing in the menu is without a test', async () => {
    await family();
    assert.deepEqual((await untested('#menu')).filter((id) => id !== 'smartEntries'), []); // in that one are the lines
    await back();
    assert.deepEqual((await untested('#menu')).filter((id) => id.startsWith('smart')), []); // the others are tested with shapes and pictures
  });
  return { make, family, saved };
}
