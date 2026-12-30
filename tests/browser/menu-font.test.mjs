// The group "font" of the menu "home" in a document. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, choose, enter, inMenu, offers, oneEditor, openMenu, page, phone, use, valueOf } from '../support/app.mjs';
import { chooseAll, chosenText, file, isOn, saved, undo, write as writeIn } from '../support/menu-word.mjs';
import { paragraphs } from '../support/office.mjs';

oneEditor('word');

/** A page with these lines, all of them chosen, and the menu "home". */
async function write(...lines) {
  await writeIn('home', ...lines);
  await chooseAll();
}

test('a font for English and one for Hindi', async () => {
  await write('Hello');
  await use('font', 'font-Times New Roman');
  assert.equal(await valueOf('font'), 'Times New Roman');
  assert.match(await saved(), /<w:rFonts [^>]*w:ascii="Times New Roman"/);
  await write('नमस्ते');
  assert.equal(await valueOf('font'), 'Mangal');
  await use('font', 'font-Kokila');
  assert.equal(await valueOf('font'), 'Kokila');
  assert.match(await saved(), /<w:rFonts [^>]*w:cs="Kokila"/);
  await write('नमस्ते Hello');
  assert.equal(await valueOf('font'), 'अलग-अलग');
});

test('every font is shown in its own letters', async () => {
  await write('Hello');
  await use('font');
  await page.waitForFunction(() => [...document.querySelectorAll('#menu [data-tool^=font-] span')].every((name) => document.fonts.check(`16px ${name.style.fontFamily}`) && name.style.fontFamily));
  const faces = await page.locator('#menu [data-tool^=font-] span').evaluateAll((names) => Object.fromEntries(names.map((name) => [name.textContent, name.style.fontFamily])));
  assert.ok(Object.keys(faces).length >= 9);
  assert.notEqual(faces.Arial, faces['Times New Roman']);
  assert.ok(!('Symbol' in faces));
});

for (const [id, xml] of Object.entries({
  strike: /<w:strike ?\/>|<w:strike w:val="true"/, high: /<w:vertAlign w:val="superscript"/, low: /<w:vertAlign w:val="subscript"/, caps: /<w:caps ?\/>|<w:caps w:val="true"/, smallCaps: /<w:smallCaps ?\/>|<w:smallCaps w:val="true"/,
})) test(`${id} goes on with one tap and off with the next`, async () => {
  await write('H2O');
  assert.equal(await isOn(id), false);
  await use(id);
  assert.equal(await isOn(id), true);
  assert.match(await saved(), xml);
  await use(id);
  assert.equal(await isOn(id), false);
  assert.doesNotMatch(await saved(), xml);
});

test('a marker in the colours that Word knows, and none', async () => {
  await write('ज़रूरी');
  assert.equal(await isOn('marker-none'), true);
  await use('marker-FFFF00');
  assert.deepEqual([await isOn('marker-FFFF00'), await isOn('marker-none')], [true, false]);
  assert.match(await saved(), /<w:highlight w:val="yellow"/);
  await use('marker-000000');
  assert.equal(await isOn('marker-000000'), true);
  await use('marker-none');
  assert.equal(await isOn('marker-none'), true);
  assert.doesNotMatch(await saved(), /<w:highlight w:val="(?!none)/);
});

test('capital and small letters', async () => {
  await write('hello big WORLD');
  for (const [id, changed] of [['upper', 'HELLO BIG WORLD'], ['words', 'Hello Big World'], ['swap', 'hELLO bIG wORLD'], ['lower', 'hello big world'], ['sentence', 'Hello big world']]) {
    await use(id);
    assert.equal(await chosenText(), changed, id);
  }
  await undo();
  assert.equal(await chosenText(), 'hello big world');
});

test('letters stand further apart', async () => {
  await write('दूर');
  assert.equal(await valueOf('spacing'), '0');
  await enter('spacing', '2');
  assert.equal(await valueOf('spacing'), '2');
  assert.match(await saved(), /<w:spacing w:val="40"/);
});

test('all of it can be cleared', async () => {
  await write('सजा');
  await use('bold', 'strike', 'marker-FFFF00', 'colour-FF0000', 'clear');
  assert.deepEqual([await isOn('bold'), await isOn('strike')], [false, false]);
  assert.equal(await isOn('marker-FFFF00'), true); // as in Word
  const xml = await saved();
  assert.doesNotMatch(xml, /<w:(b|strike) ?\/>|ff0000/i);
});

test('letters grow and shrink by one step', async () => {
  await write('Hello');
  await enter('size', '20');
  await use('larger');
  assert.match(await saved(), /<w:sz w:val="44"/);
  assert.equal(await valueOf('size'), '22');
  await use('smaller', 'smaller');
  assert.match(await saved(), /<w:sz w:val="36"/);
});

test('the look of one word is put on another, once, and taken back with one step', async () => {
  await write('पहला', 'दूसरा');
  await button('मेनू बंद करें').tap();
  const middleOf = async (key) => {
    await page.keyboard.press(key);
    await phone.wait(700); // the next tap is not the second one of two
    const { x, y, height } = await page.locator('#id_target_cursor').boundingBox();
    return [key === 'Control+Home' ? x + 15 : x - 15, y + height / 2];
  };
  const bold = async () => paragraphs(await file()).map(({ xml }) => /<w:b ?\/>/.test(xml.replace(/<w:pPr>.*?<\/w:pPr>/s, '')));
  const second = await middleOf('Control+End'), first = await middleOf('Control+Home');
  await phone.doubleTap(...first);
  assert.ok(!(await offers()).includes('रूप लगाएँ'));
  await openMenu('home');
  await use('bold', 'marker-FFFF00', 'copyLook');
  assert.equal(await page.locator('#menu').isVisible(), false);
  await phone.doubleTap(...second);
  assert.equal((await offers())[0], 'रूप लगाएँ');
  await choose('look');
  assert.deepEqual(await bold(), [true, true]);
  await undo();
  assert.deepEqual(await bold(), [true, false]);
  await phone.wait(700);
  await phone.doubleTap(...second);
  assert.ok(!(await offers()).includes('रूप लगाएँ'));
});

test('more colours for letters: shades, and any colour by its code', async () => {
  await write('Hello');
  await use('colourMore');
  await inMenu('colourCode').locator('input').fill('#1F4E79');
  await phone.wait(100);
  assert.match(await saved(), /<w:color w:val="1F4E79"/i);
  const shade = await page.locator('#menu [data-tool^="colourMore-"]').nth(3).getAttribute('data-tool');
  await use(shade);
  assert.ok(await isOn(shade));
  assert.match(await saved(), new RegExp(`<w:color w:val="${shade.split('-')[1]}"`, 'i'));
  await back();
  assert.equal(await valueOf('colourMore'), `#${shade.split('-')[1]}`);
});
