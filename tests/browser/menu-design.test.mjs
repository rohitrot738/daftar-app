// The menu "design" of a document. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, enter, inMenu, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { chooseAll, chosenBox, file, isOff, isOn, partsOf, pick, saved, undo, write as writeIn } from '../support/menu-word.mjs';
import { unzip } from '../support/office.mjs';
import { png } from '../support/picture.mjs';

oneEditor('word');

const write = (...lines) => writeIn('design', ...lines);
const theme = () => saved('theme/theme1');
const accent = (xml, name = 'accent1') => xml.match(new RegExp(`<a:${name}>.*?</a:${name}>`, 's'))[0].match(/(?:val|lastClr)="([0-9A-F]{6})"/)[1];
/** The fonts in a theme: [Latin, Hindi], for headings and for the text. */
const fontsIn = (xml) => ['major', 'minor'].map((kind) => {
  const part = xml.match(new RegExp(`<a:${kind}Font>.*?</a:${kind}Font>`, 's'))[0];
  return ['latin', 'cs'].map((letters) => part.match(new RegExp(`<a:${letters} typeface="([^"]*)"`))?.[1]);
});
const styleIn = (xml, name) => [...xml.matchAll(/<w:style [^>]*w:type="paragraph".*?<\/w:style>/gs)].map(([style]) => style).find((style) => style.toLowerCase().includes(`<w:name w:val="${name}"`));
const values = (tag = '') => Object.fromEntries([...tag.matchAll(/w:(\w+)="([^"]*)"/g)].map(([, key, value]) => [key, value]));
const tagOf = (xml, name) => values(xml.match(new RegExp(`<w:${name}(?=[ />])[^>]*>`))?.[0]);
/** How wide the text is, in px: another font or size makes it another one. */
async function width() {
  await chooseAll();
  const [left, , right] = await chosenBox();
  return right - left;
}
/** Fonts come first when they are not here yet. */
const shows = (id, value) => inMenu(id).locator('.value', { hasText: value }).waitFor();
const type = async (id, text) => { await inMenu(id).locator('input').fill(text); await use(id); await phone.wait(100); };

// ---- the theme ----

test('a theme is other colours and other fonts, in one step', async () => {
  await write('पाठ');
  assert.equal(await valueOf('theme'), 'दफ़्तर');
  assert.equal(await valueOf('themeColours'), 'Office 2013–2022');
  assert.equal(await valueOf('themeFonts'), 'Calibri');
  await pick('theme', 'theme-clay');
  await shows('theme', 'मिट्टी');
  assert.equal(await valueOf('themeColours'), 'नारंगी-लाल');
  assert.equal(await valueOf('themeFonts'), 'Cambria और Calibri');
  const xml = await theme();
  assert.equal(accent(xml), 'D34817');
  assert.deepEqual(fontsIn(xml), [['Cambria', 'Aparajita'], ['Calibri', 'Mangal']]);
  await undo();
  assert.equal(await valueOf('theme'), 'दफ़्तर');
  assert.deepEqual(fontsIn(await theme()), [['Calibri', 'Mangal'], ['Calibri', 'Mangal']]);
});

test('other colours of the theme: the headings have them', async () => {
  await write('शीर्षक');
  await use('themeColours');
  assert.equal(await page.locator('#menu .part[aria-pressed=true]').count(), 1);
  assert.equal(await page.locator('#menu .part').count(), 24, 'the colours of our own theme are those of Office and not there twice');
  assert.equal(await inMenu('scheme-7').locator('.dot').count(), 6);
  await use('scheme-7');
  assert.equal(await valueOf('themeColours'), 'हरा');
  assert.equal(accent(await theme()), '549E39');
  const heading = styleIn(await saved('styles'), 'heading 1');
  assert.deepEqual([tagOf(heading, 'color').themeColor, tagOf(heading, 'color').themeShade.toUpperCase()], ['accent1', 'BF']);
});

test('other fonts of the theme: the text has them at once, and the old ones after a step back', async () => {
  await write('The quick brown fox'); // one line on the phone, with both fonts
  const before = await width();
  await pick('themeFonts', 'fonts-8');
  const courier = await width();
  assert.ok(courier > before * 1.15, `${before} → ${courier}`);
  assert.deepEqual(fontsIn(await theme()), [['Courier New', 'Mangal'], ['Courier New', 'Mangal']]);
  await undo();
  assert.ok(Math.abs(await width() - before) < 0.01);
});

test('fonts of one\'s own for headings and text, for English and Hindi', async () => {
  await write('पाठ');
  await use('themeFontsOwn');
  for (const [part, font] of [['heading', 'Arial'], ['headingHindi', 'Kokila'], ['text', 'Times New Roman'], ['textHindi', 'Nirmala UI']]) {
    await pick(`themeFont-${part}`, `themeFont-${part}-${font}`);
    assert.equal(await valueOf(`themeFont-${part}`), font);
  }
  assert.deepEqual(fontsIn(await theme()), [['Arial', 'Kokila'], ['Times New Roman', 'Nirmala UI']]);
});

// ---- the look of the styles ----

test('another look of all styles, which follows the theme', async () => {
  await write('पाठ');
  await use('styleSet');
  assert.equal(await page.locator('#menu .part').count(), 8);
  await use('set-bands');
  const xml = await saved('styles'), heading = styleIn(xml, 'heading 1');
  assert.equal(tagOf(heading, 'sz').val, '24');
  assert.match(heading, /<w:caps/);
  assert.deepEqual([tagOf(heading, 'shd').themeFill, tagOf(heading, 'color').themeColor], ['accent1', 'background1']);
  assert.equal(tagOf(heading, 'left').val, 'single');
  assert.equal(tagOf(heading, 'rFonts').asciiTheme, 'majorHAnsi');
  assert.equal(tagOf(styleIn(xml, 'heading 2'), 'shd').themeFillTint, '33');
  assert.match(heading, /<w:keepNext/); // what belongs to the style and not to its look
  assert.match(heading, /<w:outlineLvl w:val="0"/);
  assert.deepEqual([tagOf(xml.match(/<w:docDefaults>.*?<\/w:docDefaults>/s)[0], 'spacing').before, tagOf(xml.match(/<w:docDefaults>.*?<\/w:docDefaults>/s)[0], 'spacing').after], ['100', '200']);
  await undo();
  const old = styleIn(await saved('styles'), 'heading 1');
  assert.equal(tagOf(old, 'sz').val, '32');
  assert.doesNotMatch(old, /<w:caps|<w:shd/);
});

test('every look can be put on, and the usual one is that of a new document', async () => {
  await write('पाठ');
  const before = styleIn(await saved('styles'), 'heading 1');
  for (const id of ['plain', 'lines', 'middle', 'large', 'small', 'colourful']) {
    await pick('styleSet', `set-${id}`);
    assert.ok(tagOf(styleIn(await saved('styles'), 'heading 1'), 'sz').val, id);
  }
  await pick('styleSet', 'set-office');
  const after = styleIn(await saved('styles'), 'heading 1');
  for (const name of ['sz', 'color', 'spacing']) assert.deepEqual(tagOf(after, name), tagOf(before, name), name);
});

test('the room between the paragraphs of the whole file', async () => {
  await write('एक', 'दो');
  assert.equal(await valueOf('paragraphSpacing'), 'सामान्य');
  const second = async () => (await page.locator('#id_target_cursor').boundingBox()).y; // px: the caret is in it
  const before = await second();
  await pick('paragraphSpacing', 'spacing-double');
  assert.ok(await second() > before + 4);
  assert.equal(await valueOf('paragraphSpacing'), 'दोगुनी');
  const defaults = tagOf((await saved('styles')).match(/<w:docDefaults>.*?<\/w:docDefaults>/s)[0], 'spacing');
  assert.deepEqual([defaults.after, defaults.line], ['160', '480']);
  await undo();
  assert.equal(await valueOf('paragraphSpacing'), 'सामान्य');
  assert.ok(Math.abs(await second() - before) < 0.01);
});

// ---- watermarks ----

/** What is drawn in the headers of the file, or ''. */
async function marks() {
  const office = unzip(await file());
  return office.names.filter((name) => /^word\/header\d+\.xml$/.test(name)).map((name) => office.xml(name)).join('');
}

test('a text behind the pages: a ready one, changed, and gone again', async () => {
  await write('पाठ');
  assert.equal(await valueOf('watermark'), 'नहीं');
  await use('watermark');
  assert.ok(await isOff('markMake') && await isOff('markRemove'));
  await pick('markReady', 'mark-draft-en');
  assert.equal(await valueOf('markText'), 'DRAFT');
  await use('markMake');
  await openMenu('design');
  assert.equal(await valueOf('watermark'), 'DRAFT');
  let xml = await marks();
  assert.match(xml, /DRAFT/);
  assert.match(xml, /PowerPlusWaterMarkObject/);
  assert.match(xml, /Calibri/);

  await use('watermark');
  await type('markText', 'गोपनीय है');
  await pick('markFont', 'markFont-Kokila');
  await pick('markSize', 'markSize-72');
  await use('markColour-FF0000', 'markSlanted', 'markFaint');
  assert.ok(!await isOn('markSlanted') && !await isOn('markFaint'));
  await use('markMake');
  xml = await marks();
  assert.match(xml, /गोपनीय है/);
  assert.doesNotMatch(xml, /DRAFT/);
  assert.match(xml, /Kokila/);
  assert.match(xml, /FF0000/i);

  await openMenu('design');
  await use('watermark');
  assert.deepEqual([await valueOf('markText'), await valueOf('markFont'), await valueOf('markSize')], ['गोपनीय है', 'Kokila', '72 पॉइंट']);
  assert.ok(await isOn('markColour-FF0000') && !await isOn('markSlanted') && !await isOn('markFaint'));
  await use('markRemove');
  assert.doesNotMatch(await marks(), /गोपनीय/);
  await openMenu('design');
  assert.equal(await valueOf('watermark'), 'नहीं');
});

test('a picture behind the pages', async () => {
  await write('पाठ');
  await use('watermark');
  const chooser = page.waitForEvent('filechooser');
  await use('markPicture');
  await (await chooser).setFiles({ name: 'photo.png', mimeType: 'image/png', buffer: png(300, 200) });
  await phone.wait(500);
  assert.match(await marks(), /PowerPlusWaterMarkObject/);
  assert.ok((await partsOf()).some((name) => name.startsWith('word/media/')));
  await openMenu('design');
  assert.equal(await valueOf('watermark'), 'तस्वीर');
});

// ---- the colour of the page ----

test('a colour of the page: one of the row, one by its code, and none', async () => {
  await write('पाठ');
  await use('pageColour');
  assert.ok(await isOn('pageColour-none'));
  await use('pageColour-DEEAF6');
  assert.equal(tagOf(await saved(), 'background').color, 'DEEAF6');
  assert.match(await saved('settings'), /<w:displayBackgroundShape/);
  await use('pageColourMore');
  await type('pageColourCode', '#1f4');
  assert.equal(tagOf(await saved(), 'background').color, 'DEEAF6');
  await type('pageColourCode', '#1f4e79');
  assert.equal(tagOf(await saved(), 'background').color, '1F4E79');
  const shade = page.locator('#menu [data-tool^="pageColourMore-"]').nth(1), name = await shade.getAttribute('aria-label');
  assert.equal(name, 'लाल, गहराई 2');
  await use(await shade.getAttribute('data-tool'));
  assert.ok(await isOn(await shade.getAttribute('data-tool')));
  await back();
  await use('pageColour-none');
  assert.doesNotMatch(await saved(), /<w:background/);
});

// ---- the border of the page ----

const border = async () => (await saved()).match(/<w:pgBorders.*?<\/w:pgBorders>/s)?.[0] ?? '';

test('a border around the pages: sides, line, width, colour, distance and pages', async () => {
  await write('पाठ');
  assert.equal(await valueOf('pageBorder'), 'नहीं');
  await use('pageBorder');
  assert.ok(await isOn('border-none') && await isOff('lineSize') && await isOff('borderPages'));
  await use('border-box');
  assert.ok(await isOn('border-box') && await isOn('border-top') && await isOn('border-right'));
  await pick('lineKind', 'line-double');
  await enter('lineSize', '1.5');
  await use('lineColour-FF0000');
  await enter('borderSpace', '10');
  let xml = await border();
  assert.deepEqual(['top', 'left', 'bottom', 'right'].map((side) => tagOf(xml, side)).map(({ val, sz, space, color }) => [val, sz, space, color.toUpperCase()]), Array(4).fill(['double', '12', '10', 'FF0000']));
  assert.equal(tagOf(xml, 'pgBorders').offsetFrom, 'page');
  await use('borderFromText');
  await pick('borderPages', 'borderPages-first');
  xml = await border();
  assert.notEqual(tagOf(xml, 'pgBorders').offsetFrom, 'page');
  assert.equal(tagOf(xml, 'pgBorders').display, 'firstPage');
  await use('border-left', 'border-right');
  xml = await border();
  assert.deepEqual([tagOf(xml, 'top').val, tagOf(xml, 'left').val, tagOf(xml, 'right').val], ['double', undefined, undefined]);
  await use('lineColourMore');
  await type('lineColourCode', '#00B050');
  assert.equal(tagOf(await border(), 'top').color.toUpperCase(), '00B050');
  await back();
  await use('border-none');
  assert.doesNotMatch(await border(), /w:val="(?!nil|none)/);
  await back();
  assert.equal(await valueOf('pageBorder'), 'नहीं');
});

test('dashes and dots around a page are drawn as such', async () => {
  await write('पाठ');
  await use('pageBorder', 'border-box');
  await pick('lineKind', 'line-dashed');
  await enter('lineSize', '6');
  assert.equal(tagOf(await border(), 'top').val, 'dashed');
  /** The line on the left side of the page: how often it begins, and how many there are beside each other. */
  const left = () => page.evaluate(() => {
    const canvas = document.getElementById('id_viewer'), { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height);
    const isDark = (x, y) => { const at = (y * width + x) * 4; return data[at + 3] > 100 && data[at] < 160; };
    const begins = (count, is) => Array.from({ length: count }, (_, i) => i).filter((i) => is(i) && !(i && is(i - 1))).length;
    const pieces = Array.from({ length: width >> 2 }, (_, x) => begins(height, (y) => isDark(x, y)));
    return { pieces: Math.max(...pieces), lines: begins(width >> 2, (x) => isDark(x, height >> 1)) };
  });
  const plain = async () => { await pick('lineKind', 'line-single'); return (await left()).pieces; };
  const dashed = (await left()).pieces, single = await plain();
  assert.ok(dashed >= single + 4, `${dashed} dashes`);
  assert.equal((await left()).lines, 1);
  await pick('lineKind', 'line-double');
  assert.equal((await left()).lines, 2);
  await pick('lineKind', 'line-dotted');
  const dotted = (await left()).pieces;
  assert.ok(dotted > dashed * 2, `${dotted} dots`);
});

test('a border around the pages of the whole file, or only of this part', async () => {
  await writeIn('layout', 'एक');
  await pick('breaks', 'break-nextPage');
  await openMenu('design');
  await use('pageBorder');
  assert.ok(await isOn('borderAll'));
  await use('border-box');
  assert.equal([...(await saved()).matchAll(/<w:pgBorders/g)].length, 2);
  await undo();
  assert.equal([...(await saved()).matchAll(/<w:pgBorders/g)].length, 0);
  await use('borderAll', 'border-box');
  assert.equal([...(await saved()).matchAll(/<w:pgBorders/g)].length, 1);
});

test('nothing in the menu is without a test', async () => {
  await write('');
  assert.deepEqual(await untested('#menu'), []);
});
