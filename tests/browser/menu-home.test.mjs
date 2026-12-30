// The groups clipboard, paragraph, styles and editing of the menu "home" in a document.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, inMenu, less, message, more, oneEditor, openMenu, page, phone, tap, use, valueOf } from '../support/app.mjs';
import { chooseAll, chosenText, file, isOff, isOn, pick, saved, undo, write as writeIn } from '../support/menu-word.mjs';
import { paragraphs } from '../support/office.mjs';

oneEditor('word');

const write = (...lines) => writeIn('home', ...lines);
/** The settings of the last paragraph with text in the saved file. */
const settings = async () => paragraphs(await file()).filter(({ text }) => text).at(-1).xml.match(/<w:pPr>.*?<\/w:pPr>/s)?.[0] ?? '';

// ---- clipboard ----

test('cut, copy and paste, with and without the look', async () => {
  await write('मोटा');
  assert.ok(await isOff('cut'));
  await chooseAll();
  await use('bold', 'copy');
  await phone.wait(300);
  await page.evaluate(() => { const api = window.Asc.editor; api.asc_Remove(); api.ClearFormating(); });
  await use('pasteText');
  await phone.wait(500);
  assert.doesNotMatch(await saved(), /<w:b ?\/>/);
  await use('paste');
  await phone.wait(500);
  assert.match(await saved(), /<w:b ?\/>/);
  await use('selectAll');
  assert.equal(await chosenText(), 'मोटामोटा');
  await use('cut');
  await phone.wait(500);
  assert.deepEqual(paragraphs(await file()).map(({ text }) => text).join(''), '');
});

// ---- lists ----

for (const [list, id, format, sign] of [
  ['bulletKind', 'bulletKind-tick', 'bullet'], ['numberKind', 'numberKind-\u0967. \u0968. \u0969.', 'hindiNumbers', '%1.'], ['numberKind', 'numberKind-\u0915. \u0916. \u0917.', 'hindiVowels', '%1.'],
  ['numberKind', 'numberKind-(1) (2) (3)', 'decimal', '(%1)'], ['numberKind', 'numberKind-I. II. III.', 'upperRoman', '%1.'],
]) test(`a list with ${id}`, async () => {
  await write('दाल');
  await pick(list, id);
  assert.equal(paragraphs(await file())[0].list, format);
  if (sign) assert.ok((await saved('numbering')).includes(`w:val="${sign}"`));
  await inMenu(list).tap();
  assert.ok(await isOn(id));
});

test('a list with levels counts in each of them', async () => {
  await write('एक', 'दो');
  await chooseAll();
  await pick('listLevels', 'listLevels-1. 1.1. 1.1.1.');
  assert.match(await saved('numbering'), /w:val="%1\.%2\."/);
  assert.equal(paragraphs(await file())[1].list, 'decimal');
});

test('the numbers begin where the person wants, and go on again', async () => {
  await write('एक', 'दो', 'तीन');
  assert.ok(await isOff('numberFrom'));
  await inMenu('numberOn').tap({ force: true });
  await message('पहले गिनती वाली सूची में छुएँ।');
  await chooseAll();
  await use('numbers');
  await button('मेनू बंद करें').tap();
  await page.keyboard.press('ArrowRight'); // to the end of what is chosen
  await openMenu('home');
  await phone.wait(200);
  assert.equal(await valueOf('numberFrom'), '3');
  await enter('numberFrom', '7');
  assert.equal(await valueOf('numberFrom'), '7');
  assert.match(await saved('numbering'), /<w:start(Override)? w:val="7"/);
  await use('numberOn');
  assert.equal(await valueOf('numberFrom'), '3');
});

// ---- distances ----

test('the space between the lines', async () => {
  await write('दूरी');
  await use('lines-1.5');
  assert.ok(await isOn('lines-1.5'));
  assert.match(await settings(), /<w:spacing [^>]*w:line="360" w:lineRule="auto"/);
  await more('lineExact').tap();
  await phone.wait(200);
  assert.equal(await valueOf('lineExact'), '12');
  assert.equal(await isOn('lines-1.5'), false);
  await enter('lineExact', '20');
  assert.match(await settings(), /w:line="400" w:lineRule="exact"/);
  await enter('lineAtLeast', '18');
  assert.deepEqual([await valueOf('lineExact'), await valueOf('lineAtLeast')], ['', '18']);
  assert.match(await settings(), /w:line="360" w:lineRule="atLeast"/);
});

test('the space around a paragraph', async () => {
  await write('एक');
  await enter('spaceBefore', '12');
  await less('spaceAfter').tap();
  await phone.wait(200);
  assert.deepEqual([await valueOf('spaceBefore'), await valueOf('spaceAfter')], ['12', '6']);
  assert.match(await settings(), /<w:spacing [^>]*w:before="240"/);
  assert.match(await settings(), /<w:spacing [^>]*w:after="120"/);
  await enter('indentLeft', '2');
  await enter('indentRight', '1,5');
  await more('indentFirst').tap();
  await phone.wait(200);
  assert.deepEqual([await valueOf('indentLeft'), await valueOf('indentRight'), await valueOf('indentFirst')], ['2', '1.5', '0.25']);
  const [, xml] = /(<w:ind [^>]*>)/.exec(await settings());
  assert.deepEqual(['left', 'right', 'firstLine'].map((side) => Math.round(Number(new RegExp(`w:${side}="(\\d+)"`).exec(xml)[1]) / 567 * 100) / 100), [2, 1.5, 0.25]);
  await undo();
  assert.equal(await valueOf('indentFirst'), '0');
});

// ---- colour, borders, first letter ----

test('the paragraph gets a colour and a border', async () => {
  await write('रंग');
  assert.ok(await isOn('shade-none') && await isOn('borderNone'));
  await use('shade-FFFF00', 'borderBottom');
  assert.ok(await isOn('shade-FFFF00') && await isOn('borderBottom'));
  assert.equal(await isOn('borderBox'), false);
  assert.match(await settings(), /<w:shd [^>]*w:fill="FFFF00"/i);
  assert.match(await settings(), /<w:bottom w:val="single"/);
  assert.doesNotMatch(await settings(), /<w:top w:val="single"/);
  await use('borderBox');
  assert.match(await settings(), /<w:top w:val="single".*<w:bottom w:val="single"/s);
  for (const side of ['Top', 'Left', 'Right']) await use(`border${side}`);
  assert.deepEqual([await isOn('borderTop'), await isOn('borderLeft'), await isOn('borderRight'), await isOn('borderBottom')], [false, false, false, true]);
  await use('borderBetween');
  assert.match(await settings(), /<w:between w:val="single"/);
  await use('shadeMore');
  await inMenu('shadeCode').locator('input').fill('#DEEAF6');
  await phone.wait(100);
  assert.match(await saved(), /<w:shd [^>]*w:fill="DEEAF6"/i);
  await back();
  await use('borderNone', 'shade-none');
  assert.ok(await isOn('shade-none') && await isOn('borderNone'));
  assert.doesNotMatch(await settings(), /w:val="single"|FFFF00/i);
});

// ---- tabs and the rest ----

const lines = async () => paragraphs(await file()).map(({ text }) => text).filter(Boolean);

test('chosen paragraphs in order', async () => {
  await write('ग', 'क', 'ख');
  assert.equal(await isOff('paragraphSort'), true, 'nothing is chosen');
  await chooseAll();
  await use('paragraphSort', 'sortMake');
  assert.deepEqual(await lines(), ['क', 'ख', 'ग']);
  assert.match(await chosenText(), /^क\s+ख\s+ग$/, 'they are still chosen');
  await undo();
  assert.deepEqual(await lines(), ['ग', 'क', 'ख']);
  const note = page.locator('#menu').getByText('क्रम का यह बदलाव उसमें दर्ज नहीं होगा');
  await use('paragraphSort');
  assert.equal(await note.count(), 0);
  await page.evaluate(() => window.Asc.editor.asc_SetGlobalTrackRevisions(true));
  await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  await use('paragraphSort');
  assert.equal(await note.count(), 1);
  await page.evaluate(() => window.Asc.editor.asc_SetGlobalTrackRevisions(false));
});

test('only those that are chosen, and what stands behind a tab can decide', async () => {
  await write('नाम', 'राम\t20', 'श्याम\t3', 'अनु\t100', 'अंत');
  await button('मेनू बंद करें').tap();
  for (const key of ['ArrowUp', 'End', 'Shift+Home', 'Shift+ArrowUp', 'Shift+ArrowUp']) await page.keyboard.press(key);
  assert.match(await chosenText(), /^राम[^]*100$/);
  await openMenu('home');
  await use('paragraphSort');
  await pick('sortBy-1', 'sortBy-1-1');
  assert.equal(await isOn('sortKind-1-number'), true, 'they are numbers');
  await use('sortMake');
  assert.deepEqual(await lines(), ['नाम', 'श्याम3', 'राम20', 'अनु100', 'अंत']);
});

test('the list at the caret in order, with its numbers from the beginning', async () => {
  await write('ऊपर');
  await button('मेनू बंद करें').tap();
  await page.keyboard.press('Enter');
  await tap('numbers');
  for (const [i, word] of ['तीन', 'एक', 'दो'].entries()) {
    if (i) await page.keyboard.press('Enter');
    await phone.type(word);
  }
  await openMenu('home');
  await use('paragraphSort');
  assert.equal(await isOn('sortHeader'), false);
  await use('sortMake');
  assert.deepEqual(await lines(), ['ऊपर', 'एक', 'तीन', 'दो']);
  assert.equal((await saved()).match(/<w:numId /g).length, 3);
  assert.equal(await page.evaluate(() => window.Daftar.plainText(window.Asc.editor)), 'ऊपर\r\n1.\tएक\r\n2.\tतीन\r\n3.\tदो\r\n');
});

test('places where a tab stops come and go', async () => {
  await write('नाम\tदाम');
  await use('tabs');
  await enter('tabAt', '6');
  await use('tabRight', 'tabAdd');
  await more('tabAt').tap();
  await use('tabDecimal', 'tabAdd');
  const stops = async () => [...(await settings()).matchAll(/<w:tab w:val="(\w+)" [^>]*w:pos="(\d+)"/g)].map(([, kind, at]) => [kind, Math.round(at / 56.7) / 10]);
  assert.deepEqual(await stops(), [['right', 6], ['decimal', 6.5]]);
  await use('tabRemove-0');
  assert.deepEqual(await stops(), [['decimal', 6.5]]);
  await use('tabCenter', 'tabLeft');
  await page.locator('#menu .head button').first().tap();
  assert.equal(await valueOf('tabs'), '6.5');
});

for (const [id, xml] of Object.entries({
  keepLines: 'keepLines', keepNext: 'keepNext', pageBefore: 'pageBreakBefore', noLineNumbers: 'suppressLineNumbers', contextual: 'contextualSpacing', fromRight: 'bidi',
})) test(`${id} goes on and off`, async () => {
  await write('एक');
  assert.equal(await isOn(id), false);
  await use(id);
  assert.ok(await isOn(id));
  assert.match(await settings(), new RegExp(`<w:${xml}( w:val="(true|1)")? ?/>`));
  await use(id);
  assert.equal(await isOn(id), false);
});

test('single lines at the end of a page are allowed when the person says so', async () => {
  await write('एक');
  assert.ok(await isOn('widow'));
  await use('widow');
  assert.match(await settings(), /<w:widowControl w:val="(false|0)"/);
});

test('a paragraph counts as a heading without looking like one', async () => {
  await write('एक');
  assert.equal(await valueOf('outline'), 'सामान्य टेक्स्ट');
  await pick('outline', 'outline-2');
  assert.equal(await valueOf('outline'), 'स्तर 2');
  assert.match(await settings(), /<w:outlineLvl w:val="1"/);
  await pick('outline', 'outline-0');
  assert.equal(await valueOf('outline'), 'सामान्य टेक्स्ट');
});

// ---- styles ----

test('all styles are there, in their own look', async () => {
  await write('शीर्षक');
  assert.equal(await valueOf('style'), 'सामान्य');
  await use('style');
  const names = await page.locator('#menu [data-tool^=style-] span').allInnerTexts();
  assert.equal(names[0], 'सामान्य');
  for (const name of ['मुख्य शीर्षक', 'उप-शीर्षक', 'शीर्षक 1', 'शीर्षक 9', 'उद्धरण', 'ख़ास उद्धरण', 'बिना दूरी']) assert.ok(names.includes(name), name);
  const size = (id) => inMenu(id).locator('span').evaluate((name) => parseFloat(getComputedStyle(name).fontSize));
  assert.ok(await size('style-Title') > await size('style-Normal'));
  await use('style-Title');
  assert.equal(await valueOf('style'), 'मुख्य शीर्षक');
  assert.equal(paragraphs(await file())[0].style, 'Title');
});

test('a style of my own is made, changed and deleted', async () => {
  await write('मेरा');
  await chooseAll();
  await use('bold', 'styleNew');
  assert.ok(await isOff('styleMake'));
  await inMenu('styleName').locator('input').fill('मेरी स्टाइल');
  await use('styleMake');
  await message('स्टाइल "मेरी स्टाइल" बन गई');
  await openMenu('home');
  assert.equal(await valueOf('style'), 'मेरी स्टाइल');
  const own = async () => (await saved('styles')).split('</w:style>').find((style) => style.includes('w:val="मेरी स्टाइल"'));
  assert.match(await own(), /<w:b ?\/>/);
  assert.doesNotMatch(await own(), /<w:i ?\/>/);
  await chooseAll();
  await use('italic', 'styleUpdate');
  assert.match(await own(), /<w:i ?\/>/);
  await use('styleDelete');
  assert.equal(await own(), undefined);
  assert.equal(await valueOf('style'), 'सामान्य');
  assert.ok(await isOff('styleDelete'));
});

// ---- editing ----

test('the search begins in the menu, too', async () => {
  await write('ढूँढो');
  await use('search');
  assert.equal(await page.locator('#menu').isVisible(), false);
  assert.ok(await page.locator('#search').isVisible());
  await back();
});
