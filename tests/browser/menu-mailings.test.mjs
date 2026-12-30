// The menu "mailings": a letter to many people, whose names and addresses come from a list.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { sheetOf } from '../../web/js/converter/table.js';
import { button, dialog, enter, fill, fixture, inMenu, less, message, more, newPhoneForEachTest, openMenu, page, phone, save, start, startNew, status, tap, tool, untested, use, valueOf } from '../support/app.mjs';
import { chooseAll, chosenText, file, isOff, isOn, pick, saved, undo, write as writeInto } from '../support/menu-word.mjs';
import { cells, unzip, wordText } from '../support/office.mjs';

newPhoneForEachTest();

const LIST = [['नाम', 'मकान', 'शहर', 'पिन कोड', 'रकम'], ['राम कुमार', '12, गांधी मार्ग', 'पटना', '800001', '5000'], ['गीता देवी', '', 'गया', '823001', '12000'], ['सलीम', 'नई बस्ती', '', '', '700']];
const SHEET = sheetOf(LIST);
/** Chooses a file for the list. */
async function choose(name = 'लोग.xlsx', bytes = SHEET) {
  const chooser = page.waitForEvent('filechooser');
  await use('mailChoose');
  await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer: Buffer.from(bytes) });
}
async function write(...lines) {
  await startNew('word');
  await writeInto(...lines);
}
/** An open letter with this text, and the list. */
async function letter(...lines) {
  await write('mailings', ...lines);
  await choose();
  await message('3 लोग मिले');
}
const field = async (name) => { await use('mailField', name); await phone.wait(300); await tap('menu'); };
/** The instructions of the fields in the file, and what stands there. */
const codes = (xml) => [...xml.matchAll(/<w:instrText[^>]*>([^<]*)</g)].map(([, code]) => code.replaceAll('&quot;', '"').replaceAll('&lt;', '<').replaceAll('&gt;', '>').trim()).filter(Boolean);
const text = async () => { await chooseAll(); return (await chosenText()).replace(/\s*[\r\n]+\s*/g, '|'); };
const back = () => page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
const close = () => button('मेनू बंद करें').tap();
const newest = async () => Object.entries(await phone.files()).at(-1);

// ---- the list ----

test('a list comes from a sheet, and its columns can stand in the letter', async () => {
  await write('mailings', 'प्रिय ');
  assert.equal(await isOff('mailPeople'), true);
  await choose();
  await message('3 लोग मिले');
  assert.equal(await valueOf('mailChoose'), 'लोग.xlsx');
  assert.equal(await valueOf('mailPeople'), '3 / 3');
  await field('column-1');
  await close();
  await phone.type(',');
  const xml = await saved();
  assert.deepEqual(codes(xml), ['MERGEFIELD "नाम"']);
  assert.deepEqual(wordText(await file()), ['प्रिय «नाम»,']);
});

test('a text with commas is a list, too', async () => {
  await write('mailings');
  await choose('लोग.csv', new TextEncoder().encode('नाम;शहर\nराम;पटना\nगीता;गया\n'));
  await message('2 लोग मिले');
  await use('mailField');
  assert.equal(await inMenu('column-2').innerText(), 'शहर');
});

test('a file with several sheets lets the person choose one', async () => {
  await write('mailings');
  await choose('किताब.xlsx', fixture('lists.xlsx'));
  await message('2 लोग मिले');
  assert.equal(await valueOf('mailSheet'), 'ग्राहक');
  await pick('mailSheet', 'sheet-2');
  await message('1 व्यक्ति मिला');
  assert.equal(await valueOf('mailPeople'), '1 / 1');
});

test('a file without a list says so', async () => {
  await write('mailings');
  await choose('खाली.xlsx', sheetOf([]));
  await message('इस फ़ाइल में कोई सूची नहीं मिली');
  assert.equal(await isOff('mailPeople'), true);
});

test('a new list is a sheet with the columns that somebody wants', async () => {
  await write('mailings');
  await use('mailNew');
  assert.equal(await isOn('newColumn-name'), true);
  await use('newColumn-email');
  await fill('newColumnOwn', 'सदस्य नंबर');
  await use('mailNewMake');
  await dialog().getByRole('button', { name: 'अभी नहीं' }).tap();
  const [name, bytes] = await newest();
  assert.equal(name, 'सूची.xlsx');
  assert.deepEqual(Object.values(cells(bytes)), ['नाम', 'पता', 'शहर', 'पिन कोड', 'मोबाइल', 'ईमेल', 'सदस्य नंबर']);
});

test('who gets a letter: one by one, by a condition, and only once', async () => {
  await letter();
  await use('mailPeople', 'person-2');
  assert.equal(await isOn('person-2'), false);
  await back();
  assert.equal(await valueOf('mailPeople'), '2 / 3');
  await use('mailPeople', 'peopleAll');
  assert.equal(await isOn('person-2'), true);
  await use('peopleNone');
  assert.equal(await isOn('person-1'), false);
  await use('peopleWhere');
  await pick('whereColumn', 'whereColumn-5');
  await pick('whereSign', 'whereSign-more');
  await fill('whereValue', '1000');
  await use('whereMake');
  await message('2 लोग चुने गए');
  assert.deepEqual([await isOn('person-1'), await isOn('person-2'), await isOn('person-3')], [true, true, false]);
  await use('peopleAll');
  await enter('peopleFind', 'गया');
  assert.deepEqual([await inMenu('person-1').count(), await inMenu('person-2').innerText()], [0, 'गीता देवी, गया']);
});

test('those who are there twice get one letter', async () => {
  await write('mailings');
  await choose('दो.xlsx', sheetOf([['नाम', 'मोबाइल'], ['राम', '9'], ['राम ', '9'], ['श्याम', '8']]));
  await use('mailPeople', 'peopleOnce', 'once-2');
  await message('1 दोहराया हुआ नाम हटाया');
  assert.deepEqual([await isOn('person-1'), await isOn('person-2'), await isOn('person-3')], [true, false, true]);
});

test('the letters come in the order of a column', async () => {
  await letter();
  await field('column-1');
  await use('mailPeople', 'peopleSort');
  await pick('sortBy-1', 'sortBy-1-4');
  await use('sortMake');
  assert.deepEqual(await page.locator('#menu [data-tool^="person-"]').evaluateAll((all) => all.map(({ dataset }) => dataset.tool)), ['person-3', 'person-1', 'person-2']);
  await back();
  await use('mailShow');
  assert.equal(await text(), 'सलीम');
});

test('a field that the list does not have can be filled from another column', async () => {
  await letter();
  await use('mailField');
  await fill('columnOwn', 'ग्राहक का नाम');
  await use('columnOwnMake');
  await tap('menu');
  assert.equal(await valueOf('mailMatch'), '1 बाकी');
  await use('mailMatch');
  await pick('match-1', 'match-1-1');
  await back();
  await use('mailShow');
  assert.equal(await text(), 'राम कुमार');
  await tap('letterEnd');
  assert.deepEqual(codes(await saved()), ['MERGEFIELD "ग्राहक का नाम"']); // the letter stays as it is
});

test('the list of the last letter is read again with one tap', async () => {
  await write('mailings');
  assert.equal(await isOff('mailAgain'), true);
  await choose();
  await message('3 लोग मिले');
  await close();
  await page.reload();
  await page.waitForFunction(() => document.getElementById('cover').hidden);
  await openMenu('mailings');
  assert.equal(await valueOf('mailAgain'), 'लोग.xlsx');
  assert.equal(await isOff('mailPeople'), true);
  await use('mailAgain');
  await message('3 लोग मिले');
  assert.equal(await valueOf('mailPeople'), '3 / 3');
});

// ---- fields ----

test('an address has a line for each part, and lines that are empty are left out', async () => {
  await letter();
  await use('mailAddress');
  assert.deepEqual([await isOn('address-1'), await isOn('address-4'), await isOn('address-5')], [true, true, false]);
  assert.match(await page.locator('#menu .note').innerText(), /^राम कुमार\n12, गांधी मार्ग\nपटना - 800001$/);
  await use('addressMake');
  await tap('menu');
  assert.deepEqual(codes(await saved()), ['MERGEFIELD "नाम"', 'MERGEFIELD "मकान"', 'MERGEFIELD "शहर"', 'MERGEFIELD "पिन कोड" \\b " - "']);
  await use('mailShow');
  assert.equal(await text(), 'राम कुमार|12, गांधी मार्ग|पटना - 800001');
  const { height } = await box();
  await tap('letterAfter');
  assert.equal(await text(), 'गीता देवी|गया - 823001');
  assert.ok((await box()).height < height * 0.8);
});
const box = async () => { const [, top, , bottom] = await page.evaluate(() => window.Daftar.selection(window.Asc.editor).box); return { height: bottom - top }; };

test('a greeting has the name, or other words for those without one', async () => {
  await write('mailings');
  await choose('लोग.xlsx', sheetOf([['नाम', 'शहर'], ['राम', 'पटना'], ['', 'गया']]));
  await use('mailGreeting');
  await pick('greetingWord', 'greeting-respected');
  await pick('greetingEnd', 'end-colon');
  await fill('greetingElse', 'नमस्ते जी');
  await use('greetingMake');
  await tap('menu');
  await use('mailShow');
  assert.equal(await text(), 'आदरणीय राम:');
  await tap('letterAfter');
  assert.equal(await text(), 'नमस्ते जी');
});

test('a rule chooses one of two texts', async () => {
  await letter('ध्यान दें: ');
  await use('mailRule');
  await pick('ruleColumn', 'ruleColumn-5');
  await pick('ruleSign', 'ruleSign-more');
  await fill('ruleValue', '1000');
  await fill('ruleThen', 'आपकी रकम "बड़ी" है');
  await fill('ruleElse', 'धन्यवाद');
  await use('ruleMake');
  await tap('menu');
  assert.equal(codes(await saved()).join(''), 'IFMERGEFIELD "रकम"> "1000" "आपकी रकम \\"बड़ी\\" है" "धन्यवाद"');
  await use('mailShow');
  assert.equal(await text(), 'ध्यान दें: आपकी रकम "बड़ी" है');
  await tap('letterAfter', 'letterAfter');
  assert.equal(await text(), 'ध्यान दें: धन्यवाद');
});

test('a rule leaves people out, or puts the next one on the same page', async () => {
  await letter();
  await field('column-1');
  await use('mailRule');
  await pick('ruleWhat', 'rule-skip');
  await pick('ruleColumn', 'ruleColumn-3');
  await pick('ruleSign', 'ruleSign-empty');
  await use('ruleMake');
  await tap('menu');
  await use('mailShow');
  assert.equal(await tool('letterWhich').innerText(), '1 / 2'); // without the one who has no town
  await tap('letterEnd');
  await undo();
  await tap('menu');
  await use('mailRule');
  await pick('ruleWhat', 'rule-next');
  await pick('ruleColumn', 'ruleColumn-1');
  await pick('ruleSign', 'ruleSign-full');
  await use('ruleMake');
  await tap('menu');
  await field('column-1');
  await use('mailShow');
  assert.equal(await text(), 'राम कुमारगीता देवी');
});

test('the next person, and the numbers of the person and of the letter', async () => {
  await letter();
  for (const [id, code] of [['mailNumber', 'MERGEREC'], ['mailLetterNumber', 'MERGESEQ'], ['mailNext', 'NEXT']]) {
    await use(id);
    await phone.wait(200);
    assert.equal(codes(await saved()).at(-1), code);
    await tap('menu');
  }
  await use('mailPeople', 'person-1');
  await back();
  await use('mailShow');
  assert.equal(await text(), '21'); // the second of the list, the first letter
});

test('the fields can be shaded', async () => {
  await letter();
  await field('column-1');
  await use('mailShade');
  assert.equal(await isOn('mailShade'), true);
  await use('mailShade');
  assert.equal(await isOn('mailShade'), false);
});

// ---- the letter of one person ----

test('the letter is shown as each person gets it, and nothing of that is in the file', async () => {
  await letter('प्रिय ');
  await field('column-1');
  await use('mailShow');
  assert.equal(await page.locator('#menu').isVisible(), false);
  assert.match(await status(), /नतीजा दिख रहा है/);
  assert.equal(await text(), 'प्रिय राम कुमार');
  assert.equal(await tool('letterWhich').innerText(), '1 / 3');
  assert.equal(await tool('letterBefore').getAttribute('aria-disabled'), 'true');
  await tap('letterAfter');
  assert.equal(await text(), 'प्रिय गीता देवी');
  assert.deepEqual(wordText(await file()), ['प्रिय «नाम»']); // saved while it is shown
  assert.equal(await text(), 'प्रिय गीता देवी');
  await tap('letterWhich');
  await use('person-3');
  assert.equal(await text(), 'प्रिय सलीम');
  assert.equal(await button('पहले जैसा करें').getAttribute('aria-disabled'), 'true');
  await tap('letterBefore', 'letterEnd');
  assert.equal(await text(), 'प्रिय «नाम»');
  await undo();
  assert.equal(await text(), 'प्रिय');
});

test('nobody can write into a letter that is only shown', async () => {
  await letter();
  await field('column-1');
  await use('mailShow');
  await phone.tap(200, 300);
  await page.keyboard.type('abc');
  assert.equal(await text(), 'राम कुमार');
  await tap('menu');
  await inMenu('mailNext').tap({ force: true });
  await message('अभी एक व्यक्ति की चिट्ठी दिख रही है');
});

test('a letter without a field has nothing to show', async () => {
  await letter('सबको नमस्ते');
  await use('mailShow');
  await message('चिट्ठी में सूची का कोई फ़ील्ड नहीं है');
  assert.equal(await tool('letterEnd').isVisible(), false);
});

// ---- all letters ----

test('all letters come into a new file, each on its own page', async () => {
  await letter('प्रिय ');
  await field('column-1');
  await use('mailFinish');
  assert.equal(await valueOf('finishMake'), '3');
  await use('finishMake');
  await dialog().getByText('3 चिट्ठियाँ').waitFor();
  await dialog().getByRole('button', { name: 'अभी नहीं' }).tap();
  const [name, bytes] = await newest();
  assert.equal(name, 'नया दस्तावेज़ - चिट्ठियाँ.docx');
  assert.deepEqual(wordText(bytes), ['प्रिय राम कुमार', 'प्रिय गीता देवी', 'प्रिय सलीम']);
  assert.equal(unzip(bytes).xml('word/document.xml').match(/<w:sectPr/g).length, 3);
  assert.match(await status(), /सेव नहीं हुई/); // the letter itself is still open
});

test('some of the letters, one below the other', async () => {
  await letter('प्रिय ');
  await field('column-1');
  await use('mailFinish');
  await pick('finishWhich', 'finish-range');
  await more('finishFrom').tap();
  assert.equal(await valueOf('finishFrom'), '2');
  await less('finishTo').tap();
  await more('finishTo').tap();
  await use('finishPages', 'finishMake');
  await dialog().getByRole('button', { name: 'अभी नहीं' }).tap();
  const [, bytes] = await newest();
  assert.deepEqual(wordText(bytes), ['प्रिय गीता देवी', 'प्रिय सलीम']);
  assert.equal(unzip(bytes).xml('word/document.xml').match(/<w:sectPr/g).length, 1);
});

test('only the letter that is shown, which then opens', async () => {
  await letter('प्रिय ');
  await field('column-1');
  await save('word');
  await use('mailShow');
  await tap('letterAfter', 'menu');
  await use('mailFinish');
  await pick('finishWhich', 'finish-shown');
  await use('finishMake');
  await dialog().getByRole('button', { name: 'खोलें' }).tap();
  await page.locator('#name', { hasText: 'चिट्ठियाँ' }).waitFor();
  await page.waitForFunction(() => document.getElementById('cover').hidden);
  assert.equal(await text(), 'प्रिय गीता देवी');
});

test('nobody chosen, no letters', async () => {
  await letter();
  await field('column-1');
  await use('mailPeople', 'peopleNone');
  await back();
  assert.equal(await isOff('mailFinish'), true);
  assert.equal(await isOff('mailShow'), true);
});

// ---- envelopes and labels ----

const mm = (twips) => Math.round(Number(twips) / 56.6929);
/** The pages of each section: [width, height] in mm. */
const pagesIn = (xml) => [...xml.matchAll(/<w:pgSz[^>]*>/g)].map(([size]) => ['w', 'h'].map((name) => mm(size.match(new RegExp(` w:${name}="(\\d+)"`))[1])));
const countPages = () => page.evaluate(() => window.Daftar.countPages(window.Asc.editor).pages);
const cellsIn = (xml) => [...xml.matchAll(/<w:tc>.*?<\/w:tc>/gs)].map(([cell]) => [...cell.matchAll(/<w:t[ >][^<]*/g)].map(([text]) => text.replace(/^[^>]*>/, '')).join(''));

test('an envelope comes before the letter, on a page of its own size', async () => {
  await write('mailings', 'प्रिय मित्र');
  await use('mailEnvelope');
  await pick('envelopeSize', 'envelope-C6');
  await fill('envelopeTo', 'गीता देवी\nगया - 823001');
  await fill('envelopeFrom', 'राम कुमार\nपटना');
  await use('envelopeMake');
  await phone.wait(300);
  assert.equal(await countPages(), 2);
  const xml = await saved();
  assert.deepEqual(pagesIn(xml), [[162, 114], [210, 297]]);
  assert.match(xml, /<w:pgSz[^>]* w:orient="landscape"/);
  assert.deepEqual(cellsIn(xml).filter(Boolean), ['राम कुमारपटना', 'गीता देवीगया - 823001']);
  assert.equal(wordText(await file()).at(-1), 'प्रिय मित्र');
  await openMenu('mailings');
  await use('mailEnvelope');
  assert.equal(await valueOf('envelopeFrom'), 'राम कुमार\nपटना'); // it is the same for the next envelope
  await button('मेनू बंद करें').tap();
  await undo();
  assert.deepEqual(pagesIn(await saved()), [[210, 297]]);
});

test('the chosen lines are the address of the envelope', async () => {
  await write('mailings', 'सलीम ख़ान', 'नई बस्ती, आरा', 'आपका पत्र मिला');
  await button('मेनू बंद करें').tap();
  await start.word();
  for (const key of ['Control+Home', 'Shift+ArrowDown', 'Shift+ArrowDown']) {
    await page.keyboard.press(key);
    await phone.wait(200);
  }
  assert.match(await chosenText(), /आरा/);
  await openMenu('mailings');
  await use('mailEnvelope');
  assert.equal(await valueOf('envelopeTo'), 'सलीम ख़ान\nनई बस्ती, आरा');
});

test('an empty file becomes an envelope for everybody in the list', async () => {
  await letter();
  await use('mailEnvelope');
  assert.equal(await isOn('envelopeList'), true);
  await enter('envelopeWidth', '23');
  await enter('envelopeHeight', '12');
  await use('envelopeMake');
  await phone.wait(300);
  assert.equal(await countPages(), 1);
  assert.deepEqual(pagesIn(await saved()), [[230, 120]]);
  await openMenu('mailings');
  await use('mailFinish', 'finishMake');
  await dialog().getByText('3 चिट्ठियाँ').waitFor();
  await dialog().getByRole('button', { name: 'अभी नहीं' }).tap();
  const xml = unzip((await newest())[1]).xml('word/document.xml');
  assert.deepEqual(cellsIn(xml).filter(Boolean), ['राम कुमार12, गांधी मार्गपटना - 800001', 'गीता देवीगया - 823001', 'सलीमनई बस्ती']);
  assert.deepEqual(pagesIn(xml), [[230, 120], [230, 120], [230, 120]]);
});

test('a sheet of labels has one for each person', async () => {
  await letter();
  await use('mailLabels');
  assert.equal(await isOn('labelList'), true);
  await pick('labelSheet', 'labels-24');
  await use('labelMake');
  await phone.wait(500);
  assert.equal(await countPages(), 1);
  const xml = await saved();
  assert.equal(cellsIn(xml).filter((text) => text.includes('«नाम»')).length, 24);
  assert.equal(codes(xml).filter((code) => code === 'NEXT').length, 23);
  assert.equal(xml.match(/<w:trHeight[^>]*w:hRule="exact"/g).length, 8);
  await openMenu('mailings');
  await use('mailShow');
  assert.equal(await tool('letterWhich').innerText(), '1 / 1');
  assert.deepEqual((await text()).split('\t').filter((label) => label.trim()), ['राम कुमार|12, गांधी मार्ग|पटना - 800001', 'गीता देवी|गया - 823001', 'सलीम|नई बस्ती']);
  await tap('letterEnd');
  await openMenu('mailings');
  await use('mailFinish', 'finishMake');
  await dialog().getByText('1 चिट्ठी').waitFor();
  await dialog().getByRole('button', { name: 'अभी नहीं' }).tap();
  const made = unzip((await newest())[1]).xml('word/document.xml');
  assert.deepEqual(cellsIn(made).filter(Boolean), ['राम कुमार12, गांधी मार्गपटना - 800001', 'गीता देवीगया - 823001', 'सलीमनई बस्ती']);
  assert.deepEqual(codes(made), []);
});

test('labels with the same text, on a sheet of its own measures', async () => {
  await write('mailings');
  await use('mailLabels');
  assert.equal(await isOff('labelMake'), true);
  await fill('labelText', 'शर्मा स्टोर\nपटना');
  await enter('labelColumns', '2');
  await enter('labelRows', '5');
  await enter('labelWidth', '9');
  await enter('labelHeight', '5');
  await enter('labelGap', '1');
  await enter('labelRowGap', '0.4');
  await use('labelMake');
  await phone.wait(300);
  assert.equal(await countPages(), 1);
  const xml = await saved();
  assert.equal(cellsIn(xml).filter((text) => text === 'शर्मा स्टोरपटना').length, 10);
  assert.deepEqual([...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map(([, width]) => mm(width)), [90, 10, 90]);
  await openMenu('mailings');
  assert.equal(await isOff('mailLabels'), true); // only in an empty file
});

test('what is changed in the first label comes into all others', async () => {
  await letter();
  await use('mailLabels');
  await pick('labelSheet', 'labels-4');
  await use('labelMake');
  await phone.wait(500);
  await start.word();
  await phone.type('सेवा में ');
  await openMenu('mailings');
  await use('labelSpread');
  await phone.wait(300);
  const labels = cellsIn(await saved());
  assert.equal(labels.filter((text) => text.includes('सेवा में')).length, 4);
  assert.equal(codes(await saved()).filter((code) => code === 'NEXT').length, 3);
});

test('every part of the menu "mailings" has a test', async () => {
  await letter();
  assert.deepEqual(await untested('#menu'), []);
});
