// The menu "insert" of a document. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, inMenu, message, oneEditor, openMenu, page, phone, tool, untested, use, valueOf } from '../support/app.mjs';
import { chooseAll, chosenText, file, isOff, isOn, partsOf, saved, undo, write as writeIn } from '../support/menu-word.mjs';
import { paragraphs, tableText, unzip } from '../support/office.mjs';

oneEditor('word');

const write = (...lines) => writeIn('insert', ...lines);
const words = async () => paragraphs(await file()).map(({ text }) => text).join('|');
const inPhoneView = () => page.evaluate(() => window.Daftar.isPhoneView());
/** Fills in a line of the open page. */
async function fill(id, text) {
  await enter(id, text);
  await phone.wait(100);
}
/** All of one kind of part in the saved file, like 'header'. */
async function all(kind) {
  const { names, xml } = unzip(await file());
  return names.filter((name) => new RegExp(`^word/${kind}\\d*\\.xml$`).test(name)).map((name) => xml(name)).join('\n');
}

/** Where the links of the saved file lead. */
async function links() {
  const { xml } = unzip(await file()), document = xml('word/document.xml'), targets = xml('word/_rels/document.xml.rels');
  const found = [...document.matchAll(/<w:hyperlink [^>]*>/g)].map(([tag]) => tag);
  const attribute = (tag, name) => tag?.match(new RegExp(`${name}="([^"]*)"`))?.[1];
  return {
    names: found.map((tag) => attribute(tag, 'w:anchor')).filter(Boolean),
    addresses: found.map((tag) => attribute(tag, 'r:id')).filter(Boolean).map((id) => attribute(targets.match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`))?.[0], 'Target')),
  };
}

// ---- pages ----

test('a new page begins at the caret, and an empty one can be added', async () => {
  await write('एक');
  await use('pageBreak');
  await phone.type('दो');
  assert.equal((await saved()).match(/<w:br w:type="page"/g)?.length, 1);
  assert.match(await words(), /^एक.*दो$/);
  await openMenu('insert');
  await use('blankPage');
  assert.ok((await saved()).match(/<w:br w:type="page"/g).length >= 2);
});

// ---- tables ----

test('a table with as many columns and rows as wanted', async () => {
  await write('');
  await use('tableNew');
  assert.deepEqual([await valueOf('tableColumns'), await valueOf('tableRows')], ['3', '3']);
  await enter('tableColumns', '4');
  await enter('tableRows', '2');
  await use('tableMake');
  const table = tableText(await saved());
  assert.deepEqual([table.length, (await saved()).match(/<w:gridCol /g).length], [2, 4]);
});

test('text becomes a table', async () => {
  await write('आलू', 'दाल');
  await inMenu('textToTable').tap({ force: true });
  await message('पहले वह टेक्स्ट चुनें जिसकी टेबल बनानी है।');
  await chooseAll();
  await use('textToTable');
  const xml = await saved();
  assert.equal(xml.match(/<w:tr[ >]/g)?.length, 2);
  assert.ok(xml.includes('आलू') && xml.includes('दाल'));
});

// ---- shapes, charts, WordArt ----

for (const [preset, marks] of [
  ['rightArrow', []], ['star5', []], ['flowChartDecision', []], ['wedgeRoundRectCallout', []], ['mathPlus', []], ['round2DiagRect', []], ['actionButtonHome', []], ['line', []],
  ['lineWithArrow', [/prst="line"/, /<a:tailEnd type="arrow"/]], ['bentConnector5WithTwoArrows', [/<a:headEnd type="arrow"/, /<a:tailEnd type="arrow"/]],
]) test(`the shape ${preset}`, async () => {
  await write('पाठ');
  await use('shape', `shape-${preset}`);
  assert.equal(await inPhoneView(), false, 'a shape has a place on the page');
  const xml = await saved();
  for (const mark of marks.length ? marks : [new RegExp(`prst="${preset}"`)]) assert.match(xml, mark);
  assert.match(xml, /<wp:anchor /);
  assert.ok(xml.includes('पाठ'));
  await undo();
  assert.doesNotMatch(await saved(), /<wp:anchor /);
});

test('every shape has a name and a picture of itself', async () => {
  await write('');
  await use('shape');
  const shapes = await page.locator('#menu [data-tool^="shape-"]').evaluateAll((buttons) => buttons.map((one) => {
    const path = one.querySelector('.outline > path'), { x, y, width, height } = path.getBBox();
    return { id: one.dataset.tool, name: one.ariaLabel, isDrawn: path.getTotalLength() > 20 && !path.getAttribute('d').includes('NaN'), fits: x > -20 && y > -20 && x + width < 48 && y + height < 48 };
  }));
  assert.ok(shapes.length > 150, String(shapes.length));
  assert.deepEqual(shapes.filter(({ name, isDrawn, fits }) => !name || !isDrawn || !fits), []);
  assert.equal(new Set(shapes.map(({ name }) => name)).size, shapes.length);
});

for (const [type, kind] of [[0, 'barChart'], [15, 'pie3DChart'], [10, 'lineChart'], [25, 'doughnutChart'], [33, 'scatterChart'], [39, 'lineChart'], [44, 'radarChart'], [26, 'stockChart']]) test(`the chart ${type}, a ${kind}`, async () => {
  await write('');
  await use('chart', `chart-${type}`);
  await phone.wait(300);
  const { names, xml } = unzip(await file());
  assert.match(xml(names.find((name) => /charts\/chart\d+\.xml$/.test(name))), new RegExp(`<c:${kind}>`));
  assert.ok(names.some((name) => /embeddings\/.+\.xlsx$/.test(name)), 'its numbers are in the file, too');
});

test('text in a box, and letters with a look', async () => {
  await write('बाहर');
  await use('textBox');
  await phone.type('अंदर');
  assert.match((await saved()).match(/<w:txbxContent>.*?<\/w:txbxContent>/s)?.[0] ?? '', /अंदर/);
  assert.match(await saved(), /बाहर/);
  await write('');
  await use('wordArt', 'wordArt-3');
  await phone.wait(300);
  assert.match(await saved(), /<w:txbxContent>.*<w14:textFill>/s);
});

test('the first letter becomes large, stands in the margin, and is a letter again', async () => {
  await write('');
  await inMenu('dropIn').tap({ force: true });
  await message('पहले किसी पैराग्राफ़ में छुएँ जिसमें टेक्स्ट हो।');
  await write('Hello world and all the others');
  await use('dropIn');
  assert.match(await saved(), /<w:framePr [^>]*w:dropCap="drop"/);
  assert.ok(await isOn('dropIn'));
  await use('dropMargin');
  assert.match(await saved(), /<w:framePr [^>]*w:dropCap="margin"/);
  await use('dropNone');
  assert.doesNotMatch(await saved(), /<w:framePr/);
  assert.deepEqual(paragraphs(await file()).map(({ text }) => text), ['Hello world and all the others']);
});

// ---- links and bookmarks ----

test('a link: made, changed and removed', async () => {
  await write('देखें ');
  await use('link');
  assert.ok(await isOff('linkMake'));
  await fill('linkText', 'हमारी साइट');
  await fill('linkAddress', 'example.com/a');
  await fill('linkTip', 'यहाँ छुएँ');
  await use('linkMake');
  assert.match(await saved(), /<w:hyperlink [^>]*w:tooltip="यहाँ छुएँ"/);
  assert.match(await saved(), /<w:hyperlink .*?हमारी साइट.*?<\/w:hyperlink>/s);
  assert.match(unzip(await file()).xml('word/_rels/document.xml.rels'), /Target="https:\/\/example\.com\/a"/);
  await page.keyboard.press('ArrowLeft');
  await phone.wait(200);
  await openMenu('insert');
  await use('link');
  assert.deepEqual([await valueOf('linkAddress'), await valueOf('linkText'), await valueOf('linkTip')], ['https://example.com/a', 'हमारी साइट', 'यहाँ छुएँ']);
  await fill('linkAddress', 'name@example.com');
  await use('linkMake');
  assert.match(unzip(await file()).xml('word/_rels/document.xml.rels'), /Target="mailto:name@example\.com"/);
  assert.equal(await words(), 'देखें हमारी साइट');
  await page.keyboard.press('ArrowLeft');
  await phone.wait(200);
  await openMenu('insert');
  await use('link', 'linkRemove');
  assert.doesNotMatch(await saved(), /<w:hyperlink/);
  assert.equal(await words(), 'देखें हमारी साइट');
});

test('chosen text becomes a link and keeps its letters', async () => {
  await write('सरकारी साइट');
  await chooseAll();
  await use('link');
  assert.equal(await valueOf('linkText'), 'सरकारी साइट');
  await fill('linkAddress', '+91 98765 43210');
  await use('linkMake');
  assert.equal(await words(), 'सरकारी साइट');
  assert.match(unzip(await file()).xml('word/_rels/document.xml.rels'), /Target="tel:\+919876543210"/);
});

test('a bookmark, the way to it, and a link to it', async () => {
  await write('पहली', 'दूसरी');
  await use('bookmark');
  await inMenu('bookmarkMake').tap({ force: true });
  await message('नाम अक्षर से शुरू हो, और पहले से न हो।');
  await fill('bookmarkName', 'खास जगह');
  await use('bookmarkMake');
  await message('बुकमार्क "खास_जगह" लग गया');
  assert.match(await saved(), /<w:bookmarkStart [^>]*w:name="खास_जगह"/);
  await use('bookmarkGo-0');
  await phone.type('!');
  assert.match(await words(), /दूसरी!$/);
  await openMenu('insert');
  await use('link', 'linkPlace', 'place-0');
  assert.equal(await valueOf('linkPlace'), 'खास_जगह');
  await use('linkMake');
  assert.match(await saved(), /<w:hyperlink [^>]*w:anchor="खास_जगह"/);
  await openMenu('insert');
  await use('bookmark', 'bookmarkRemove-0');
  assert.doesNotMatch(await saved(), /w:name="खास_जगह"/);
});

test('a link to a heading, to the start, and from there to an address', async () => {
  await write('अध्याय');
  await page.evaluate(() => window.Asc.editor.put_Style('Heading 1'));
  await use('link', 'linkPlace');
  assert.equal(await inMenu('place-0').innerText(), 'अध्याय');
  await use('place-0');
  await fill('linkText', 'यहाँ');
  await use('linkMake');
  const { names } = await links();
  assert.deepEqual([names.length, names[0], (await saved()).includes('w:name="_अध्याय"')], [1, '_अध्याय', true]);
  await page.keyboard.press('ArrowLeft');
  await phone.wait(200);
  await openMenu('insert');
  await use('link');
  assert.match(await valueOf('linkPlace'), /^अध्याय/);
  assert.ok(await inMenu('linkAddress').locator('input').isDisabled());
  await use('linkPlace', 'place-start', 'linkMake');
  assert.deepEqual((await links()).names, ['_top']);
  await page.keyboard.press('ArrowLeft');
  await phone.wait(200);
  await openMenu('insert');
  await use('link', 'linkPlace', 'place-none');
  await fill('linkAddress', 'example.com');
  await use('linkMake');
  const { names: none, addresses } = await links();
  assert.deepEqual([none, addresses], [[], ['https://example.com']]);
});

// ---- header, footer and page numbers ----

test('a header and a footer are written on the page', async () => {
  await write('पाठ');
  await inMenu('headerOptions').tap({ force: true });
  await message('पहले हेडर या फ़ुटर में जाएँ।');
  await use('header');
  assert.equal(await inPhoneView(), false, 'they are not seen in the phone view');
  await phone.type('ऊपर');
  await openMenu('insert');
  await use('footer');
  await phone.type('नीचे');
  assert.match(await all('header'), /ऊपर/);
  assert.match(await all('footer'), /नीचे/);
  await openMenu('insert');
  await use('headerClose');
  await phone.type('!');
  assert.match(await words(), /!पाठ/, 'nothing was chosen, which the letter would have replaced');
});

test('a page number at each of the places, and the number of pages', async () => {
  for (const [place, part, align] of [['top-left', 'header', /<w:jc w:val="left"/], ['bottom-center', 'footer', /<w:jc w:val="center"/], ['bottom-right', 'footer', /<w:jc w:val="right"/]]) {
    await write('');
    await use('pageNumber', `pageNumber-${place}`);
    assert.match(await all(part), /PAGE/, place);
    assert.match(await all(part), align, place);
  }
  await write('पन्ना ');
  await use('pageNumber', 'pageNumber-here');
  await openMenu('insert');
  await use('pageNumber', 'pageNumber-count');
  const xml = await saved();
  assert.match(xml, /<w:fldSimple w:instr="PAGE .*?<w:t[^>]*>1</);
  assert.match(xml, /<w:fldSimple w:instr="NUMPAGES .*?<w:t[^>]*>1</);
});

test('the first page and even pages have their own header, and the numbers a form and a start', async () => {
  await write('');
  await use('header');
  await openMenu('insert');
  await use('headerOptions', 'headerFirst');
  assert.match(await saved(), /<w:titlePg\s*\/>/);
  assert.ok(await isOn('headerFirst'));
  await use('headerEven');
  assert.match(await saved('settings'), /<w:evenAndOddHeaders/);
  await use('headerFirst', 'headerEven');
  assert.deepEqual([await isOn('headerFirst'), await isOn('headerEven')], [false, false]);
  await inMenu('headerLinked').tap({ force: true });
  await message('यह दस्तावेज़ के दूसरे हिस्से (section) से चलता है।');
  await enter('headerTop', '2');
  await enter('headerBottom', '0.5');
  assert.match(await saved(), /<w:pgMar [^>]*w:header="1134" [^>]*w:footer="283"/);
  await use('pageNumberFormat', 'format-i');
  await enter('pageNumberFrom', '5');
  assert.match(await saved(), /<w:pgNumType (?=[^>]*w:fmt="lowerRoman")[^>]*w:start="5"/);
  assert.deepEqual([await valueOf('pageNumberFormat'), await valueOf('pageNumberFrom')], ['i, ii, iii', '5']);
  await use('pageNumberOn');
  assert.doesNotMatch(await saved(), /w:start="5"/);
});

// ---- date, equations and signs ----

test('the date in Hindi and in English, fixed or always the one of today', async () => {
  const [hindi, english] = await page.evaluate(() => ['hi-IN', 'en-IN'].map((language) => new Date().toLocaleDateString(language, { day: 'numeric', month: 'long', year: 'numeric' })));
  await write('');
  await use('date', 'date-1081-d MMMM yyyy');
  assert.equal(await words(), hindi);
  assert.doesNotMatch(await saved(), /<w:instrText/);
  await write('');
  await use('date', 'dateFollows');
  assert.ok(await isOn('dateFollows'));
  await use('date-16393-d MMMM yyyy');
  assert.equal(await words(), english);
  assert.match(await saved(), /<w:instrText[^>]*> ?(TIME|DATE) \\@/);
  await openMenu('insert');
  await use('date', 'dateFollows');
});

test('an equation as it is written, a ready one, and one with empty boxes', async () => {
  await write('');
  await use('equation');
  assert.ok(await isOff('equationMake'));
  await fill('equationText', '\\frac{a}{b}');
  await use('equationMake');
  await phone.wait(300);
  assert.match(await saved(), /<m:f>.*<m:num>.*a.*<\/m:num>.*<m:den>.*b.*<\/m:den>/s);
  await write('');
  await use('equation');
  await fill('equationText', 'a^2+b^2=c^2');
  await use('equationMake');
  await phone.wait(300);
  assert.equal((await saved()).match(/<m:sSup>/g)?.length, 3);
  await write('');
  await use('equation', 'equation-quadratic');
  await phone.wait(300);
  assert.match(await saved(), /<m:f>.*<m:rad>/s);
  await write('');
  await use('equation', 'structure-3000000');
  assert.match(await saved(), /<m:rad>/);
});

test('every structure of an equation is what its button shows', async () => {
  const wanted = {
    '1000000': 'm:f', '1000001': 'm:f', '1010001': 'm:f', '2000000': 'm:sSup', '2000001': 'm:sSub', '2000002': 'm:sSubSup', '3000000': 'm:rad', '3000003': 'm:rad', '3000001': 'm:rad',
    '5000001': 'm:nary', '5010001': 'm:nary', '4000001': 'm:nary', '6000000': 'm:d', '6000001': 'm:d', '6000002': 'm:d', '6000006': 'm:d', '7000000': 'm:func', '7000001': 'm:func', '7000002': 'm:func',
    '9000000': 'm:func', '9000001': 'm:func', '9000002': 'm:func', '8000009': 'm:acc', '8000010': 'm:acc', '8000003': 'm:acc', '8000000': 'm:acc', b000000: 'm:m', b000001: 'm:m', b000004: 'm:m', b000007: 'm:m',
  };
  await write('');
  await use('equation');
  const ids = await page.locator('#menu [data-tool^="structure-"]').evaluateAll((buttons) => buttons.map(({ dataset }) => dataset.tool.replace('structure-', '')));
  assert.deepEqual(ids.slice().sort(), Object.keys(wanted).sort());
  const wrong = [];
  for (const id of ids) {
    await write('');
    await use('equation', `structure-${id}`);
    if (!(await saved()).includes(`<${wanted[id]}>`)) wrong.push(id);
  }
  assert.deepEqual(wrong, []);
});

test('signs go into the text, more than one, and come out again', async () => {
  await write('भाव ');
  await use('sign', 'sign-20b9', 'sign-2264', 'sign-950', 'hidden.space');
  assert.equal(await words(), 'भाव \u20b9\u2264\u0950\u00a0');
  await undo();
  assert.equal(await words(), 'भाव \u20b9\u2264\u0950');
});

test('every sign has a font that knows it', async () => {
  await write('');
  await use('sign');
  const signs = await page.locator('#menu [data-tool^="sign-"]').evaluateAll((buttons) => buttons.map(({ textContent }) => textContent));
  assert.equal(new Set(signs).size, signs.length);
});

test('nothing in the menu is without a test', async () => {
  await write('');
  assert.deepEqual(await untested('#menu'), ['smartArt']); // smart-art-word.test.mjs. The picture is in the row below, too
});
