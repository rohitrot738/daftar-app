// The menu "home" of a presentation. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, choose, choosePhoto, clipboard, enter, inMenu, less, message, more, offers, oneEditor, openMenu, page, phone, putOnClipboard, tap, untested, use, valueOf } from '../support/app.mjs';
import { attribute, file, inBody, isOff, isOn, near, number, pick, saved, slides, undo, write, writeBody } from '../support/menu-slide.mjs';
import { slideText } from '../support/office.mjs';

oneEditor('slide');

const closeMenu = () => button('मेनू बंद करें').tap();
const inPage = (act, arg) => page.evaluate(act, arg);
const titles = async () => slideText(await file()).map(([title]) => title);
const names = async () => (await slides()).map(({ layout }) => layout);
const openNow = () => inPage(() => window.Asc.editor.getCurrentPage() + 1);
/** So many slides, with the titles "1", "2" …, the first one open, and the menu. */
async function several(count) {
  await write(null, '1');
  for (let i = 2; i <= count; i++) {
    await tap('addSlide');
    await phone.wait(100);
    await phone.type(String(i));
  }
  await inPage(() => window.Asc.editor.goToPage(0));
  await openMenu('home');
}
/** Chooses these slides in the list of the menu, and no others. */
async function chooseSlides(...numbers) {
  await use('slidesList');
  for (const i of numbers) if (!await isOn(`slide-${i}`)) await use(`slide-${i}`);
  const chosen = await page.locator('#menu [data-tool^="slide-"][aria-pressed=true]').evaluateAll((lines) => lines.map(({ dataset }) => dataset.tool));
  for (const id of chosen) if (!numbers.includes(Number(id.slice(6)))) await use(id);
  await back();
}
/** A slide with these lines in its text, all of them chosen, or the last one, or the whole box, or nothing, and the menu "home". It is the second one. */
async function body(lines, chosen = 'text') {
  await writeBody(...lines);
  if (chosen === 'line') await page.keyboard.press('Shift+Home');
  else if (chosen !== 'caret') await inPage(() => window.Asc.editor.asc_EditSelectAll());
  if (chosen === 'box') await page.keyboard.press('Escape');
  await phone.wait(200);
  await openMenu('home');
}
const xml = () => saved('slides/slide2');
/** The paragraphs of the text on the second slide: {xml, text}. */
const paragraphs = async () => [...(await xml()).match(/<p:sp>(?:(?!<\/p:sp>).)*idx="1".*?<\/p:sp>/s)[0].matchAll(/<a:p>.*?<\/a:p>/gs)].map(([one]) => ({ xml: one, text: [...one.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(([, text]) => text).join('') }));

// ---- slides ----

test('what comes after a new slide in the menu is for that slide', async () => {
  await several(1);
  await use('newSlide', 'layout-4', 'hideSlides');
  assert.deepEqual((await slides()).map(({ xml }) => /<p:sld [^>]*show="(0|false)"/.test(xml)), [false, true]);
  await use('layout', 'layout-7');
  assert.deepEqual(await names(), ['Title Slide', 'Blank']);
  await use('copySlides', 'deleteSlides', 'deleteSlides');
  assert.deepEqual(await titles(), ['1']);
});

test('a new slide gets the layout whose picture is tapped', async () => {
  await several(2);
  await use('newSlide');
  const pictures = page.locator('#menu [data-tool^="layout-"]');
  assert.deepEqual((await pictures.allInnerTexts()).slice(0, 4), ['शीर्षक वाली स्लाइड', 'शीर्षक और टेक्स्ट', 'नए हिस्से का शीर्षक', 'दो खाने']);
  assert.equal(await pictures.count(), 11);
  await page.waitForFunction(() => [...document.querySelectorAll('#menu [data-tool^="layout-"] img')].slice(0, 6).every((image) => image.naturalWidth > 100));
  assert.deepEqual(await phone.tooTight(), []);
  await use('layout-4');
  assert.deepEqual(await names(), ['Title Slide', 'Two Content', 'Title and Content']);
  assert.equal(await openNow(), 2);
  await undo();
  assert.deepEqual(await names(), ['Title Slide', 'Title and Content']);
});

test('several slides are chosen, and all of them get another layout in one step', async () => {
  await several(4);
  assert.equal(await valueOf('slidesList'), '1');
  await use('slidesList');
  assert.deepEqual(await page.locator('#menu [data-tool^="slide-"]').allInnerTexts(), ['1. 1', '2. 2', '3. 3', '4. 4']);
  assert.deepEqual([await isOn('slide-1'), await isOn('slide-2')], [true, false]);
  await use('slide-2', 'slide-4', 'slide-1');
  assert.deepEqual([await isOn('slide-1'), await isOn('slide-2'), await isOn('slide-3'), await isOn('slide-4')], [false, true, false, true]);
  await use('slide-2', 'slide-4');
  assert.equal(await isOn('slide-4'), true, 'one stays chosen');
  await use('slide-2');
  await back();
  assert.equal(await valueOf('slidesList'), '2');
  assert.equal(await valueOf('layout'), 'शीर्षक और टेक्स्ट');
  await use('layout');
  assert.equal(await isOn('layout-2'), true);
  await use('layout-7');
  assert.deepEqual(await names(), ['Title Slide', 'Blank', 'Title and Content', 'Blank']);
  assert.equal(await valueOf('layout'), 'खाली');
  assert.equal(await valueOf('slidesList'), '2');
  await undo();
  assert.deepEqual(await names(), ['Title Slide', 'Title and Content', 'Title and Content', 'Title and Content']);
  await use('slidesList', 'slidesAll');
  assert.equal(await page.locator('#menu [data-tool^="slide-"][aria-pressed=true]').count(), 4);
  await back();
  assert.equal(await valueOf('slidesList'), '4');
  assert.equal(await valueOf('layout'), 'अलग-अलग');
});

test('a slide goes back to the places of its layout', async () => {
  await write('home', 'यहाँ');
  await inPage(() => {
    const api = window.Asc.editor, look = new window.Asc.asc_CShapeProperty(), place = new window.Asc.CPosition();
    place.put_X(5);
    place.put_Y(5);
    look.put_Position(place);
    api.ShapeApply(look);
  });
  assert.match(await saved(), /<a:off x="180000"/);
  await use('resetSlide');
  assert.doesNotMatch(await saved(), /<a:off x="180000"/);
  assert.match(await saved(), /यहाँ/);
});

test('chosen slides are copied, hidden, shown and deleted', async () => {
  await several(3);
  await chooseSlides(1, 3);
  await use('copySlides');
  assert.deepEqual(await titles(), ['1', '2', '3', '1', '3']);
  await undo();
  await chooseSlides(2, 3);
  assert.equal(await isOn('hideSlides'), false);
  await use('hideSlides');
  assert.equal(await isOn('hideSlides'), true);
  assert.deepEqual((await slides()).map(({ xml }) => / show="(0|false)"/.test(xml.slice(0, 1500))), [false, true, true]);
  await use('slidesList');
  assert.match(await inMenu('slide-2').innerText(), /छिपी/);
  await back();
  await use('hideSlides');
  assert.deepEqual((await slides()).map(({ xml }) => / show="(0|false)"/.test(xml.slice(0, 1500))), [false, false, false]);
  await use('deleteSlides');
  assert.deepEqual(await titles(), ['1']);
  await undo();
  assert.deepEqual(await titles(), ['1', '2', '3']);
});

test('chosen slides go to the front, to the end, and one further', async () => {
  await several(4);
  assert.deepEqual([await isOff('slidesFirst'), await isOff('slidesEarlier'), await isOff('slidesLater'), await isOff('slidesLast')], [true, true, false, false]);
  await use('slidesLast');
  assert.deepEqual(await titles(), ['2', '3', '4', '1']);
  assert.deepEqual([await isOff('slidesFirst'), await isOff('slidesLast')], [false, true]);
  await use('slidesEarlier');
  assert.deepEqual(await titles(), ['2', '3', '1', '4']);
  await use('slidesLater');
  assert.deepEqual(await titles(), ['2', '3', '4', '1']);
  await chooseSlides(2, 3);
  await use('slidesFirst');
  assert.deepEqual(await titles(), ['3', '4', '2', '1']);
  assert.equal(await valueOf('slidesList'), '2');
  await undo();
  assert.deepEqual(await titles(), ['2', '3', '4', '1']);
});

test('without a slide there is only a new one', async () => {
  await write('home');
  await use('deleteSlides');
  for (const id of ['slidesList', 'layout', 'resetSlide', 'copySlides', 'deleteSlides', 'hideSlides', 'slidesFirst', 'bold', 'bullets', 'boxTop']) assert.equal(await isOff(id), true, id);
  await inMenu('deleteSlides').tap({ force: true });
  await message('पहले स्लाइड जोड़ें।');
  await use('newSlide', 'layout-1');
  assert.deepEqual(await names(), ['Title Slide']);
  assert.equal(await isOff('layout'), false);
});

// ---- letters ----

for (const chosen of ['text', 'box']) {
  test(`the letters of ${chosen === 'box' ? 'a chosen box' : 'chosen text'} change`, async () => {
    await body(['राम Ram'], chosen);
    await use('font', 'font-Times New Roman');
    assert.match(await xml(), /<a:latin typeface="Times New Roman"/);
    await enter('size', '30');
    assert.equal(number(await xml(), 'a:rPr', 'sz'), 3000);
    await use('bold', 'italic', 'underline', 'strike', 'high');
    let text = (await paragraphs())[0].xml;
    assert.deepEqual(['b', 'i', 'u', 'strike'].map((name) => attribute(text, 'a:rPr', name)), ['1', '1', 'sng', 'sngStrike']);
    assert.ok(number(text, 'a:rPr', 'baseline') > 0);
    assert.deepEqual([await isOn('strike'), await isOn('high'), await isOn('low')], [true, true, false]);
    await use('low');
    assert.ok(number((await paragraphs())[0].xml, 'a:rPr', 'baseline') < 0);
    await use('colour-FF0000', 'marker-FFFF00');
    text = (await paragraphs())[0].xml;
    assert.match(text, /<a:solidFill><a:srgbClr val="FF0000"/i);
    assert.match(text, /<a:highlight><a:srgbClr val="FFFF00"/i);
    assert.equal(await isOn('marker-FFFF00'), true);
    await use('clear');
    text = (await paragraphs())[0].xml;
    assert.doesNotMatch(text, / b="1"| i="1"|sngStrike|FF0000/);
    assert.equal(await isOn('strike'), false);
  });
}

test('letters grow and shrink by one step, each from its own size', async () => {
  await body(['बड़ा', 'छोटा'], 'line');
  await enter('size', '20');
  await inPage(() => window.Asc.editor.asc_EditSelectAll());
  await phone.wait(200);
  assert.equal(await valueOf('size'), '');
  const sizes = async () => (await paragraphs()).map(({ xml }) => number(xml, 'a:rPr', 'sz') / 100);
  await use('larger');
  assert.deepEqual(await sizes(), [36, 22]);
  await use('smaller', 'smaller');
  assert.deepEqual(await sizes(), [26, 18]);
});

test('capitals, room between letters, and any colour for the marker', async () => {
  await body(['Hello big WORLD']);
  await use('caps');
  assert.equal(attribute(await xml(), 'a:rPr', 'cap'), 'all');
  assert.equal(await isOn('caps'), true);
  await use('smallCaps');
  assert.equal(attribute(await xml(), 'a:rPr', 'cap'), 'small');
  assert.deepEqual([await isOn('caps'), await isOn('smallCaps')], [false, true]);
  await use('smallCaps');
  assert.notEqual(attribute(await xml(), 'a:rPr', 'cap'), 'small');
  await enter('spacing', '3');
  assert.equal(attribute(await xml(), 'a:rPr', 'spc'), '300');
  assert.equal(await valueOf('spacing'), '3');
  await use('markerMore');
  await enter('markerCode', '#12AB34');
  await back();
  assert.match(await xml(), /<a:highlight><a:srgbClr val="12AB34"/i);
  await use('marker-none');
  assert.doesNotMatch(await xml(), /<a:highlight>/);
  assert.equal(await isOn('marker-none'), true);
  for (const [id, changed] of [['upper', 'HELLO BIG WORLD'], ['words', 'Hello Big World'], ['swap', 'hELLO bIG wORLD'], ['lower', 'hello big world'], ['sentence', 'Hello big world']]) {
    await use(id);
    assert.equal((await paragraphs())[0].text, changed, id);
  }
  await use('colourMore');
  const shade = await page.locator('#menu [data-tool^="colourMore-"]').nth(4).getAttribute('data-tool');
  await use(shade);
  assert.match(await xml(), new RegExp(`<a:srgbClr val="${shade.slice(-6)}"`, 'i'));
});

test('the look of one box is put on another', async () => {
  await body(['सजा'], 'box');
  await use('bold', 'colour-FF0000', 'copyLook');
  await message('रूप');
  assert.equal(await page.locator('#menu').isVisible(), false);
  const [x, y] = await inBody(), inTitle = [x, y - 42];
  for (let i = 0; i < 2; i++) { // the second time the caret goes in
    await phone.tap(...inTitle);
    await phone.wait(700);
  }
  await phone.type('सादा');
  await phone.wait(700);
  await phone.doubleTap(55, inTitle[1]); // on the word
  assert.equal((await offers())[0], 'रूप लगाएँ');
  await choose('look');
  const [title] = (await xml()).match(/<p:sp>.*?<\/p:sp>/s);
  assert.match(title, /सादा/);
  assert.match(title, / b="1"/);
  assert.match(title, /FF0000/i);
});

test('the look of one box, with its colour and its text, is put on another box', async () => {
  await body(['नीचे'], 'box');
  await inPage(() => {
    const look = new window.Asc.asc_CShapeProperty(), fill = new window.Asc.asc_CShapeFill(), solid = new window.Asc.asc_CFillSolid();
    solid.put_color(new window.Asc.asc_CColor(255, 255, 0));
    fill.put_type(window.Asc.c_oAscFill.FILL_TYPE_SOLID);
    fill.put_fill(solid);
    look.put_fill(fill);
    window.Asc.editor.ShapeApply(look);
  });
  await use('bold', 'colour-FF0000', 'copyLook');
  await message('रूप');
  const [x, y] = await inBody(), inTitle = [x, y - 42];
  for (let i = 0; i < 2; i++) {
    await phone.tap(...inTitle);
    await phone.wait(700);
  }
  await phone.type('ऊपर');
  await page.keyboard.press('Escape');
  await phone.hold(...inTitle);
  assert.ok((await offers()).includes('रूप लगाएँ'), String(await offers()));
  await choose('look');
  const [title] = (await xml()).match(/<p:sp>.*?<\/p:sp>/s);
  assert.match(title, /ऊपर/);
  assert.match(title, / b="1"/);
  assert.match(title, /<a:srgbClr val="FFFF00"/i);
  assert.match(title, /<a:srgbClr val="FF0000"/i);
  await undo();
  assert.doesNotMatch((await xml()).match(/<p:sp>.*?<\/p:sp>/s)[0], /FF0000|FFFF00| b="1"/i);
});

// ---- paragraphs ----

test('lists with signs and numbers of many kinds', async () => {
  await body(['एक', 'दो']);
  assert.equal(await isOn('bullets'), true);
  await use('bulletKind');
  await use('bulletKind-tick');
  let [first, second] = await paragraphs();
  for (const { xml } of [first, second]) {
    assert.equal(attribute(xml, 'a:buFont', 'typeface'), 'Wingdings');
    assert.equal(attribute(xml, 'a:buChar', 'char'), 'ü');
  }
  await use('bulletKind');
  assert.equal(await isOn('bulletKind-tick'), true);
  await back();
  for (const [id, format] of [['1. 2. 3.', 'arabicPeriod'], ['(1) (2) (3)', 'arabicParenBoth'], ['\u0967. \u0968. \u0969.', 'hindiNumPeriod'], ['\u0905. \u0906. \u0907.', 'hindiAlphaPeriod'], ['a) b) c)', 'alphaLcParenR'], ['I. II. III.', 'romanUcPeriod']]) {
    await pick('numberKind', `numberKind-${id}`);
    assert.equal(attribute((await paragraphs())[1].xml, 'a:buAutoNum', 'type'), format, id);
  }
  assert.deepEqual([await isOn('bullets'), await isOn('numbers')], [false, true]);
  await enter('numberFrom', '5');
  assert.equal(attribute((await paragraphs())[0].xml, 'a:buAutoNum', 'startAt'), '5');
  assert.equal(await valueOf('numberFrom'), '5');
  await use('numbers');
  assert.match((await paragraphs())[0].xml, /<a:buNone ?\/>/);
  assert.equal(await isOff('numberFrom'), true);
  await use('numbers');
  assert.equal(attribute((await paragraphs())[0].xml, 'a:buAutoNum', 'type'), 'arabicPeriod');
  await use('bullets');
  assert.equal(await isOn('bullets'), true);
});

test('the signs of a list have a colour and a size, an own sign or a picture', async () => {
  await body(['एक', 'दो']);
  await use('bulletColour-FF0000');
  assert.match((await paragraphs())[1].xml, /<a:buClr><a:srgbClr val="FF0000"/i);
  await enter('bulletSize', '150');
  assert.match((await paragraphs())[0].xml, /<a:buClr>.*<a:buSzPct val="150(000|%)"/s);
  assert.equal(await valueOf('bulletSize'), '150');
  await use('bulletColourMore');
  const shade = await page.locator('#menu [data-tool^="bulletColourMore-"]').nth(4).getAttribute('data-tool'), hex = shade.slice(-6);
  await use(shade);
  await back();
  assert.match((await paragraphs())[0].xml, new RegExp(`<a:buClr><a:srgbClr val="${hex}"`, 'i'));
  await use('bulletColour-auto');
  const plain = (await paragraphs())[0].xml;
  assert.doesNotMatch(plain, new RegExp(hex, 'i'));
  assert.match(plain, /<a:buSzPct/);
  assert.equal(await isOn('bulletColour-auto'), true);
  await enter('bulletOwn', '★ और');
  assert.equal(attribute((await paragraphs())[0].xml, 'a:buChar', 'char'), '★');
  assert.equal(await valueOf('bulletOwn'), '★');
  await choosePhoto(() => use('bulletPicture'), 20, 20);
  assert.match((await paragraphs())[0].xml, /<a:buBlip>/);
  assert.equal(await isOn('bullets'), true);
});

test('a line goes further in, down to the fifth level, and out again', async () => {
  await body(['ऊपर', 'अंदर'], 'caret');
  assert.equal(await isOff('outdent'), true);
  await use('indent', 'indent', 'indent', 'indent');
  assert.deepEqual((await paragraphs()).map(({ xml }) => attribute(xml, 'a:pPr', 'lvl') ?? '0'), ['0', '4']);
  await use('outdent');
  assert.equal(attribute((await paragraphs())[1].xml, 'a:pPr', 'lvl'), '3');
});

test('where the lines stand, and the room between them', async () => {
  await body(['एक', 'दो']);
  const first = async () => (await paragraphs())[0].xml;
  for (const [id, algn] of [['center', 'ctr'], ['right', 'r'], ['justify', 'just'], ['left', 'l']]) {
    await use(id);
    assert.equal(attribute(await first(), 'a:pPr', 'algn'), algn);
    assert.equal(await isOn(id), true);
  }
  for (const times of [1, 1.15, 2, 2.5, 3]) {
    await use(`lines-${times}`);
    assert.match(await first(), new RegExp(`<a:lnSpc>\\s*<a:spcPct val="${Math.round(times * 100000)}"`));
  }
  await use('lines-1.5');
  assert.match(await first(), /<a:lnSpc>\s*<a:spcPct val="150(000|%)"/);
  assert.equal(await isOn('lines-1.5'), true);
  await enter('lineExact', '40');
  assert.match(await first(), /<a:lnSpc>\s*<a:spcPts val="4000"/);
  assert.equal(await valueOf('lineExact'), '40');
  await enter('spaceBefore', '12');
  await enter('spaceAfter', '6');
  assert.match(await first(), /<a:spcBef>\s*<a:spcPts val="1200"/);
  assert.match(await first(), /<a:spcAft>\s*<a:spcPts val="600"/);
  await enter('indentLeft', '2');
  near(number(await first(), 'a:pPr', 'marL'), 720000, 400);
  await enter('indentRight', '1');
  near(number(await first(), 'a:pPr', 'marR'), 360000, 400);
  await enter('indentFirst', '-1');
  near(number(await first(), 'a:pPr', 'indent'), -360000, 400);
  await use('tabs');
  await enter('tabAt', '4');
  await use('tabCenter', 'tabAdd');
  assert.match(await first(), /<a:tab pos="14400\d\d" algn="ctr"|<a:tab algn="ctr" pos="14400\d\d"/);
  await use('tabRemove-0');
  assert.doesNotMatch(await first(), /<a:tab /);
  await back();
  await use('fromRight');
  assert.match(await first(), /<a:pPr[^>]* rtl="1"/);
  assert.equal(await isOn('fromRight'), true);
  await use('fromRight');
  assert.equal(await isOn('fromRight'), false);
});

test('the text in its box: up or down, turned, in columns, and what gives way', async () => {
  await body(['एक', 'दो'], 'box');
  const look = async () => (await xml()).match(/<p:sp>(?:(?!<\/p:sp>).)*idx="1".*?<\/p:sp>/s)[0].match(/<a:bodyPr.*?(\/>|<\/a:bodyPr>)/s)[0];
  for (const [id, anchor] of [['boxBottom', 'b'], ['boxMiddle', 'ctr'], ['boxTop', 't']]) {
    await use(id);
    assert.equal(attribute(await look(), 'a:bodyPr', 'anchor'), anchor);
    assert.equal(await isOn(id), true);
  }
  for (const [id, vert] of [['boxDown', 'vert'], ['boxUp', 'vert270'], ['boxAcross', 'horz']]) {
    await use(id);
    assert.equal(attribute(await look(), 'a:bodyPr', 'vert'), vert);
    assert.equal(await isOn(id), true);
  }
  await enter('boxColumns', '2');
  await enter('boxGap', '1');
  assert.equal(attribute(await look(), 'a:bodyPr', 'numCol'), '2');
  near(number(await look(), 'a:bodyPr', 'spcCol'), 360000, 400);
  assert.deepEqual([await valueOf('boxColumns'), await valueOf('boxGap')], ['2', '1']);
  for (const [id, tag] of [['none', 'noAutofit'], ['grows', 'spAutoFit'], ['shrinks', 'normAutofit']]) {
    await pick('boxFit', `boxFit-${id}`);
    assert.match(await look(), new RegExp(`<a:${tag}`));
  }
  assert.equal(await valueOf('boxFit'), 'अक्षर छोटे हों');
});

test('in a table the text goes up or down in its cells, and what is for boxes is off', async () => {
  await write();
  await inPage(() => window.Asc.editor.AddSlide(7)); // without any box
  await inPage(() => window.Asc.editor.put_Table(2, 2));
  await phone.wait(300);
  await openMenu('home');
  await use('selectAll');
  await use('boxBottom');
  assert.match(await xml(), /<a:tcPr[^>]* anchor="b"/);
  assert.equal(await isOn('boxBottom'), true);
  for (const id of ['boxDown', 'boxColumns', 'boxGap', 'boxFit']) assert.equal(await isOff(id), true, id);
  await inMenu('boxDown').tap({ force: true });
  await message('पहले टेक्स्ट वाला डिब्बा या आकृति चुनें।');
});

// ---- clipboard, finding ----

test('text and whole slides are cut, copied and pasted', async () => {
  await body(['राम']);
  await use('copy');
  await phone.wait(300);
  assert.equal((await clipboard()).trim(), 'राम');
  await use('cut');
  await phone.wait(300);
  assert.equal((await paragraphs())[0].text, '');
  await use('paste');
  await phone.wait(500);
  assert.equal((await paragraphs())[0].text, 'राम');
  await putOnClipboard({ 'text/html': '<b>मोटा</b>', 'text/plain': 'मोटा' });
  await inPage(() => window.Asc.editor.asc_EditSelectAll());
  await phone.wait(200);
  await use('pasteText');
  await phone.wait(500);
  assert.equal((await paragraphs())[0].text, 'मोटा');
  assert.doesNotMatch((await paragraphs())[0].xml, / b="1"/);
});

test('everything on the slide is chosen, and the search opens', async () => {
  await body(['राम'], 'caret');
  await use('selectAll');
  await use('bold');
  assert.match((await paragraphs())[0].xml, / b="1"/);
  await inMenu('search').tap();
  await phone.wait(300);
  assert.equal(await page.locator('#menu').isVisible(), false);
  assert.equal(await page.locator('#search').isVisible(), true);
  await page.locator('#search').getByRole('button').first().tap();
  assert.equal(await page.locator('#search').isVisible(), false);
});

test('every part is large enough for a finger, has a name, and was used here', async () => {
  await body(['राम']);
  assert.deepEqual(await phone.tooTight(), []);
  assert.deepEqual((await untested('#menu')).filter((id) => !['search', 'drawingsList', 'sections'].includes(id)), []); // they have tests of their own
});
