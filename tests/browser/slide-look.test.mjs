// The menu "design" of a presentation. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, caret, choosePhoto, enter, fixture, inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { attribute, drawingsOn, emptySlide, file, isOff, isOn, number, pick, saved, undo, write as writeIn } from '../support/menu-slide.mjs';
import { slideText, unzip } from '../support/office.mjs';
import { replaceEntries } from '../../web/js/converter/zip.js';

oneEditor('slide');

const CM = 360000;
const near = (a, b) => Math.abs(a - b) <= Math.max(0.05, Math.abs(b) * 0.005);
const write = (title) => writeIn('design', title);
/** Two slides: one with a title, and an empty one that is open. */
async function two() {
  await emptySlide();
  await openMenu('design');
}
/** The part of the file that another one points to. */
function next({ xml }, part, kind) {
  const at = part.replace(/[^/]*$/, '_rels/$&.rels'), [link] = [...xml(at).matchAll(/<Relationship\s[^>]*>/g)].map(([tag]) => tag).filter((tag) => new RegExp(`Type="[^"]*/${kind}"`).test(tag));
  return new URL(link.match(/Target="([^"]*)"/)[1], `file:///${part}`).pathname.slice(1);
}
/** The slides with the parts that they get their look from: {xml, layout, master, theme}. */
function looksOf(bytes) {
  const its = unzip(bytes);
  return its.names.filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name)).sort().map((slide) => {
    const layout = next(its, slide, 'slideLayout'), master = next(its, layout, 'slideMaster'), theme = next(its, master, 'theme');
    return { xml: its.xml(slide), layout: its.xml(layout), master: its.xml(master), theme: its.xml(theme) };
  });
}
const looks = async () => looksOf(await file());
const nameOf = (theme) => theme.match(/<a:theme\s[^>]*name="([^"]*)"/)[1];
const fontsIn = (theme) => ['major', 'minor'].map((kind) => { const xml = theme.match(new RegExp(`<a:${kind}Font>.*?</a:${kind}Font>`, 's'))[0]; return [attribute(xml, 'a:latin', 'typeface'), attribute(xml, 'a:cs', 'typeface')]; });
const accent = (theme) => theme.match(/<a:accent1>.*?val="(\w+)"/s)[1].toUpperCase();
const shows = (id, value) => inMenu(id).locator('.value', { hasText: value }).waitFor();
const themeShows = (name) => page.waitForFunction((name) => window.Daftar.designName(window.Asc.editor) === name, name);

// ---- the theme ----

test('each theme of the app has its picture, and a slide gets its look in one step', async () => {
  await write('शीर्षक');
  assert.equal(await valueOf('design'), 'नई प्रेज़ेंटेशन वाली');
  await use('design');
  const pictures = [];
  for (const picture of await page.locator('#menu [data-tool^="design-"] img').all()) { // each is brought only when it can be seen
    await picture.scrollIntoViewIfNeeded();
    pictures.push(await picture.evaluate(async (image) => { while (!image.naturalWidth) await new Promise((next) => { setTimeout(next, 50); }); return image.naturalWidth / image.naturalHeight; }));
  }
  assert.equal(pictures.length, 12);
  assert.ok(pictures.every((shape) => near(shape, 16 / 9)), pictures.join());
  assert.equal(await isOn('design-usual'), true);
  await use('design-leaf');
  await themeShows('Green leaf');
  await back();
  assert.equal(await valueOf('design'), 'हरी पत्ती');
  const [{ xml, layout, theme }] = await looks();
  assert.deepEqual(slideText(await file())[0].filter(Boolean), ['शीर्षक']);
  assert.match(layout, /type="title"/);
  assert.equal(nameOf(theme), 'Green leaf');
  assert.deepEqual(fontsIn(theme).map(([, hindi]) => hindi), ['Mangal', 'Mangal'], 'Hindi has its font, also when it is saved');
  assert.match(xml, /type="ctrTitle"/);
  await undo();
  assert.equal(await valueOf('design'), 'नई प्रेज़ेंटेशन वाली');
  assert.equal(nameOf((await looks())[0].theme), 'Daftar');
});

test('the pictures of a theme are in the file', async () => {
  await write('शीर्षक');
  await use('design', 'design-safari');
  await themeShows('Safari');
  const { names, bytes } = unzip(await file());
  const sizes = names.filter((name) => /^ppt\/media\/.*\.jpe?g$/.test(name)).map((name) => bytes(name).length).sort((a, b) => a - b);
  assert.ok(sizes.length >= 2 && sizes.every((size) => size > 50000), sizes.join());
});

test('every theme of the app can be put on, one after the other', async () => {
  await write('शीर्षक');
  await use('design');
  for (const [id, name] of Object.entries({ blank: 'Blank', basic: 'Basic', classic: 'Classic', official: 'Official', lines: 'Lines', office: 'Office', dotted: 'Dotted', corner: 'Corner', turtle: 'Turtle', usual: 'Daftar' })) {
    await use(`design-${id}`);
    await themeShows(name);
    assert.equal(await isOn(`design-${id}`), true);
  }
});

test('only the chosen slides get another theme', async () => {
  await two();
  await use('design', 'designForChosen', 'design-lines');
  await themeShows('Lines');
  assert.deepEqual((await looks()).map(({ theme }) => nameOf(theme)), ['Daftar', 'Lines']);
  await use('designForChosen', 'design-corner');
  await themeShows('Corner');
  assert.deepEqual((await looks()).map(({ theme }) => nameOf(theme)), ['Corner', 'Corner']);
});

/** Chooses another presentation, whose theme has this name, for the button. */
async function give(name, bytes = fixture('sample.pptx')) {
  const theme = 'ppt/theme/theme1.xml', old = unzip(bytes).xml(theme);
  const own = old.replace(/(<a:theme\s[^>]*name=")[^"]*/, `$1${name}`).replace(/<a:accent1>.*?<\/a:accent1>/s, '<a:accent1><a:srgbClr val="AB12CD"/></a:accent1>')
    .replace(/(<a:majorFont>\s*<a:latin typeface=")[^"]*/, '$1Cambria').replace(/(<a:majorFont>.*?<a:cs typeface=")[^"]*/s, '$1Aparajita');
  const chooser = page.waitForEvent('filechooser');
  await use('designOther');
  await (await chooser).setFiles({ name: 'दूसरी.pptx', mimeType: 'application/octet-stream', buffer: Buffer.from(replaceEntries(bytes, { [theme]: new TextEncoder().encode(own) })) });
}

test('the theme of another presentation, with its font for Hindi', async () => {
  await write('शीर्षक');
  await use('design');
  await give('मेरे स्कूल की');
  await themeShows('मेरे स्कूल की');
  const [{ theme }, ...more] = await looks();
  assert.equal(more.length, 0, 'its slides stay where they are');
  assert.deepEqual(slideText(await file())[0].filter(Boolean), ['शीर्षक']);
  assert.deepEqual([nameOf(theme), accent(theme), fontsIn(theme)[0]], ['मेरे स्कूल की', 'AB12CD', ['Cambria', 'Aparajita']]);
  await openMenu('design');
  assert.equal(await valueOf('design'), 'मेरे स्कूल की');
});

test('a file that is no presentation changes nothing, and the app says why', async () => {
  await write('शीर्षक');
  await use('design');
  const chooser = page.waitForEvent('filechooser');
  await use('designOther');
  await (await chooser).setFiles({ name: 'टूटी.pptx', mimeType: 'application/octet-stream', buffer: Buffer.from('यह फ़ाइल नहीं है') });
  const question = page.locator('dialog.question');
  await question.waitFor();
  assert.match(await question.textContent(), /टूटी\.pptx/);
  await question.getByRole('button').last().tap();
  assert.equal(await page.evaluate(() => window.Daftar.designName(window.Asc.editor)), 'Daftar');
});

test('other colours and other fonts for the theme of all slides, each in one step', async () => {
  await two();
  assert.equal(await valueOf('themeColours'), 'Office 2013–2022');
  await pick('themeColours', 'scheme-7');
  await shows('themeColours', 'हरा');
  await pick('themeFonts', 'fonts-8');
  await shows('themeFonts', 'Courier New');
  const all = await looks();
  assert.deepEqual(all.map(({ theme }) => accent(theme)), ['549E39', '549E39']);
  assert.deepEqual(fontsIn(all[1].theme), [['Courier New', 'Mangal'], ['Courier New', 'Mangal']]);
  await undo();
  assert.equal(await valueOf('themeFonts'), 'Calibri');
  await undo();
  assert.equal(await valueOf('themeColours'), 'Office 2013–2022');
});

test('fonts of one\'s own', async () => {
  await write('शीर्षक');
  await use('themeFontsOwn', 'themeFont-heading', 'themeFont-heading-Cambria');
  await shows('themeFont-heading', 'Cambria');
  assert.deepEqual(fontsIn((await looks())[0].theme), [['Cambria', 'Mangal'], ['Calibri', 'Mangal']]);
});

// ---- the size of the slides ----

const size = async () => { const xml = await saved('presentation'); return [number(xml, 'p:sldSz', 'cx'), number(xml, 'p:sldSz', 'cy'), attribute(xml, 'p:sldSz', 'type')]; };
/** An empty slide with a picture in the middle of it, twice as wide as it is high. */
async function withPicture() {
  await emptySlide();
  await openMenu('insert');
  await choosePhoto(() => use('picture'), 400, 200);
  await openMenu('design');
}
const drawing = async () => drawingsOn(await saved('slides/slide2'))[0];

test('the known sizes, and a picture on the slide keeps its shape and stays in the middle', async () => {
  await withPicture();
  const before = await drawing();
  assert.equal(await valueOf('slideSize'), 'चौड़ी (16:9)');
  await pick('slideSize', 'slideSize-old');
  assert.equal(await valueOf('slideSize'), 'पुरानी स्क्रीन (4:3)');
  assert.deepEqual(await size(), [9144000, 6858000, 'screen4x3']);
  let after = await drawing();
  assert.ok(near(after.width / before.width, 0.75) && near(after.height / before.height, 0.75), 'so much smaller that all has room');
  assert.ok(near(after.x + after.width / 2, 254 / 2) && near(after.y + after.height / 2, 190.5 / 2), JSON.stringify({ ...after, xml: '' }));
  await undo();
  assert.deepEqual((await size()).slice(0, 2), [12192000, 6858000]);
  after = await drawing();
  assert.ok(['x', 'y', 'width', 'height'].every((key) => near(after[key], before[key])), 'and back');
});

test('when nothing is to get smaller, a picture stays as large as it is', async () => {
  await withPicture();
  const before = await drawing();
  assert.equal(await isOn('slideSizeWhole'), true);
  await use('slideSizeWhole');
  await pick('slideSize', 'slideSize-old');
  const after = await drawing();
  assert.ok(near(after.width, before.width) && near(after.height, before.height) && near(after.x + after.width / 2, 254 / 2));
  await use('slideSizeWhole');
  assert.equal(await isOn('slideSizeWhole'), true);
});

test('upright, and back', async () => {
  await write('शीर्षक');
  assert.equal(await isOn('sideways'), true);
  await use('upright');
  assert.deepEqual((await size()).slice(0, 2), [6858000, 12192000]);
  assert.equal(await valueOf('slideSize'), 'चौड़ी (16:9)', 'it is the same one, upright');
  await pick('slideSize', 'slideSize-a4');
  assert.deepEqual(await size(), [6858000, 9906000, 'A4']);
  await use('sideways');
  assert.deepEqual(await size(), [9906000, 6858000, 'A4']);
});

test('a size of one\'s own', async () => {
  await write('शीर्षक');
  await use('slideSizeOwn');
  await enter('pageWidth', '20');
  await enter('pageHeight', '12.5');
  assert.deepEqual((await size()).slice(0, 2), [20 * CM, 12.5 * CM]);
  await back();
  assert.equal(await valueOf('slideSize'), 'अपना');
});

test('letters and tables get smaller with the slide, and get their old size back', async () => {
  await emptySlide();
  await openMenu('insert');
  await use('tableNew', 'tableMake');
  await phone.wait(300);
  const cell = await caret();
  await phone.tap(cell.x + 4, cell.y + cell.height / 2);
  await phone.type('खाना');
  await openMenu('design');
  const look = async () => {
    const its = unzip(await file()), xml = its.xml('ppt/slides/slide2.xml'), master = its.xml('ppt/slideMasters/slideMaster1.xml');
    return { widths: [...xml.matchAll(/<a:gridCol w="(\d+)"/g)].map(([, width]) => Number(width)), letters: Number(xml.match(/<a:rPr[^>]*\ssz="(\d+)"/)?.[1] ?? 1800), title: Number(master.match(/<p:titleStyle>.*?\ssz="(\d+)"/s)[1]) };
  };
  const before = await look();
  await pick('slideSize', 'slideSize-screen');
  const after = await look();
  assert.ok(after.widths.length === before.widths.length && after.widths.every((width, i) => near(width / before.widths[i], 0.75)), JSON.stringify([before, after]));
  assert.deepEqual([after.letters, after.title], [before.letters * 0.75, before.title * 0.75]);
  await undo();
  assert.deepEqual(await look(), before);
});

// ---- what is behind them ----

const behind = async (slide = 2) => (await saved(`slides/slide${slide}`)).match(/<p:bg>.*?<\/p:bg>/s)?.[0] ?? '';

test('a colour, two colours, a pattern or a picture is behind the slide', async () => {
  await two();
  assert.equal(await behind(), '');
  await use('slideFill');
  await pick('fillKind', 'fill-colour');
  await use('fillColour-FF0000');
  assert.match(await behind(), /<a:solidFill>.*val="ff0000"/is);
  assert.equal(await behind(1), '', 'the other slide keeps its own');
  await pick('fillKind', 'fill-gradient');
  await use('fillFirst-FF0000', 'fillLast-FFFF00', 'fillWay-45');
  assert.equal(number(await behind(), 'a:lin', 'ang'), 45 * 60000);
  await pick('fillKind', 'fill-pattern');
  await page.locator('#menu [data-tool^="fillPattern-"]').nth(5).tap();
  assert.match(await behind(), /<a:pattFill prst=/);
  await choosePhoto(() => pick('fillKind', 'fill-picture'), 160, 90);
  assert.match(await behind(), /<a:blipFill/);
  await undo();
  assert.match(await behind(), /<a:pattFill prst=/);
});

test('the same for all slides, and that of the theme again', async () => {
  await two();
  assert.equal(await isOff('backgroundReset'), true);
  await inMenu('backgroundReset').tap({ force: true });
  await message('इस स्लाइड पर थीम वाला ही रंग है');
  await use('slideFill');
  await pick('fillKind', 'fill-colour');
  await use('fillColour-FF0000');
  await back();
  assert.equal(await valueOf('slideFill'), '#FF0000');
  await use('backgroundReset');
  assert.equal(await behind(), '');
  await undo();
  await use('backgroundForAll'); // the theme has it then, also for slides that come later
  assert.match((await saved('slideMasters/slideMaster1')).match(/<p:bg>.*?<\/p:bg>/s)[0], /val="ff0000"/i);
  assert.deepEqual([await behind(1), await behind(2)], ['', '']);
  assert.equal(await valueOf('slideFill'), '#FF0000');
});

test('the shapes of the layout are hidden, and there again', async () => {
  await two();
  assert.equal(await isOn('layoutShapes'), true);
  await use('layoutShapes');
  assert.match(await saved('slides/slide2'), /<p:sld\s[^>]*showMasterSp="0"/);
  await use('layoutShapes');
  assert.equal(await isOn('layoutShapes'), true);
  assert.doesNotMatch(await saved('slides/slide2'), /showMasterSp="0"/);
});

test('nothing in the menu is without a test', async () => {
  await write();
  assert.deepEqual(await untested('#menu'), []);
});
