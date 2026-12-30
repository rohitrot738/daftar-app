// The menu "insert" of a presentation. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, caret, choose, choosePhoto, choosePhotos, enter, fixture, inMenu, message, newestFile, offers, oneEditor, openFile, openMenu, page, phone, ready, saveFile, untested, use, valueOf } from '../support/app.mjs';
import { attribute, drawingsOn, drawn, emptySlide, file, isOff, isOn, saved, slides, undo, write as writeIn } from '../support/menu-slide.mjs';
import { slideText, unzip } from '../support/office.mjs';
import { replaceEntries } from '../../web/js/converter/zip.js';

oneEditor('slide');

const WIDTH = 338.67, HEIGHT = 190.5; // of a slide, in mm
const SECOND = 'slides/slide2';
const write = (title) => writeIn('insert', title);
const names = async () => (await slides()).map(({ layout }) => layout);
/** An empty slide, and the menu. */
async function empty() {
  await emptySlide();
  await openMenu('insert');
}
const isAbout = (a, b, by) => Math.abs(a - b) <= by;
const isInMiddle = ({ x, y, width, height }) => isAbout(x + width / 2, WIDTH / 2, 0.5) && isAbout(y + height / 2, HEIGHT / 2, 0.5);
const inPage = (act, arg) => page.evaluate(act, arg);

test('a new slide with the layout that is wanted', async () => {
  await write('पहली');
  await use('newSlide', 'layout-4');
  assert.deepEqual(await names(), ['Title Slide', 'Two Content']);
});

test('several pictures become slides of their own, as large as they can be', async () => {
  await write('पहली');
  await inPage(() => { window.Asc.editor.AddSlide(5); window.Asc.editor.goToPage(0); });
  await openMenu('insert');
  await choosePhotos(() => use('pictureSlides'), [600, 100], [100, 300], [60, 60]);
  assert.deepEqual(await names(), ['Title Slide', 'Blank', 'Blank', 'Blank', 'Title Only']);
  const all = (await slides()).slice(1, 4).map(({ xml }) => drawingsOn(xml));
  for (const [i, [width, height]] of [[WIDTH, WIDTH / 6], [HEIGHT / 3, HEIGHT], [HEIGHT, HEIGHT]].entries()) {
    const [picture, ...more] = all[i];
    assert.ok(picture.kind === 'pic' && !more.length && isInMiddle(picture) && isAbout(picture.width, width, 0.5) && isAbout(picture.height, height, 0.5), JSON.stringify({ ...picture, xml: '' }));
  }
  assert.equal(new Set(all.map(([{ xml }]) => attribute(xml, 'a:blip', 'r:embed') + xml)).size, 3);
  await undo();
  assert.deepEqual(await names(), ['Title Slide', 'Title Only']);
});

test('what is no picture is left out of them, and the app says so', async () => {
  await write('पहली');
  await choosePhotos(() => use('pictureSlides'), [60, 60], null);
  await message('कुछ तस्वीरें नहीं खुलीं');
  assert.deepEqual(await names(), ['Title Slide', 'Blank']);
});

test('a table with as many columns and rows as wanted', async () => {
  await empty();
  await use('tableNew');
  await enter('tableColumns', '4');
  await enter('tableRows', '2');
  await use('tableMake');
  await phone.wait(300);
  const xml = await saved(SECOND);
  assert.deepEqual([xml.match(/<a:gridCol /g).length, xml.match(/<a:tr /g).length], [4, 2]);
});

test('a picture and a shape stand in the middle, and the menu of each comes', async () => {
  await empty();
  await choosePhoto(() => use('picture'), 300, 200);
  await openMenu('insert');
  await use('shape', 'shape-ellipse');
  await phone.wait(300);
  assert.equal(await inPage(() => window.Daftar.drawings(window.Asc.editor).find(({ isChosen }) => isChosen).kind), 'shape');
  const [picture, shape] = await drawn(SECOND);
  assert.deepEqual([picture.kind, shape.preset], ['pic', 'ellipse']);
  assert.ok(isInMiddle(picture) && isInMiddle(shape), JSON.stringify([picture, shape].map(({ xml, ...place }) => place)));
  assert.ok(isAbout(shape.width, HEIGHT / 3, 0.5) && isAbout(shape.height, HEIGHT / 3, 0.5), `${shape.width} x ${shape.height}`);
  await undo();
  assert.equal((await drawn(SECOND)).length, 1); // one step
});

test('a line, and a shape that is wider than high', async () => {
  await empty();
  await use('shape', 'shape-lineWithArrow');
  await phone.wait(200);
  await openMenu('insert');
  await use('shape', 'shape-rightArrow');
  await phone.wait(200);
  const [line, arrow] = await drawn(SECOND);
  assert.match(line.xml, /<a:tailEnd type="(arrow|triangle)"/);
  assert.ok(isInMiddle(line) && line.width > 40, JSON.stringify({ ...line, xml: '' }));
  assert.ok(isInMiddle(arrow) && arrow.width > arrow.height, JSON.stringify({ ...arrow, xml: '' }));
});

test('a chart with its numbers', async () => {
  await empty();
  await use('chart', 'chart-14');
  await phone.wait(500);
  const { names: parts, xml } = unzip(await file());
  assert.match(xml(parts.find((name) => /charts\/chart\d+\.xml$/.test(name))), /<c:pieChart>/);
  assert.ok(parts.some((name) => /embeddings\/.+\.xlsx$/.test(name)));
});

test('text in a box, and letters with a look', async () => {
  await empty();
  await use('textBox');
  await phone.type('बाज़ार में आज सब्ज़ी के भाव बहुत बढ़ गए हैं');
  const [box] = await drawn(SECOND);
  assert.match(box.xml, /भाव/);
  assert.ok(isInMiddle({ ...box, y: 0, height: HEIGHT }) && isAbout(box.width, WIDTH / 2, 1) && box.y > HEIGHT / 3 && box.y + box.height < HEIGHT, JSON.stringify({ ...box, xml: '' }));
  await empty();
  await use('wordArt', 'wordArt-3');
  await phone.wait(300);
  assert.equal(await inPage(() => window.Asc.editor.asc_GetSelectedText()?.length > 3), true); // the next words take its place
  await inPage(() => window.Daftar.showKeyboard());
  await phone.type('सेल');
  const [art] = await drawn(SECOND);
  assert.match(art.xml, /सेल/);
  assert.ok(isAbout(art.x + art.width / 2, WIDTH / 2, 3), JSON.stringify({ ...art, xml: '' }));
});

// ---- links ----

const LINK = /<a:hlinkClick\s([^>]*)>/g;
/** The links on the second slide: {action, to, tip}. to: an address or the part of a slide */
async function links(part = SECOND, bytes) {
  const { xml } = unzip(bytes ?? await file());
  return [...xml(`ppt/${part}.xml`).matchAll(LINK)].map(([, tag]) => {
    const read = (name) => tag.match(new RegExp(`${name}="([^"]*)"`))?.[1] ?? '', id = read('r:id');
    const relation = id && xml(`ppt/${part.replace('/', '/_rels/')}.xml.rels`).match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`))[0];
    return { action: read('action'), to: relation ? relation.match(/Target="([^"]*)"/)[1] : '', tip: read('tooltip') };
  });
}
/** Three slides, and a box with a caret on the second one, which is the open one. */
async function withBox(words = '') {
  await write('पहली');
  await inPage(() => { const { editor: api } = window.Asc; api.AddSlide(6); api.AddSlide(5); api.goToPage(1); });
  await openMenu('insert');
  await use('textBox');
  if (words) await phone.type(words);
  await openMenu('insert');
}

/** The caret stands behind a new link, so that one can go on writing. This puts it into the link, and opens the page for it. */
async function intoLink() {
  const { x, y, height } = await caret();
  await phone.tap(x - 4, y + height / 2); // the letters are small there
  await phone.wait(300);
  await openMenu('insert');
  await use('link');
}

test('a link to a page: made, changed and removed', async () => {
  await withBox();
  await use('link');
  assert.ok(await isOff('linkMake'));
  await enter('linkAddress', 'example.com/a');
  await enter('linkText', 'हमारी दुकान');
  await enter('linkTip', 'पूरा पता');
  await use('linkMake');
  assert.deepEqual(await links(), [{ action: '', to: 'https://example.com/a', tip: 'पूरा पता' }]);
  assert.deepEqual((slideText(await file()))[1], ['हमारी दुकान']);
  await intoLink();
  assert.deepEqual([await valueOf('linkAddress'), await valueOf('linkText'), await valueOf('linkTip')], ['https://example.com/a', 'हमारी दुकान', 'पूरा पता']);
  await enter('linkAddress', 'ram@example.com');
  await enter('linkTip', '');
  await use('linkMake');
  assert.deepEqual(await links(), [{ action: '', to: 'mailto:ram@example.com', tip: '' }]);
  await intoLink();
  assert.equal(await valueOf('linkTip'), ''); // and not the words of the engine
  await use('linkRemove');
  assert.deepEqual(await links(), []);
  assert.deepEqual((slideText(await file()))[1], ['हमारी दुकान']);
});

test('a link to a slide, and to the next, the one before, the first and the last', async () => {
  await withBox('आगे');
  await inPage(() => window.Asc.editor.asc_EditSelectAll());
  await use('link', 'linkPlace');
  assert.deepEqual(await inMenu('place-slide-1').innerText(), '1. पहली');
  await use('place-slide-1');
  assert.ok(await inMenu('linkAddress').locator('input').isDisabled());
  await use('linkMake');
  assert.deepEqual(await links(), [{ action: 'ppaction://hlinksldjump', to: 'slide1.xml', tip: '' }]);
  for (const [id, jump] of [['next', 'nextslide'], ['previous', 'previousslide'], ['first', 'firstslide'], ['last', 'lastslide'], ['seen', 'lastslideviewed'], ['end', 'endshow']]) {
    await intoLink();
    await use('linkPlace', `place-${id}`, 'linkMake');
    assert.deepEqual(await links(), [{ action: `ppaction://hlinkshowjump?jump=${jump}`, to: '', tip: '' }], id);
  }
  await intoLink();
  assert.equal(await valueOf('linkPlace'), 'शो बंद करना');
  await use('linkPlace', 'place-none');
  assert.ok(await isOff('linkMake'));
});

test('a shape becomes a link, and a tap on "open" follows it', async () => {
  await empty();
  await use('shape', 'shape-rect');
  await phone.wait(300);
  await openMenu('insert');
  await use('link');
  assert.equal(await inMenu('linkText').count(), 0);
  await use('linkPlace', 'place-slide-1', 'linkMake');
  await phone.wait(300);
  assert.deepEqual(await links(), [{ action: 'ppaction://hlinksldjump', to: 'slide1.xml', tip: '' }]);
  await openMenu('insert');
  await use('link');
  assert.equal(await valueOf('linkPlace'), '1. बिना शीर्षक');
  await button('मेनू बंद करें').tap();
  await phone.wait(400);
  const { x, y, width, height } = await page.locator('#id_main_view').boundingBox();
  await phone.tap(x + 20, y + 20);
  await phone.wait(500);
  await phone.tap(x + width / 2, y + height / 2);
  await offers('खोलें');
  await choose('open');
  await phone.wait(200);
  assert.equal(await inPage(() => window.Asc.editor.getCurrentPage()), 0);
  await inPage(() => window.Asc.editor.goToPage(1));
  await undo();
  assert.deepEqual(await links(), []);
});

test('two things at once cannot have a link, and the menu says why', async () => {
  await empty();
  await use('shape', 'shape-rect');
  await openMenu('insert');
  await use('shape', 'shape-ellipse');
  await phone.wait(200);
  await inPage(() => window.Asc.editor.asc_EditSelectAll());
  await openMenu('insert');
  assert.ok(await isOff('link'));
  await inMenu('link').tap({ force: true });
  await message('पहले टेक्स्ट में कर्सर रखें या कोई एक चीज़ चुनें');
});

// ---- number, date and footer ----

const fields = (xml) => [...xml.matchAll(/<p:ph type="(sldNum|dt|ftr)"/g)].map(([, type]) => type).sort();
const boxWith = (xml, type) => xml.match(new RegExp(`<p:sp>(?:(?!</p:sp>).)*<p:ph type="${type}".*?</p:sp>`, 's'))?.[0] ?? '';
const words = (xml) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(([, text]) => text).join('');
/** A title slide, one with a title and one with text, the second one open, and the page of the menu. */
async function threeSlides() {
  await write('पहली');
  await inPage(() => { const { editor: api } = window.Asc; api.AddSlide(5); api.AddSlide(1); api.goToPage(1); });
  await phone.wait(100);
  await openMenu('insert');
  await use('slideWords');
}

test('number, date and footer on the chosen slide only', async () => {
  await threeSlides();
  await use('numberShown', 'footerShown');
  await enter('footerWords', 'राम स्टोर, पटना');
  await use('dateShown', 'dateKind', 'date-1081-datetime3', 'slideWordsHere');
  await phone.wait(300);
  const all = (await slides()).map(({ xml }) => xml);
  assert.deepEqual(all.map(fields), [[], ['dt', 'ftr', 'sldNum'], []]);
  assert.match(boxWith(all[1], 'sldNum'), /<a:fld id="\{[^}]*\}" type="slidenum">/);
  assert.equal(words(boxWith(all[1], 'sldNum')), '2');
  assert.equal(words(boxWith(all[1], 'ftr')), 'राम स्टोर, पटना');
  const today = await inPage(() => new Intl.DateTimeFormat('hi-IN', { day: 'numeric', month: 'long', year: 'numeric' }).format());
  assert.equal(words(boxWith(all[1], 'dt')), today);
  assert.match(boxWith(all[1], 'dt'), /type="datetime3"[^>]*>\s*<a:rPr[^>]* lang="hi-IN"/);
  await openMenu('insert');
  await use('slideWords');
  assert.deepEqual([await isOn('numberShown'), await isOn('footerShown'), await isOn('dateShown'), await valueOf('footerWords'), await valueOf('dateKind')], [true, true, true, 'राम स्टोर, पटना', today]);
  await use('numberShown', 'dateShown', 'slideWordsHere');
  await phone.wait(300);
  assert.deepEqual(fields(await saved(SECOND)), ['ftr']);
  await undo();
  assert.deepEqual(fields(await saved(SECOND)), ['dt', 'ftr', 'sldNum']);
});

test('on all slides but the one with the title, and on new ones, too', async () => {
  await threeSlides();
  await use('numberShown');
  await enter('footerWords', 'बिक्री'); // whoever writes one wants it
  assert.ok(await isOn('footerShown'));
  await use('notOnTitle', 'slideWordsAll');
  await phone.wait(300);
  assert.deepEqual((await slides()).map(({ xml }) => fields(xml)), [[], ['ftr', 'sldNum'], ['ftr', 'sldNum']]);
  assert.match(await saved('presentation'), /showSpecialPlsOnTitleSld="(0|false)"/);
  await inPage(() => window.Asc.editor.AddSlide(5));
  const [, , added] = await slides();
  assert.deepEqual(fields(added.xml), ['ftr', 'sldNum']);
  assert.equal(words(boxWith(added.xml, 'ftr')), 'बिक्री');
  await openMenu('insert');
  await use('slideWords');
  assert.ok(await isOn('notOnTitle'));
  await use('notOnTitle', 'slideWordsAll');
  await phone.wait(300);
  assert.deepEqual((await slides()).map(({ xml }) => fields(xml).length), [2, 2, 2, 2]);
});

test('a date that stays as it is written', async () => {
  await threeSlides();
  await use('dateShown', 'dateKind', 'date-fixed');
  await enter('dateWords', 'दिवाली 2026');
  await use('slideWordsHere');
  await phone.wait(300);
  const date = boxWith(await saved(SECOND), 'dt');
  assert.equal(words(date), 'दिवाली 2026');
  assert.doesNotMatch(date, /<a:fld/);
  await openMenu('insert');
  await use('slideWords');
  assert.deepEqual([await valueOf('dateWords'), await isOn('dateShown')], ['दिवाली 2026', true]);
});

test('the number of the slide and the date in the text, where the caret is', async () => {
  await withBox('पन्ना ');
  await use('numberHere');
  await phone.type(' / ');
  await openMenu('insert');
  await use('date', 'date-16393-datetime3');
  const today = await inPage(() => new Intl.DateTimeFormat('en-GB', { day: 'numeric', month: 'long', year: 'numeric' }).format());
  const [box] = await drawn(SECOND);
  assert.equal(words(box.xml), `पन्ना 2 / ${today}`);
  assert.doesNotMatch(box.xml, /type="datetime/); // it stays that of today
  assert.match(box.xml, /type="slidenum"/);
  await openMenu('insert');
  await use('date', 'dateFollows', 'date-16393-datetime1');
  const digits = await inPage(() => { const now = new Date(), two = (number) => String(number).padStart(2, '0'); return `${two(now.getDate())}-${two(now.getMonth() + 1)}-${now.getFullYear()}`; });
  const [after] = await drawn(SECOND);
  assert.match(after.xml, /type="datetime1"/);
  assert.equal(words(after.xml), `पन्ना 2 / ${today}${digits}`); // day, month, year, as in India
  await openMenu('insert');
  await use('date', 'dateFollows');
});

test('without a caret there is no place for a sign, a number or a date', async () => {
  await empty();
  await use('shape', 'shape-rect');
  await phone.wait(200);
  await openMenu('insert');
  for (const id of ['sign', 'numberHere', 'date']) assert.ok(await isOff(id), id);
  await inMenu('sign').tap({ force: true });
  await message('पहले टेक्स्ट में कर्सर रखें');
});

// ---- equations and signs ----

test('an equation as it is written, a ready one, and one with empty boxes', async () => {
  await empty();
  await use('equation');
  await enter('equationText', '\\frac{a}{b}');
  await use('equationMake');
  await phone.wait(400);
  let [box, ...more] = await drawn(SECOND);
  assert.match(box.xml, /<m:f>.*<m:num>.*a.*<\/m:num>.*<m:den>.*b.*<\/m:den>/s);
  assert.ok(!more.length && isInMiddle(box), JSON.stringify({ ...box, xml: '' }));
  await undo();
  assert.deepEqual(await drawn(SECOND), []); // one step
  await openMenu('insert');
  await use('equation', 'equation-pythagoras');
  await phone.wait(400);
  [box] = await drawn(SECOND);
  assert.equal(box.xml.match(/<m:sSup>/g)?.length, 3);
  assert.ok(isInMiddle(box) && box.width > 25, JSON.stringify({ ...box, xml: '' }));
  await empty();
  await use('equation', 'structure-3000000');
  await phone.wait(300);
  assert.match(await saved(SECOND), /<m:rad>/);
});

test('an equation in the middle of a text stays in its line', async () => {
  await withBox('क्षेत्रफल ');
  await use('equation', 'equation-circle');
  await phone.wait(400);
  await phone.type(' होता है');
  const [box, ...more] = await drawn(SECOND);
  assert.equal(more.length, 0);
  assert.equal(box.xml.match(/<a:p>/g).length, 1);
  assert.match(box.xml, /क्षेत्रफल.*<m:sSup>.*होता है/s);
});

test('signs go into the text, more than one, and come out again', async () => {
  await withBox('भाव ');
  await use('sign', 'sign-20b9', 'sign-2264', 'sign-950', 'hidden.space');
  assert.equal(words(await saved(SECOND)), 'भाव \u20b9\u2264\u0950\u00a0');
  await undo();
  assert.equal(words(await saved(SECOND)), 'भाव \u20b9\u2264\u0950');
});

test('without a slide there is only what makes one', async () => {
  await write();
  await inPage(() => window.Asc.editor.DeleteSlide());
  await phone.wait(200);
  await openMenu('insert');
  const off = [];
  for (const id of ['tableNew', 'picture', 'shape', 'chart', 'link', 'textBox', 'wordArt', 'slideWords', 'equation']) if (!await isOff(id)) off.push(id);
  assert.deepEqual(off, []);
  assert.deepEqual([await isOff('newSlide'), await isOff('pictureSlides')], [false, false]);
  await choosePhotos(() => use('pictureSlides'), [60, 60]);
  assert.deepEqual(await names(), ['Blank']);
});

test('nothing in the menu is without a test', async () => {
  await write();
  assert.deepEqual((await untested('#menu')).filter((id) => !['smartArt', 'addVideo', 'addSound'].includes(id)), []); // smart-art-slide.test.mjs and slide-media.test.mjs
});

// ---- other files ----

/** The presentation of the tests, with some of its parts changed. */
async function openTalk(change) {
  const talk = new Uint8Array(fixture('talk.pptx')), { names, xml } = unzip(talk), encoder = new TextEncoder();
  const changed = Object.fromEntries(names.filter((name) => /^ppt\/slide.*\.xml$/.test(name)).map((name) => [name, change(name, xml(name))]).filter(([name, text]) => text !== xml(name)).map(([name, text]) => [name, encoder.encode(text)]));
  await openFile('slide', await phone.addFile('talk.pptx', replaceEntries(talk, changed)));
  await ready();
}

test('the app says when the layout has no place for them', async () => {
  await openTalk((name, xml) => (name.includes('slideLayout') ? xml.replace(/<p:sp>(?:(?!<\/p:sp>).)*type="sldNum".*?<\/p:sp>/gs, '') : xml));
  await openMenu('insert');
  await use('slideWords', 'numberShown', 'slideWordsAll');
  await message('4 स्लाइडों के लेआउट में इसकी जगह नहीं है');
});

test('a link that only PowerPoint can follow stays until there is another one', async () => {
  const macro = 'ppaction://macro?name=Total';
  await openTalk((name, xml) => (name === 'ppt/slides/slide1.xml' ? xml.replace('<p:cNvPr id="3" name="Subtitle 2"/>', `<p:cNvPr id="3" name="Subtitle 2"><a:hlinkClick r:id="" action="${macro}"/></p:cNvPr>`) : xml));
  await inPage(() => { const { editor: api } = window.Asc; window.Daftar.chooseDrawings(api, [window.Daftar.drawings(api)[1].id]); });
  await phone.wait(300);
  await openMenu('insert');
  await use('link');
  assert.equal(await valueOf('linkPlace'), 'कुछ जो सिर्फ़ PowerPoint करता है');
  await enter('linkTip', 'जोड़');
  await use('linkMake');
  const saved = async () => { await saveFile(); return links('slides/slide1', await newestFile()); };
  assert.deepEqual(await saved(), [{ action: macro, to: '', tip: 'जोड़' }]);
  await openMenu('insert');
  await use('link', 'linkPlace', 'place-slide-4', 'linkMake');
  assert.deepEqual((await saved()).map(({ action, to }) => [action, to]), [['ppaction://hlinksldjump', 'slide4.xml']]);
});
