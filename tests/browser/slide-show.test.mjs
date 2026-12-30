// The menu "slide show" of a presentation, and the tools in the show itself. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, fill, fixture, inMenu, oneEditor, openFile, openMenu, page, phone, ready, tap, untested, use, valueOf } from '../support/app.mjs';
import { attribute, drawn, file, isOff, isOn, near, saved, slides, undo, write } from '../support/menu-slide.mjs';

oneEditor('slide');

/** Three slides with a title each, and the menu open. The last slide is the open one. */
async function deck(...titles) {
  await write(null, titles[0]);
  for (const title of titles.slice(1)) {
    await tap('addSlide');
    await phone.wait();
    await phone.type(title);
  }
  await openMenu('slideShow');
}
const three = () => deck('एक', 'दो', 'तीन');
const goTo = (place) => page.evaluate((place) => window.Asc.editor.goToPage(place), place);
/** Where the show is: the place of its slide, null when it is over, undefined when there is none. */
async function shown() {
  await phone.wait(400);
  if (!await page.locator('#show').count()) return undefined;
  return page.evaluate(() => window.Daftar.slideInShow(window.Asc.editor)?.place ?? null);
}
const next = () => phone.tap(200, 400);
const usedInShow = new Set();
/** Uses the tools of the show. */
async function inShow(...ids) {
  for (const id of ids) {
    if (!await page.locator('#showBar').isVisible()) await page.locator('#showMore').tap();
    await page.locator(`:is(#showBar, .sheet) [data-tool="${id}"]`).tap();
    usedInShow.add(id);
    await phone.wait(150);
  }
}
const showTool = (id) => page.locator(`#showBar [data-tool="${id}"]`);
/** All slides that come from now on, until the show is over. */
async function restOfShow() {
  const places = [];
  for (let place = await shown(); place !== null && places.length < 9; place = await shown()) {
    places.push(place);
    await next();
  }
  return places;
}
const settings = async () => (await saved('presProps')).match(/<p:showPr\b[^>]*\/>|<p:showPr.*?<\/p:showPr>/s)?.[0] ?? '';
/** The own shows of the file: [name, ...numbers of the slides] */
async function ownShows() {
  const xml = await saved('presentation'), places = [...xml.matchAll(/<p:sldId\s[^>]*r:id="([^"]*)"/g)].map(([, id]) => id);
  return [...xml.matchAll(/<p:custShow .*?<\/p:custShow>/gs)].map(([show]) => [attribute(show, 'p:custShow', 'name'), ...[...show.matchAll(/<p:sld r:id="([^"]*)"/g)].map(([, id]) => places.indexOf(id) + 1)]);
}

test('from the first slide or from the open one, without those that are hidden', async () => {
  await three();
  await goTo(1);
  await use('showHere');
  assert.equal(await shown(), 1);
  await back();
  await openMenu('slideShow');
  assert.equal(await isOn('hideInShow'), false);
  await use('hideInShow');
  assert.equal(await isOn('hideInShow'), true);
  await use('showFirst');
  assert.deepEqual(await restOfShow(), [0, 2]);
  await next();
  assert.equal(await shown(), undefined, 'one more tap ends it');
});

test('only some of the slides, by their numbers', async () => {
  await three();
  assert.equal(await valueOf('showScope'), 'सारी स्लाइडें');
  await use('showScope', 'showScope-range');
  assert.equal(await valueOf('showScope'), '1 से 3');
  await enter('showFrom', '2');
  assert.match(await settings(), /^<p:showPr>\s*<p:sldRg st="2" end="3"/);
  await use('showFirst');
  assert.deepEqual(await restOfShow(), [1, 2]);
  await back();
  await openMenu('slideShow');
  await enter('showTo', '1');
  assert.match(await settings(), /<p:sldRg st="1" end="1"/);
  await use('showScope', 'showScope-all');
  assert.match(await settings(), /<p:sldAll\s*\/>/);
  assert.equal(await inMenu('showFrom').count(), 0);
});

test('an own show has some slides in its own order, and one of them twice', async () => {
  await three();
  await use('ownShows', 'ownShowNew');
  assert.deepEqual(await ownShows(), [['अपना शो 1', 3]], 'it begins with the chosen slide');
  await fill('ownShowName', 'छोटा "शो" & बस');
  await use('ownShowAdd', 'addToShow-1', 'addToShow-3');
  await back();
  assert.deepEqual(await ownShows(), [['छोटा &quot;शो&quot; &amp; बस', 3, 1, 3]]);
  await use('inShow-2', 'inShowEarlier');
  assert.deepEqual((await ownShows())[0].slice(1), [1, 3, 3]);
  await use('inShowLater');
  assert.deepEqual((await ownShows())[0].slice(1), [3, 1, 3]);
  await use('ownShowPlay');
  assert.deepEqual(await restOfShow(), [2, 0, 2]);
  await inShow('showBack', 'showBack');
  assert.equal(await shown(), 0, 'back through the same order');
  await back();
  await openMenu('slideShow');
  await use('showScope', 'showScope-0');
  assert.match(await settings(), /^<p:showPr>\s*<p:custShow id="0"/);
  await use('showFirst');
  assert.equal(await shown(), 2);
  await back();
  await openMenu('slideShow');
  await use('ownShows', 'ownShow-0', 'inShow-1', 'inShowRemove');
  assert.deepEqual((await ownShows())[0].slice(1), [1, 3]);
  await undo();
  assert.deepEqual((await ownShows())[0].slice(1), [3, 1, 3]);
  await use('ownShowRemove');
  assert.deepEqual(await ownShows(), []);
});

test('an own show of a file is there, and stays right when slides go', async () => {
  await three();
  await use('ownShows', 'ownShowNew', 'ownShowAdd', 'addToShow-2');
  await openFile('slide', await phone.addFile('शो.pptx', await file()));
  await ready();
  await page.evaluate(() => window.Asc.editor.goToPage(0));
  await tap('deleteSlide');
  await openMenu('slideShow');
  await use('ownShows');
  assert.equal(await inMenu('ownShow-0').innerText().then((text) => text.includes('अपना शो 1')), true);
  await back();
  assert.deepEqual(await page.evaluate(() => window.Daftar.ownShows(window.Asc.editor).map(({ slides }) => slides)), [[1, 0]]);
});

test('by itself, again and again, without effects', async () => {
  await deck('एक', 'दो');
  await use('showKind', 'showKind-browse');
  assert.match(await settings(), /<p:browse/);
  await use('showRepeats');
  assert.equal(attribute(await settings(), 'p:showPr', 'loop'), '1');
  await use('showFirst');
  await next();
  assert.equal(await shown(), 1);
  await next();
  assert.equal(await shown(), 0, 'once more');
  await back();
  await openMenu('slideShow');
  await use('showEffects');
  assert.equal(attribute(await settings(), 'p:showPr', 'showAnimation'), '0');
  await use('showKind', 'showKind-kiosk');
  assert.match(await settings(), /<p:kiosk/);
  assert.equal(await isOff('showRepeats'), true);
  await use('showFirst');
  await next();
  assert.equal(await shown(), 0, 'no finger turns it');
  await inShow('showNext');
  assert.equal(await shown(), 1);
  await back();
});

test('a rehearsal takes the time, and then the slides go on by themselves', async () => {
  await deck('एक', 'दो');
  assert.equal(await isOff('showTimesRemove'), true);
  await use('showRehearse');
  assert.match(await page.locator('#showTimes').innerText(), /कुल 0:0\d/);
  await phone.wait(1200);
  await next();
  await phone.wait(1200);
  await inShow('showPause', 'showPause', 'showEnd');
  await button('समय रखें').tap();
  await phone.wait(200);
  const times = (await slides()).map(({ xml }) => Number(attribute(xml, 'p:transition', 'advTm')));
  assert.ok(times.every((ms) => ms >= 1000 && ms < 6000), String(times));
  await openMenu('slideShow');
  await use('showFirst');
  await phone.wait(times[0] + 300);
  assert.equal(await shown(), 1, 'it went on by itself');
  await back();
  await openMenu('slideShow');
  await use('showByTime');
  assert.equal(attribute(await settings(), 'p:showPr', 'useTimings'), '0');
  await use('showFirst');
  await phone.wait(times[0] + 300);
  assert.equal(await shown(), 0);
  await back();
  await openMenu('slideShow');
  await use('showTimesRemove');
  assert.deepEqual((await slides()).map(({ xml }) => /advTm=/.test(xml)), [false, false]);
});

test('a rehearsal whose times nobody wants changes nothing', async () => {
  await deck('एक');
  await use('showRehearse');
  await inShow('showEnd');
  await button('न रखें').tap();
  await phone.wait(200);
  assert.doesNotMatch(await saved(), /advTm=/);
});

test('pens draw on the slides, a rubber takes lines away, and the rest stays as shapes', async () => {
  await deck('एक', 'दो');
  const before = (await drawn()).length;
  await use('showFirst');
  await inShow('showPen');
  await phone.drag([[100, 380]], [[160, 400]], [[220, 380]], [[300, 400]]);
  assert.equal(await shown(), 0, 'a line is no swipe');
  await inShow('showColour-0070C0');
  await phone.drag([[100, 440]], [[200, 440]], [[300, 440]]);
  await inShow('showRubber');
  await phone.tap(200, 440);
  await inShow('showMarker');
  await phone.drag([[100, 460]], [[200, 460]], [[300, 460]]);
  await inShow('showNext');
  assert.equal(await showTool('showWipe').isVisible(), false, 'the other slide has no lines');
  await phone.drag([[100, 400]], [[200, 400]], [[300, 400]]);
  await inShow('showWipe', 'showMarker', 'showEnd');
  await button('स्लाइडों पर रखें').tap();
  await phone.wait(200);
  const lines = (await drawn()).slice(before);
  assert.deepEqual(lines.map(({ xml }) => [xml.match(/<a:ln\b[^>]*>.*?srgbClr val="(\w+)"/s)[1], attribute(xml, 'a:ln', 'w')]), [['FF0000', '43200'], ['FFFF00', '252000']]);
  assert.match(lines[1].xml, /<a:alpha val="50\d*"/);
  assert.match(lines[0].xml, /<a:custGeom>/);
  const width = await page.evaluate(() => window.Asc.editor.get_PresentationWidth()) / 36000, across = page.viewportSize().width; // in mm
  near(lines[0].width, 200 / across * width, 3);
  assert.equal((await drawn('slides/slide2')).length, before);
  await undo();
  assert.equal((await drawn()).length, before, 'one step');
});

test('the light only points, and lines can be thrown away', async () => {
  await deck('एक');
  const before = (await drawn()).length;
  await use('showFirst');
  await inShow('showLaser');
  await phone.drag([[100, 400]], [[200, 400]], [[300, 400]]);
  assert.equal(await showTool('showWipe').isVisible(), false);
  await inShow('showPen');
  await phone.drag([[100, 400]], [[200, 400]], [[300, 400]]);
  await inShow('showEnd');
  await button('न रखें').tap();
  assert.equal((await drawn()).length, before);
});

test('right after a quick swipe the next tap counts', async () => {
  await three();
  await use('showFirst');
  assert.equal(await shown(), 0);
  await phone.drag([[300, 400]], [[200, 400]], [[100, 400]]);
  await phone.wait(300);
  await page.locator('#showMore').tap();
  await phone.wait(100);
  assert.equal(await page.locator('#showBar').isVisible(), true);
  assert.equal(await shown(), 1);
  assert.equal(await back(), true);
});

test('to a slide out of the list, and a screen that shows nothing', async () => {
  await three();
  await use('showFirst');
  await inShow('showList');
  await page.waitForFunction(() => [...document.querySelectorAll('.sheet img')].length === 3 && [...document.querySelectorAll('.sheet img')].every((image) => image.src.startsWith('data:image/png')));
  await inShow('shown-3');
  assert.equal(await shown(), 2);
  for (const id of ['showBlack', 'showWhite']) {
    await inShow(id);
    assert.equal(await page.locator('#showBlank').evaluate((blank) => getComputedStyle(blank).backgroundColor), id === 'showBlack' ? 'rgb(0, 0, 0)' : 'rgb(255, 255, 255)');
    await page.locator('#showBlank').tap({ position: { x: 100, y: 500 } });
    assert.equal(await page.locator('#showBlank').isVisible(), false);
  }
  assert.equal(await shown(), 2, 'the touch only brought the slide back');
});

test('notes with the next slide, and the time', async () => {
  await openFile('slide', await phone.addFile('बात.pptx', fixture('talk.pptx')));
  await ready();
  await openMenu('slideShow');
  const notes = await page.evaluate(() => window.Daftar.notes(window.Asc.editor)), words = () => page.locator('#showWords').evaluate((element) => element.textContent);
  assert.ok(notes[0]);
  await use('showFirst');
  await inShow('showNotes');
  assert.equal(await words(), notes[0]);
  assert.match(await page.locator('#showNotes figcaption').innerText(), /^अगली: 2/);
  assert.ok((await page.locator('#show').boundingBox()).height < page.viewportSize().height * 0.6);
  await inShow('showNext');
  assert.equal(await words(), notes[1] || 'इस स्लाइड पर कोई नोट नहीं है।');
  await inShow('showClock');
  assert.match(await page.locator('#showTimes').innerText(), /कुल \d+:\d\d, यह स्लाइड 0:\d\d/);
  await phone.wait(1200);
  await inShow('showRestart');
  assert.match(await page.locator('#showTimes').innerText(), /कुल 0:00/);
  await inShow('showNotes');
  assert.equal((await page.locator('#show').boundingBox()).height, page.viewportSize().height);
});

test('links lead to an own show and back, to the slide before, and to the end', async () => {
  await three();
  await use('ownShows', 'ownShowNew');
  await back();
  await back();
  await use('showFirst');
  const follow = (link) => page.evaluate((link) => window.Asc.editor.sync_HyperlinkClickCallback(link), link);
  assert.equal(await shown(), 0);
  await follow('ppaction://customshow?id=0&return=true');
  assert.equal(await shown(), 2);
  await next();
  assert.equal(await shown(), 0, 'and back again');
  await follow('ppaction://hlinkshowjump?jump=lastslideviewed');
  assert.equal(await shown(), 2);
  await follow('ppaction://hlinkshowjump?jump=endshow');
  assert.equal(await shown(), undefined);
});

test('nothing in the menu or the show is without a test', async () => {
  await three();
  assert.deepEqual(await untested('#menu'), []);
  await use('showFirst');
  await inShow('showPen', 'showClock');
  const all = await page.locator('#showBar [data-tool]').evaluateAll((tools) => tools.map(({ dataset }) => dataset.tool.replace(/-.*/, '')));
  assert.deepEqual(all.filter((id) => ![...usedInShow].some((used) => used.replace(/-.*/, '') === id)), []);
});
