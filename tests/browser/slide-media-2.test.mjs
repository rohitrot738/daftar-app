// Sound and video on slides: into the file, in the show, and out of a file that says when they begin.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, choosePhoto, enter, fixture, message, newestFile, oneEditor, openFile, openMenu, page, phone, ready, saveFile, tap, untested, use, valueOf } from '../support/app.mjs';
import { attribute, drawingsOn, emptySlide, file, isOff, isOn, pick, saved, undo } from '../support/menu-slide.mjs';
import { unzip } from '../support/office.mjs';
import { replaceEntries } from '../../web/js/converter/zip.js';

oneEditor('slide');

const FILM = fixture('film.mp4'), SOUND = fixture('sound.mp3');
const PART = 'ppt/slides/slide2.xml'; // emptySlide() makes it behind the first one
const chosen = {};
async function put(part, name, buffer) {
  const chooser = page.waitForEvent('filechooser');
  await use(part);
  chosen.accepts = await (await chooser).element().getAttribute('accept');
  await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer });
}
/** An empty slide with a film or a sound in the middle, which is chosen. */
async function slideWith(part = 'addVideo', name = 'फ़िल्म.mp4', buffer = FILM) {
  await emptySlide();
  await openMenu('insert');
  await put(part, name, buffer);
  await page.waitForFunction(() => window.Daftar.chosenMedia(window.Asc.editor));
  await phone.wait(500);
}
/** All sound and video of a file. */
function mediaOf(bytes) {
  const all = unzip(bytes);
  return all.names.filter((name) => /^ppt\/media\/.*\.(mp4|mp3|m4a)$/.test(name)).map((name) => Buffer.from(all.bytes(name)));
}
const films = () => page.locator('#films video, #films audio');
const plays = () => films().evaluateAll((all) => all.map(({ tagName, paused, currentTime }) => ({ tagName, paused, hasMoved: currentTime > 0 })));
const middle = () => { const { width, height } = page.viewportSize(); return [width / 2, height / 2]; };
async function show() {
  await tap('show');
  await phone.wait(900);
}

test('a video from the phone is in the file, with its first picture and what PowerPoint needs to play it', async () => {
  await slideWith();
  assert.equal(chosen.accepts, 'video/*');
  const bytes = await file(), slide = unzip(bytes).xml(PART), [film, ...more] = mediaOf(bytes);
  assert.ok(film, `not in the file. The app has ${await page.evaluate(() => Object.keys(window.Daftar.getMedia()))}, the file has ${unzip(bytes).names.filter((name) => name.includes('/media/'))} and ${slide.match(/<p:pic>.*?<\/p:pic>/s)?.[0]}`);
  assert.ok(film.equals(FILM) && !more.length, 'the same film, once');
  assert.match(slide, /<a:videoFile\b/);
  assert.match(slide, /<p:video><p:cMediaNode vol="80000">.*<p:spTgt spid="\d+"\/>/s);
  assert.match(unzip(bytes).xml('[Content_Types].xml'), /Extension="mp4" ContentType="video\/mp4"/);
  const [{ width, height, kind }] = drawingsOn(slide);
  assert.ok(kind === 'pic' && Math.abs(width / height - 16 / 9) < 0.02, `${width} × ${height}`);
});

test('a sound gets a loudspeaker to tap on', async () => {
  await slideWith('addSound', 'गाना.mp3', SOUND);
  assert.equal(chosen.accepts, 'audio/*');
  const bytes = await file(), slide = unzip(bytes).xml(PART);
  assert.deepEqual(mediaOf(bytes).map((own) => own.equals(SOUND)), [true]);
  assert.match(slide, /<a:audioFile\b/);
  assert.match(slide, /<p:audio><p:cMediaNode/);
  assert.ok(Math.abs(drawingsOn(slide)[0].width - 20) < 0.5);
});

test('what the phone cannot play does not come into the file', async () => {
  await emptySlide();
  await openMenu('insert');
  await put('addVideo', 'फ़िल्म.mp4', Buffer.from('no film at all, whatever its name says'));
  await message('फ़ोन इस फ़ाइल को चला नहीं सकता।');
  await openMenu('insert');
  await put('addVideo', 'गाना.mp4', SOUND);
  await message('फ़ोन इस फ़ाइल को चला नहीं सकता।');
  assert.deepEqual(drawingsOn(await saved('slides/slide2')), []);
});

test('a video keeps its film with another picture, and as a copy', async () => {
  await slideWith();
  await openMenu('media');
  await choosePhoto(() => use('pictureOther'));
  let all = mediaOf(await file());
  assert.ok(all.length === 1 && all[0].equals(FILM), 'with another picture');
  await page.evaluate(() => window.Asc.editor.DublicateSlide());
  await phone.wait(500);
  const bytes = await file();
  all = mediaOf(bytes);
  assert.ok(all.length >= 1 && all.every((one) => one.equals(FILM)));
  for (const number of [2, 3]) assert.match(unzip(bytes).xml(`ppt/slides/slide${number}.xml`), /<a:videoFile\b/);
});

test('its menu plays it, and saves it as a file of its own', async () => {
  await slideWith();
  await openMenu('media');
  await use('mediaPlay');
  await page.waitForFunction(() => document.querySelector('#alone').currentTime > 0);
  await page.locator('#aloneClose').click();
  await phone.wait(300);
  assert.equal(await page.locator('#alone').count(), 0);
  await use('mediaSave');
  await message('फ़ाइल फ़ोन में सेव हो गई।');
  assert.ok(Buffer.from((await phone.files())['वीडियो.mp4']).equals(FILM));
});

test('how a video plays is said in the file as PowerPoint says it', async () => {
  await slideWith();
  await openMenu('media');
  assert.equal(await valueOf('mediaVolume'), '80');
  await enter('mediaVolume', '50');
  await use('media-isMute', 'media-repeats', 'media-rewinds', 'media-hides', 'media-fills');
  const slide = await saved('slides/slide2'), [film, ...more] = slide.match(/<p:video\b.*?<\/p:video>/gs);
  assert.equal(more.length, 0, 'it is said once');
  assert.deepEqual([['p:video', 'fullScrn'], ['p:cMediaNode', 'vol'], ['p:cMediaNode', 'mute'], ['p:cMediaNode', 'showWhenStopped'], ['p:cTn', 'repeatCount'], ['p:cTn', 'fill']].map(([tag, name]) => attribute(film, tag, name)), ['1', '50000', '1', '0', 'indefinite', 'remove']);
  assert.equal(await isOff('media-goesOn'), true);
  for (const part of ['media-isMute', 'media-repeats', 'media-rewinds', 'media-hides', 'media-fills']) assert.equal(await isOn(part), true, part);
  await undo();
  assert.equal(await isOn('media-fills'), false);
});

test('it begins by itself, in its turn, or with a tap on it', async () => {
  await slideWith();
  await openMenu('media');
  assert.equal(await valueOf('mediaStart'), 'उस पर छूने से');
  await pick('mediaStart', 'mediaStart-turn');
  assert.match(await saved('slides/slide2'), /<p:cTn [^>]*presetID="1" presetClass="mediacall"[^>]* nodeType="clickEffect"/);
  await pick('mediaStart', 'mediaStart-slide');
  const slide = await saved('slides/slide2');
  assert.match(slide, /<p:cTn [^>]*presetID="1" presetClass="mediacall"[^>]* nodeType="withEffect".*<p:cmd type="call" cmd="playFrom\(0\.0\)">/s);
  assert.equal(slide.match(/presetClass="mediacall"/g).length, 1);
  await button('मेनू बंद करें').tap();
  await show();
  await page.waitForFunction(() => document.querySelector('#films video')?.currentTime > 0);
  assert.equal(await back(), true);
  await openMenu('media');
  await pick('mediaStart', 'mediaStart-tap');
  assert.match(await saved('slides/slide2'), /nodeType="interactiveSeq".*cmd="togglePause"/s);
  assert.equal(await valueOf('mediaStart'), 'उस पर छूने से');
});

test('a sound goes on over the next slides when it shall, and else ends with its own', async () => {
  await slideWith('addSound', 'गाना.mp3', SOUND);
  await openMenu('media');
  await use('media-goesOn');
  assert.equal(attribute(await saved('slides/slide2'), 'p:cMediaNode', 'numSld'), '999');
  assert.equal(await isOff('media-fills'), true);
  await pick('mediaStart', 'mediaStart-slide');
  await button('मेनू बंद करें').tap();
  await page.evaluate(() => { window.Asc.editor.AddSlide(6); window.Asc.editor.goToPage(1); }); // one behind it
  await phone.wait(200);
  await show();
  await page.waitForFunction(() => document.querySelector('#films audio')?.currentTime > 0);
  await page.evaluate(() => window.Asc.editor.DemonstrationNextSlide());
  await phone.wait(900);
  assert.deepEqual((await plays()).map(({ tagName, paused }) => [tagName, paused]), [['AUDIO', false]]);
  assert.equal(await back(), true);
  await films().waitFor({ state: 'detached' });
});

test('nothing in the menu about it is without a test', async () => {
  await slideWith();
  await openMenu('media');
  assert.deepEqual((await untested('#menu')).filter((id) => /^media|^add(Video|Sound)$/.test(id)), []);
});

test('in the show a tap plays a video and stops it, and a swipe over it turns the slide', async () => {
  await slideWith();
  await page.evaluate(() => { window.Asc.editor.DublicateSlide(); window.Asc.editor.goToPage(1); });
  await show();
  assert.deepEqual(await plays(), []);
  await phone.tap(...middle());
  await page.waitForFunction(() => document.querySelector('#films video')?.currentTime > 0);
  const [x, y] = middle(), box = await films().boundingBox();
  assert.ok(box.x <= x && box.x + box.width >= x && Math.abs(box.y + box.height / 2 - y) < 3, 'over its picture');
  await phone.tap(...middle());
  await phone.wait(300);
  assert.deepEqual(await plays(), [{ tagName: 'VIDEO', paused: true, hasMoved: true }]);
  await page.locator('#mediaToggle').click();
  await phone.wait(300);
  assert.equal((await plays())[0].paused, false);
  await page.locator('#mediaAt').fill('4');
  assert.ok(await films().evaluate(({ currentTime }) => currentTime >= 4), 'wound on');
  await phone.drag([[x + 100, y]], [[x, y]], [[x - 100, y]]);
  await phone.wait(900);
  assert.deepEqual([await plays(), await page.locator('#mediaBar').isVisible()], [[], false]);
  assert.equal(await back(), true);
});

test('in the show a sound plays until it is over', async () => {
  await slideWith('addSound', 'गाना.mp3', SOUND);
  await show();
  await phone.tap(...middle());
  await phone.wait(500);
  assert.deepEqual(await plays(), [{ tagName: 'AUDIO', paused: false, hasMoved: true }]);
  await page.locator('#mediaAt').fill('5.8');
  await phone.wait(900);
  assert.deepEqual([await plays(), await page.locator('#mediaBar').isVisible()], [[], false]);
  assert.equal(await back(), true);
});

test('a video of a file begins by itself when the file says so, as loud as it says and again and again', async () => {
  await slideWith();
  const bytes = await file(), slide = unzip(bytes).xml(PART), id = /<p:spTgt\s+spid="(\d+)"/.exec(slide)[1];
  const node = (number, inside, more = '') => `<p:par><p:cTn id="${number}" ${more}fill="hold"><p:stCondLst>${number === 11 ? '<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="10"/></p:cond>' : '<p:cond delay="0"/>'}</p:stCondLst><p:childTnLst>${inside}</p:childTnLst></p:cTn></p:par>`;
  const command = `<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="14" dur="6000" fill="hold"/><p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl></p:cBhvr></p:cmd>`;
  const sequence = `<p:seq concurrent="1" nextAc="seek"><p:cTn id="10" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${node(11, node(12, node(13, command, 'presetID="1" presetClass="mediacall" presetSubtype="0" nodeType="afterEffect" ')))}</p:childTnLst></p:cTn>`
    + '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>';
  const changed = slide.replace(/(<p:cTn id="1"[^>]*><p:childTnLst>)/, `$1${sequence}`).replace('vol="80000"', 'vol="30000"').replace(/(<p:cMediaNode[^>]*><p:cTn id="\d+")/, '$1 repeatCount="indefinite"');
  assert.notEqual(changed, slide);
  await openFile('slide', await phone.addFile('अपने आप.pptx', replaceEntries(bytes, { [PART]: new TextEncoder().encode(changed) })));
  await ready();
  await page.evaluate(() => window.Asc.editor.goToPage(1));
  await phone.wait(300);
  await show();
  await page.waitForFunction(() => document.querySelector('#films video')?.currentTime > 0);
  assert.deepEqual(await films().evaluate(({ volume, loop, muted }) => ({ volume: Math.round(volume * 100), loop, muted })), { volume: 30, loop: true, muted: false });
  assert.equal(await back(), true);
  await phone.wait(300);
  await page.evaluate(() => window.Asc.editor.AddSlide(5));
  await saveFile();
  const after = await newestFile();
  assert.ok(mediaOf(after)[0].equals(FILM));
  assert.match(unzip(after).xml(PART), /playFrom\(0\.0\)/);
});
