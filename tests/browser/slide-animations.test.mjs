// The menu "animations" of a presentation. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, fixture, inMenu, newestFile, oneEditor, openFile, openMenu, page, phone, ready, saveFile, untested, use, valueOf } from '../support/app.mjs';
import { attribute, file, isOff, isOn, number, pick, saved, saved as savedAs, undo, write as writeIn, writeBody } from '../support/menu-slide.mjs';
import { unzip } from '../support/office.mjs';
import { EFFECTS, KINDS } from '../../web/js/editor/effects.js';

oneEditor('slide');

const takeBack = () => page.locator('#menu').getByRole('button', { name: 'वापस' }).tap();
/** A new slide with a title, which is chosen in the menu. */
async function write(title = 'शीर्षक') {
  await writeIn('animations', title);
  await use('drawingsList', 'drawing-1');
  await takeBack();
}
/** An effect for what is chosen: in the place of those it has, or one more. */
async function give(kind, id, start = 'effect') {
  await use(start === 'more' ? 'effectMore' : 'effect', `${start}-${kind}`, `${start}-${kind}-${id}`);
  await takeBack();
}
/** The effects of a slide in the file: [kind, number, way, start] */
const effectsIn = (xml) => (xml.match(/<p:cTn\b[^>]* presetClass="[^>]*>/g) ?? []).map((tag) => [attribute(tag, 'p:cTn', 'presetClass'), number(tag, 'p:cTn', 'presetID'), number(tag, 'p:cTn', 'presetSubtype'), attribute(tag, 'p:cTn', 'nodeType')]);
const effects = async () => effectsIn(await saved());

test('something comes, in the way that is chosen, or without an effect again', async () => {
  await write();
  assert.equal(await valueOf('effect'), 'नहीं');
  assert.ok(await isOff('effectWay') && await isOff('effectStart') && await isOff('effectMore') && await isOff('effectPlay') && await isOff('effectList'));
  await give('come', 'fly');
  assert.deepEqual([await valueOf('effect'), await valueOf('effectWay'), await valueOf('effectStart')], ['उड़ना', 'नीचे से', 'छूने पर']);
  assert.deepEqual(await effects(), [['entr', 2, 4, 'clickEffect']]);
  await pick('effectWay', 'way-fromTopLeft');
  assert.deepEqual(await effects(), [['entr', 2, 9, 'clickEffect']]);
  await undo();
  assert.equal(await valueOf('effectWay'), 'नीचे से');
  await give('come', 'fade');
  assert.deepEqual(await effects(), [['entr', 10, 0, 'clickEffect']], 'in the place of the first one');
  assert.equal(await isOff('effectWay'), true);
  await use('effect', 'effect-none');
  assert.doesNotMatch(await saved(), /<p:timing/);
});

test('something is stressed: how far it turns, how large it gets, in which colour', async () => {
  await write();
  await give('stress', 'spin');
  assert.equal(await valueOf('effectAmount'), '360');
  await enter('effectAmount', '180');
  assert.equal(number(await saved(), 'p:animRot', 'by'), 180 * 60000);
  await give('stress', 'growShrink');
  await enter('effectAmount', '200');
  assert.match(await saved(), /<p:by x="200000" y="200000"\/>/);
  await give('stress', 'transparency');
  await enter('effectAmount', '30');
  assert.match(await saved(), /prLst="opacity: 0\.7"/);
  assert.equal(await isOff('effectColour'), true);
  await give('stress', 'fillColour');
  assert.equal(await isOff('effectAmount'), true);
  await use('effectColour', 'effectColour-FF0000');
  await takeBack();
  assert.equal(await valueOf('effectColour'), '#FF0000');
  assert.match(await saved(), /<p:animClr\b.*?<p:to>\s*<a:srgbClr val="FF0000"/s);
});

test('something goes, or takes a way', async () => {
  await write();
  await give('go', 'fly');
  assert.equal(await valueOf('effectWay'), 'नीचे की ओर');
  assert.deepEqual(await effects(), [['exit', 2, 4, 'clickEffect']]);
  await give('path', 'heart');
  assert.equal(await valueOf('effect'), 'दिल');
  const xml = await saved();
  assert.deepEqual(effectsIn(xml), [['path', 9, 0, 'clickEffect']]);
  assert.match(xml, /<p:animMotion [^>]*path="M/);
});

test('the engine knows every effect, in each of its ways', async () => {
  await write();
  const wrong = await page.evaluate(({ EFFECTS, KINDS }) => {
    const { Daftar, Asc: { editor: api } } = window, wrong = [];
    for (const [kind, all] of Object.entries(EFFECTS)) {
      for (const [id, [preset, ways]] of Object.entries(all)) {
        for (const way of Object.values(ways)) {
          let made = null;
          try { Daftar.putEffect(api, KINDS[kind], preset, way); [made] = Daftar.effects(api); } catch (error) { made = { fault: error.message }; }
          if (made?.kind !== KINDS[kind] || made.preset !== preset || made.way !== way || Daftar.effects(api).length !== 1) wrong.push([kind, id, way, made]);
        }
      }
    }
    return wrong;
  }, { EFFECTS, KINDS });
  assert.deepEqual(wrong, []);
});

test('the lists of the menu name them all', async () => {
  await write();
  for (const [kind, all] of Object.entries(EFFECTS)) {
    await use('effect', `effect-${kind}`);
    const names = await page.locator(`#menu [data-tool^="effect-${kind}-"]`).allTextContents();
    assert.deepEqual([names.length, new Set(names).size], [Object.keys(all).length, names.length], kind);
    await takeBack();
    await takeBack();
  }
});

test('when it begins, how long it takes, and how often it comes', async () => {
  await write();
  await give('stress', 'pulse');
  await pick('effectStart', 'effectStart-after');
  await enter('effectDelay', '1.5');
  await enter('effectDuration', '3');
  await pick('effectRepeat', 'effectRepeat-3');
  await use('effectTurnsBack', 'effectBackAtEnd');
  const xml = await saved(), [tag] = xml.match(/<p:cTn\b[^>]* presetClass="[^>]*>/);
  assert.deepEqual(['nodeType', 'repeatCount', 'autoRev', 'fill'].map((name) => attribute(tag, 'p:cTn', name)), ['afterEffect', '3000', '1', 'remove']);
  assert.equal(xml.slice(xml.indexOf(tag) + tag.length).match(/<p:cond delay="(\d+)"/)[1], '1500');
  assert.deepEqual([await valueOf('effectDelay'), await valueOf('effectDuration'), await valueOf('effectRepeat')], ['1.5', '3', '3 बार']);
  assert.ok(await isOn('effectTurnsBack') && await isOn('effectBackAtEnd'));
  await pick('effectRepeat', 'effectRepeat-end');
  assert.match(await saved(), /<p:cTn\b[^>]* repeatCount="indefinite"/);
  await pick('effectStart', 'effectStart-with');
  assert.deepEqual((await effects())[0][3], 'withEffect');
});

test('a tap on another thing begins it', async () => {
  await write();
  await give('come', 'wipe');
  await pick('effectTrigger', 'effectTrigger-2');
  const xml = await saved();
  assert.match(xml, /nodeType="interactiveSeq"/);
  assert.deepEqual(effectsIn(xml), [['entr', 22, 4, 'clickEffect']]);
  assert.match(await valueOf('effectTrigger'), /^2\. /);
  await pick('effectTrigger', 'effectTrigger-turn');
  assert.match(await saved(), /nodeType="mainSeq"/);
  assert.doesNotMatch(await saved(), /interactiveSeq/);
});

test('several effects for one thing: their order, and one of them goes', async () => {
  await write();
  await give('come', 'fade');
  await give('go', 'fly', 'more');
  assert.deepEqual((await effects()).map(([kind]) => kind), ['entr', 'exit']);
  assert.equal(await valueOf('effect'), 'उड़ना', 'the new one is chosen');
  assert.equal(await valueOf('effectList'), '2');
  await use('effectList');
  assert.match(await inMenu('effects-1').textContent(), /^1\. धीरे-धीरे उभरना या मिटना, छूने पर: /);
  assert.equal(await isOn('effects-2'), true);
  await use('effectEarlier');
  assert.deepEqual((await effects()).map(([kind]) => kind), ['exit', 'entr']);
  assert.equal(await isOn('effects-1'), true);
  await use('effectLater');
  assert.deepEqual((await effects()).map(([kind]) => kind), ['entr', 'exit']);
  await use('effects-1');
  assert.deepEqual([await isOn('effects-1'), await isOn('effects-2')], [true, false]);
  await use('effectRemove');
  assert.deepEqual((await effects()).map(([kind]) => kind), ['exit']);
  await takeBack();
});

test('text comes paragraph by paragraph, and word by word', async () => {
  await writeBody('एक', 'दो'); // in a title the enter key begins only a new line
  const saved = () => savedAs('slides/slide2');
  await openMenu('animations');
  await use('drawingsList', 'drawing-2');
  await takeBack();
  await give('come', 'fade');
  await use('effectParagraphs');
  let xml = await saved();
  assert.equal(effectsIn(xml).length, 2);
  for (const i of [0, 1]) assert.match(xml, new RegExp(`<p:pRg st="${i}" end="${i}"/>`));
  assert.match(xml, /<p:bldP [^>]*build="p"/);
  await use('effectList');
  assert.match(await inMenu('effects-2').textContent(), /पैराग्राफ़ 2$/);
  await takeBack();
  await use('drawingsList', 'drawing-2');
  await takeBack();
  await use('effectParagraphs');
  xml = await saved();
  assert.equal(effectsIn(xml).length, 1);
  assert.doesNotMatch(xml, /<p:pRg|build="p"/);
  await pick('effectLetters', 'effectLetters-word');
  assert.match(await saved(), /<p:iterate type="wd">\s*<p:tmPct val="10000"\/>/);
  await pick('effectLetters', 'effectLetters-all');
  assert.doesNotMatch(await saved(), /<p:iterate/);
});

// ---- sound ----

/** The sound of the first effect of a file: {name, wav} */
function soundIn(bytes) {
  const its = unzip(bytes), xml = its.xml('ppt/slides/slide1.xml'), id = attribute(xml, 'p:sndTgt', 'r:embed');
  const target = id && its.xml('ppt/slides/_rels/slide1.xml.rels').match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`))[0].match(/Target="\.\.\/([^"]*)"/)[1];
  return { name: attribute(xml, 'p:sndTgt', 'name'), wav: target && its.bytes(`ppt/${target}`) };
}
async function giveSound() {
  const chooser = page.waitForEvent('filechooser');
  await use('effectSound', 'effectSound-phone');
  await (await chooser).setFiles({ name: 'घंटी & शोर.mp3', mimeType: 'audio/mpeg', buffer: Buffer.from(fixture('sound.mp3')) });
  await phone.wait(600);
}
const listen = () => page.evaluate(() => {
  window.heard = [];
  const { play } = HTMLMediaElement.prototype;
  HTMLMediaElement.prototype.play = function () { window.heard.push(this.loop ? 'loop' : 'once'); return play.call(this); };
});

test('a sound comes with an effect: in the file, when it is looked at, and when the file is opened again', async () => {
  await write();
  await give('come', 'fade');
  await giveSound();
  assert.equal(await valueOf('effectSound'), 'घंटी & शोर.wav');
  await enter('effectDuration', '1');
  const first = await file(), { name, wav } = soundIn(first);
  assert.equal(name, 'घंटी &amp; शोर.wav');
  assert.equal(String.fromCharCode(...wav.slice(0, 4), ...wav.slice(8, 12)), 'RIFFWAVE');
  await listen();
  await use('effectPlay');
  assert.equal(await page.locator('#menu').isVisible(), false);
  await page.waitForFunction(() => window.heard.length === 1);
  await phone.wait(1300);

  await openFile('slide', await phone.addFile('आवाज़.pptx', first));
  await ready();
  await openMenu('animations');
  await use('effectList', 'effects-1');
  await takeBack();
  assert.equal(await valueOf('effectSound'), 'घंटी & शोर.wav');
  await enter('effectDelay', '1');
  await saveFile();
  assert.equal(soundIn(await newestFile()).wav.length, wav.length);
  await pick('effectSound', 'effectSound-none');
  await saveFile();
  assert.equal(soundIn(await newestFile()).name, undefined);
});

// ---- its own way ----

test('a finger draws the way that something takes', async () => {
  await write();
  await use('effect', 'effect-own');
  assert.equal(await page.locator('#menu').isVisible(), false);
  const { x, y, width, height } = await page.locator('#pathDrawing').boundingBox(), [left, top] = [x + width * 0.3, y + height / 2];
  await phone.drag([[left, top]], [[left + 40, top]], [[left + 80, top]], [[left + 80, top + 30]], [[left + 80, top + 60]]);
  await phone.wait(300);
  assert.equal(await page.locator('#pathDrawing').count(), 0);
  const xml = await saved(), path = attribute(xml, 'p:animMotion', 'path'), points = [...path.matchAll(/L ([\d.e-]+) ([\d.e-]+)/g)].map(([, across, down]) => [Number(across), Number(down)]);
  assert.deepEqual(effectsIn(xml), [['path', 0, 0, 'clickEffect']]);
  assert.equal(points.length, 2, path);
  assert.ok(points[0][0] > 0.1 && Math.abs(points[0][1]) < 0.02 && Math.abs(points[1][0] - points[0][0]) < 0.02 && points[1][1] > 0.1, path);
  await openMenu('animations');
  assert.equal(await valueOf('effect'), 'अपना रास्ता');
});

test('whoever does not want to draw goes back, and nothing has changed', async () => {
  await write();
  await give('come', 'fade');
  await use('effectMore', 'more-own');
  assert.equal(await page.locator('#pathDrawing').count(), 1);
  assert.equal(await back(), true);
  assert.equal(await page.locator('#pathDrawing').count(), 0);
  await openMenu('animations');
  await use('effectMore', 'more-own');
  await page.locator('#pathCancel').tap();
  assert.equal(await page.locator('#pathDrawing').count(), 0);
  assert.equal((await effects()).length, 1);
});

// ---- on the screen ----

test('all effects can be looked at, and their numbers are seen as long as the menu is open', async () => {
  await write();
  const areShown = () => page.evaluate(() => window.Daftar.areEffectNumbersShown(window.Asc.editor));
  assert.equal(await areShown(), true);
  await give('come', 'wipe');
  await page.evaluate(() => {
    window.told = [];
    for (const event of ['asc_onAnimPreviewStarted', 'asc_onAnimPreviewFinished']) window.Asc.editor.asc_registerCallback(event, () => window.told.push(event));
  });
  await use('effectsPlay');
  assert.equal(await areShown(), false);
  await page.waitForFunction(() => window.told.length === 2);
  await openMenu('home');
  assert.equal(await areShown(), false);
  await openMenu('animations');
  assert.equal(await areShown(), true);
  await button('मेनू बंद करें').tap();
  assert.equal(await areShown(), false);
});

test('what another program wrote about effects stays when one of them changes', async () => {
  await write();
  await give('come', 'fade');
  await pick('effectStart', 'effectStart-with');
  await saveFile();
  await openFile('slide', await phone.addFile('असर.pptx', await newestFile()));
  await ready();
  await openMenu('animations');
  await use('effectList', 'effects-1');
  await takeBack();
  assert.deepEqual([await valueOf('effect'), await valueOf('effectStart')], ['धीरे-धीरे उभरना या मिटना', 'पिछले के साथ']);
  await enter('effectDuration', '2');
  await saveFile();
  const xml = unzip(await newestFile()).xml('ppt/slides/slide1.xml');
  assert.deepEqual(effectsIn(xml), [['entr', 10, 0, 'withEffect']]);
  assert.match(xml, /dur="2000"/);
});

test('nothing in the menu is without a test', async () => {
  await write();
  assert.deepEqual(await untested('#menu'), []);
});
