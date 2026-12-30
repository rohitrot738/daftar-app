// The menu "transitions" of a presentation. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, enter, fixture, inMenu, message, newestFile, oneEditor, openFile, openMenu, page, phone, ready, saveFile, untested, use, valueOf } from '../support/app.mjs';
import { attribute, emptySlide, file, isOff, isOn, number, pick, saved, undo, write as writeIn } from '../support/menu-slide.mjs';
import { unzip } from '../support/office.mjs';
import { changeEntries } from '../../web/js/converter/zip.js';

oneEditor('slide');

const write = () => writeIn('transitions', 'शीर्षक');
/** The transition of a slide as PowerPoint reads it: {xml, needs, kind, params}. needs: which PowerPoint knows it, or null for each. */
function transitionIn(slide) {
  const choice = slide.match(/<mc:Choice[^>]*>(?=\s*<p:transition)/)?.[0], xml = slide.match(/<p:transition\b[^>]*(?:\/>|>.*?<\/p:transition>)/s)?.[0] ?? '';
  const [, kind = null, params = ''] = xml.match(/^<p:transition[^>]*>\s*<([\w:]+)([^>]*)>/) ?? [];
  if (choice) for (const prefix of ['p14', kind?.split(':')[0] ?? 'p']) assert.ok(prefix === 'p' || choice.includes(`xmlns:${prefix}="`), 'a name that nothing explains makes a file that does not open');
  return { xml, needs: choice?.match(/Requires="(\w+)"/)[1] ?? null, kind, params: Object.fromEntries([...params.matchAll(/\s(\w+)="([^"]*)"/g)].map(([, name, value]) => [name, value])) };
}
const transition = async (slide = 1) => transitionIn(await saved(`slides/slide${slide}`));
const kindOf = async () => { const { kind, params, needs } = await transition(); return [kind, params, needs]; };
const takeBack = () => page.locator('#menu').getByRole('button', { name: 'वापस' });

test('a transition that the app shows, in each of its ways', async () => {
  await write();
  assert.equal(await valueOf('transition'), 'कुछ नहीं');
  assert.ok(await isOff('transitionWay') && await isOff('transitionTime') && await isOff('transitionPlay'));
  await use('transition', 'transition-push');
  assert.equal(await valueOf('transition'), 'धकेलना');
  assert.equal(await valueOf('transitionWay'), 'दाएँ से');
  assert.deepEqual(await kindOf(), ['p:push', { dir: 'l' }, 'p14']);
  await pick('transitionWay', 'way-fromBottom');
  assert.deepEqual(await kindOf(), ['p:push', { dir: 'u' }, 'p14']);
  await use('transition', 'transition-clock');
  await pick('transitionWay', 'way-backwards');
  assert.deepEqual(await kindOf(), ['p14:wheelReverse', { spokes: '1' }, 'p14']);
  await use('transition', 'transition-morph');
  await pick('transitionWay', 'way-words');
  assert.deepEqual(await kindOf(), ['p159:morph', { option: 'byWord' }, 'p159']);
  await undo();
  assert.equal(await valueOf('transitionWay'), 'चीज़ों के साथ');
  await use('transition', 'transition-none');
  assert.equal((await transition()).kind, null);
});

test('one that only PowerPoint shows is in the file as it wants it, and is known by its name', async () => {
  await write();
  await use('transition', 'transition-curtains');
  assert.deepEqual(await kindOf(), ['p15:prstTrans', { prst: 'curtains' }, 'p15']);
  assert.equal(await valueOf('transition'), 'परदे');
  assert.equal(await isOff('transitionWay'), true);
  await inMenu('transitionWay').tap({ force: true });
  await message('यह एक ही तरह का होता है');
  await use('transition', 'transition-box');
  await pick('transitionWay', 'way-fromTop');
  assert.deepEqual(await kindOf(), ['p14:prism', { dir: 'd', isInverted: '1' }, 'p14']);
  assert.deepEqual([await valueOf('transition'), await valueOf('transitionWay')], ['डिब्बा', 'ऊपर से']);
  await use('transition', 'transition-pageCurl');
  await pick('transitionWay', 'way-singleRight');
  assert.deepEqual(await kindOf(), ['p15:prstTrans', { prst: 'pageCurlSingle', invX: '1' }, 'p15']);
});

test('all of them can be chosen, and each is found again', async () => {
  await write();
  await use('transition');
  const names = await page.locator('#menu [data-tool^="transition-"]').evaluateAll((all) => all.map(({ dataset }) => dataset.tool));
  assert.equal(names.length, 49);
  await takeBack().tap();
  const wrong = [];
  for (const name of names) {
    await use('transition');
    const text = await inMenu(name).textContent();
    await use(name);
    if (await valueOf('transition') !== text.trim()) wrong.push(name);
  }
  assert.deepEqual(wrong, []);
});

test('how long it takes', async () => {
  await write();
  await use('transition', 'transition-fade');
  assert.equal(await inMenu('transitionTime').locator('input').inputValue(), '0.7');
  await enter('transitionTime', '2.5');
  assert.equal(attribute((await transition()).xml, 'p:transition', 'p14:dur'), '2500');
  await pick('transitionWay', 'way-black');
  const { xml, params } = await transition();
  assert.deepEqual([attribute(xml, 'p:transition', 'p14:dur'), params], ['2500', { thruBlk: '1' }], 'another way takes as long');
  await use('transition', 'transition-cut');
  assert.equal(await isOff('transitionTime'), true);
});

test('when the next slide comes: with a tap, by itself, or both', async () => {
  await write();
  assert.equal(await isOn('nextOnTap'), true);
  await enter('nextAfter', '3');
  let { xml } = await transition();
  assert.equal(number(xml, 'p:transition', 'advTm'), 3000);
  assert.notEqual(attribute(xml, 'p:transition', 'advClick'), '0');
  await use('nextOnTap');
  ({ xml } = await transition());
  assert.equal(attribute(xml, 'p:transition', 'advClick'), '0');
  await enter('nextAfter', '');
  ({ xml } = await transition());
  assert.equal(attribute(xml, 'p:transition', 'advTm'), undefined);
});

test('the same for all slides', async () => {
  await emptySlide();
  await openMenu('transitions');
  await use('transition', 'transition-vortex');
  assert.equal((await transition(1)).kind, null);
  await use('transitionForAll');
  assert.equal((await transition(1)).kind, 'p14:vortex');
  await undo();
  assert.equal((await transition(1)).kind, null);
  assert.equal((await transition(2)).kind, 'p14:vortex');
});

test('it can be looked at, and the menu makes room for it', async () => {
  await write();
  await use('transition', 'transition-wipe');
  await use('transitionPlay');
  assert.equal(await page.locator('#menu').isVisible(), false);
  await phone.wait(1600);
  await openMenu('transitions');
  assert.equal(await valueOf('transition'), 'पोंछना');
});

// ---- sounds ----

/** What the sounds of a file are: {xml, wav, type}, of its first slide. */
function soundIn(bytes) {
  const its = unzip(bytes), { xml } = transitionIn(its.xml('ppt/slides/slide1.xml')), id = attribute(xml, 'p:snd', 'r:embed');
  const target = id && its.xml('ppt/slides/_rels/slide1.xml.rels').match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`))[0].match(/Target="\.\.\/([^"]*)"/)[1];
  return { xml, wav: target && its.bytes(`ppt/${target}`), type: its.xml('[Content_Types].xml').match(/Extension="wav" ContentType="([^"]*)"/)?.[1] };
}
async function giveSound(name = 'sound.mp3', bytes = fixture('sound.mp3')) {
  const chooser = page.waitForEvent('filechooser');
  await use('transitionSound', 'transitionSound-phone');
  await (await chooser).setFiles({ name, mimeType: 'audio/mpeg', buffer: Buffer.from(bytes) });
  await phone.wait(600);
}

test('a sound from the phone becomes one that PowerPoint knows, and comes again when the file is opened', async () => {
  await write();
  await use('transition', 'transition-fade');
  await giveSound('घंटी & शोर.mp3');
  assert.equal(await valueOf('transitionSound'), 'घंटी & शोर.wav');
  assert.equal(await isOn('transitionSoundAgain'), false);
  await use('transitionSoundAgain');
  const first = await file(), { xml, wav, type } = soundIn(first);
  assert.match(xml, /<\/?p:fade[^>]*>(<\/p:fade>)?<p:sndAc><p:stSnd loop="1"><p:snd /);
  assert.equal(attribute(xml, 'p:snd', 'name'), 'घंटी &amp; शोर.wav');
  assert.equal(String.fromCharCode(...wav.slice(0, 4), ...wav.slice(8, 12)), 'RIFFWAVE');
  assert.ok(wav.length > 6 * 44100 * 2, 'all six seconds of it');
  assert.match(type, /^audio\//);

  await openFile('slide', await phone.addFile('आवाज़.pptx', first));
  await ready();
  await openMenu('transitions');
  assert.equal(await valueOf('transitionSound'), 'घंटी & शोर.wav');
  assert.equal(await isOn('transitionSoundAgain'), true);
  await use('nextOnTap');
  await saveFile();
  const again = soundIn(await newestFile());
  assert.deepEqual([again.wav.length, attribute(again.xml, 'p:stSnd', 'loop')], [wav.length, '1']);
});

test('a slide without a transition can have a sound, too, or end the one before', async () => {
  await write();
  assert.equal(await isOff('transitionSoundAgain'), true);
  await giveSound();
  assert.equal(await valueOf('transition'), 'एकदम से');
  await use('transitionSound', 'transitionSound-end');
  assert.match((await transition()).xml, /<p:cut[^>]*>(<\/p:cut>)?<p:sndAc><p:endSnd\/><\/p:sndAc>/);
  await use('transitionSound', 'transitionSound-none');
  assert.doesNotMatch((await transition()).xml, /sndAc/);
});

test('what is no sound is not taken, and the app says so', async () => {
  await write();
  await giveSound('टूटी.mp3', Buffer.from('यह आवाज़ नहीं है'));
  await message('फ़ोन इस फ़ाइल को चला नहीं सकता');
  assert.equal(await valueOf('transitionSound'), 'नहीं');
});

test('in the show the sound comes with its slide and goes with the show', async () => {
  await write();
  await use('transition', 'transition-fade');
  await giveSound();
  await use('transitionSoundAgain');
  await page.evaluate(() => {
    window.heard = [];
    const { play, pause } = HTMLMediaElement.prototype;
    HTMLMediaElement.prototype.play = function () { window.heard.push(this.loop ? 'loop' : 'once'); return play.call(this); };
    HTMLMediaElement.prototype.pause = function () { window.heard.push('end'); return pause.call(this); };
  });
  await page.locator('#menu').getByRole('button', { name: 'मेनू बंद करें' }).tap();
  await page.locator('#toolbar [data-tool="show"]').tap();
  await phone.wait(1200);
  assert.deepEqual(await page.evaluate(() => window.heard), ['loop']);
  await back();
  await phone.wait(300);
  assert.deepEqual(await page.evaluate(() => window.heard), ['loop', 'end']);
});

// ---- other files ----

test('what a file says stays word for word when something else of it changes', async () => {
  const path = 'ppt/slides/slide1.xml', sample = fixture('sample.pptx'), old = unzip(sample).xml(path).replace(/<p:transition.*?(\/>|<\/p:transition>)/s, '');
  const own = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">'
    + '<p:transition spd="slow" p14:dur="3400"><p14:glitter pattern="hexagon" dir="u"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>';
  await openFile('slide', await phone.addFile('चमक.pptx', changeEntries(sample, { [path]: new TextEncoder().encode(old.replace('</p:clrMapOvr>', `$&${own}`)) })));
  await ready();
  await openMenu('transitions');
  assert.deepEqual([await valueOf('transition'), await valueOf('transitionWay')], ['चमकीले कण', 'छह कोने वाले, नीचे से']);
  await enter('nextAfter', '4');
  await saveFile();
  const { xml, kind, params, needs } = transitionIn(unzip(await newestFile()).xml(path));
  assert.deepEqual([kind, params, needs, attribute(xml, 'p:transition', 'p14:dur'), attribute(xml, 'p:transition', 'advTm')], ['p14:glitter', { pattern: 'hexagon', dir: 'u' }, 'p14', '3400', '4000']);
});

test('nothing in the menu is without a test', async () => {
  await write();
  assert.deepEqual(await untested('#menu'), []);
});
