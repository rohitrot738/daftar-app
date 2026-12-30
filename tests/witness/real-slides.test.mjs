// Presentations of other programs, each opened in the app. Looking at all menus and their pages changes nothing. Then one part of
// each menu is used on a new slide at the end, and LibreOffice finds in the saved file all that was there, and the new slide.
// usage: REAL_FILES=<the folder of real-files.py> [PART=1/4] [NAMES="like these"] node --test tests/witness/real-slides.test.mjs
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { test } from 'node:test';
import { createHash } from 'node:crypto';
import { gzipSync } from 'node:zlib';
import { unzipSync } from '../../web/js/vendor/fflate.js';
import { back, button, fill, inMenu, lookAtMenus, newestFile, newPhoneForEachTest, openFile, openMenu, page, phone, use } from '../support/app.mjs';
const look = null, difference = null, explain = null;
import { pick } from '../support/menu-slide.mjs';

const { REAL_FILES, PART = '1/1', NAMES } = process.env, [part, parts] = PART.split('/').map(Number);
const wanted = ['Vertiefung', 'smartart-simple', 'keyframes', 'bug62513', 'bug64693', '2411-Perf', '63200.pptx', '-layouts.pptx', 'WithMaster', 'alterman', 'aptia', 'Maloney', 'table-with-theme', 'tbl-cell', 'cht-point-props', 'with_japanese', 'stress021', 'stress022', 'customGeo', '60810', 'GeomLec1', 'shp-shapes', 'chart-slide-bg', 'bug60993', 'cht-chart-props', 'shp-access-ole', 'minimal-gradient', 'cht-chart-type'];
const names = readdirSync(REAL_FILES).sort().filter((name) => wanted.some((one) => name.includes(one))).filter((name, i) => i % parts === part - 1);

newPhoneForEachTest();

const question = () => page.locator('dialog[open]').last();
const wordsOf = async (element) => (await element.innerText()).replace(/\s+/g, ' ');
const isChanged = () => page.evaluate(() => Boolean(window.Daftar.isModified(window.Asc.editor)));
/** Waits until the file is open. → what the app says if it does not open it */
async function refused() {
  for (let i = 0; i < 600; i++, await phone.wait(100)) {
    const isCovered = await page.locator('#cover').isVisible();
    if (await question().isVisible()) {
      const words = await wordsOf(question());
      if (isCovered) return words;
      console.log(`Said at first: ${words}`);
      await question().getByRole('button').first().tap();
    } else if (!isCovered) return null;
  }
  throw new Error('It has not opened in a minute.');
}

/** A new slide at the end, with something out of each menu. */
async function useMenus() {
  await page.evaluate(() => { const { editor: api } = window.Asc; api.goToPage(window.Daftar.slides(api).length - 1); });
  await openMenu('home');
  await use('newSlide');
  await page.locator('#menu [data-tool^="layout-"]').first().tap();
  await phone.wait(300);
  await openMenu('insert');
  await use('shape', 'shape-ellipse');
  await openMenu('animations');
  await use('effect', 'effect-come', 'effect-come-fade');
  await openMenu('transitions');
  await use('transition', 'transition-push');
  await openMenu('design');
  await use('slideFill');
  await pick('fillKind', 'fill-colour');
  await use('fillColour-FF0000');
  await openMenu('review');
  await use('commentNew');
  await fill('commentText', 'नई टिप्पणी');
  if (await inMenu('writerName').count()) await fill('writerName', 'राम');
  await use('commentMake');
  await openMenu('slideShow');
  await use('showHere');
  await page.locator('#show').waitFor();
  await phone.wait(600);
  await back();
  await page.locator('#show').waitFor({ state: 'detached' });
  await openMenu('view');
  await use('slidesSmall');
  await page.locator('.sorter').waitFor();
  await back();
  await page.locator('.sorter').waitFor({ state: 'detached' });
}

/** → the file, and what the app said it cannot keep */
async function save() {
  const said = [];
  if (await page.locator('#menu').isVisible()) await button('मेनू बंद करें').tap();
  await button('सेव').tap();
  for (let i = 0; i < 600; i++, await phone.wait(100)) {
    if (await question().isVisible()) {
      said.push(await wordsOf(question()));
      await question().getByRole('button').first().tap();
    } else if (/^सेव है/.test(await page.locator('#status').innerText()) && !await isChanged()) return { bytes: await newestFile(), said };
  }
  throw new Error('It is not saved after a minute.');
}

const words = (lines) => lines.flatMap((line) => [...line.matchAll(/"((?:[^"\\]|\\.)*)"/g)].flatMap(([, text]) => text.replace(/\[[^\]]*\]|\{[^}]*\}/g, ' ').split(/\s+/)).filter(Boolean));

for (const name of names) test(name, async (t) => {
  const original = new Uint8Array(readFileSync(`${REAL_FILES}/${name}`));
  await openFile('slide', await phone.addFile(name, original));
  const reason = await refused();
  if (reason) return t.diagnostic(`NOT OPENED: ${reason}`);
  await phone.wait(300);
  const count = await page.evaluate(() => window.Daftar.slides(window.Asc.editor).length);
  const pages = await lookAtMenus(async (menu) => assert.equal(await isChanged(), false, `looking at the menu "${menu}" has changed the file`));
  t.diagnostic(`${count} slides, ${pages} pages of menus`);
  await useMenus();
  const { bytes, said } = await save();
  if (said.length) t.diagnostic(`SAID: ${said.join(' / ')}`);

  const parts = Object.entries(unzipSync(bytes)).map(([path, data]) => [path, /\.(xml|rels|vml)$/.test(path) ? Buffer.from(data).toString() : `${data.length} ${createHash('sha1').update(data).digest('hex')}`]);
  const packed = gzipSync(JSON.stringify(parts)).toString('base64');
  for (let at = 0; at < packed.length; at += 8000) console.log(`PACK ${name} ${packed.slice(at, at + 8000)}`);
});
