// Presentations of other programs, each opened in the app. Looking at all menus and their pages changes nothing. Then one part of
// each menu is used on a new slide at the end, and LibreOffice finds in the saved file all that was there, and the new slide.
// usage: REAL_FILES=<the folder of real-files.py> [PART=1/4] [NAMES="like these"] node --test tests/witness/real-slides.test.mjs
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { test } from 'node:test';
import { back, button, fill, inMenu, newestFile, newPhoneForEachTest, openFile, openMenu, page, phone, tap, use } from '../support/app.mjs';
import { difference, look } from '../support/libreoffice.mjs';
import { pick, slidesOf } from '../support/menu-slide.mjs';

const { REAL_FILES, PART = '1/1', NAMES } = process.env, [part, parts] = PART.split('/').map(Number);
const names = readdirSync(REAL_FILES).sort().filter((name, i) => (NAMES ? NAMES.split(' ').some((one) => name.includes(one)) : i % parts === part - 1));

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

/** Opens every menu, and every page that a part of it leads to. → how many pages */
async function lookAtMenus() {
  let count = 0;
  await tap('menu');
  for (const menu of await page.locator('[data-menu]').evaluateAll((all) => all.map((one) => one.dataset.menu))) {
    await openMenu(menu);
    const ids = await page.locator('#menu .parts [data-tool]').evaluateAll((all) => all.filter((one) => one.querySelector('use[href$="#chevron-right"]') && one.ariaDisabled !== 'true' && one.checkVisibility()).map((one) => one.dataset.tool));
    for (const id of ids) {
      await inMenu(id).first().tap();
      await phone.wait(60);
      if (await question().isVisible()) assert.fail(`${menu}, ${id}: ${await wordsOf(question())}`);
      count++;
      if (!await page.locator(`[data-menu="${menu}"]`).isVisible()) await back();
    }
    assert.equal(await isChanged(), false, `looking at the menu "${menu}" has changed the file`);
  }
  return count;
}

/** A new slide at the end, with something out of each menu. */
async function useMenus() {
  await page.evaluate(() => { const { editor: api } = window.Asc; api.goToPage(window.Daftar.slides(api).length - 1); });
  await openMenu('insert');
  await use('newSlide');
  await page.locator('#menu [data-tool^="layout-"]').first().tap();
  await phone.wait(300);
  await openMenu('insert');
  await use('shape', 'shape-ellipse');
  await openMenu('home');
  await use('bold');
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
  t.diagnostic(`${count} slides, ${await lookAtMenus()} pages of menus`);
  await useMenus();
  const { bytes, said } = await save();
  if (said.length) t.diagnostic(`SAID: ${said.join(' / ')}`);

  const slides = slidesOf(bytes), { xml } = slides.at(-1);
  assert.equal(slides.length, count + 1);
  for (const part of ['prst="ellipse"', '<p:timing', '<p:push', '<p:bg>']) assert.ok(xml.includes(part), `${part} is not on the new slide`);
  const [before, after] = await look([original, bytes], 'pptx'), { gone, added } = difference(before, after);
  assert.deepEqual(difference(words(before), words(after)).gone, [], 'words are missing');
  assert.ok(added.some((line) => /ellipse/.test(line)), 'the ellipse is not there');
  assert.deepEqual(gone, [], 'something is not as it was');
});
