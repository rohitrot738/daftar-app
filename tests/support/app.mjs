// The app in a phone-sized browser, and what a person does in it. A test file calls
// newPhoneForEachTest() or, when its tests only need an open editor, oneEditor(type).
import assert from 'node:assert/strict';
import { appendFileSync, existsSync, readFileSync } from 'node:fs';
import { afterEach, before, beforeEach } from 'node:test';
import { cells, slideText, wordText } from './office.mjs';
import { openPhone } from './phone.mjs';
import { png } from './picture.mjs';

export let phone, page;
export const usePhone = (opened) => { ({ page } = phone = opened); };

/** What went wrong in the page during this test. Printed, too: of a test that has failed already, the report does not say it. */
function problemsNow() {
  const problems = phone.problems.splice(0);
  for (const problem of problems) console.log(`In the page: ${problem}`);
  return problems;
}

/** What somebody would see on the phone after a test that has failed. The report of a timeout says only what did not come. */
async function tellWhatIsThere({ passed }) {
  if (passed !== false) return;
  const there = await page.evaluate(() => {
    const wordsIn = (selector) => [...document.querySelectorAll(selector)].filter((element) => element.checkVisibility({ visibilityProperty: true })).map((element) => element.innerText.replace(/\s+/g, ' ').trim().slice(0, 600));
    const { activeElement: { tagName, id } } = document, { Daftar, Asc } = window;
    return { address: location.href, status: wordsIn('#status'), questions: wordsIn('dialog[open]'), toasts: wordsIn('.toast'), menu: wordsIn('#menu'), popup: wordsIn('.popup'), focus: `${tagName} ${id}`, isModified: Asc?.editor && Daftar?.isModified?.(), now: Math.round(performance.now()), happened: window.happened };
  }).catch((error) => String(error));
  console.log(`On the screen: ${JSON.stringify(there)}`);
}

/** Every test starts on the home screen of a new phone. */
export function newPhoneForEachTest() {
  beforeEach(async () => usePhone(await openPhone('/')));
  afterEach(async (test) => {
    await tellWhatIsThere(test);
    const problems = problemsNow();
    await phone.close();
    assert.deepEqual(problems, []);
  });
}

/** All tests of a file work in the same new document, sheet or presentation, each at a place of its own. */
export function oneEditor(type) {
  before(async () => {
    usePhone(await openPhone('/'));
    await startNew(type);
  });
  afterEach(async (test) => {
    await tellWhatIsThere(test);
    assert.deepEqual(problemsNow(), []);
  });
}

/** The phone ends the app, and it is started again. */
export const restart = async () => usePhone(await phone.restart());
/** Android sends the app away, and ends it as soon as the open work has a backup. */
export async function endApp() {
  await page.evaluate(async () => {
    window.daftarPause();
    const platform = await (await import('/js/platform.js')).getPlatform();
    const isThere = async () => (await platform.listStore('drafts')).some(({ path }) => path.endsWith('meta.json'));
    for (let i = 0; i < 200 && !await isThere(); i++) await new Promise((resolve) => setTimeout(resolve, 50));
  });
  await restart();
}

export const fixture = (name) => readFileSync(`tests/fixtures/${name}`);
export const button = (name) => page.getByRole('button', { name, exact: true });
export const dialog = () => page.getByRole('dialog');
export const status = () => page.locator('#status').innerText();
/** Waits until the top bar says this about the file. */
export const says = (text) => page.locator('#status', { hasText: text }).waitFor();
/** The phone's back key. → whether the app had something to do */
export const back = () => page.evaluate(() => window.daftarBack());
export const isHome = () => page.waitForURL((url) => url.pathname === '/' || url.pathname === '/index.html');
export async function ready() {
  await page.waitForURL(/\/editor\//);
  await page.locator('#cover').waitFor({ state: 'hidden' });
  await phone.wait();
}

export const FILE = { word: 'नया दस्तावेज़.docx', cell: 'नई शीट.xlsx', slide: 'नया प्रेज़ेंटेशन.pptx' };
/** Is a file of the phone open, and not the new one? */
export let isAnother = false;
export async function startNew(type) {
  isAnother = false;
  await page.locator(`.cover[data-type="${type}"]`).tap();
  await ready();
}
/** Opens a file of the phone. */
export async function openFile(type, id) {
  isAnother = true;
  await page.goto(`/ui/editor/page/${type === 'pdf' ? 'pdf' : 'main'}/index.html?${new URLSearchParams({ type, file: id })}`);
}

/** A button of the toolbar or of the panel above it, by its id in the code. */
export const tool = (id) => page.locator(`:is(#toolbar, #panel) [data-tool="${id}"]`);
export const isOn = async (id) => await tool(id).getAttribute('aria-pressed') === 'true';
const tapped = new Set(); // one button stands for all of its kind
const { TAPPED } = process.env; // a file for them, when the tests of a file run in several processes
if (TAPPED) process.on('exit', () => appendFileSync(TAPPED, [...tapped, ''].join('\n')));
/** Buttons that differ only in their size, font or colour are tested by one of them. */
const kind = (id) => id.replace(/^(size|colour|fill|marker|font)-.*|(?<=Colour)-[0-9A-F]{6}$/, (_, kind = '') => `${kind}-`);
/** Taps buttons, one after the other. */
export async function tap(...ids) {
  for (const id of ids) {
    await tool(id).tap();
    tapped.add(kind(id));
    await phone.wait(100);
  }
}
/**
 * Every button on the toolbar has a name, is big enough for a finger, and was tapped by a test of this file. Search and the menus have files of their own.
 * @param {string[]} elsewhere  the buttons that are only there at times, and are tested where they come up
 */
export async function everyToolHasATest(elsewhere = []) {
  const problems = [];
  const check = async (row) => {
    for (const button of await page.locator(`${row} [data-tool]`).all()) {
      const id = await button.getAttribute('data-tool');
      if (elsewhere.includes(id)) continue;
      const { width, height } = await button.boundingBox();
      if (!(await button.getAttribute('aria-label') ?? await button.innerText()).trim()) problems.push(`${id} has no name`);
      if (width < 47.5 || height < 47.5) problems.push(`${id} is ${width} × ${height}`);
      if (!tapped.has(kind(id)) && !['menu', 'search'].includes(id)) problems.push(`${id} has no test`);
    }
  };
  await check('#toolbar');
  for (const button of await page.locator('#toolbar [aria-expanded]:not([data-tool=menu])').all()) {
    await button.tap();
    await check('#panel');
    await button.tap();
  }
  assert.deepEqual(problems, []);
}

/** Opens one of the large menus, like 'home', if it is not open. From a page of a menu it goes back first. */
export async function openMenu(id) {
  const menu = page.locator(`[data-menu="${id}"]`);
  if (!await page.locator('#menu').isVisible()) await tap('menu');
  for (let i = 0; i < 3 && !await menu.isVisible(); i++) await back();
  await menu.tap();
}
/**
 * Opens every menu, and every page that a part of it leads to. → how many pages
 * @param {(menu: string) => void} [look] is called after each menu
 */
export async function lookAtMenus(look) {
  const question = page.locator('dialog[open]').last();
  let count = 0;
  if (!await page.locator('#menu').isVisible()) await tap('menu');
  for (const menu of await page.locator('[data-menu]').evaluateAll((all) => all.map((one) => one.dataset.menu))) {
    await openMenu(menu);
    const ids = await page.locator('#menu .parts [data-tool]').evaluateAll((all) => all.filter((one) => one.querySelector('use[href$="#chevron-right"]') && one.ariaDisabled !== 'true' && one.checkVisibility()).map((one) => one.dataset.tool));
    for (const id of ['', ...ids]) {
      if (id) await inMenu(id).first().tap();
      await phone.wait(60);
      if (await question.isVisible()) assert.fail(`menu "${menu}", ${id || 'opened'}: ${await question.innerText()}`);
      if (id) count++;
      if (!await page.locator(`[data-menu="${menu}"]`).isVisible()) await back();
    }
    await look?.(menu);
  }
  return count;
}
/** Something in the open menu. The same button can be in the row below, too. */
export const inMenu = (id) => page.locator(`#menu [data-tool="${id}"]`);
/** Uses parts of the open menu, one after the other. */
export async function use(...ids) {
  for (const id of ids) {
    await inMenu(id).tap();
    tapped.add(kind(id));
    await phone.wait(150);
  }
}
/** The parts in the open menu that no test of this file has used. The buttons that are in the row below, too, are tested there. */
export async function untested(place) {
  const below = await page.locator('#toolbar [data-tool]').evaluateAll((buttons) => buttons.map(({ dataset }) => dataset.tool));
  const ids = await page.locator(`${place} [data-tool]`).evaluateAll((parts) => parts.map(({ dataset }) => dataset.tool));
  const elsewhere = TAPPED && existsSync(TAPPED) ? readFileSync(TAPPED, 'utf8').split('\n') : [];
  return ids.filter((id) => !tapped.has(kind(id)) && !elsewhere.includes(kind(id)) && !below.includes(id));
}
/** What a line of the open menu shows as its value. */
export const valueOf = async (id) => (await inMenu(id).locator('input, textarea, .value').evaluate((element) => element.value ?? element.textContent));
/** Types a number into a part of the open menu. */
export async function enter(id, text) {
  tapped.add(kind(id));
  await inMenu(id).locator('input').tap();
  await inMenu(id).locator('input').fill(text);
  await page.keyboard.press('Enter');
  await phone.wait(150);
}
/** Writes into a part of the open menu that has room for more than one line, or in which every letter counts. */
export async function fill(id, text) {
  tapped.add(kind(id));
  const field = inMenu(id).locator('input, textarea');
  await field.tap();
  await field.fill(text);
  await phone.wait(100);
}
export const less = (id) => inMenu(id).getByRole('button').first();
export const more = (id) => inMenu(id).getByRole('button').last();

/** The menu beside what is chosen in the file. */
export const menu = () => page.locator('.popup');
const offered = new Set(), chosen = new Set();
/** Waits for that menu. → the names of its buttons, which are all big enough for a finger */
export async function offers() {
  await menu().waitFor();
  const names = [];
  for (const button of await menu().getByRole('button').all()) {
    const { width, height } = await button.boundingBox();
    assert.ok(width > 47.5 && height > 47.5, `${width} × ${height}`);
    offered.add(await button.getAttribute('data-tool'));
    names.push(await button.innerText());
  }
  return names;
}
/** Whether the menu stays away, also after the time that a second tap may take. */
export async function offersNothing() {
  await phone.wait(500);
  return !await menu().isVisible();
}
/** Taps a button of the menu. */
export async function choose(id) {
  await menu().locator(`[data-tool="${id}"]`).tap();
  chosen.add(id);
  await phone.wait();
}
export const everyChoiceHasATest = () => assert.deepEqual([...offered].filter((id) => !chosen.has(id)), []);
/** The menu is near this box, not on it, and all of it is on the screen. → 'above' or 'below' */
export async function isBeside({ left, right, top, bottom }) {
  const { x, y, width, height } = await menu().boundingBox(), screen = await page.locator('#holder').boundingBox();
  assert.ok(x >= screen.x && x + width <= screen.x + screen.width, `from ${x}, ${width} wide`);
  assert.ok(y >= screen.y && y + height <= screen.y + screen.height, `from ${y}, ${height} high`);
  assert.ok(x < right && x + width > left, 'over or under it');
  const above = top - y - height, below = y - bottom, distance = Math.max(above, below);
  assert.ok(distance > 10 && distance < 40, `${above} above, ${below} below`); // the handles have room
  return above > below ? 'above' : 'below';
}

/** Waits for the short message that has this in it. */
export const message = (text) => page.locator('.toast.shown', { hasText: text }).waitFor();
/** The text on the phone's clipboard. */
export const clipboard = () => page.evaluate(() => navigator.clipboard.readText());
/** What another app copied: {type: value}. */
export const putOnClipboard = (parts) => page.evaluate((parts) => navigator.clipboard.write([new ClipboardItem(Object.fromEntries(
  Object.entries(parts).map(([type, value]) => [type, new Blob([value], { type })])))]), parts);
/** Runs something while the phone's clipboard takes nothing. */
export async function withoutClipboard(run) {
  await page.evaluate(() => { navigator.clipboard.write = async () => { throw new Error('too much'); }; });
  try {
    await run();
  } finally {
    await page.evaluate(() => { delete navigator.clipboard.write; });
  }
}

/** Lets somebody choose a picture of this size where the app asks for one. */
export async function choosePhoto(open, width = 300, height = 200) {
  const chooser = page.waitForEvent('filechooser');
  await open();
  await (await chooser).setFiles({ name: 'photo.png', mimeType: 'image/png', buffer: Buffer.from(png(width, height)) });
  await phone.wait(400);
}

/** The same for several of these sizes at once. null: something that is no picture. */
export async function choosePhotos(open, ...sizes) {
  const chooser = page.waitForEvent('filechooser');
  await open();
  await (await chooser).setFiles(sizes.map((size, i) => ({ name: `photo${i}.png`, mimeType: 'image/png', buffer: size ? Buffer.from(png(...size)) : Buffer.from('no picture') })));
  await phone.wait(600);
}

export const caret = () => phone.caret();
/** Whether the phone would show its keyboard. */
export const hasKeyboard = () => page.evaluate(() => document.activeElement.matches('textarea, input'));
/** Android hides the keyboard when its field is left, or is read-only even for a moment. → tells later whether it has stayed */
export async function watchKeyboard() {
  await page.evaluate(() => {
    const field = document.activeElement, hide = () => { window.keyboardStayed = false; };
    window.keyboardStayed = field.matches('textarea, input');
    field.addEventListener('blur', hide);
    new MutationObserver(hide).observe(field, { attributes: true, attributeFilter: ['readonly'] });
  });
  return () => page.evaluate(() => window.keyboardStayed);
}
/** Two taps that are not a double tap. */
export async function tapTwice(x, y) {
  await phone.tap(x, y);
  await phone.wait(600);
  await phone.tap(x, y);
}

/** Where a finger taps an element. For taps that must not wait until the button is on. */
export async function middle(element) {
  const { x, y, width, height } = await element.boundingBox();
  return [x + width / 2, y + height / 2];
}
/** A place in the document: x and y in CSS pixels from the middle of the top edge of the holder. */
export async function at(x, y) {
  const box = await page.locator('#holder').boundingBox();
  return [box.x + box.width / 2 + x, box.y + y];
}
/** Puts the caret on the page, into A1, or into the title of the slide. */
export const start = {
  word: async () => phone.tap(...await at(0, 160)),
  cell: async () => phone.doubleTap(...await at(-150, 28)),
  slide: async () => {
    const { x, y, width, height } = await page.locator('#id_main_view').boundingBox();
    await phone.doubleTap(x + width / 2, y + height / 2 - 35);
  },
};
export async function write(type, text) {
  await start[type]();
  await phone.wait();
  await phone.type(text);
}

const inFile = { word: (bytes) => wordText(bytes)[0], cell: (bytes) => cells(bytes).A1, slide: (bytes) => slideText(bytes)[0]?.[0] };
/** The first paragraph, the cell A1 or the title in the file on the phone. */
export const saved = async (type, name = FILE[type]) => inFile[type]((await phone.files())[name]);
/** The file that came to the phone last. */
export const newestFile = async () => Object.values(await phone.files()).at(-1);
/** Taps save and waits until the file is written. */
export async function saveFile() {
  await button('सेव').tap();
  await page.waitForFunction(() => !window.Daftar.isModified(window.Asc.editor)); // until then it can still say so of the last time
  await says('सेव है');
}
/** Taps save. → what is in the file then */
export async function save(type) {
  await saveFile();
  return saved(type);
}
/** The text at the caret or in the chosen cell, as the engine has it. */
export const shown = (type) => page.evaluate((type) => {
  if (type === 'cell') return document.getElementById('formula').value;
  const { editor } = window.Asc;
  editor.asc_EditSelectAll();
  return editor.asc_GetSelectedText().trim();
}, type);
