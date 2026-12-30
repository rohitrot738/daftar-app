// For the tests of the large menus of a document. What a menu did is read from the saved file.
import assert from 'node:assert/strict';
import { FILE, button, inMenu, openMenu, page, phone, save, start, tap, use } from './app.mjs';
import { unzip } from './office.mjs';

/** An empty page with these lines, the caret behind them, and one of the menus open. */
export async function write(menu, ...lines) {
  if (await page.locator('#menu').isVisible()) await button('मेनू बंद करें').tap();
  await page.evaluate(() => { const api = window.Asc.editor; while (api.asc_getCanUndo()) api.Undo(); });
  if (!await page.evaluate(() => window.Daftar.isPhoneView())) await tap('page');
  await start.word();
  for (const [i, line] of lines.entries()) {
    if (i) await page.keyboard.press('Enter');
    await phone.type(line);
  }
  await openMenu(menu);
  await phone.wait(100);
}
export const chooseAll = async () => { await page.evaluate(() => window.Asc.editor.asc_EditSelectAll()); await phone.wait(200); };
export const chosenText = () => page.evaluate(() => window.Asc.editor.asc_GetSelectedText().trim());
export const undo = async () => { await button('पहले जैसा करें').tap(); await phone.wait(200); };
export const file = async () => { await save('word'); return (await phone.files())[FILE.word]; };
/** A part of the saved file, like 'styles' or 'document'. */
export const saved = async (part = 'document') => unzip(await file()).xml(`word/${part}.xml`);
export const partsOf = async () => unzip(await file()).names;
/** Is a button, a switch or a line of a list on? */
export const isOn = async (id) => (await inMenu(id).getAttribute('aria-pressed') ?? await inMenu(id).getAttribute('aria-checked')) === 'true';
export const isOff = async (id) => await inMenu(id).getAttribute('aria-disabled') === 'true';
/** Chooses a line of a list that a part opens. */
export async function pick(list, id) {
  await use(list, id);
  await phone.wait(50);
}

/** What a tag of the saved file says, the first of its name. */
export const attribute = (xml, tag, name) => xml.match(new RegExp(`<${tag}(?=[ />])[^>]*? ${name}="([^"]*)"`))?.[1];
export const number = (xml, tag, name) => Number(attribute(xml, tag, name) ?? NaN);
export const near = (a, b, by) => assert.ok(Math.abs(a - b) <= by, `${a} is not about ${b}`);
/** Where what is chosen is on the screen: [left, top, right, bottom]. */
export async function chosenBox() {
  const [left, top, right, bottom] = await page.evaluate(() => window.Daftar.selection(window.Asc.editor).box), { x, y } = await page.locator('#holder').boundingBox();
  return [left + x, top + y, right + x, bottom + y];
}
