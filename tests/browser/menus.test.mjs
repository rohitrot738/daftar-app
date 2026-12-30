// The panel with the menus: how it opens, closes and keeps what is chosen. What the parts do is tested in files of their own.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { at, back, button, enter, hasKeyboard, inMenu, less, more, oneEditor, openMenu, page, phone, start, tap, tool, use, valueOf } from '../support/app.mjs';

oneEditor('word');

const menu = () => page.locator('#menu');
const isOpen = () => menu().isVisible();
const chosen = () => page.evaluate(() => window.Asc.editor.asc_GetSelectedText().trim());

async function write(text) {
  if (await isOpen()) await button('मेनू बंद करें').tap();
  await start.word();
  await page.evaluate(() => { window.Asc.editor.asc_EditSelectAll(); window.Asc.editor.asc_Remove(); window.Asc.editor.ClearFormating(); });
  await phone.type(text);
}
const chooseAll = () => page.evaluate(() => window.Asc.editor.asc_EditSelectAll());

test('the menu takes the place of the keyboard, keeps what is chosen, and gives the keyboard back', async () => {
  await write('नमस्ते');
  await chooseAll();
  assert.equal(await tool('menu').getAttribute('aria-expanded'), 'false');
  await tap('menu');
  assert.deepEqual([await isOpen(), await tool('menu').getAttribute('aria-expanded'), await hasKeyboard()], [true, 'true', false]);
  await use('strike');
  assert.equal(await chosen(), 'नमस्ते');
  assert.equal(await inMenu('strike').getAttribute('aria-pressed'), 'true');
  await button('मेनू बंद करें').tap();
  assert.deepEqual([await isOpen(), await tool('menu').getAttribute('aria-expanded'), await hasKeyboard()], [false, 'false', true]);
  await phone.type('नया');
  await chooseAll();
  assert.equal(await chosen(), 'नया');
});

test('it closes with its button, with another one, with a tap on the page, and with the back key', async () => {
  await write('बंद');
  await tap('menu', 'menu');
  assert.equal(await isOpen(), false);
  await tap('menu', 'style');
  assert.deepEqual([await isOpen(), await page.locator('#panel').isVisible()], [false, true]);
  await tap('menu');
  assert.deepEqual([await isOpen(), await page.locator('#panel').isVisible()], [true, false]);
  await phone.tap(...await at(0, 160));
  await phone.wait(500);
  assert.equal(await isOpen(), false);
  await tap('menu');
  assert.equal(await back(), true);
  assert.equal(await isOpen(), false);
});

test('a list opens in the place of the menu, shows what is chosen, and leads back to the same place', async () => {
  await write('Hello');
  await chooseAll();
  await openMenu('home');
  await use('font');
  assert.equal(await page.locator('#menu [aria-pressed=true]').innerText(), 'Calibri');
  await back();
  assert.ok(await inMenu('font').isVisible());
  await use('font', 'font-Arial');
  assert.equal(await valueOf('font'), 'Arial');
});

test('a number goes up and down in steps, can be typed, and stays within its bounds', async () => {
  await write('Hello');
  await chooseAll();
  await openMenu('home');
  assert.equal(await valueOf('size'), '11');
  await more('size').tap();
  await phone.wait(200);
  assert.equal(await valueOf('size'), '12');
  await enter('size', '20,5');
  assert.equal(await valueOf('size'), '20.5');
  await less('size').tap();
  await phone.wait(200);
  assert.equal(await valueOf('size'), '20');
  await enter('size', '१४');
  assert.equal(await valueOf('size'), '14');
  await enter('size', 'abc');
  assert.equal(await valueOf('size'), '14');
  await enter('size', '9999');
  assert.equal(await valueOf('size'), '300');
  assert.equal(await more('size').getAttribute('aria-disabled'), 'true');
  assert.equal(await chosen(), 'Hello');
});

test('everything in the menus has a name and is big enough for a finger, also with the largest letters', async () => {
  await write('बड़ा');
  await tap('menu');
  for (const tab of await page.locator('#menu [role=tab]').all()) {
    await tab.tap();
    const name = await tab.innerText();
    assert.deepEqual((await phone.controls()).filter(({ name, width, height }) => !name || width < 47.5 || height < 47.5), [], name);
    await phone.enlargeLetters(2);
    assert.deepEqual(await phone.tooTight(), [], name);
    await phone.enlargeLetters(0.5);
  }
});
