// The list of all drawings, in which each has a name and can be hidden: the same in all three editors. What comes of it is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, inMenu, message, openMenu, page, phone, use, valueOf } from './app.mjs';
import { isOff, isOn, undo } from './menu-word.mjs';
import { findPicture } from './picture.mjs';

const BLUE = [0x44, 0x72, 0xc4]; // of a new shape
const redo = async () => { await button('फिर से करें').tap(); await phone.wait(150); };

/**
 * @param {object} the
 * @param {() => Promise<void>} the.two  makes two shapes that do not touch; the second is chosen, and its menu is open
 * @param {number} the.first  its number in the list
 * @param {number} the.second
 * @param {() => Promise<string>} the.xml  the part of the saved file that they are in
 * @param {string} the.tag  the element that holds their names, like 'p:cNvPr'
 */
export function listsDrawings({ two, first, second, xml, tag }) {
  /** What the file says of the two, in its order. */
  const named = async () => [...(await xml()).matchAll(new RegExp(`<${tag}\\s[^>]*>`, 'g'))].map(([one]) => ({ name: one.match(/\sname="([^"]*)"/)?.[1] ?? '', isHidden: /\shidden="(1|true)"/.test(one) })).slice(-2);
  const line = (number) => inMenu(`drawing-${number}`).innerText();

  test('a drawing gets a name, and the list shows it', async () => {
    await two();
    await use('drawingsList');
    assert.deepEqual(await phone.tooTight(), []);
    await enter('drawingName', 'डिब्बा');
    assert.deepEqual((await named()).map(({ name }) => name).filter((name) => name === 'डिब्बा'), ['डिब्बा']);
    assert.match(await line(second), /डिब्बा/);
    assert.doesNotMatch(await line(first), /डिब्बा/);
    await undo();
    assert.ok((await named()).every(({ name }) => name !== 'डिब्बा'));
    assert.doesNotMatch(await line(second), /डिब्बा/);
    await use(`drawing-${first}`); // two of them have no name together
    assert.equal(await inMenu('drawingName').locator('input').isDisabled(), true);
  });

  test('drawings are hidden, and shown again', async () => {
    await two();
    await use('drawingsList');
    assert.equal(await isOn('drawingSeen'), true);
    await use('drawingSeen');
    assert.equal(await isOn('drawingSeen'), false);
    assert.deepEqual((await named()).map(({ isHidden }) => isHidden).sort(), [false, true]);
    assert.match(await line(second), /छिपी हुई/);
    await use(`drawing-${first}`);
    assert.equal(await isOn('drawingSeen'), false); // one of them is not seen
    await use('drawingSeen');
    assert.deepEqual((await named()).map(({ isHidden }) => isHidden), [false, false]);
    assert.ok(await findPicture(page, BLUE));
    await use('drawingSeen');
    assert.deepEqual((await named()).map(({ isHidden }) => isHidden), [true, true]);
    assert.equal(await findPicture(page, BLUE), null);
    await undo();
    assert.ok(await findPicture(page, BLUE));
    assert.deepEqual((await named()).map(({ isHidden }) => isHidden), [false, false]);
    await redo();
    assert.equal(await findPicture(page, BLUE), null);
  });

  test('what is hidden is found again in the menu "home"', async () => {
    await two();
    await use('drawingsList', `drawing-${first}`, 'drawingSeen');
    await page.evaluate(() => window.Daftar.chooseDrawings(window.Asc.editor, []));
    await back();
    await openMenu('home');
    await use('drawingsList');
    assert.equal(await isOff('drawingSeen'), true);
    await inMenu('drawingSeen').tap({ force: true });
    await message('सूची में');
    await use(`drawing-${second}`);
    assert.equal(await isOn('drawingSeen'), false);
    await use('drawingSeen');
    assert.equal(await isOn('drawingSeen'), true); // and the list is still open
    assert.deepEqual((await named()).map(({ isHidden }) => isHidden).sort(), [false, true]);
    assert.ok(await findPicture(page, BLUE));
  });
}
