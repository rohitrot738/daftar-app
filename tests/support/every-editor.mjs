// What must work in all three editors.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { at, back, button, dialog, endApp, FILE, isHome, newPhoneForEachTest, page, phone, ready, save, saved, says, shown, start, startNew, status, write } from './app.mjs';

/** @param {'word'|'cell'|'slide'} type */
export function everyEditor(type) {
  const title = FILE[type].split('.')[0];
  newPhoneForEachTest();

  test('new → Hindi text → saved → listed → opens with the same text', async () => {
    await startNew(type);
    assert.equal(await status(), 'नई फ़ाइल');
    await write(type, 'नमस्ते दुनिया');
    if (type !== 'cell') await says('सेव नहीं हुई'); // a cell counts when it is finished
    assert.equal(await save(type), 'नमस्ते दुनिया');
    assert.equal(await back(), true);
    await isHome();
    await page.locator('#recents').getByRole('link', { name: FILE[type] }).tap();
    await ready();
    assert.equal(await page.locator('#name').innerText(), title);
    await start[type]();
    await phone.wait();
    assert.equal(await shown(type), 'नमस्ते दुनिया');
  });

  test('the phone ends the app while someone types, the work is still there', async () => {
    await startNew(type);
    await write(type, 'अधूरी बात');
    await endApp();
    await page.locator('#drafts').getByRole('link', { name: title }).tap();
    await ready();
    assert.equal(await status(), 'सेव नहीं हुई');
    assert.equal(await save(type), 'अधूरी बात');
  });

  test('with the largest letters of Android every text still has its place, in both languages', async () => {
    for (const language of ['hi', 'en']) {
      await page.goto('/');
      if (language === 'en') await button('English').tap();
      await startNew(type);
      assert.deepEqual(await phone.tooTight(), [], language);
      await phone.enlargeLetters(2);
      assert.deepEqual(await phone.tooTight(), [], `${language}, large`);
      await write(type, 'नमस्ते दुनिया, आज इतना ही'); // longer than the line above the cells of a sheet
      await page.locator('[data-tool=size]').tap(); // its choices are on a strip of their own
      assert.deepEqual(await phone.tooTight(), [], `${language}, sizes`);
      await page.locator('#file').tap();
      await dialog().waitFor();
      assert.deepEqual(await phone.tooTight(), [], `${language}, file`);
    }
  });

  test('keys pressed in one of our dialogs do not reach the document', async () => {
    await startNew(type);
    await write(type, 'एक');
    await button('वापस').tap();
    await dialog().waitFor();
    await page.keyboard.type('xyz');
    await button('काम जारी रखें').focus();
    await page.keyboard.press('Enter');
    await dialog().waitFor({ state: 'detached' });
    await phone.wait();
    assert.equal(await shown(type), 'एक');
  });

  test('undo and redo, and they are off when there is nothing to do', async () => {
    const undo = button('पहले जैसा करें'), redo = button('फिर से करें');
    const isOff = async () => [await undo.getAttribute('aria-disabled'), await redo.getAttribute('aria-disabled')];
    await startNew(type);
    assert.deepEqual(await isOff(), ['true', 'true']);
    await write(type, 'एक');
    if (type === 'cell') { await page.keyboard.press('Enter'); await phone.tap(...await at(-150, 28)); }
    await phone.wait();
    assert.deepEqual(await isOff(), ['false', 'true']);
    for (let i = 0; i < 9 && (await isOff())[0] === 'false'; i++) { await undo.tap(); await phone.wait(100); }
    assert.deepEqual(await isOff(), ['true', 'false']);
    assert.equal(await status(), 'नई फ़ाइल');
    for (let i = 0; i < 9 && (await isOff())[1] === 'false'; i++) { await redo.tap(); await phone.wait(100); }
    assert.equal(await shown(type), 'एक');
  });
}

/** In a document and on a slide: the keyboard still underlines a word when a button is tapped. */
export function openWord(type) {
  test('a word that is still underlined is saved, and can be finished after that', async () => {
    await startNew(type);
    await write(type, 'एक ');
    await phone.compose('बा');
    assert.equal(await save(type), 'एक बा');
    await phone.compose('त');
    await phone.insert('त');
    await says('सेव नहीं हुई');
    assert.equal(await shown(type), 'एक बात');
  });

  test('undo in the middle of a word, and typing goes on from there', async () => {
    await startNew(type);
    await write(type, 'एक ');
    await phone.compose('बा');
    await button('पहले जैसा करें').tap();
    await phone.wait();
    const left = await save(type);
    assert.doesNotMatch(left, /बा/);
    await phone.type('दो');
    assert.equal(await save(type), `${left}दो`);
  });
}
