// What the keyboard of a phone does besides adding letters, in every place that text is written in.
import assert from 'node:assert/strict';
import { after, test } from 'node:test';
import { paragraphs, sheetShapeText, slideText } from '../support/office.mjs';
import { openEditor } from '../support/editor.mjs';

// begin: goes to the text the first time. next: the keys to an empty place. written: the text there, without moving the caret.
const places = {
  'in a document': {
    type: 'word',
    begin: (editor) => editor.tap(150, 200),
    next: ['Control+a', 'Backspace'],
    newLine: 'Enter',
    written: async (editor) => paragraphs(await editor.save()).map(({ text }) => text).join('\n'),
  },
  'on a slide': {
    type: 'slide',
    begin: (editor) => editor.doubleTap(206, 470), // the subtitle
    next: ['Control+a', 'Backspace'],
    newLine: 'Enter',
    written: async (editor) => slideText(await editor.save())[0].slice(1).join('\n'),
  },
  'in a cell': {
    type: 'cell',
    begin: (editor) => editor.doubleTap(90, 70),
    next: ['Enter'],
    newLine: 'Alt+Enter',
    written: (editor) => editor.page.inputValue('#formula'),
  },
  'in a shape on a sheet': {
    type: 'cell',
    begin: (editor) => editor.page.evaluate(() => { window.engine.api.asc_addTextArt(0); window.engine.focusText(); }),
    next: ['Control+a', 'Backspace'],
    newLine: 'Enter',
    written: async (editor) => sheetShapeText(await editor.save()).join('\n'),
  },
};

/** The keyboard chooses the signs from so many to so many before the caret. */
const choose = (editor, from, to) => editor.page.evaluate(([from, to]) => {
  const field = document.activeElement, caret = field.selectionStart;
  field.setSelectionRange(caret - from, caret - to);
}, [from, to]);

/** What the keyboard finds in front of the caret and behind it, up to the next line. */
const seen = (editor) => editor.page.evaluate(() => {
  const { value, selectionStart: caret } = document.activeElement;
  return [value.slice(0, caret).split('\n').at(-1), value.slice(caret).split('\n')[0]];
});

const cases = {
  async 'a finished word is taken back and shortened'(editor, written) {
    await editor.type('hello');
    await editor.compose('hell', 5);
    await editor.insert('hell');
    assert.equal(await written(), 'hell');
  },
  async 'a finished word is taken back and made longer'(editor, written) {
    await editor.type('नम');
    await editor.compose('नमस्ते', 2);
    await editor.insert('नमस्ते');
    assert.equal(await written(), 'नमस्ते');
  },
  async 'autocorrect replaces a word, and backspace brings back what was typed'(editor, written) {
    await editor.type('say teh');
    await editor.compose('the', 3);
    await editor.insert('the');
    await editor.insert(' ');
    assert.equal(await written(), 'say the ');
    await editor.remove(4);
    await editor.insert('teh');
    assert.equal(await written(), 'say teh');
  },
  async 'the word that the caret is in is corrected'(editor, written) {
    await editor.type('say helo now');
    await editor.moveBack(6); // he|lo
    await editor.compose('helo', 2, 2);
    assert.equal(await written(), 'say helo now');
    await editor.compose('help');
    await editor.insert('help');
    assert.equal(await written(), 'say help now');
    await editor.remove(1);
    await editor.type('lo');
    assert.equal(await written(), 'say hello now');
  },
  async 'two spaces make a full stop'(editor, written) {
    await editor.type('the ');
    await editor.remove(1);
    await editor.insert('। ');
    assert.equal(await written(), 'the। ');
  },
  async 'the backspace key removes one sign after the other'(editor, written) {
    await editor.type('क्या ');
    for (let i = 0; i < 2; i++) await editor.page.keyboard.press('Backspace');
    assert.equal(await written(), 'क्य');
    await editor.compose('हाँ');
    await editor.page.keyboard.press('Backspace');
    await editor.insert('हा');
    assert.equal(await written(), 'क्यहा');
  },
  // Chrome 103 does so while a button has the focus.
  async 'the caret stays where it was when the browser has forgotten it'(editor, written) {
    await editor.type('राम ');
    await editor.page.evaluate(async () => {
      const field = document.activeElement;
      field.blur();
      field.setSelectionRange(0, 0);
      await new Promise((resolve) => setTimeout(resolve, 100));
      window.engine.focusText();
      await new Promise((resolve) => setTimeout(resolve, 100));
    });
    await editor.type('और श्याम');
    assert.equal(await written(), 'राम और श्याम');
  },
  async 'the keyboard may begin a word with a vowel sign that belongs to the letter in front of it'(editor, written) {
    await editor.type('क्या ');
    for (let i = 0; i < 2; i++) await editor.page.keyboard.press('Backspace');
    await editor.compose('ो');
    await editor.compose('ों');
    await editor.insert('ों ');
    await editor.type('हुआ');
    assert.equal(await written(), 'क्यों हुआ');
    for (let i = 0; i < 3; i++) await editor.remove(1);
    assert.equal(await written(), 'क्यों');
    await editor.type(' सब');
    await editor.moveBack(3);
    for (let i = 0; i < 2; i++) await editor.page.keyboard.press('Backspace');
    await editor.compose('ा');
    await editor.compose('ाँ');
    await editor.insert('ाँ');
    await editor.type('?');
    assert.equal(await written(), 'क्याँ? सब');
  },
  async 'letters are removed without a key, one after the other'(editor, written) {
    await editor.type('क्यों हुआ');
    for (let i = 0; i < 3; i++) await editor.remove(1);
    assert.equal(await written(), 'क्यों');
    await editor.type(' नहीं');
    assert.equal(await written(), 'क्यों नहीं');
  },
  async 'text is removed that was there before, and after undo'(editor, written) {
    await editor.type('नया ');
    await editor.compose('बरतन');
    await editor.page.evaluate(() => window.engine.finishWord()); // the keyboard begins anew
    await editor.remove(1);
    assert.equal(await written(), 'नया बरत');
    await editor.remove(2);
    assert.equal(await written(), 'नया ब');
    await editor.insert('त');
    await editor.page.evaluate(() => window.engine.undo());
    await editor.remove(1);
    assert.equal(await written(), 'नया ');
  },
  async 'chosen text goes at once'(editor, written) {
    await editor.type('एक दो');
    await editor.page.evaluate(() => window.engine.selectWord());
    await editor.remove(1);
    assert.equal(await written(), 'एक ');
  },
  async 'the caret is moved without a key'(editor, written) {
    await editor.type('one two ');
    await editor.moveBack(3);
    await editor.type('x');
    await editor.moveBack(2);
    await editor.type('y');
    assert.equal(await written(), 'one ytxwo ');
  },
  async 'what the keyboard has chosen goes with the next key or word'(editor, written) {
    await editor.type('एक दो तीन');
    await choose(editor, 3, 0); // as a finger does that slides away from the backspace key
    await editor.page.keyboard.press('Backspace');
    assert.equal(await written(), 'एक दो ');
    await choose(editor, 4, 1);
    await editor.type('चार');
    assert.equal(await written(), 'एकचार ');
  },
  async 'after a button the keyboard begins anew'(editor, written) {
    await editor.type('एक दो');
    await editor.page.evaluate(() => { window.engine.finishWord(); window.engine.api.asc_EditSelectAll(); });
    await editor.insert('तिन');
    await editor.remove(4);
    await editor.insert('तीन');
    assert.equal(await written(), 'तीन');
  },
  async 'the keyboard sees the text around the caret, so that it knows the word there'(editor, written, { newLine }) {
    await editor.type('यह');
    await editor.page.keyboard.press(newLine);
    await editor.type('one two three');
    await editor.page.evaluate(() => window.engine.finishWord());
    await editor.wait(500);
    assert.deepEqual(await seen(editor), ['one two three', '']);
    await editor.moveBack(8);
    await editor.wait(500);
    assert.deepEqual(await seen(editor), ['one t', 'wo three']);
    await editor.compose('तीन', 1, 2);
    await editor.insert('तीन');
    assert.equal(await written(), 'यह\none तीन three');
    await editor.page.evaluate(() => { window.engine.finishWord(); window.engine.selectWord(); });
    await editor.wait(500);
    assert.deepEqual(await seen(editor), ['', '']);
    await editor.insert('क्या');
    await editor.wait(500);
    assert.deepEqual(await seen(editor), ['one क्या', ' three']);
    await editor.remove(1);
    assert.equal(await written(), 'यह\none  three');
  },
  async 'the keyboard may begin a sentence with a capital letter, and corrects words, but not in a sheet of names and codes'(editor, written, { type }) {
    const asked = await editor.page.evaluate(() => ['autocapitalize', 'autocorrect'].map((name) => document.activeElement.getAttribute(name)));
    assert.deepEqual(asked, ['sentences', type === 'cell' ? 'off' : 'on']);
  },
  async 'signs whose font is not loaded yet'(editor, written) {
    await editor.compose('ठीक');
    await editor.compose('ठीक✓');
    await editor.insert('ठीक✓');
    await editor.insert(' ☎ हाँ');
    await editor.wait(500);
    assert.equal(await written(), 'ठीक✓ ☎ हाँ');
  },
  async 'a word is typed over all lines, which the keyboard has chosen'(editor, written, { newLine }) {
    await editor.type('एक ');
    await editor.page.keyboard.press(newLine);
    await editor.type('दो');
    assert.equal(await written(), 'एक \nदो');
    await editor.page.evaluate(() => document.activeElement.select());
    await editor.wait(50);
    await editor.type('नया');
    assert.equal(await written(), 'नया');
  },
};

for (const [name, place] of Object.entries(places)) {
  let editor;
  after(() => editor?.close());
  for (const [what, run] of Object.entries(cases)) {
    test(`${name}: ${what}`, async () => {
      if (editor) {
        for (const key of place.next) await editor.page.keyboard.press(key);
      } else {
        editor = await openEditor(place.type);
        await place.begin(editor);
      }
      await editor.wait();
      await run(editor, () => place.written(editor), place);
      assert.deepEqual(editor.problems, []);
    });
  }
}
