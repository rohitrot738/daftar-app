// A document that others have written in Word, with comments and recorded changes.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { inMenu, message, newPhoneForEachTest, openMenu, page, phone, use, valueOf } from '../support/app.mjs';
import { chosenText, isOn } from '../support/menu-word.mjs';
import { linesOf as words, open as openHere, saved, tapOn } from '../support/opened-word.mjs';

newPhoneForEachTest();

const open = (menu, file = 'reviewed.docx') => openHere(file, menu);

test('its comments, with the names and the times of their writers', async () => {
  await open('review');
  assert.equal(await valueOf('comments'), '2');
  await use('comments');
  const [first, second] = await words('comment-');
  assert.match(first[0], /^राम, 5 जन.* 2026, 10:30/);
  assert.equal(first[1], 'क्या यह ठीक है?');
  assert.deepEqual([second[1], second[2]], ['यह हो गया', 'हल']);
  await use('comment-0');
  assert.deepEqual((await words('said-')).map(([, text]) => text), ['क्या यह ठीक है?', 'हाँ, ठीक है']);
});

test('a comment is reached by a tap on its text, and all of them can go', async () => {
  await open();
  await tapOn('एक बात');
  await page.locator('.popup [data-tool=comment]').tap();
  assert.match(await page.locator('#menu .note').first().innerText(), /एक बात/);
  await page.locator('#menu').getByRole('button', { name: 'वापस' }).tap();
  await openMenu('review');
  await use('commentsRemove');
  const { names, xml } = await saved();
  assert.doesNotMatch(xml('word/document.xml'), /comment/i);
  assert.ok(!names.includes('word/comments.xml') || !/<w:comment /.test(xml('word/comments.xml')));
});

const CHANGES = ['हटाया: सौ', 'जोड़ा: हज़ार', 'अक्षर: मोटा', 'पैराग्राफ़: बाएँ, बीच में या दाएँ', 'जोड़ा: नया पैराग्राफ़'];

test('its changes, in the order of the text', async () => {
  await open('review');
  assert.equal(await isOn('tracking'), false);
  await use('changes');
  assert.deepEqual((await words('change-')).map(([, text]) => text), CHANGES);
  assert.match((await words('change-'))[0][0], /^राम, 5 जन.* 2026, 10:30/);
  await use('change-4');
  await use('changeAccept');
  assert.equal(await page.locator('#menu .note').first().innerText(), CHANGES[0], 'after the last one comes the first');
  await use('changeReject', 'changeAccept');
  assert.equal(await chosenText(), 'मोटा');
  await use('changeReject', 'changeAccept');
  const xml = (await saved()).xml('word/document.xml');
  assert.doesNotMatch(xml, /<w:(ins|del|rPrChange|pPrChange)[ >]/);
  assert.doesNotMatch(xml, /<w:b\s*\/>/, 'the bold letters are as they were');
  assert.match(xml, /<w:jc\s+w:val="center"/);
  assert.match(xml.replace(/<[^>]*>/g, ''), /दाम सौहज़ार रुपये|दाम सौ हज़ार रुपये/);
});

test('it is saved as it was after it has been seen without its changes', async () => {
  await open('review');
  await use('changesShown', 'shown-final');
  assert.match(await page.evaluate(() => { const { editor } = window.Asc; editor.asc_EditSelectAll(); return editor.asc_GetSelectedText(); }), /दाम हज़ार रुपये/);
  await inMenu('tracking').tap({ force: true });
  await message('सिर्फ़ देखने के लिए');
  await page.evaluate(() => window.Daftar.markUnsaved(window.Asc.editor));
  const xml = (await saved()).xml('word/document.xml');
  for (const tag of ['ins', 'del', 'rPrChange', 'pPrChange']) assert.match(xml, new RegExp(`<w:${tag}[ >]`), tag);
  await phone.wait(300);
  assert.match(await page.locator('#status').innerText(), /^सेव है, सिर्फ़ देखने के लिए$/);
});

const RARE = [
  ['जोड़ा: मसौदा', 'मसौदा'], ['यहाँ से गया: चला वाक्य।', 'चला वाक्य।'], ['यहाँ आया: चला वाक्य।', 'चला वाक्य।'], ['जोड़ा: दूध', 'दूध'], ['हटाया: चीनी', 'चीनी'],
  ['टेबल का रूप बदला', 'चाय\r\nदूध\r\nचीनी'], ['टेबल में पंक्तियाँ जोड़ीं', 'दूध'], ['टेबल से पंक्तियाँ हटाईं', 'चीनी'],
];
test('what has moved, rows of a table and a change in the header are found and chosen', async () => {
  await open('review', 'moved.docx');
  await use('changes');
  assert.deepEqual((await words('change-')).map(([, text]) => text), RARE.map(([text]) => text));
  await use('change-0');
  for (const [i, [text, chosen]] of RARE.entries()) {
    if (i) await use('changeNext');
    assert.equal(await page.locator('#menu .note').first().innerText(), text);
    assert.equal(await chosenText(), chosen, text);
  }
});

async function decide(way, isThere, isGone) {
  await open('review', 'moved.docx');
  await use('changes', 'change-1');
  for (let i = 0; i < RARE.length && await inMenu(way).count(); i++) await use(way);
  assert.equal(await page.locator('#menu .note').first().innerText(), 'अब कोई बदलाव बाक़ी नहीं है।');
  const { names, xml } = await saved(), all = names.filter((part) => /^word\/(document|header\d*)\.xml$/.test(part)).map(xml).join('');
  assert.doesNotMatch(all, /<w:(ins|del|moveFrom|moveTo|tblPrChange|trPrChange|moveFromRangeStart|moveToRangeStart)[ >]/);
  const text = all.replace(/<\/w:p>/g, '|').replace(/<[^>]*>/g, '');
  for (const part of isThere) assert.ok(text.includes(part), `${part} is missing: ${text}`);
  for (const part of isGone) assert.ok(!text.includes(part), `${part} is there: ${text}`);
}
test('those are accepted one after the other', () => decide('changeAccept', ['मसौदा', 'पहले। ', 'बाद में। चला वाक्य।', 'दूध'], ['पहले। चला', 'चीनी']));
test('those are rejected one after the other', () => decide('changeReject', ['पहले। चला वाक्य।', 'चीनी'], ['मसौदा', 'में। चला', 'दूध']));

test('they are still in the file when somebody else saves it', async () => {
  await open('home', 'moved.docx');
  await use('selectAll', 'bold');
  const { names, xml } = await saved(), whole = xml('word/document.xml');
  for (const tag of ['moveFrom', 'moveTo', 'moveFromRangeStart', 'moveToRangeEnd', 'tblPrChange', 'ins', 'del']) assert.match(whole, new RegExp(`<w:${tag}[ >]`), tag);
  assert.match(whole, /<w:trPr>.*?<w:ins .*?<\/w:trPr>/s);
  assert.match(names.filter((part) => part.includes('header')).map(xml).join(''), /<w:ins [^>]*>.*मसौदा/s);
});

test('a change is reached by a tap on its text', async () => {
  await open();
  await tapOn('हज़ार');
  await page.locator('.popup [data-tool=change]').tap();
  assert.equal(await page.locator('#menu .note').first().innerText(), 'जोड़ा: हज़ार');
  await use('changeAccept');
  assert.match(await page.locator('#menu .note').first().innerText(), /^अक्षर/);
});
