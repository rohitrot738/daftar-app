// The menu "review" of a presentation. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, fill, inMenu, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { attribute, file, isOff, isOn, pick, saved, slides, undo, write } from '../support/menu-slide.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('slide');

/** Slides with a title each, and the menu open. The last slide is the open one. */
async function deck(...titles) {
  await write(null, titles[0]);
  for (const title of titles.slice(1)) {
    await tap('addSlide');
    await phone.wait();
    await phone.type(title);
  }
  await openMenu('review');
}
const goTo = (place) => page.evaluate((place) => window.Asc.editor.goToPage(place), place);
const openSlide = () => page.evaluate(() => window.Daftar.slides(window.Asc.editor).findIndex((slide) => slide.isChosen));
/** The texts of all comments in the file, with the names of the slides that have them. */
async function comments() {
  const { names, xml } = unzip(await file());
  const targets = (name) => (names.includes(name) ? [...xml(name).matchAll(/Target="([^"]*comment[^"]*\.xml)"/gi)].map(([, target]) => target.split('/').at(-1)) : []);
  return Object.fromEntries(names.filter((name) => /slides\/slide\d+\.xml$/.test(name)).sort().map((name, i) => [i + 1, targets(name.replace('slides/', 'slides/_rels/') + '.rels')
    .flatMap((target) => [...xml(names.find((name) => name.endsWith(`/${target}`))).matchAll(/<p:text>([^<]*)/g)].map(([, text]) => text))]).filter(([, texts]) => texts.length));
}
async function comment(text) {
  await use('commentNew');
  await fill('commentText', text);
  if (await inMenu('writerName').count()) await fill('writerName', 'राम कुमार');
  await use('commentMake');
}

test('a comment on a slide, an answer to it, other words, and done', async () => {
  await deck('एक');
  assert.equal(await isOff('comments'), true);
  await comment('यह शीर्षक बदलो');
  assert.equal(await valueOf('comments'), '1');
  assert.deepEqual(await comments(), { 1: ['यह शीर्षक बदलो'] });
  assert.match(unzip(await file()).xml('ppt/commentAuthors.xml'), /name="राम कुमार"/);
  await use('comments', 'comment-0');
  await fill('answerText', 'बदल दिया');
  await use('answerMake');
  await use('said-0');
  await fill('saidText', 'यह शीर्षक छोटा करो');
  await use('saidChange');
  assert.equal(await isOn('commentDone'), false);
  await use('commentDone');
  assert.equal(await isOn('commentDone'), true);
  assert.deepEqual(await comments(), { 1: ['यह शीर्षक छोटा करो', 'बदल दिया'] });
  await use('said-1', 'saidRemove');
  assert.deepEqual(await comments(), { 1: ['यह शीर्षक छोटा करो'] });
  await use('commentRemove');
  assert.deepEqual(await comments(), {});
  await undo();
  assert.deepEqual(await comments(), { 1: ['यह शीर्षक छोटा करो'] });
});

test('from comment to comment, over all slides', async () => {
  await deck('एक', 'दो', 'तीन');
  await comment('तीसरी पर');
  await goTo(0);
  await comment('पहली पर');
  assert.deepEqual(await comments(), { 1: ['पहली पर'], 3: ['तीसरी पर'] });
  await use('commentNext');
  const first = () => inMenu('said-0').innerText();
  assert.match(await first(), /पहली पर/);
  await use('commentNext');
  assert.match(await first(), /तीसरी पर/);
  assert.equal(await openSlide(), 2);
  await use('commentPrevious');
  assert.match(await first(), /पहली पर/);
  assert.equal(await openSlide(), 0);
  await back();
  await use('commentPrevious');
  assert.match(await first(), /तीसरी पर/);
  await back();
  await use('commentsDone', 'commentsRemove');
  assert.deepEqual(await comments(), {});
  assert.equal(await isOff('commentsRemove'), true);
  await undo();
  assert.equal(await valueOf('comments'), '2');
});

test('the sign of a comment on the slide opens its page', async () => {
  await deck('एक');
  await comment('यहाँ देखो');
  await back();
  await phone.wait();
  await page.evaluate(() => { // where the right end of the sign is as long as no menu is open. The engine opens its page then, too
    const api = window.Asc.editor;
    api.asc_registerCallback('asc_onShowComment', (ids, x, y) => { window.testSign = [x, y]; });
    api.asc_showComment(window.Daftar.comments(api)[0].id);
  });
  await inMenu('said-0').waitFor();
  await back();
  await phone.wait();
  assert.equal(await inMenu('said-0').count(), 0);
  const { x, y } = await page.locator('#holder').boundingBox(), [right, middle] = await page.evaluate(() => window.testSign);
  await phone.tap(x + right - 8, y + middle);
  await inMenu('said-0').waitFor();
  assert.match(await inMenu('said-0').innerText(), /यहाँ देखो/);
});

test('the language of the text', async () => {
  await write(null, 'नमस्ते');
  await page.evaluate(() => window.Asc.editor.asc_EditSelectAll());
  await openMenu('review');
  await pick('language', 'language-1102');
  assert.equal(attribute(await saved(), 'a:rPr', 'lang'), 'mr-IN');
  assert.match(await valueOf('language'), /मराठी/);
});

test('the name of the writer', async () => {
  await deck('एक');
  await fill('writerName', 'सीता');
  await page.keyboard.press('Enter');
  await comment('मेरी राय');
  assert.match(unzip(await file()).xml('ppt/commentAuthors.xml'), /name="सीता"/);
  assert.equal((await slides()).length, 1);
});

test('nothing in the menu is without a test', async () => {
  await deck('एक');
  assert.deepEqual(await untested('#menu'), []);
});
