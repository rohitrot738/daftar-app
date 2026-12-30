// The menu "review" of a document. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, choose, enter, fill, inMenu, menu, message, offers, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { chooseAll, chosenText, file, isOff, isOn, near, pick, saved, undo, write as writeIn } from '../support/menu-word.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('word');

const write = (...lines) => writeIn('review', ...lines);
const lines = (id) => page.locator(`#menu [data-tool^="${id}"]`);
const words = (id) => lines(id).evaluateAll((all) => all.map(({ innerText }) => innerText.split(/\n+/)));

// ---- comments ----

/** The comments of the saved file: {id, by, short, text, answers to, done}. */
async function comments() {
  const { names, xml } = unzip(await file());
  if (!names.includes('word/comments.xml')) return [];
  const more = names.includes('word/commentsExtended.xml') ? [...xml('word/commentsExtended.xml').matchAll(/<w15:commentEx [^>]*>/g)].map(([tag]) => tag) : [];
  const attribute = (tag, name) => tag?.match(new RegExp(`${name}="([^"]*)"`))?.[1];
  const all = [...xml('word/comments.xml').matchAll(/(<w:comment [^>]*>)(.*?)<\/w:comment>/gs)].map(([, tag, inside]) => ({
    id: attribute(tag, 'w:id'), by: attribute(tag, 'w:author'), short: attribute(tag, 'w:initials'), paragraph: attribute(inside.match(/<w:p [^>]*>/g)?.at(-1), 'w14:paraId'),
    text: [...inside.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([one]) => [...one.matchAll(/<w:t[^>]*>([^<]*)/g)].map(([, text]) => text).join('')).join('|'),
  }));
  return all.map(({ paragraph, ...one }) => {
    const its = more.find((tag) => attribute(tag, 'w15:paraId') === paragraph), above = attribute(its, 'w15:paraIdParent');
    return { ...one, to: above && all.find((other) => other.paragraph === above)?.id, done: attribute(its, 'w15:done') === '1' };
  });
}
/** What the only comment is about. */
async function commentedText() {
  const xml = await saved();
  return [...xml.slice(xml.indexOf('<w:commentRangeStart'), xml.indexOf('<w:commentRangeEnd')).matchAll(/<w:t[ >][^<]*/g)].map(([text]) => text.replace(/^[^>]*>/, '')).join('').trim();
}
const texts = async () => (await comments()).map(({ text }) => text);
/** Writes a comment on what is chosen. */
async function comment(text) {
  await use('commentNew');
  await fill('commentText', text);
  await use('commentMake');
  await phone.wait(150);
}
/** Lines with a comment on each of them. */
async function commented(...all) {
  await write(...all);
  for (const [i, text] of all.entries()) {
    await page.evaluate(({ text }) => { window.Daftar.find(window.Asc.editor, text, { matchCase: false, whole: false, replace: false }, 1, () => {}); window.Asc.editor.asc_endFindText(); }, { text });
    await comment(`${text} पर`);
    assert.equal(await lines('comment-').count(), 0, `the menu is back after comment ${i + 1}`);
  }
}

test('nobody has to give a name', async () => {
  await write('एक');
  await comment('बिना नाम');
  assert.deepEqual((await comments()).map(({ by, text }) => [by, text]), [['लेखक', 'बिना नाम']]);
});

test('a comment on what is chosen has the name that the person gives once', async () => {
  await write('एक दो');
  await chooseAll();
  await use('commentNew');
  assert.equal(await isOff('commentMake'), true);
  await inMenu('commentMake').tap({ force: true });
  await message('पहले टिप्पणी लिखें।');
  await fill('commentText', 'यह ठीक है?\nहाँ');
  await fill('writerName', 'राम शर्मा');
  await use('commentMake');
  const [{ id, ...one }, ...others] = await comments();
  assert.deepEqual([one, others.length], [{ by: 'राम शर्मा', short: 'राश', text: 'यह ठीक है?|हाँ', to: undefined, done: false }, 0]);
  assert.equal(id, '0');
  assert.equal(await commentedText(), 'एक दो');
  await chooseAll();
  await use('commentNew');
  assert.equal(await inMenu('writerName').count(), 0, 'the name is known');
  await fill('commentText', 'और एक');
  await use('commentMake');
  assert.deepEqual((await comments()).map(({ by }) => by), ['राम शर्मा', 'राम शर्मा']);
});

test('the name can be another one from now on', async () => {
  await write('एक');
  await enter('writerName', 'राम');
  assert.equal(await valueOf('writerName'), 'राम');
  await enter('writerName', 'सीता');
  await chooseAll();
  await comment('मेरी');
  assert.deepEqual((await comments()).map(({ by, short }) => [by, short]), [['सीता', 'सी']]);
});

test('without anything chosen the comment is about the word at the caret', async () => {
  await write('एक दो तीन');
  await comment('किस पर');
  assert.equal(await commentedText(), 'तीन');
});

test('all comments in the order of the text, and a tap goes to the place of one', async () => {
  await write('');
  await enter('writerName', 'सीता');
  await commented('एक', 'दो', 'तीन');
  assert.equal(await valueOf('comments'), '3');
  await use('comments');
  assert.deepEqual((await words('comment-')).map(([, text]) => text), ['एक पर', 'दो पर', 'तीन पर']);
  assert.match((await words('comment-'))[0][0], /^सीता/);
  await use('comment-1');
  assert.match(await page.locator('#menu .note').first().innerText(), /दो/);
  await back();
  assert.equal(await lines('comment-').count(), 3);
  await button('मेनू बंद करें').tap();
  await phone.type('!');
  assert.match(await saved(), /<w:commentRangeStart[^>]*>(?:(?!<w:p[ >]).)*!(?:(?!<w:p[ >]).)*दो|!(?:(?!<w:p[ >]).)*<w:commentRangeStart[^>]*>(?:(?!<w:p[ >]).)*दो/s, 'the caret is where the comment begins');
});

test('from one comment to the next and to the one before', async () => {
  await commented('एक', 'दो', 'तीन');
  await phone.wait(100);
  await page.evaluate(() => window.Asc.editor.asc_EditSelectAll());
  await use('commentNext');
  const about = async () => (await page.locator('#menu .note').first().innerText()).match(/एक|दो|तीन/)[0];
  assert.equal(await about(), 'एक', 'after the last one comes the first one');
  await use('commentNext');
  assert.equal(await about(), 'दो');
  await use('commentPrevious');
  assert.equal(await about(), 'एक');
  await use('commentPrevious');
  assert.equal(await about(), 'तीन');
});

test('an answer, and the comment is done', async () => {
  await commented('एक');
  await use('comments', 'comment-0');
  assert.equal(await isOff('answerMake'), true);
  await fill('answerText', 'ठीक है');
  await use('answerMake');
  assert.deepEqual((await words('said-')).map(([, text]) => text), ['एक पर', 'ठीक है']);
  assert.equal(await valueOf('answerText'), '', 'ready for the next one');
  await use('commentDone');
  assert.equal(await isOn('commentDone'), true);
  const [first, answer] = await comments();
  assert.deepEqual([first.done, answer.to, answer.text], [true, first.id, 'ठीक है']);
  await undo();
  assert.equal(await isOn('commentDone'), false);
});

test('a comment and an answer get other words, and an answer goes', async () => {
  await commented('एक');
  await use('comments', 'comment-0');
  await fill('answerText', 'पहला जवाब');
  await use('answerMake', 'said-0');
  assert.equal(await valueOf('saidText'), 'एक पर');
  await fill('saidText', 'दूसरे शब्द');
  await use('saidChange', 'said-1');
  await fill('saidText', 'दूसरा जवाब');
  await use('saidChange');
  assert.deepEqual(await texts(), ['दूसरे शब्द', 'दूसरा जवाब']);
  await use('said-1', 'saidRemove');
  assert.deepEqual(await texts(), ['दूसरे शब्द']);
});

test('a comment goes with its answers and comes back with undo', async () => {
  await commented('एक', 'दो');
  await use('comments', 'comment-0');
  await fill('answerText', 'जवाब');
  await use('answerMake', 'commentRemove');
  assert.deepEqual((await words('comment-')).map(([, text]) => text), ['दो पर'], 'back in the list');
  assert.deepEqual(await texts(), ['दो पर']);
  await undo();
  assert.deepEqual((await words('comment-')).map(([, text]) => text), ['एक पर', 'दो पर']);
});

test('all are done, and all go', async () => {
  await commented('एक', 'दो');
  await use('commentsDone');
  assert.deepEqual((await comments()).map(({ done }) => done), [true, true]);
  await use('commentsRemove');
  assert.deepEqual(await comments(), []);
  assert.doesNotMatch(await saved(), /commentRange|commentReference/);
  for (const id of ['comments', 'commentNext', 'commentPrevious', 'commentsDone', 'commentsRemove']) assert.equal(await isOff(id), true, id);
  await inMenu('comments').tap({ force: true });
  await message('इस फ़ाइल में कोई टिप्पणी नहीं है।');
});

test('the menu beside what is chosen makes a comment, and opens the one at the caret', async () => {
  await write('शब्द');
  await button('मेनू बंद करें').tap();
  await phone.doubleTap(...await phone.caret().then(({ x, y, height }) => [x - 12, y + height / 2]));
  assert.ok((await offers()).includes('टिप्पणी'));
  await choose('comment');
  await fill('commentText', 'यहीं से');
  await use('commentMake');
  assert.equal(await page.locator('#menu').isVisible(), false, 'back to the text');
  assert.deepEqual(await texts(), ['यहीं से']);
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('ArrowRight');
  const { x, y, height } = await phone.caret();
  await phone.tap(x, y + height / 2);
  assert.ok((await offers()).includes('टिप्पणी'));
  await choose('comment');
  assert.deepEqual((await words('said-')).map(([, text]) => text), ['यहीं से']);
  await button('मेनू बंद करें').tap();
  assert.equal(await menu().isVisible(), false);
});

// ---- changes ----

const status = () => page.locator('#status').innerText();
const all = () => page.evaluate(() => { const { editor } = window.Asc; editor.asc_EditSelectAll(); const text = editor.asc_GetSelectedText(); editor.asc_RemoveSelection(); return text.trim().split(/[\r\n]+/); });
/** The changes in the saved file: '+' and what has come, '-' and what has gone, as often as there are pieces in a row. */
async function pieces() {
  const xml = await saved(), found = [];
  for (const [, sign, tag, inside] of xml.matchAll(/<w:(ins|del)\s([^>]*[^/])>(.*?)<\/w:\1>/gs)) {
    const one = { sign: sign === 'ins' ? '+' : '-', by: tag.match(/w:author="([^"]*)"/)[1], text: [...inside.matchAll(/<w:(?:t|delText)[ >][^<]*/g)].map(([text]) => text.replace(/^[^>]*>/, '')).join('') };
    const last = found.at(-1);
    if (last?.sign === one.sign && last.by === one.by) last.text += one.text;
    else found.push(one);
  }
  return found.filter(({ text }) => text.trim()).map(({ sign, by, text }) => `${sign}${text.trim()} (${by})`);
}
const TRACKED = /<w:trackRevisions\s+w:val="true"/;
const closeMenu = () => button('मेनू बंद करें').tap();

/** 'एक दो तीन' without 'दो', and with 'चार' at its end, both recorded. */
async function changed() {
  await write('एक दो तीन');
  await enter('writerName', 'राम');
  await use('tracking');
  await page.evaluate(() => { const { Daftar, Asc } = window; Daftar.find(Asc.editor, 'दो', { matchCase: false, whole: false, replace: false }, 1, () => {}); Asc.editor.asc_endFindText(); Asc.editor.asc_Remove(); });
  await page.evaluate(() => { const { editor } = window.Asc; editor.asc_EditSelectAll(); });
  await closeMenu();
  await page.keyboard.press('ArrowRight');
  await phone.type(' चार');
  await openMenu('review');
}

test('changes are recorded while that is switched on, and the head says so', async () => {
  await write('एक दो');
  await enter('writerName', 'राम');
  await use('tracking');
  assert.equal(await isOn('tracking'), true);
  assert.match(await status(), /बदलाव दर्ज हो रहे हैं$/);
  await closeMenu();
  await phone.type(' तीन');
  for (let i = 0; i < 4; i++) await page.keyboard.press('Backspace');
  await phone.type(' चार');
  assert.deepEqual(await pieces(), ['+चार (राम)'], 'what is recorded as new goes without a trace');
  assert.match(await saved('settings'), TRACKED);
  const now = await page.evaluate(() => Date.now() - new Date().getTimezoneOffset() * 60000);
  near(Date.parse((await saved()).match(/<w:ins\s[^>]*w:date="([^"]*)"/)[1]), now, 60000); // Word takes it for the clock of the writer, not for UTC
  for (let i = 0; i < 6; i++) await page.keyboard.press('Backspace');
  assert.deepEqual(await pieces(), ['-दो (राम)']);
  await openMenu('review');
  await use('tracking');
  assert.doesNotMatch(await status(), /दर्ज/);
  await closeMenu();
  await phone.type('पाँच');
  assert.deepEqual(await pieces(), ['-दो (राम)']);
  assert.doesNotMatch(await saved('settings'), TRACKED);
});

test('all changes in the order of the text, and each of them is accepted or rejected', async () => {
  await changed();
  assert.equal(await valueOf('changes'), '2');
  await use('changes');
  assert.deepEqual((await words('change-')).map(([, text]) => text), ['हटाया: दो', 'जोड़ा: चार']);
  assert.match((await words('change-'))[0][0], /^राम, .*2026/);
  await use('change-0');
  assert.equal(await chosenText(), 'दो');
  await use('changeReject');
  assert.match(await page.locator('#menu .note').first().innerText(), /जोड़ा/, 'the next one is there');
  assert.equal(await chosenText(), 'चार');
  await use('changeAccept');
  assert.equal(await page.locator('#menu .note').first().innerText(), 'अब कोई बदलाव बाक़ी नहीं है।');
  assert.deepEqual(await pieces(), []);
  assert.deepEqual(await all(), ['एक दो तीन चार']);
  await undo();
  await undo();
  assert.deepEqual(await pieces(), ['-दो (राम)', '+चार (राम)']);
});

test('from one change to the next and to the one before', async () => {
  await changed();
  await use('changeNext');
  const first = await chosenText();
  await use('changeNext');
  const second = await chosenText();
  assert.deepEqual([first, second].sort(), ['चार', 'दो']);
  await use('changePrevious');
  assert.equal(await chosenText(), first);
  await use('changePrevious');
  assert.equal(await chosenText(), second);
});

async function decideAll(id, text) {
  await changed();
  await use(id);
  assert.deepEqual(await pieces(), []);
  assert.deepEqual((await all()).map((line) => line.replace(/\s+/g, ' ')), [text]);
  for (const other of ['changes', 'changeNext', 'changePrevious', 'changesAccept', 'changesReject']) assert.equal(await isOff(other), true, other);
  await inMenu('changes').tap({ force: true });
  await message('इस फ़ाइल में दर्ज किया हुआ कोई बदलाव नहीं है।');
}
test('all changes are accepted at once', () => decideAll('changesAccept', 'एक तीन चार'));
test('all changes are rejected at once', () => decideAll('changesReject', 'एक दो तीन'));

test('the changes in the chosen part are accepted or rejected, the others stay', async () => {
  await changed();
  assert.equal(await isOff('chosenAccept'), true);
  const choose = async (text) => { await page.evaluate((text) => { const { Daftar, Asc } = window; Daftar.find(Asc.editor, text, { matchCase: false, whole: false, replace: false }, 1, () => {}); Asc.editor.asc_endFindText(); }, text); await phone.wait(200); };
  await choose('दो तीन');
  await use('chosenReject');
  assert.deepEqual(await pieces(), ['+चार (राम)']);
  await choose('तीन चार');
  await use('chosenAccept');
  assert.deepEqual(await pieces(), []);
  assert.deepEqual(await all(), ['एक दो तीन चार']);
});

test('the file can be seen as it will be and as it was, and nothing of that comes into what is saved', async () => {
  await changed();
  const shown = async () => (await all())[0].replace(/\s+/g, ' '), kept = ['-दो (राम)', '+चार (राम)'];
  assert.equal(await valueOf('changesShown'), 'बदलावों के साथ');
  for (const [id, text] of [['shown-final', 'एक तीन चार'], ['shown-original', 'एक दो तीन']]) {
    await openMenu('review');
    await use('changesShown', id);
    assert.equal(await shown(), text);
    assert.match(await status(), /सिर्फ़ देखने के लिए$/);
    await openMenu('home');
    await use('selectAll');
    await inMenu('bold').tap({ force: true });
    await message('फ़ाइल अभी सिर्फ़ देखने के लिए है।');
    await closeMenu();
    await phone.type('नहीं').catch(() => {});
    await page.keyboard.press('Control+z');
    assert.equal(await shown(), text);
    await page.evaluate(() => window.Daftar.markUnsaved(window.Asc.editor));
    assert.match(await status(), /^सेव नहीं हुई/);
    assert.deepEqual(await pieces(), kept);
    assert.match(await status(), /^सेव है/);
    assert.equal(await shown(), text, 'it is still seen that way');
  }
  await openMenu('review');
  await use('changesShown', 'shown-all');
  assert.doesNotMatch(await status(), /देखने/);
  assert.deepEqual(await pieces(), kept);
  await undo();
  assert.deepEqual(await pieces(), ['-दो (राम)'], 'the steps to undo are those from before');
});

/** What the page of the counted text says: its rows, without the names of the columns. */
const facts = async () => Object.fromEntries((await page.locator('#menu .facts tr').evaluateAll((rows) => rows.map((row) => [...row.cells].map(({ textContent }) => textContent)))).filter(([name]) => name).map(([name, ...numbers]) => [name, numbers.join(' / ')]));
const lookFor = (text) => page.evaluate((text) => { const { Daftar, Asc: { editor } } = window; Daftar.find(editor, text, { matchCase: false, whole: false, replace: false }, 1, () => {}); editor.asc_endFindText(); }, text);

test('the text is counted, and what is chosen of it', async () => {
  await write('एक दो  तीन', 'चार पाँच', '');
  await use('count');
  await page.locator('#menu .facts tr', { hasText: 'पन्ने' }).filter({ hasText: '1' }).waitFor();
  assert.deepEqual(await facts(), { 'शब्द': '5', 'अक्षर, ख़ाली जगह छोड़कर': '14', 'अक्षर, ख़ाली जगह के साथ': '18', 'पैराग्राफ़': '2', 'पन्ने': '1', 'लाइनें': '2' });
  await lookFor('दो  तीन');
  await phone.wait(200);
  assert.deepEqual(await facts(), { 'शब्द': '2 / 5', 'अक्षर, ख़ाली जगह छोड़कर': '5 / 14', 'अक्षर, ख़ाली जगह के साथ': '7 / 18', 'पैराग्राफ़': '1 / 2', 'पन्ने': ' / 1', 'लाइनें': ' / 2' });
  await page.evaluate(() => window.Asc.editor.asc_EditSelectAll());
  await phone.wait(200);
  assert.equal((await facts())['शब्द'], '5 / 5');
  assert.equal(await page.evaluate(() => window.Daftar.isModified(window.Asc.editor)), true);
  await undo();
  assert.notEqual(await page.evaluate(() => window.Asc.editor.asc_GetSelectedText()), null);
});

test('notes and boxes are counted when that is wanted, and what is recorded as gone is not', async () => {
  await write('एक दो', 'तीन');
  await closeMenu();
  await page.evaluate(() => window.Asc.editor.asc_AddFootnote());
  await phone.type('नीचे की बात');
  await openMenu('review');
  await use('count');
  const words = async () => (await facts())['शब्द'];
  assert.equal(await words(), '3');
  await use('countAll');
  assert.equal(await words(), '6');
  await use('countAll');
  assert.equal(await words(), '3');
  await page.locator('#menu').getByRole('button', { name: 'वापस' }).tap();
  await use('tracking');
  await lookFor('एक');
  await page.evaluate(() => window.Asc.editor.asc_Remove());
  await use('count');
  assert.equal(await words(), '2');
  await page.locator('#menu').getByRole('button', { name: 'वापस' }).tap();
  await use('tracking');
});

test('chosen cells of a table are counted', async () => {
  await write('पहले');
  await closeMenu();
  await page.evaluate(() => window.Asc.editor.put_Table(2, 2));
  for (const word of ['चाय दूध', 'दस', 'चीनी', 'बीस रुपये']) {
    await phone.type(word);
    await page.keyboard.press('Tab');
  }
  await page.evaluate(() => window.Asc.editor.selectColumn());
  await openMenu('review');
  await use('count');
  assert.match((await facts())['शब्द'], /^\d+ \/ 7$/);
  await page.evaluate(() => window.Asc.editor.selectTable());
  await phone.wait(200);
  assert.equal((await facts())['शब्द'], '6 / 7');
});

test('a text gets the language of its spelling, each kind of letters its own', async () => {
  const langs = async () => [...(await saved()).matchAll(/<w:lang\s([^>]*)><\/w:rPr><w:t /g)].map(([, tag]) => [tag.match(/w:val="([^"]*)"/)?.[1], tag.match(/w:bidi="([^"]*)"/)?.[1]].join(' '));
  await write('एक two');
  await chooseAll();
  await pick('language', 'language-1033');
  assert.deepEqual(await langs(), ['en-US ', 'en-US ']);
  await pick('language', 'language-1102');
  assert.deepEqual(await langs(), ['en-US mr-IN', 'en-US mr-IN']);
  assert.equal(await valueOf('language'), 'मराठी');
  await lookFor('two');
  await phone.wait(200);
  assert.equal(await valueOf('language'), 'अमेरिकी अंग्रेज़ी');
  await pick('language', 'language-2057');
  assert.equal(await valueOf('language'), 'ब्रिटिश अंग्रेज़ी');
  await undo();
  assert.equal(await valueOf('language'), 'अमेरिकी अंग्रेज़ी');
});

test('every part of the menu has a test', async () => {
  await write('एक');
  const elsewhere = ['compare', 'combine', 'protect']; // compare.test.mjs, protect.test.mjs
  assert.deepEqual((await untested('#menu')).filter((id) => !elsewhere.includes(id)), []);
});
