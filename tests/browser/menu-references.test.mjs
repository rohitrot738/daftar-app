// The menu "references": the table of contents, notes, captions, and references to other places of the file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, fill, inMenu, less, message, more, newPhoneForEachTest, openMenu, page, phone, tap, tool, untested, use, valueOf } from '../support/app.mjs';
import { isOff, isOn, pick } from '../support/menu-word.mjs';
import { body, content, open, paragraph, saved, tapOn } from '../support/opened-word.mjs';
import { png } from '../support/picture.mjs';

newPhoneForEachTest();

const FILE = 'sample.docx', NEW_PAGE = '<w:pageBreakBefore/>';
const BOOK = body(
  paragraph('यहाँ'), paragraph('पहला अध्याय', 'Heading1', NEW_PAGE), paragraph('कुछ टेक्स्ट'), paragraph('पहला भाग', 'Heading2'),
  paragraph('दूसरा अध्याय', 'Heading1', NEW_PAGE), paragraph('छोटी बात', 'Heading3'), paragraph('आख़िर'),
);
const close = () => button('मेनू बंद करें').tap();
const back = () => page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
const undo = async () => { await button('पहले जैसा करें').tap(); await phone.wait(300); };
/** The instructions of the fields in the saved file, like 'TOC \\o "1-3"'. */
const fields = ({ xml }, name, part = 'document') => [...xml(`word/${part}.xml`).matchAll(/<w:instrText[^>]*>([^<]*)</g)].map(([, text]) => text.replace(/&quot;/g, '"').replace(/\s+/g, ' ').trim()).filter((text) => text.startsWith(name));
const type = async (words, text) => { await tapOn(words, 1); await page.keyboard.press('End'); await phone.type(text); };

// ---- the table of contents ----

/** Opens the file with a table of contents above its first line, and the page for it. */
async function withContents(file = BOOK) {
  await open(FILE, 'references', file);
  await use('contents', 'contentsMake');
  await phone.wait(600);
}
const contents = (parts) => content(parts).filter((line) => /^(toc|TOC)/.test(line));

test('a table of contents gets its name, the headings and the numbers of the printed pages', async () => {
  await open(FILE, 'references', BOOK);
  assert.equal(await isOff('contentsUpdate'), true);
  await use('contents');
  assert.equal(await valueOf('contentsTitle'), 'विषय सूची');
  assert.equal(await valueOf('contentsLevels'), '3');
  await use('contentsMake');
  await page.locator('#menu').waitFor({ state: 'hidden' });
  const parts = await saved();
  assert.deepEqual(content(parts), [
    'TOCHeading विषय सूची', 'toc1 पहला अध्याय 2', 'toc2 पहला भाग 2', 'toc1 दूसरा अध्याय 3', 'toc3 छोटी बात 3', '', // as in Word
    'यहाँ', 'Heading1 पहला अध्याय', 'कुछ टेक्स्ट', 'Heading2 पहला भाग', 'Heading1 दूसरा अध्याय', 'Heading3 छोटी बात', 'आख़िर',
  ]);
  assert.deepEqual(fields(parts, 'TOC'), ['TOC \\o "1-3" \\h']);
  assert.match(parts.xml('word/document.xml'), /<w:docPartGallery w:val="Table of Contents" ?\/>/);
  await undo();
  assert.equal(content(await saved())[0], 'यहाँ');
});

test('its lines end at the edge of the screen', async () => {
  await withContents();
  await openMenu('references');
  await use('contents', 'contentsGo');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('End');
  const { x } = await phone.caret();
  assert.ok(x > 380 && x < 412, `it ends at ${x}`);
  await openMenu('view');
  await use('viewPage');
  assert.ok((await phone.caret()).x > 330, 'and at the edge of the printed page');
});

test('the levels, the numbers, the dots and the links are chosen before it is made', async () => {
  await open(FILE, 'references', BOOK);
  await use('contents');
  await fill('contentsTitle', '');
  await fill('contentsLevels', '1');
  await page.keyboard.press('Enter');
  assert.equal(await valueOf('contentsLevels'), '1');
  await pick('contentsLeader', 'leader-line');
  assert.equal(await valueOf('contentsLeader'), 'लाइन');
  await use('contentsLinks', 'contentsMake');
  await phone.wait(600);
  const parts = await saved();
  assert.deepEqual(contents(parts), ['toc1 पहला अध्याय 2', 'toc1 दूसरा अध्याय 3']);
  assert.deepEqual(fields(parts, 'TOC'), ['TOC \\o "1-1"']);
  assert.match(parts.xml('word/document.xml'), /<w:tab [^>]*w:leader="underscore"/, parts.xml('word/document.xml').match(/<w:tab [^>]*>/g)?.join());
});

test('it changes at once when it is there', async () => {
  await withContents();
  await openMenu('references');
  await use('contents');
  assert.equal(await inMenu('contentsMake').count(), 0);
  await more('contentsLevels').tap();
  await less('contentsLevels').tap();
  await less('contentsLevels').tap();
  await phone.wait(400);
  await use('contentsNumbers');
  assert.equal(await isOff('contentsLeader'), true);
  assert.deepEqual(contents(await saved()), ['TOCHeading विषय सूची', 'toc1 पहला अध्याय', 'toc2 पहला भाग', 'toc1 दूसरा अध्याय']);
  await openMenu('references');
  await use('contents');
  assert.equal(await valueOf('contentsLevels'), '2');
  assert.equal(await isOn('contentsNumbers'), false);
  await use('contentsNumbers', 'contentsRight');
  assert.equal(await isOn('contentsRight'), false);
  const parts = await saved();
  assert.deepEqual(contents(parts).slice(1), ['toc1 पहला अध्याय 2', 'toc2 पहला भाग 2', 'toc1 दूसरा अध्याय 3']);
  assert.match(fields(parts, 'TOC')[0], /\\p " "/);
});

test('it gets another look', async () => {
  await withContents();
  const look = ({ xml }) => xml('word/styles.xml').match(/<w:name w:val="toc 1".*?<\/w:style>/s)[0];
  const usual = look(await saved());
  await openMenu('references');
  await use('contents');
  await pick('contentsLook', 'look-modern');
  assert.equal(await valueOf('contentsLook'), 'आधुनिक');
  const modern = look(await saved());
  assert.notEqual(modern, usual);
  assert.match(modern, /<w:b[ /]/);
});

test('it is brought up to date: everything, or only the numbers', async () => {
  await withContents();
  await type('कुछ टेक्स्ट', ' और');
  await page.keyboard.press('Enter');
  await phone.type('नया भाग');
  await openMenu('references');
  await pick('contentsLevel', 'level-2');
  assert.equal(await valueOf('contentsLevel'), 'स्तर 2');
  await use('contentsUpdate');
  assert.deepEqual(contents(await saved()).slice(1), ['toc1 पहला अध्याय 2', 'toc2 नया भाग 2', 'toc2 पहला भाग 2', 'toc1 दूसरा अध्याय 3', 'toc3 छोटी बात 3']);

  await type('कुछ टेक्स्ट और', '');
  await openMenu('insert');
  await use('pageBreak');
  await tapOn('छोटी बात', 1);
  await openMenu('references');
  await pick('contentsLevel', 'level-0');
  await use('contents', 'contentsPages');
  assert.deepEqual(contents(await saved()).slice(1), ['toc1 पहला अध्याय 2', 'toc2 नया भाग 3', 'toc2 पहला भाग 3', 'toc1 दूसरा अध्याय 4', 'toc3 छोटी बात 4']);
});

test('the way to it, and it goes away', async () => {
  await withContents();
  await type('आख़िर', '');
  await openMenu('references');
  await use('contents', 'contentsGo');
  await phone.type('X');
  assert.match(contents(await saved())[0], /X/);
  await openMenu('references');
  await use('contents', 'contentsRemove');
  assert.equal(await isOff('contentsUpdate'), true);
  assert.equal(content(await saved())[0], 'यहाँ');
});

test('without a heading it says what to do', async () => {
  await open(FILE, 'references', body(paragraph('बस टेक्स्ट')));
  await use('contents', 'contentsMake');
  await message('शीर्षक');
  assert.equal(content(await saved()).length, 1);
});

test('the paragraphs of other styles are in it, too', async () => {
  await open(FILE, 'references', body(paragraph('यहाँ'), paragraph('नाम', 'Title'), paragraph('शीर्षक', 'Heading1')));
  await use('contents', 'contentsStyles');
  await fill('contentsStyle-Title', '2');
  await page.keyboard.press('Enter');
  await button('वापस').last().tap();
  await use('contentsMake');
  await phone.wait(600);
  const parts = await saved();
  assert.deepEqual(contents(parts).slice(1), ['toc2 नाम 1', 'toc1 शीर्षक 1']);
  assert.match(fields(parts, 'TOC')[0], /\\t "Title[,;]2"/);
});

// ---- notes ----

const LINES = body(paragraph('राम का घर'), paragraph('श्याम का घर'), paragraph('गीता का घर'));
/** The notes of the saved file, without the two that every file has. */
const notes = ({ xml }, kind = 'footnote') => [...xml(`word/${kind}s.xml`).matchAll(new RegExp(`<w:${kind} (?![^>]*w:type)[^>]*>.*?</w:${kind}>`, 'gs'))]
  .map(([one]) => [...one.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)</g)].map(([, text]) => text).join('').trim());
/** The text of the file with a # for every footnote and a * for every endnote. */
const marked = ({ xml }) => [...xml('word/document.xml').matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([one]) => [...one.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<|<w:(foot|end)noteReference/g)]
  .map(([, text, kind]) => text ?? { foot: '#', end: '*' }[kind]).join(''));
/** Writes a note behind some words. The caret stays in it. */
async function note(words, kind, text) {
  await type(words, '');
  await openMenu('references');
  await use(kind);
  await phone.wait(300);
  await phone.type(text);
}

test('a footnote is written at once, and from it one gets back to the text', async () => {
  await open(FILE, undefined, LINES);
  await note('राम का घर', 'footnote', 'पहला नोट');
  assert.equal(await tool('style').innerText(), 'फ़ुटनोट का टेक्स्ट');
  await openMenu('references');
  assert.equal(await isOff('footnote'), true);
  await use('noteBack');
  await phone.type('!');
  const parts = await saved();
  assert.deepEqual(marked(parts), ['राम का घर#!', 'श्याम का घर', 'गीता का घर']);
  assert.deepEqual(notes(parts), ['पहला नोट']);
});

test('an endnote stands at the end of the file', async () => {
  await open(FILE, undefined, LINES);
  await note('राम का घर', 'endnote', 'आख़िर का नोट');
  const parts = await saved();
  assert.deepEqual(marked(parts), ['राम का घर*', 'श्याम का घर', 'गीता का घर']);
  assert.deepEqual(notes(parts, 'endnote'), ['आख़िर का नोट']);
});

test('a note can have a sign of its own', async () => {
  await open(FILE, undefined, LINES);
  await type('राम का घर', '');
  await openMenu('references');
  await use('noteOwn');
  assert.equal(await isOff('noteOwnFoot'), true);
  await fill('noteSign', '★');
  await use('noteOwnFoot');
  await phone.wait(300);
  await phone.type('तारे वाला');
  const parts = await saved();
  assert.match(parts.xml('word/document.xml'), /<w:footnoteReference [^>]*w:customMarkFollows="(1|true)"[^>]*\/>.*?★/s);
  assert.match(notes(parts)[0], /★\s*तारे वाला/);
  await type('गीता का घर', '');
  await openMenu('references');
  await use('noteOwn');
  await fill('noteSign', '#');
  await use('noteOwnEnd');
  await phone.wait(300);
  await phone.type('आख़िर में');
  assert.match(notes(await saved(), 'endnote')[0], /#\s*आख़िर में/);
});

test('from one note to the next, in the text and in the notes', async () => {
  await open(FILE, 'references', LINES);
  assert.deepEqual([await isOff('footnoteNext'), await isOff('endnotePrevious'), await isOff('noteBack'), await isOff('noteRemove')], [true, true, true, true]);
  await close();
  await note('राम का घर', 'footnote', 'एक');
  await note('श्याम का घर', 'endnote', 'दो');
  await note('गीता का घर', 'footnote', 'तीन');
  await openMenu('references');
  await use('footnotePrevious');
  await close();
  await phone.type('1');
  await openMenu('references');
  await use('footnoteNext');
  await close();
  await phone.type('3');
  await openMenu('references');
  await use('noteBack');
  await openMenu('references');
  await use('endnotePrevious');
  await close();
  await phone.type('2');
  await openMenu('references');
  await use('endnoteNext');
  const parts = await saved();
  assert.deepEqual(notes(parts), ['1एक', '3तीन']);
  assert.deepEqual(marked(parts).map((line) => line.replace(/[^#*\d]/g, '')), ['#', '2*', '#']);
});

test('a note goes away with its number, from the text or from the note itself', async () => {
  await open(FILE, undefined, LINES);
  await note('राम का घर', 'footnote', 'एक');
  await note('श्याम का घर', 'footnote', 'दो');
  await openMenu('references');
  await use('noteRemove');
  await close();
  await phone.type('!');
  let parts = await saved();
  assert.deepEqual(marked(parts), ['राम का घर#', 'श्याम का घर!', 'गीता का घर']);
  await type('राम का घर', '');
  await openMenu('references');
  await use('noteRemove');
  parts = await saved();
  assert.deepEqual(marked(parts), ['राम का घर', 'श्याम का घर!', 'गीता का घर']);
  await undo();
  assert.deepEqual(marked(await saved())[0], 'राम का घर#');
});

/** What the last section says of its notes. */
const noteNumbers = ({ xml }, kind) => Object.fromEntries([...xml('word/document.xml').split('<w:sectPr').at(-1).split(`<w:${kind}Pr>`)[1].split(`</w:${kind}Pr>`)[0]
  .matchAll(/<w:(\w+)\s+w:val="([^"]*)"/g)].map(([, name, value]) => [name, value]));

test('the numbers of footnotes and their place', async () => {
  await open(FILE, undefined, LINES);
  await note('राम का घर', 'footnote', 'एक');
  await openMenu('references');
  await use('footnoteLook');
  await pick('noteFormat', 'format-i');
  assert.equal(await valueOf('noteFormat'), 'i, ii, iii');
  await fill('noteStart', '3');
  await page.keyboard.press('Enter');
  await pick('noteRestart', 'restart-page');
  await pick('notePlace', 'place-text');
  assert.equal(await valueOf('notePlace'), 'टेक्स्ट के ठीक नीचे');
  assert.deepEqual(noteNumbers(await saved(), 'footnote'), { pos: 'beneathText', numFmt: 'lowerRoman', numStart: '3', numRestart: 'eachPage' });
});

test('the numbers of endnotes and their place', async () => {
  await open(FILE, undefined, LINES);
  await note('राम का घर', 'endnote', 'एक');
  await openMenu('references');
  await use('endnoteLook');
  await pick('noteFormat', 'format-hindi');
  await more('noteStart').tap();
  await pick('noteRestart', 'restart-section');
  await pick('notePlace', 'place-section');
  const parts = await saved();
  const { pos, ...numbers } = noteNumbers(parts, 'endnote');
  assert.deepEqual(numbers, { numFmt: 'hindiNumbers', numStart: '2', numRestart: 'eachSect' });
  assert.match(parts.xml('word/settings.xml'), /<w:endnotePr>\s*<w:pos w:val="sectEnd" ?\/>/);
});

test('the numbers of footnotes in this part of the file only', async () => {
  const [first, ...more] = Object.values(body(paragraph('पहला भाग', '', '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>'), paragraph('दूसरा भाग')));
  assert.equal(more.length, 0);
  await open(FILE, undefined, { 'word/document.xml': first });
  await note('दूसरा भाग', 'footnote', 'एक');
  await openMenu('references');
  await use('footnoteLook');
  assert.equal(await isOn('noteWholeFile'), true);
  await use('noteWholeFile');
  await pick('noteFormat', 'format-i');
  const parts = (await saved()).xml('word/document.xml').match(/<w:sectPr.*?<\/w:sectPr>/gs).map((part) => part.match(/<w:numFmt w:val="(\w+)"/)?.[1]);
  assert.deepEqual(parts, [undefined, 'lowerRoman']);
});

test('all footnotes become endnotes, or they change places, or all go', async () => {
  await open(FILE, undefined, LINES);
  await note('राम का घर', 'footnote', 'एक');
  await note('श्याम का घर', 'endnote', 'दो');
  await openMenu('references');
  await use('notesAll', 'notesSwap');
  let parts = await saved();
  assert.deepEqual(marked(parts), ['राम का घर*', 'श्याम का घर#', 'गीता का घर']);
  assert.deepEqual([notes(parts), notes(parts, 'endnote')], [['दो'], ['एक']]);
  await openMenu('references');
  await use('notesAll', 'notesToEnd');
  assert.equal(await isOff('notesToEnd'), true);
  assert.deepEqual(marked(await saved()), ['राम का घर*', 'श्याम का घर*', 'गीता का घर']);
  await openMenu('references');
  await use('notesAll', 'notesToFoot');
  assert.deepEqual(marked(await saved()), ['राम का घर#', 'श्याम का घर#', 'गीता का घर']);
  await openMenu('references');
  await use('notesAll', 'notesRemove');
  assert.deepEqual(marked(await saved()), ['राम का घर', 'श्याम का घर', 'गीता का घर']);
});

// ---- captions ----

/** The text of the file, with the fields in {}: "Figure {SEQ Figure} text". */
const withFields = ({ xml }) => content({ xml }).map((line) => line.trim());
const captions = (parts) => [...parts.xml('word/document.xml').matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([one]) => one).filter((one) => /SEQ /.test(one))
  .map((one) => [...one.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)</g)].map(([, text]) => text).join(''));

test('captions are counted, each kind for itself', async () => {
  await open(FILE, undefined, LINES);
  await type('श्याम का घर', '');
  await openMenu('references');
  await use('caption');
  assert.equal(await valueOf('captionMake'), 'चित्र 1');
  await fill('captionText', 'नक़्शा');
  await use('captionMake');
  await type('राम का घर', '');
  await openMenu('references');
  await use('caption', 'captionMake');
  await type('गीता का घर', '');
  await openMenu('references');
  await use('caption');
  await pick('captionLabel', 'label-table');
  await use('captionAbove', 'captionMake');
  const parts = await saved();
  assert.deepEqual(captions(parts), ['चित्र 1', 'चित्र 2 नक़्शा', 'टेबल 1']);
  assert.deepEqual(withFields(parts).map((line) => line.replace(/^Caption |^caption /, '')), ['राम का घर', 'चित्र 1', 'श्याम का घर', 'चित्र 2 नक़्शा', 'टेबल 1', 'गीता का घर']);
  assert.deepEqual(fields(parts, ''), ['SEQ चित्र \\* Arabic', 'SEQ चित्र \\* Arabic', 'SEQ टेबल \\* Arabic']);
});

test('a kind of its own, other numbers, and no name before the number', async () => {
  await open(FILE, undefined, LINES);
  await type('राम का घर', '');
  await openMenu('references');
  await use('caption');
  await fill('captionOwn', 'नक़्शा नंबर');
  await pick('captionFormat', 'format-I');
  assert.equal(await valueOf('captionMake'), 'नक़्शा नंबर I');
  await use('captionMake');
  await type('गीता का घर', '');
  await openMenu('references');
  await use('caption');
  await pick('captionLabel', 'label-नक़्शा नंबर');
  await use('captionBare');
  assert.equal(await valueOf('captionMake'), 'II');
  await use('captionMake');
  assert.deepEqual(captions(await saved()), ['नक़्शा नंबर I', 'II']);
});

test('the number of the chapter stands before it', async () => {
  await open(FILE, undefined, body(paragraph('शुरुआत', 'Heading1'), paragraph('राम का घर')));
  await type('राम का घर', '');
  await openMenu('references');
  await use('caption');
  assert.equal(await isOff('captionLevel'), true);
  await use('captionChapter');
  await pick('captionSeparator', 'separator-dot');
  await fill('captionLevel', '1');
  await page.keyboard.press('Enter');
  await use('captionMake');
  const parts = await saved();
  assert.ok(fields(parts, '').some((one) => /^STYLEREF .*1.* \\s$/.test(one)), fields(parts, '').join());
  assert.match(captions(parts)[0], /^चित्र .*\.1$/);
});

/** A caption of its own for a line of the file. */
async function caption(words, text, ...more) {
  await type(words, '');
  await openMenu('references');
  await use('caption', ...more);
  await fill('captionText', text);
  await use('captionMake');
}

test('a picture gets its caption, also one that stands freely', async () => {
  await open(FILE, undefined, LINES);
  await type('श्याम का घर', '');
  const chooser = page.waitForEvent('filechooser');
  await tap('picture');
  await (await chooser).setFiles({ name: 'photo.png', mimeType: 'image/png', buffer: Buffer.from(png(300, 200)) });
  await phone.wait(400);
  const choosePicture = () => page.evaluate(() => window.Daftar.chooseDrawings(window.Asc.editor, [window.Daftar.drawings(window.Asc.editor)[0].id]));
  await choosePicture();
  await phone.wait(100);
  await openMenu('references');
  await use('caption', 'captionMake');
  assert.deepEqual(withFields(await saved()).map((line) => line.replace(/^caption /i, '')), ['राम का घर', 'श्याम का घर', 'चित्र 1', 'गीता का घर']);
  await undo();
  await choosePicture();
  await openMenu('picture');
  await pick('drawingWrap', 'wrap-square');
  await close();
  await openMenu('references');
  await use('caption', 'captionMake');
  const { xml } = await saved();
  assert.match(xml('word/document.xml'), /<w:txbxContent>.*चित्र.*SEQ.*<\/w:txbxContent>/s);
});

test('a table gets its caption above it', async () => {
  await open('sample.docx', undefined);
  await page.evaluate(() => window.Asc.editor.put_Table(2, 2));
  await phone.wait(200);
  await openMenu('references');
  await use('caption');
  assert.equal(await valueOf('captionMake'), 'टेबल 1');
  assert.equal(await isOn('captionAbove'), true);
  await use('captionMake');
  assert.match((await saved()).xml('word/document.xml'), /SEQ टेबल[^]*?<\/w:p>\s*<w:tbl>/);
});

test('a table of figures has the captions of one kind, with their pages', async () => {
  await open(FILE, undefined, body(paragraph('शुरू'), paragraph('राम का घर'), paragraph('श्याम का घर', '', NEW_PAGE)));
  await openMenu('references');
  await use('figures');
  assert.equal(await isOff('contentsMake'), true);
  await close();
  await caption('राम का घर', 'पहला');
  await caption('श्याम का घर', 'दूसरा');
  await type('शुरू', '');
  await openMenu('references');
  await use('figures', 'contentsMake');
  const table = (parts) => withFields(parts).filter((line) => /^tableoffigures /i.test(line)).map((line) => line.replace(/^tableoffigures /i, ''));
  let parts = await saved();
  assert.deepEqual(table(parts), ['चित्र 1 पहला 1', 'चित्र 2 दूसरा 2'], withFields(parts).join('|'));
  assert.ok(fields(parts, '').some((one) => /^TOC .*\\c "चित्र"/.test(one)), fields(parts, '').join());
  await openMenu('references');
  await use('figures', 'figuresName');
  parts = await saved();
  assert.deepEqual(table(parts), ['पहला 1', 'दूसरा 2']);
  await caption('शुरू', 'सबसे पहला');
  await openMenu('references');
  await use('figures');
  await pick('contentsLook', 'look-formal');
  await use('contentsUpdate', 'contentsPages', 'contentsGo');
  assert.deepEqual(table(await saved()), ['सबसे पहला 1', 'पहला 1', 'दूसरा 2']);
  await openMenu('references');
  await use('figures');
  await pick('figuresLabel', 'label-table');
  assert.equal(await isOff('contentsMake'), true);
  await pick('figuresLabel', 'label-picture');
  await use('contentsRemove');
  assert.deepEqual(table(await saved()), []);
});

// ---- references to other places ----

const PLACES = body(
  paragraph('देखें:'), paragraph('पहला अध्याय', 'Heading1'), paragraph('दूसरा अध्याय', 'Heading1', NEW_PAGE),
  '<w:p><w:bookmarkStart w:id="7" w:name="Ghar"/><w:r><w:t>घर का पता</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>', paragraph('राम का घर'),
);
/** Writes a reference behind the first line, and tells what the line says then. */
async function refer(kind, target, what, ...more) {
  await tapOn('देखें:', 1);
  await page.keyboard.press('End');
  await openMenu('references');
  await use('crossReference');
  await pick('refKind', `kind-${kind}`);
  await pick('refTarget', `target-${target}`);
  await pick('refWhat', `what-${what}`);
  await use(...more, 'refMake');
  return saved();
}
const firstLine = (parts) => content(parts)[0].trim();

test('a reference to a heading: its text, its page, where it is', async () => {
  await open(FILE, undefined, PLACES);
  let parts = await refer('heading', 1, 'text');
  assert.equal(firstLine(parts), 'देखें:दूसरा अध्याय');
  assert.match(fields(parts, '')[0], /^REF _Ref\d+ \\h$/);
  await undo();
  parts = await refer('heading', 1, 'page', 'refLink');
  assert.equal(firstLine(parts), 'देखें:2');
  assert.match(fields(parts, '')[0], /^PAGEREF _Ref\d+$/);
  await undo();
  assert.equal(firstLine(await refer('heading', 1, 'place')), 'देखें:नीचे');
  await undo();
  assert.equal(firstLine(await refer('heading', 1, 'page', 'refPlace')), 'देखें:पन्ना 2');
});

test('a reference to a bookmark, a note, a caption, a numbered line', async () => {
  await open(FILE, undefined, PLACES);
  assert.equal(firstLine(await refer('bookmark', 0, 'text')), 'देखें:घर का पता');
  await undo();
  await caption('राम का घर', 'नक़्शा');
  assert.equal(firstLine(await refer('चित्र', 0, 'label')), 'देखें:चित्र 1');
  await undo();
  assert.equal(firstLine(await refer('चित्र', 0, 'caption')), 'देखें:नक़्शा');
  await undo();
  await note('राम का घर', 'footnote', 'नोट');
  assert.equal(firstLine(await refer('footnote', 0, 'note')), 'देखें:1');
  await undo();
  await tapOn('राम का घर', 1);
  await tap('numbers');
  assert.equal(firstLine(await refer('number', 0, 'number')).replace(/\.$/, ''), 'देखें:1');
});

test('all numbers, tables and references are brought up to date at once', async () => {
  await open(FILE, undefined, PLACES);
  await refer('heading', 1, 'text');
  await type('दूसरा अध्याय', ''); // what is written behind the last letter is outside of the bookmark, as in Word
  await page.keyboard.press('ArrowLeft');
  await phone.type('-');
  await openMenu('references');
  await use('fieldsUpdate');
  await message('सारे नंबर, सूचियाँ और हवाले ताज़ा हो गए');
  assert.equal(firstLine(await saved()), 'देखें:दूसरा अध्या-य');
});

test('every part of the menu has a test', async () => {
  await open(FILE, 'references', PLACES);
  assert.deepEqual(await untested('#menu'), []);
  for (const page of ['contents', 'noteOwn', 'footnoteLook', 'endnoteLook', 'caption', 'figures', 'crossReference']) {
    await use(page);
    assert.deepEqual(await untested('#menu'), [], page);
    await back();
  }
});
