// Marks in a PDF, as far as the engine and the file go: tests/fixtures/marked.pdf has those of other programs (make_fixtures.py says which).
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { dialog, fixture, newPhoneForEachTest, openFile, page, phone, ready } from '../support/app.mjs';

newPhoneForEachTest();
const [WIDTH, HEIGHT] = [595.28, 841.89]; // A4 in points
const YELLOW = 'FFE600', RED = 'E53935', BLUE = '1E88E5';

async function openPdf(bytes, password) {
  await openFile('pdf', await phone.addFile('a.pdf', bytes));
  if (password) {
    await dialog().getByRole('textbox').fill(password);
    await dialog().getByRole('button', { name: 'खोलें', exact: true }).tap();
  }
  await ready();
}
/** Runs a function of engine/addon/pdf-marks.js. */
const call = (name, ...values) => page.evaluate(([name, values]) => window.Daftar[name](window.Asc.editor, ...values), [name, values]);
const marks = () => call('marksInPdf');
const withoutIds = (list) => list.map(({ id, ...rest }) => rest);
const isModified = () => page.evaluate(() => window.Daftar.isModified());
const hasChanges = async () => (await page.evaluate(() => window.Daftar.pdfChanges(window.Asc.editor)?.length ?? null)) !== null;
/** @returns {Promise<Buffer>} the file with what has changed */
const written = async (bytes, password) => Buffer.from(await page.evaluate(async ([file, password]) => {
  const { createConverter } = await import('/js/converter/client.js');
  return (await createConverter().markPdf(Uint8Array.fromBase64(file), window.Daftar.pdfChanges(window.Asc.editor), password, window.Daftar.getFonts())).toBase64();
}, [Buffer.from(bytes).toString('base64'), password]), 'base64');

/** Where a place of a page is in the window. x and y in points from the upper left corner. */
const spot = (x, y, number = 1) => page.evaluate(([number, x, y]) => {
  const { x: left, y: top } = document.getElementById('holder').getBoundingClientRect();
  const matrix = window.inside.Asc.editor.DocumentRenderer.getPDFDoc().pagesTransform[number - 1].invert;
  return [left + matrix.TransformPointX(x, y), top + matrix.TransformPointY(x, y)];
}, [number, x, y]);
async function chooseWord(x, y, number) {
  await call('choosePdfWord', ...await spot(x, y, number));
  return page.evaluate(() => window.Asc.editor.asc_GetSelectedText().trim());
}

/** The objects of a PDF by their numbers. The last one with a number counts. */
function objects(bytes) {
  const found = new Map();
  for (const [, number, body] of Buffer.from(bytes).toString('latin1').matchAll(/(?:^|[\r\n])(\d+) \d+ obj\b([\s\S]*?)endobj/g)) found.set(Number(number), body);
  return found;
}
/** What another program shows: the colour at some places of a page. places: [x, y] in points from the upper left corner */
function shows(bytes, number, places) {
  const folder = mkdtempSync(join(tmpdir(), 'marks-'));
  try {
    writeFileSync(join(folder, 'a.pdf'), bytes);
    const picture = execFileSync('pdftoppm', ['-r', '72', '-f', number, '-l', number, '-aa', 'no', join(folder, 'a.pdf')].map(String), { maxBuffer: 1e8 });
    const [head, width] = /^P6\s+(\d+)\s+\d+\s+255\s/.exec(picture.subarray(0, 40).toString('latin1'));
    return places.map(([x, y]) => [...picture.subarray(head.length + 3 * (Math.floor(y) * width + Math.floor(x)))].slice(0, 3));
  } finally {
    rmSync(folder, { recursive: true });
  }
}
const isLike = ([r, g, b], [red, green, blue], within = 40) => Math.max(Math.abs(r - red), Math.abs(g - green), Math.abs(b - blue)) <= within;

const JANUARY = Date.UTC(2026, 0, 5, 10, 30);
const OTHERS = [
  { page: 0, kind: 'note', color: '0080FF', by: 'Ravi', said: [{ by: 'Ravi', time: JANUARY, text: 'Check the river.' }] },
  { page: 0, kind: 'highlight', color: 'FFFF00', by: 'आशा', said: [{ by: 'आशा', time: JANUARY, text: 'कौन सी चिड़िया?' }, { by: 'Ravi', time: JANUARY, text: 'A kingfisher.' }, { by: 'आशा', time: 0, text: 'नीली वाली?' }] },
  { page: 0, kind: 'other', color: '009900', by: 'आशा', said: [{ by: 'Ravi', time: JANUARY, text: 'Why?' }] },
  { page: 0, kind: 'ink', color: 'FF0000', by: 'आशा', said: [] },
  { page: 1, kind: 'underline', color: 'FF0000', by: 'आशा', said: [] },
];
const inShort = (list) => list.map(({ page, kind, color, by, said }) => ({ page, kind, color, by, said }));

test('the marks of other programs are known, and opening a file changes nothing', async () => {
  await openPdf(fixture('marked.pdf'));
  const found = await marks();
  assert.deepEqual(inShort(found), OTHERS);
  assert.equal(found[1].opacity, 0.4);
  assert.equal(found[3].width, 2);
  assert.equal(await isModified(), false);
  assert.equal(await hasChanges(), false);
  await openPdf(fixture('pages.pdf'));
  assert.deepEqual(await marks(), []);
  assert.equal(await isModified(), false);
  assert.equal(await hasChanges(), false);
});

test('marks get into the file, and nothing else in it changes', async (t) => {
  const before = fixture('marked.pdf');
  await openPdf(before);
  assert.equal(await chooseWord(100, 172), 'waits'); // It waits for a small fish.
  const [light] = await call('markChosenInPdf', 'highlight', YELLOW, 1, 'मीरा');
  assert.equal(await chooseWord(145, 212), 'dives'); // Then it dives.
  await call('markChosenInPdf', 'underline', RED, 1, 'मीरा');
  await call('markChosenInPdf', 'strikeout', BLUE, 1, 'मीरा');
  await call('choosePdfNothing');
  await call('drawInPdf', 0, [[100, 600, 200, 600]], RED, 6, 1, 'मीरा'); // level, which has no height
  await call('drawInPdf', 0, [[300, 600]], BLUE, 12, 1, 'मीरा'); // a dot
  await call('drawInPdf', 0, [[100, 700, 150, 740, 200, 700], [100, 750, 200, 750]], '000000', 2, 0.5, ''); // two strokes, by nobody
  const note = await call('noteInPdf', 0, 450, 600, 'यहाँ फिर देखना 🐦', 'मीरा');
  assert.equal(await isModified(), true);
  const made = await marks();
  assert.equal(made.length, OTHERS.length + 7);

  const after = await written(before);
  assert.ok(after.subarray(0, before.length).equals(Buffer.from(before)), 'the file was written anew');
  const counted = await call('pdfCounts');
  assert.deepEqual(counted.texts, {}); // nobody has filled in the field that is there
  assert.deepEqual(await page.evaluate((file) => window.Daftar.lookIntoPdf(Uint8Array.fromBase64(file), ''), after.toString('base64')), { ...counted, texts: { name: 'Asha' } });
  const old = objects(before), anew = [...objects(after.subarray(before.length)).keys()].filter((number) => old.has(number));
  t.diagnostic(`written anew: ${anew.map((number) => `${number}${/\/Type \/\w+/.exec(old.get(number))?.[0] ?? ''}`)}`);
  assert.deepEqual(anew.filter((number) => /\/Type \/Annot\b/.test(old.get(number))), []);
  const [paper, yellow, under, level, dot] = shows(after, 1, [[250, 250], [91, 182], [135, 221], [150, 600], [300, 600]]);
  t.diagnostic(JSON.stringify({ paper, yellow, under, level, dot }));
  assert.ok(isLike(paper, [255, 255, 255]) && isLike(yellow, [255, 230, 0]) && isLike(level, [229, 57, 53]) && isLike(dot, [30, 136, 229]));

  await openPdf(after);
  assert.equal(await isModified(), false);
  assert.equal(await hasChanges(), false);
  const now = await marks();
  const rounded = (list) => withoutIds(list).map((one) => ({ ...one, time: Math.floor(one.time / 1000), opacity: Math.round(one.opacity * 100), said: one.said.map((said) => ({ ...said, time: Math.floor(said.time / 1000) })) }));
  assert.deepEqual(rounded(now), rounded(made));
  assert.ok(made.find(({ id }) => id === light) && made.find(({ id }) => id === note).said[0].text === 'यहाँ फिर देखना 🐦');
});

test('everything can be undone, and then the file is as it was', async () => {
  await openPdf(fixture('marked.pdf'));
  const [, light, square] = await marks();
  await chooseWord(100, 172);
  await call('markChosenInPdf', 'highlight', YELLOW, 0.4, 'मीरा');
  const steps = [await marks()];
  const step = async (...what) => { await call(...what); steps.push(await marks()); };
  await step('drawInPdf', 0, [[100, 600, 200, 640]], RED, 2, 1, 'मीरा');
  await step('changePdfMark', light.id, { color: '00FF00', opacity: 0.6 });
  await step('talkOnPdfMark', light.id, { add: 'नीलकंठ!' }, 'मीरा');
  await step('talkOnPdfMark', light.id, { said: 1, text: 'A blue one.' }, 'मीरा');
  await step('talkOnPdfMark', light.id, { said: 2, text: null }, 'मीरा');
  await step('silencePdfMark', light.id);
  await step('removePdfMarks', [square.id, light.id]);
  assert.deepEqual(steps[4].find(({ id }) => id === light.id).said.map(({ by, text }) => [by, text]), [['आशा', 'कौन सी चिड़िया?'], ['Ravi', 'A blue one.'], ['आशा', 'नीली वाली?'], ['मीरा', 'नीलकंठ!']]);
  assert.deepEqual(steps[5].find(({ id }) => id === light.id).said.map(({ text }) => text), ['कौन सी चिड़िया?', 'A blue one.', 'नीलकंठ!']);
  assert.deepEqual(steps[6].find(({ id }) => id === light.id).said, []);
  assert.equal(steps[7].length, steps[6].length - 2);
  for (const expected of steps.slice(0, -1).reverse()) {
    await call('undoInPdf', false);
    assert.deepEqual(await marks(), expected);
  }
  await call('undoInPdf', false);
  assert.deepEqual(inShort(await marks()), OTHERS);
  assert.equal(await isModified(), false);
  assert.equal(await hasChanges(), false);
  for (const expected of steps) {
    await call('undoInPdf', true);
    assert.deepEqual(await marks(), expected);
  }
});

test('changes to the marks of others get into the file, and the rest stays', async () => {
  const before = fixture('marked.pdf');
  await openPdf(before);
  const [note, light, square, ink] = await marks();
  await call('changePdfMark', light.id, { color: '00FF00' });
  await call('talkOnPdfMark', light.id, { said: 1, text: null }, 'मीरा');
  await call('talkOnPdfMark', note.id, { add: 'देख लिया' }, 'मीरा');
  await call('talkOnPdfMark', ink.id, { add: 'रास्ता' }, 'मीरा');
  await call('removePdfMarks', [square.id]);
  const after = await written(before), counted = await call('pdfCounts');
  assert.deepEqual(await page.evaluate((file) => window.Daftar.lookIntoPdf(Uint8Array.fromBase64(file), ''), after.toString('base64')), { ...counted, texts: { name: 'Asha' } });
  await openPdf(after);
  const now = await marks();
  assert.deepEqual(now.map(({ kind, color, by, said }) => [kind, color, by, said.map(({ by, text }) => `${by}: ${text}`)]), [
    ['note', '0080FF', 'Ravi', ['Ravi: Check the river.', 'मीरा: देख लिया']],
    ['highlight', '00FF00', 'आशा', ['आशा: कौन सी चिड़िया?', 'आशा: नीली वाली?']],
    ['ink', 'FF0000', 'आशा', ['मीरा: रास्ता']], // an answer, though nobody has said anything before: the stroke stays Asha's
    ['underline', 'FF0000', 'आशा', []],
  ]);
  assert.match(objects(after).get([...objects(before)].find(([, body]) => /\/FileAttachment/.test(body))[0]), /feathers|FS/);
  const [light2, gone] = shows(after, 1, [[338, 123], [150, 442.5]]);
  assert.ok(isLike(gone, [255, 255, 255]), `the square is still there: ${gone}`);
  assert.ok(light2[1] > light2[0] + 30, `the mark is not green: ${light2}`);
});

test('a finger finds the mark that it means', async () => {
  await openPdf(fixture('marked.pdf'));
  const at = async (x, y, onlyInk = false) => {
    const id = await call('markInPdfAt', ...await spot(x, y), onlyInk);
    return id && (await marks()).find((one) => one.id === id).kind;
  };
  assert.equal(await at(200, 135), 'highlight');
  assert.equal(await at(507, 88), 'note');
  assert.equal(await at(350, 522), 'ink');
  assert.equal(await at(350, 527), 'ink'); // a little beside
  assert.equal(await at(390, 545), null); // inside the box around the stroke, but far from it
  assert.equal(await at(200, 135, true), null);
  assert.equal(await at(350, 522, true), 'ink');
  assert.equal(await at(300, 700), null);
  assert.equal(await at(130, 630), null); // the link
});

test('on a page that lies on its side, marks come to where the finger is', async () => {
  await openPdf(fixture('marked.pdf'));
  await page.evaluate(() => window.Asc.editor.goToPage(1));
  await page.waitForFunction(() => window.Asc.editor.getCurrentPage() === 1);
  const [x, y] = await page.evaluate(() => {
    const { left, top, width, height } = document.getElementById('holder').getBoundingClientRect();
    return [left + width / 2, top + height / 2];
  });
  const place = await call('placeOnPdfPage', x, y);
  assert.equal(place.page, 1);
  assert.ok(place.x > 0 && place.x < WIDTH && place.y > 0 && place.y < HEIGHT, JSON.stringify(place));
  const seen = async (id) => {
    const { left, top, right, bottom } = await call('markSeenInPdf', id), holder = await page.locator('#holder').boundingBox();
    return [holder.x + (left + right) / 2, holder.y + (top + bottom) / 2];
  };
  const near = ([left, top]) => Math.hypot(left - x, top - y) < 3;
  const dot = await call('drawInPdf', 1, [[place.x, place.y]], RED, 4, 1, '');
  assert.ok(near(await seen(dot)), JSON.stringify([x, y, await seen(dot)]));
  const note = await call('noteInPdf', 1, place.x, place.y, 'यहाँ', '');
  assert.ok(near(await seen(note)), JSON.stringify([x, y, await seen(note)]));
});

test('the list leads to a mark on any page', async () => {
  await openPdf(fixture('marked.pdf'));
  const under = (await marks()).at(-1);
  await call('goToPdfMark', under.id);
  await page.waitForFunction(() => window.Asc.editor.getCurrentPage() === 1);
  await page.waitForFunction((id) => {
    const { top, bottom, left, right } = window.Daftar.markSeenInPdf(window.Asc.editor, id), { offsetWidth, offsetHeight } = document.getElementById('holder');
    return top >= 0 && bottom <= offsetHeight && left < offsetWidth && right > 0;
  }, under.id);
});

test('a file with a password keeps it', async () => {
  const before = fixture('locked.pdf');
  await openPdf(before, '1234');
  assert.equal(await chooseWord(120, 142), 'report');
  await call('markChosenInPdf', 'highlight', YELLOW, 0.4, 'मीरा');
  const after = await written(before, '1234');
  const look = (password) => page.evaluate(([file, password]) => window.Daftar.lookIntoPdf(Uint8Array.fromBase64(file), password), [after.toString('base64'), password]);
  assert.deepEqual(await look('1234'), { pages: 6, marks: 3, texts: {} }); // two links
  assert.equal(await look(''), null);
  assert.equal((await marks()).length, 1); // the shown file is as before
  await openPdf(after, '1234');
  assert.deepEqual((await marks()).map(({ kind, color, page }) => [kind, color, page]), [['highlight', YELLOW, 0]]);
});

test('a finished file is looked into, and a broken one is told from it', async () => {
  await openPdf(fixture('pages.pdf'));
  const look = (bytes) => page.evaluate((file) => window.Daftar.lookIntoPdf(Uint8Array.fromBase64(file), ''), Buffer.from(bytes).toString('base64'));
  const { pages, marks: count } = await look(fixture('marked.pdf'));
  assert.equal(pages, 2);
  assert.ok(count >= 10, String(count));
  assert.equal(await look(Buffer.from('%PDF-1.7 and nothing else')), null);
  assert.equal(await chooseWord(100, 92), 'Start'); // the shown file still works
});
