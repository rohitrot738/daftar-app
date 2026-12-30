import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createDocument } from '../../web/js/pdf/document.js';
import { pack, unpack } from '../../web/js/pdf/pack.js';

const bytes = (...list) => Uint8Array.from(list), text = (words) => new TextEncoder().encode(words);

test('a backup of a PDF gives back what went into it, also with line breaks and words in Hindi', () => {
  const what = { base: 'file-1.pdf', password: 'राज़\n"1"', pages: 6, marks: 3, sizes: [[595, 842, 90]], texts: { 'पता': 'पटना\nबिहार' }, isLess: true, changes: bytes(37, 10, 0, 255, 10) };
  assert.deepEqual(unpack(pack(what)), what);
  assert.deepEqual(unpack(pack({ ...what, changes: null })), { ...what, changes: null });
});

/** A viewer that only counts, and a converter that writes the changes behind the file. */
function start({ counts = { pages: 1, marks: 0 }, found = counts } = {}) {
  const shown = [], given = [], now = { changes: null, counts };
  const pdf = { password: () => 'x', counts: () => now.counts, changes: () => now.changes, look: () => found };
  const { engine, converter, hasRests } = createDocument(async (file, password) => { shown.push([new TextDecoder().decode(file), password]); return pdf; }, { markPdf: async (file, changes, password, fonts) => { given.push([password, fonts]); return Uint8Array.from([...file, ...changes]); } }, async () => ['0', '1']);
  return { shown, now, given, engine, converter, hasRests };
}

test('a file without changes stays the same', async () => {
  const { engine, converter, shown } = start(), file = text('%PDF');
  const { bin, media, parts } = await converter.toEditor(file);
  assert.deepEqual(parts, []);
  assert.equal(await engine.open(bin, media), true);
  assert.deepEqual(shown, [['%PDF', '']]);
  assert.equal(await converter.fromEditor(engine.bytes(), await engine.media()), file);
});

test('after a backup was opened, the file with its changes is the one that is changed further', async () => {
  const first = start();
  const { bin, media } = await first.converter.toEditor(text('%PDF'));
  await first.engine.open(bin, media);
  first.now.changes = text(' one');
  const second = start();
  assert.equal(await second.engine.open(first.engine.bytes(), await first.engine.media()), true);
  assert.deepEqual(second.shown, [['%PDF one', 'x']]);
  assert.deepEqual(second.given, [['x', ['0', '1']]]); // without the fonts nobody sees a text
  assert.deepEqual(Object.keys(await second.engine.media()), ['file-2.pdf']);
  second.now.changes = text(' two');
  assert.equal(new TextDecoder().decode(await second.converter.fromEditor(second.engine.bytes(), await second.engine.media())), '%PDF one two');
});

test('a file that lacks something is never handed out', async () => {
  const counts = { pages: 1, marks: 2, sizes: [[595, 842, 0]], texts: { name: 'आशा' } };
  for (const found of [null, { ...counts, marks: 1 }, { ...counts, pages: 2 }, { ...counts, sizes: [[595, 842, 90]] }, { ...counts, sizes: [[595, 700, 0]] }, { ...counts, texts: {} }]) {
    const { engine, converter } = start({ counts, found });
    const { bin, media } = await converter.toEditor(text('%PDF'));
    await engine.open(bin, media);
    await assert.rejects(converter.fromEditor(engine.bytes(), await engine.media()), { code: 'failed' });
  }
});

test('what was taken out is not in the file any more, and if it is, the page can say so', async () => {
  const counts = { pages: 1, marks: 0, sizes: [], texts: {}, isLess: true };
  const parts = ['%PDF-1.4\n', '1 0 obj\n<</Type/Catalog/Pages 2 0 R>>\nendobj\n', '2 0 obj\n<</Type/Pages/Kids[3 0 R]/Count 1>>\nendobj\n', '3 0 obj\n<</Type/Page/Parent 2 0 R>>\nendobj\n', '4 0 obj\n(gone)\nendobj\n'];
  const places = [1, 2, 3, 4].map((i) => `${String(parts.slice(0, i).join('').length).padStart(10, '0')} 00000 n \n`).join('');
  const old = `${parts.join('')}xref\n0 5\n0000000000 65535 f \n${places}trailer\n<</Root 1 0 R/Size 5>>\nstartxref\n${parts.join('').length}\n%%EOF\n`;
  for (const [file, isClean] of [[old, true], ['%PDF, but not as it should be', false]]) {
    const { engine, converter, hasRests } = start({ counts }), { bin, media } = await converter.toEditor(text(file));
    await engine.open(bin, media);
    const after = new TextDecoder().decode(await converter.fromEditor(engine.bytes(), await engine.media()));
    assert.equal(hasRests(), !isClean);
    if (isClean) assert.doesNotMatch(after, /gone/);
    else assert.equal(after, file);
  }
});

test('a backup knows that something was taken out before', async () => {
  const first = start({ counts: { pages: 1, marks: 0, isLess: true } }), { bin, media } = await first.converter.toEditor(text('%PDF'));
  await first.engine.open(bin, media);
  const second = start();
  await second.engine.open(first.engine.bytes(), await first.engine.media());
  assert.equal(unpack(second.engine.bytes()).isLess, true);
});

test('a signature is known', async () => {
  for (const [words, isSigned] of [['%PDF //ByteRang /ByteRange [0 1 2 3]', true], ['%PDF /ByteRang', false]]) {
    const { engine, converter } = start(), { bin, media } = await converter.toEditor(text(words));
    await engine.open(bin, media);
    assert.equal(engine.isSigned(), isSigned);
  }
});

test('a file whose form does not have what was written into it is not taken', async () => {
  const counts = { pages: 1, marks: 0, texts: { name: 'Asha', pin: '' } };
  for (const [texts, isTaken] of [[{ name: 'Asha', other: 'x' }, true], [{ name: 'Ash' }, false], [{}, false]]) {
    const { engine, converter, now } = start({ counts, found: { pages: 1, marks: 0, texts } }), { bin, media } = await converter.toEditor(text('%PDF'));
    await engine.open(bin, media);
    now.changes = bytes(1);
    const made = converter.fromEditor(engine.bytes(), await engine.media());
    if (isTaken) assert.ok(await made);
    else await assert.rejects(made, { name: 'ConvertError' });
  }
});
