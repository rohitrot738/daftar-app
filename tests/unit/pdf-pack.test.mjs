import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createDocument } from '../../web/js/pdf/document.js';
import { pack, unpack } from '../../web/js/pdf/pack.js';

const bytes = (...list) => Uint8Array.from(list), text = (words) => new TextEncoder().encode(words);

test('a backup of a PDF gives back what went into it, also with line breaks and words in Hindi', () => {
  const what = { base: 'file-1.pdf', password: 'राज़\n"1"', pages: 6, marks: 3, texts: { 'पता': 'पटना\nबिहार' }, changes: bytes(37, 10, 0, 255, 10) };
  assert.deepEqual(unpack(pack(what)), what);
  assert.deepEqual(unpack(pack({ ...what, changes: null })), { ...what, changes: null });
});

/** A viewer that only counts, and a converter that writes the changes behind the file. */
function start({ counts = { pages: 1, marks: 0 }, found = counts } = {}) {
  const shown = [], given = [], now = { changes: null, counts };
  const pdf = { password: () => 'x', counts: () => now.counts, changes: () => now.changes, look: () => found };
  const { engine, converter } = createDocument(async (file, password) => { shown.push([new TextDecoder().decode(file), password]); return pdf; }, { markPdf: async (file, changes, password, fonts) => { given.push([password, fonts]); return Uint8Array.from([...file, ...changes]); } }, async () => ['0', '1']);
  return { shown, now, given, engine, converter };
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
  for (const found of [null, { pages: 1, marks: 1 }, { pages: 2, marks: 2 }]) {
    const { engine, converter } = start({ counts: { pages: 1, marks: 2 }, found });
    const { bin, media } = await converter.toEditor(text('%PDF'));
    await engine.open(bin, media);
    await assert.rejects(converter.fromEditor(engine.bytes(), await engine.media()), { code: 'failed' });
  }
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
