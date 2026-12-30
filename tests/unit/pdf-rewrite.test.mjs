// What is taken out of a PDF must not lie in the file any more. The files here are made by hand, as small as they can be.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { deflateSync } from 'node:zlib';
import { inShort } from '../../web/js/pdf/pages.js';
import { withoutRests } from '../../web/js/pdf/rewrite.js';

const text = (bytes) => Buffer.from(bytes).toString('latin1');
const stream = (content, entries = '') => `<<${entries}/Length ${content.length}>>\nstream\n${content}\nendstream`;

/** A file being written: objects one after the other, and a table for those since the last one. */
function write() {
  let all = '%PDF-1.4\n', since = new Map(), last = null;
  return {
    put(num, body) {
      since.set(num, all.length);
      all += `${num} 0 obj\n${body}\nendobj\n`;
    },
    at: () => all.length,
    /** @param {number[]} free  objects that are gone from here on */
    table(trailer, free = []) {
      const from = all.length;
      all += 'xref\n0 1\n0000000000 65535 f \n';
      for (const [num, at] of since) all += `${num} 1\n${String(at).padStart(10, '0')} 00000 n \n`;
      for (const num of free) all += `${num} 1\n0000000000 00001 f \n`;
      all += `trailer\n<<${trailer}${last === null ? '' : `/Prev ${last}`}>>\nstartxref\n${from}\n%%EOF\n`;
      last = from;
      since = new Map();
    },
    end: (from) => { all += `startxref\n${from}\n%%EOF\n`; },
    bytes: (more = '') => Uint8Array.from(Buffer.from(all + more, 'latin1')),
  };
}
const page = (content) => `<</Type/Page/Parent 2 0 R/MediaBox[0 0 200 200]/Contents ${content} 0 R>>`;
function twoPages() {
  const file = write();
  file.put(1, '<</Type/Catalog/Pages 2 0 R/Lang(a \\) b)>>');
  file.put(2, '<</Type/Pages/Kids[3 0 R 5 0 R]/Count 2>>');
  file.put(3, page(4));
  file.put(4, stream('BT (kept) Tj ET'));
  file.put(5, page(6));
  file.put(6, stream('BT (secret) Tj ET'));
  file.table('/Size 7/Root 1 0 R/ID[<01><02>]');
  return file;
}

test('a page that an update took out is no longer in the file, and all that is left is as it was', async () => {
  const file = twoPages();
  file.put(2, '<</Type/Pages/Kids[3 0 R]/Count 1>>');
  file.table('/Size 7/Root 1 0 R/ID[<01><03>]', [5]);
  const before = text(file.bytes()), after = text(await withoutRests(file.bytes()));
  assert.match(before, /secret/);
  assert.doesNotMatch(after, /secret|Kids\[3 0 R 5 0 R\]/);
  for (const object of ['1 0 obj\n<</Type/Catalog/Pages 2 0 R/Lang(a \\) b)>>\nendobj', `3 0 obj\n${page(4)}\nendobj`, `4 0 obj\n${stream('BT (kept) Tj ET')}\nendobj`, '2 0 obj\n<</Type/Pages/Kids[3 0 R]/Count 1>>\nendobj']) assert.ok(after.includes(object), object);
  assert.equal(after.split('%%EOF').length, 2);
  assert.match(after, /\/Root 1 0 R\/ID \[<01><03>\]/);
  assert.equal(text(await withoutRests(Buffer.from(after, 'latin1'))).match(/\d+ 0 obj\n<<\/Type\/Page\//g).length, 1, 'and what comes out can be read again');
});

test('something behind the end of the file does no harm', async () => {
  assert.match(text(await withoutRests(twoPages().bytes('\0\0 junk'))), /secret/); // it is still in use
});

/** A table as a stream, with rows told by how they differ from the one above. */
function packedFile(trailer = '') {
  const file = write(), rows = [];
  const know = (num, ...row) => { rows[num] = row; };
  const inside = [[1, '<</Type/Catalog/Pages 2 0 R>>'], [2, '<</Type/Pages/Kids[3 0 R]/Count 1>>'], [3, page(4)], [7, '(secret)']];
  let head = '', body = '';
  for (const [num, object] of inside) {
    head += `${num} ${body.length} `;
    body += `${object}\n`;
  }
  know(0, 0, 0, 0);
  inside.forEach(([num], i) => know(num, 2, 5, i));
  know(4, 1, file.at(), 0);
  file.put(4, stream('BT (kept) Tj ET'));
  know(5, 1, file.at(), 0);
  file.put(5, stream(deflateSync(head + body).toString('latin1'), `/Type/ObjStm/N ${inside.length}/First ${head.length}/Filter/FlateDecode`));
  const from = file.at();
  know(6, 1, from, 0);
  let above = [0, 0, 0, 0];
  const folded = Buffer.concat(rows.map(([kind, one, other]) => {
    const row = [kind, one >> 8, one & 255, other], told = [2, ...row.map((byte, i) => (byte - above[i]) & 255)];
    above = row;
    return Buffer.from(told);
  }));
  file.put(6, stream(deflateSync(folded).toString('latin1'), `/Type/XRef/Size 8/W[1 2 1]/Root 1 0 R${trailer}/Filter/FlateDecode/DecodeParms<</Predictor 12/Columns 4>>`));
  file.end(from);
  return file.bytes();
}

test('objects that are packed together are read, and only those in use are packed again', async () => {
  const once = await withoutRests(packedFile()), twice = await withoutRests(once);
  assert.match(text(twice), /4 0 obj\n<<\/Length 15>>\nstream\nBT \(kept\) Tj ET\nendstream\nendobj/);
  assert.match(text(once), /\/Type\/ObjStm\/N 3\//); // 7 is not in use
  assert.match(text(twice), /\/Type\/ObjStm\/N 3\//);
});

test('a file whose password also locks where things are stays as it is', async () => {
  await assert.rejects(withoutRests(packedFile('/Encrypt 7 0 R')), /locked/);
});

test('a file that is out of order stays as it is', async () => {
  const bytes = Buffer.from(twoPages().bytes()), at = bytes.indexOf('endstream');
  bytes.write('endstreaX', at, 'latin1');
  await assert.rejects(withoutRests(new Uint8Array(bytes)), /without an end/);
});

test('pages are named as people write them', () => {
  assert.deepEqual([[0], [1, 2, 3], [0, 1, 6], [2, 4, 5]].map(inShort), ['1', '2-4', '1-2, 7', '3, 5-6']);
});
