// What is taken out of a PDF still lies in the file, where a program can find it: changes only go behind what was there. This writes
// the file anew with everything that is in use, byte for byte and under the same numbers, and without the rest. What leads to
// something that is no longer there leads to nothing then, as the rules for PDFs want it.

const SPACE = new Set([0, 9, 10, 12, 13, 32]), SIGNS = new Set(Array.from('()<>[]{}/%', (sign) => sign.charCodeAt(0)));
const IN_ONE = 200; // so many small objects are packed together
const inBytes = (text) => Uint8Array.from(text, (letter) => letter.charCodeAt(0));

class Ref {
  constructor(num) { this.num = num; }
}

function join(parts) {
  const all = new Uint8Array(parts.reduce((length, part) => length + part.length, 0));
  let at = 0;
  for (const part of parts) {
    all.set(part, at);
    at += part.length;
  }
  return all;
}

// ---- the language of a PDF ----

/** Reads values from a place on: a Map for a dictionary, a list, a Ref, a number, a name as "/Name". What a text says does not matter here. */
function createParser(bytes, at) {
  const fail = (what) => { throw new Error(`${what} at ${at}`); };
  function skip() {
    for (;;) {
      while (SPACE.has(bytes[at])) at++;
      if (bytes[at] !== 37) return; // a comment
      while (at < bytes.length && bytes[at] !== 10 && bytes[at] !== 13) at++;
    }
  }
  function word() {
    let text = '';
    skip();
    while (at < bytes.length && !SPACE.has(bytes[at]) && !SIGNS.has(bytes[at])) text += String.fromCharCode(bytes[at++]);
    return text;
  }
  function key() {
    if (bytes[at] !== 47) fail('no name');
    at++;
    return SPACE.has(bytes[at]) ? '' : word();
  }
  /** @param {(key: string) => void} read  is called in front of every value, and reads it */
  function dictionary(read) {
    skip();
    if (bytes[at] !== 60 || bytes[at + 1] !== 60) fail('no dictionary');
    at += 2;
    for (skip(); bytes[at] !== 62; skip()) read(key());
    at += 2;
  }
  function text() {
    let deep = 0;
    do {
      const sign = bytes[at++];
      if (sign === 92) at++;
      else if (sign === 40) deep++;
      else if (sign === 41) deep--;
      if (at > bytes.length) fail('a text without an end');
    } while (deep);
    return '()';
  }
  function value() {
    skip();
    const sign = bytes[at];
    if (sign === 47) return `/${key()}`;
    if (sign === 40) return text();
    if (sign === 91) {
      const all = [];
      at++;
      for (skip(); bytes[at] !== 93; skip()) all.push(value());
      at++;
      return all;
    }
    if (sign === 60 && bytes[at + 1] === 60) {
      const all = new Map();
      dictionary((name) => all.set(name, value()));
      return all;
    }
    if (sign === 60) {
      at = bytes.indexOf(62, at) + 1;
      if (!at) fail('a text without an end');
      return '()';
    }
    const one = word();
    if (!one) fail('something strange');
    if (!/^\d+$/.test(one)) return /^[-+.\d]+$/.test(one) ? Number(one) : one;
    const behind = at;
    if (/^\d+$/.test(word())) {
      skip();
      if (bytes[at] === 82 && (at + 1 >= bytes.length || SPACE.has(bytes[at + 1]) || SIGNS.has(bytes[at + 1]))) {
        at++;
        return new Ref(Number(one));
      }
    }
    at = behind;
    return Number(one);
  }
  return { value, word, skip, dictionary, at: () => at, goTo(place) { at = place; } };
}

/** The bytes of one entry of a dictionary. */
function entryOf(bytes, start, wanted) {
  const parser = createParser(bytes, start);
  let found = null;
  parser.dictionary((name) => {
    parser.skip();
    const from = parser.at();
    parser.value();
    if (name === wanted) found = bytes.subarray(from, parser.at());
  });
  return found;
}

// ---- packed streams ----

async function through(bytes, change) {
  const parts = [], reader = new Blob([bytes]).stream().pipeThrough(change).getReader();
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      parts.push(value);
    }
  } catch (error) {
    if (!parts.length) throw error; // some files have a sign too many at the end of a stream
  }
  return join(parts);
}

/** Each row is told by how it differs from the one above it and what stands to the left. */
function unfold(bytes, wide, step) {
  const rows = Math.floor(bytes.length / (wide + 1)), plain = new Uint8Array(rows * wide);
  for (let row = 0; row < rows; row++) {
    const kind = bytes[row * (wide + 1)], from = row * wide;
    for (let i = 0; i < wide; i++) {
      const left = i < step ? 0 : plain[from + i - step], above = row ? plain[from + i - wide] : 0, corner = i < step || !row ? 0 : plain[from + i - wide - step];
      const guess = left + above - corner, [toLeft, toAbove, toCorner] = [left, above, corner].map((one) => Math.abs(guess - one));
      const near = toLeft <= toAbove && toLeft <= toCorner ? left : toAbove <= toCorner ? above : corner;
      plain[from + i] = bytes[row * (wide + 1) + 1 + i] + [0, left, above, (left + above) >> 1, near][kind];
    }
  }
  return plain;
}

/** What is in a stream that tells of other objects. Pictures and pages are copied as they are. */
async function unpacked({ value, data }) {
  const [filter, ...more] = [value.get('Filter') ?? []].flat(), [how] = [value.get('DecodeParms') ?? []].flat();
  if (more.length || (filter && filter !== '/FlateDecode')) throw new Error(`packed with ${filter} ${more}`);
  if (!filter) return data;
  const plain = await through(data, new DecompressionStream('deflate')), guess = how?.get?.('Predictor') ?? 1;
  if (guess < 2) return plain;
  if (guess < 10) throw new Error(`folded in the way ${guess}`);
  const bits = (how.get('Colors') ?? 1) * (how.get('BitsPerComponent') ?? 8);
  return unfold(plain, Math.ceil(bits * (how.get('Columns') ?? 1) / 8), Math.max(1, bits >> 3));
}

// ---- the file ----

/** @returns {{num: number, gen: number, value: *, data: Uint8Array|null, bytes: Uint8Array}} bytes: from its number to its end */
function objectAt(bytes, place, lengthOf) {
  const parser = createParser(bytes, place);
  parser.skip();
  const from = parser.at(), num = Number(parser.word()), gen = Number(parser.word());
  if (parser.word() !== 'obj') throw new Error(`no object at ${place}`);
  const value = parser.value();
  let data = null, last = parser.word();
  if (last === 'stream') {
    let start = parser.at();
    if (bytes[start] === 13) start++;
    if (bytes[start] === 10) start++;
    const end = start + lengthOf(value.get('Length'));
    data = bytes.subarray(start, end);
    parser.goTo(end);
    if (parser.word() !== 'endstream') throw new Error(`a stream without an end at ${place}`);
    last = parser.word();
  }
  if (last !== 'endobj') throw new Error(`an object without an end at ${place}`);
  return { num, gen, value, data, bytes: bytes.subarray(from, parser.at()) };
}

/** @returns {Promise<{places: Map<number, {at?: number, pack?: number}|null>, trailer: Map, start: number}>} where each object is, in the file or in a pack. null: it is not in use. start: where the trailer is */
async function readPlaces(bytes) {
  const sought = inBytes('startxref');
  let end = bytes.length - sought.length;
  while (end >= 0 && !sought.every((byte, i) => bytes[end + i] === byte)) end--;
  const places = new Map(), done = new Set(), left = [createParser(bytes, end + sought.length).value()];
  let trailer = null, start = 0;
  const know = (num, place) => { if (!places.has(num)) places.set(num, place); }; // the newest is read first
  while (left.length) {
    const at = left.shift(), parser = createParser(bytes, at);
    if (done.has(at)) continue;
    done.add(at);
    let its, from;
    if (parser.word() === 'xref') {
      for (let first = parser.word(); first !== 'trailer'; first = parser.word()) {
        const count = Number(parser.word());
        if (!/^\d+$/.test(first) || !Number.isInteger(count)) throw new Error('a table that nobody can read');
        for (let i = 0; i < count; i++) {
          const place = Number(parser.word());
          parser.word();
          know(Number(first) + i, parser.word() === 'n' ? { at: place } : null);
        }
      }
      parser.skip();
      from = parser.at();
      its = parser.value();
    } else {
      const table = objectAt(bytes, at, Number), rows = await unpacked(table), sizes = table.value.get('W'), wide = sizes.reduce((a, b) => a + b);
      its = table.value;
      const head = createParser(bytes, at);
      for (let i = 0; i < 3; i++) head.word();
      head.skip();
      from = head.at();
      const parts = its.get('Index') ?? [0, its.get('Size')];
      let row = 0;
      for (let k = 0; k < parts.length; k += 2) for (let i = 0; i < parts[k + 1]; i++, row++) {
        let next = row * wide;
        const [kind, one] = sizes.map((size, field) => {
          let number = size || field ? 0 : 1; // without a kind it is in use
          for (const until = next + size; next < until; next++) number = number * 256 + rows[next];
          return number;
        });
        know(parts[k] + i, kind === 1 ? { at: one } : kind === 2 ? { pack: one } : null);
      }
    }
    if (!trailer) [trailer, start] = [its, from];
    for (const older of ['XRefStm', 'Prev']) if (its.has(older)) left.push(its.get(older));
  }
  return { places, trailer, start };
}

/** @returns {Promise<Map<number, {num: number, gen: number, value: *, bytes: Uint8Array, isPacked: boolean}>>} */
async function readObjects(bytes, places) {
  const all = new Map();
  const plain = (num) => {
    const found = objectAt(bytes, places.get(num).at, lengthOf);
    if (found.num !== num) throw new Error(`${found.num} is where ${num} should be`);
    return found;
  };
  const lengthOf = (length) => (length instanceof Ref ? all.get(length.num)?.value ?? plain(length.num).value : length);
  for (const pack of new Set(Array.from(places.values(), (place) => place?.pack).filter((num) => num !== undefined))) {
    const its = plain(pack), inside = await unpacked(its), head = createParser(inside, 0), numbers = Array.from({ length: 2 * its.value.get('N') }, () => Number(head.word()));
    for (let i = 0; i < numbers.length; i += 2) {
      if (places.get(numbers[i])?.pack !== pack) continue;
      const parser = createParser(inside, its.value.get('First') + numbers[i + 1]);
      parser.skip();
      const from = parser.at(), value = parser.value();
      all.set(numbers[i], { num: numbers[i], gen: 0, value, bytes: inside.subarray(from, parser.at()), isPacked: true });
    }
  }
  for (const [num, place] of places) if (place?.at) {
    try {
      all.set(num, { ...plain(num), isPacked: false });
    } catch (fault) {
      all.set(num, { num, fault }); // perhaps nobody needs it
    }
  }
  return all;
}

// ---- what is in use ----

const refsIn = (value) => (value instanceof Ref ? [value.num] : Array.isArray(value) ? value.flatMap(refsIn) : value instanceof Map ? refsIn([...value.values()]) : []);

/** @returns {Set<number>} the objects that the file needs */
function findUsed(objects, trailer) {
  const valueOf = (thing) => { while (thing instanceof Ref) thing = objects.get(thing.num)?.value; return thing; };
  const list = (thing) => { const all = valueOf(thing); return Array.isArray(all) ? all : []; };

  const pages = new Set(), done = new Set();
  (function walk(node) {
    for (const kid of list(valueOf(node)?.get('Kids'))) {
      if (!(kid instanceof Ref) || done.has(kid.num)) throw new Error('strange pages');
      done.add(kid.num);
      if (valueOf(kid)?.has('Kids')) walk(kid);
      else pages.add(kid.num);
    }
  })(valueOf(trailer.get('Root')).get('Pages'));
  if (!pages.size) throw new Error('no pages');

  const oldPages = new Set([...objects.values()].filter(({ num, value }) => value instanceof Map && value.get('Type') === '/Page' && !pages.has(num)).map(({ num }) => num));
  const marksOn = (some) => new Set([...some].flatMap((num) => refsIn(list(objects.get(num).value.get('Annots')))));
  const marks = marksOn(pages), oldMarks = marksOn(oldPages);
  const isOldPage = (page) => page instanceof Ref && oldPages.has(page.num);

  /** What belongs to nothing but pages that are no longer there: their marks, the fields of a form on them, and what the file tells to those who cannot see them. */
  const known = new Map();
  function isOld(num) {
    if (known.has(num)) return known.get(num);
    known.set(num, false); // while it goes in a circle
    const its = objects.get(num)?.value;
    known.set(num, its instanceof Map && (oldPages.has(num) || (!marks.has(num) && (oldMarks.has(num) || (its.has('Rect') && isOldPage(its.get('P'))))) || isOldField(its) || isOldTale(its)));
    return known.get(num);
  }
  function isOldField(its) {
    const kids = its.has('T') || its.has('FT') ? refsIn(list(its.get('Kids'))) : [];
    return kids.length > 0 && kids.every(isOld);
  }
  function isOldTale(its) {
    if (!its.has('S') || !its.has('P') || its.has('Rect')) return false;
    const page = its.get('Pg'), flat = (kids) => (Array.isArray(valueOf(kids)) ? valueOf(kids).flatMap(flat) : [kids]), parts = its.has('K') ? flat(its.get('K')) : [];
    const isOldPart = (part) => (part instanceof Ref ? isOld(part.num) : part instanceof Map ? isOldPage(part.get('Pg') ?? page) || refsIn(part.get('Obj')).some(isOld) : isOldPage(page));
    return parts.length ? parts.every(isOldPart) : isOldPage(page);
  }

  const used = new Set(), left = refsIn(['Root', 'Info', 'Encrypt'].map((key) => trailer.get(key)));
  while (left.length) {
    const num = left.pop(), its = objects.get(num);
    if (!its || used.has(num) || isOld(num)) continue;
    if (its.fault) throw its.fault;
    used.add(num);
    for (const next of refsIn(its.value)) left.push(next);
  }
  return used;
}

// ---- writing ----

/**
 * @param {Uint8Array} bytes  a PDF
 * @returns {Promise<Uint8Array>} the same without what is no longer in use
 * @throws {Error} when it cannot be read like this: it is out of order, or its password also locks where things are
 */
export async function withoutRests(bytes) {
  const { places, trailer, start } = await readPlaces(bytes);
  if (trailer.has('Encrypt') && [...places.values()].some((place) => place?.pack !== undefined)) throw new Error('its lists are locked');
  const objects = await readObjects(bytes, places), used = [...findUsed(objects, trailer)].sort((a, b) => a - b).map((num) => objects.get(num));

  const version = String.fromCharCode(...bytes.subarray(0, 8)), parts = [inBytes(`${version.startsWith('%PDF-') && version > '%PDF-1.5' ? version : '%PDF-1.5'}\n%\xe2\xe3\xcf\xd3\n`)], rows = new Map([[0, [0, 0, 65535]]]);
  let length = parts[0].length, next = 1;
  for (const num of [...places.keys(), ...used.map((one) => one.num)]) next = Math.max(next, num + 1);
  const put = (num, gen, ...pieces) => {
    rows.set(num, [1, length, gen]);
    for (const piece of [...pieces, inBytes('\n')]) {
      parts.push(piece);
      length += piece.length;
    }
  };
  const putStream = async (num, entries, content) => {
    const packed = await through(content, new CompressionStream('deflate'));
    put(num, 0, inBytes(`${num} 0 obj\n<<${entries}/Filter/FlateDecode/Length ${packed.length}>>\nstream\n`), packed, inBytes('\nendstream\nendobj'));
  };

  for (const { num, gen, bytes: its, isPacked } of used) if (!isPacked) put(num, gen, its);
  const small = used.filter(({ isPacked }) => isPacked);
  for (let i = 0; i < small.length; i += IN_ONE) {
    const some = small.slice(i, i + IN_ONE), pack = next++;
    let at = 0;
    const head = some.map(({ num, bytes: its }, k) => {
      const entry = `${num} ${at} `;
      rows.set(num, [2, pack, k]);
      at += its.length + 1;
      return entry;
    }).join('');
    await putStream(pack, `/Type/ObjStm/N ${some.length}/First ${head.length}`, join([inBytes(head), ...some.flatMap(({ bytes: its }) => [its, inBytes('\n')])]));
  }

  const from = length, table = next++;
  rows.set(table, [1, from, 0]);
  const numbers = [...rows.keys()].sort((a, b) => a - b), content = new DataView(new ArrayBuffer(7 * numbers.length)), index = [];
  numbers.forEach((num, i) => {
    const [kind, one, other] = rows.get(num);
    content.setUint8(7 * i, kind);
    content.setUint32(7 * i + 1, one);
    content.setUint16(7 * i + 5, other);
    if (i && num === numbers[i - 1] + 1) index[index.length - 1]++;
    else index.push(num, 1);
  });
  const kept = ['Root', 'Info', 'ID', 'Encrypt'].map((key) => [key, entryOf(bytes, start, key)]).filter(([, entry]) => entry).map(([key, entry]) => `/${key} ${String.fromCharCode(...entry)}`).join('');
  await putStream(table, `/Type/XRef/Size ${next}/W[1 4 2]/Index[${index.join(' ')}]${kept}`, new Uint8Array(content.buffer));
  parts.push(inBytes(`startxref\n${from}\n%%EOF\n`));
  return join(parts);
}
