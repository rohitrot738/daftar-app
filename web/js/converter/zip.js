// Zip files, the form in which the parts of a docx, xlsx or pptx are put together.
import { deflateSync, inflateSync } from '../vendor/fflate.js';
import { ConvertError } from './error.js';

const DIRECTORY_END = 0x06054b50, DIRECTORY_END_64 = 0x06064b50, LOCATOR_64 = 0x07064b50, ENTRY = 0x02014b50, LOCAL_ENTRY = 0x04034b50;
const FULL = 0xffffffff; // the real number is in the 64-bit field

/** What is in a zip file. */
export function readDirectory(bytes) {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  try {
    let end = bytes.length - 22;
    while (data.getUint32(end, true) !== DIRECTORY_END) end--; // a comment may follow; runs out of the file when there is none
    let count = data.getUint16(end + 10, true), at = data.getUint32(end + 16, true);
    if (end >= 20 && data.getUint32(end - 20, true) === LOCATOR_64) {
      const end64 = long(data, end - 12);
      if (data.getUint32(end64, true) !== DIRECTORY_END_64) throw new RangeError('64-bit end is missing');
      count = long(data, end64 + 32);
      at = long(data, end64 + 48);
    }

    const entries = [];
    for (; entries.length < count;) {
      if (data.getUint32(at, true) !== ENTRY) throw new RangeError('directory breaks off');
      const [nameLength, extraLength, commentLength] = [28, 30, 32].map((offset) => data.getUint16(at + offset, true));
      const extra = at + 46 + nameLength;
      const [size, packedSize, start] = sizes(data, at, extra, extra + extraLength);
      entries.push({
        name: new TextDecoder().decode(bytes.subarray(at + 46, extra)),
        method: data.getUint16(at + 10, true), crc: data.getUint32(at + 16, true), size, packedSize, start,
      });
      at = extra + extraLength + commentLength;
    }
    return entries.filter((entry) => !entry.name.endsWith('/'));
  } catch (error) {
    if (error instanceof RangeError) throw new ConvertError('damaged', error.message);
    throw error;
  }
}

const long = (data, at) => Number(data.getBigUint64(at, true));

function sizes(data, entry, extra, extraEnd) {
  const values = [24, 20, 42].map((offset) => data.getUint32(entry + offset, true)); // size, packed size, start
  while (extra < extraEnd && data.getUint16(extra, true) !== 1) extra += 4 + data.getUint16(extra + 2, true);
  let at = extra + 4;
  return values.map((value) => {
    if (value !== FULL) return value;
    at += 8;
    return long(data, at - 8);
  });
}

/** The content of one entry, every byte checked. */
export function unpack(bytes, entry) {
  const { name, method, crc, size } = entry;
  let content;
  try {
    const packed = packedContent(bytes, entry);
    content = method === 0 ? packed : inflateSync(packed, { out: new Uint8Array(size) });
  } catch (error) {
    throw new ConvertError('damaged', `${name}: ${error.message}`);
  }
  if (content.length !== size || checksum(content) !== crc) throw new ConvertError('damaged', `${name} has wrong bytes`);
  return content;
}

function packedContent(bytes, { packedSize, start }) {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  if (data.getUint32(start, true) !== LOCAL_ENTRY) throw new Error('is not where it should be');
  const from = start + 30 + data.getUint16(start + 26, true) + data.getUint16(start + 28, true);
  return bytes.subarray(from, from + packedSize);
}

/**
 * The same zip file with another text in some of its entries.
 * @param {(name: string) => ((text: string) => string) | null | undefined} change what makes the new text of an entry
 * @param {RegExp} [worth] what must be in an entry of up to 40 MB to make it worth the memory for all of its text. At most 100 letters
 */
export function rewrite(bytes, change, worth) {
  const changed = {};
  for (const entry of readDirectory(bytes)) {
    const write = change(entry.name), content = write && unpack(bytes, entry);
    if (!write || (worth && !has(content, worth))) continue;
    const before = new TextDecoder().decode(content), after = write(before);
    if (after !== before) changed[entry.name] = new TextEncoder().encode(after);
  }
  return Object.keys(changed).length ? replaceEntries(bytes, changed) : bytes;
}

function has(content, pattern) {
  const letters = new TextDecoder('latin1');
  for (let at = 0; at < content.length; at += 1e6) if (pattern.test(letters.decode(content.subarray(at, at + 1e6 + 100)))) return true;
  return false;
}

/** The same zip file with other content in some of its entries: {name: bytes}. A name that it does not have is passed over. */
export function replaceEntries(bytes, contents) {
  return pack(readDirectory(bytes).map((entry) => (contents[entry.name] ? { name: entry.name, content: contents[entry.name] } : { ...entry, packed: packedContent(bytes, entry) })));
}

/** The same zip file with other content in some of its entries, and with those that it does not have yet. */
export function changeEntries(bytes, contents) {
  const entries = readDirectory(bytes), isNew = (name) => entries.every((entry) => entry.name !== name);
  return pack([
    ...entries.map((entry) => (contents[entry.name] ? { name: entry.name, content: contents[entry.name] } : { ...entry, packed: packedContent(bytes, entry) })),
    ...Object.entries(contents).filter(([name]) => isNew(name)).map(([name, content]) => ({ name, content })),
  ]);
}

/** The same zip file with other names for some of its entries. @param {Map<string, string>} names */
export function renameEntries(bytes, names) {
  return pack(readDirectory(bytes).map((entry) => ({ ...entry, name: names.get(entry.name) ?? entry.name, packed: packedContent(bytes, entry) })));
}

/**
 * A zip file.
 * @param {({name: string, content: Uint8Array}|{name: string, method: number, crc: number, size: number, packed: Uint8Array})[]} entries
 *   the second form: packed already
 */
export function pack(entries) {
  const files = [], directory = [];
  let start = 0;
  for (const entry of entries) {
    const name = new TextEncoder().encode(entry.name), { content } = entry;
    const packed = content ? deflateSync(content) : entry.packed;
    const { method, crc, size } = content ? { method: 8, crc: checksum(content), size: content.length } : entry;
    // Version 2.0, a name in UTF-8, and the first day that zip knows, as in the files of Office.
    const about = [[2, 20], [2, 0x800], [2, method], [2, 0], [2, 0x21], [4, crc], [4, packed.length], [4, size], [2, name.length], [2, 0]];
    files.push(numbers([4, LOCAL_ENTRY], ...about), name, packed);
    directory.push(numbers([4, ENTRY], [2, 20], ...about, [2, 0], [2, 0], [2, 0], [4, 0], [4, start]), name);
    start += 30 + name.length + packed.length;
  }
  const count = directory.length / 2;
  return join([...files, ...directory, numbers([4, DIRECTORY_END], [2, 0], [2, 0], [2, count], [2, count], [4, lengthOf(directory)], [4, start], [2, 0])]);
}

/** Numbers as a zip file has them, the lowest byte first. Each is [how many bytes, value]. */
const numbers = (...fields) => Uint8Array.from(fields.flatMap(([length, value]) => Array.from({ length }, (_, i) => (value / 2 ** (8 * i)) & 255)));
const lengthOf = (pieces) => pieces.reduce((sum, { length }) => sum + length, 0);

function join(pieces) {
  const all = new Uint8Array(lengthOf(pieces));
  let at = 0;
  for (const piece of pieces) {
    all.set(piece, at);
    at += piece.length;
  }
  return all;
}

const TABLE = Uint32Array.from({ length: 256 }, (_, value) => {
  for (let bit = 0; bit < 8; bit++) value = value & 1 ? (value >>> 1) ^ 0xedb88320 : value >>> 1;
  return value;
});

function checksum(bytes) {
  let crc = -1;
  for (let i = 0; i < bytes.length; i++) crc = TABLE[(crc ^ bytes[i]) & 255] ^ (crc >>> 8);
  return ~crc >>> 0;
}
