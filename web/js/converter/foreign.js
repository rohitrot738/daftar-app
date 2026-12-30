// Files that are not a docx, xlsx or pptx: which ones the app can open. core.js makes one of the three of them.
// What a file is called says little: banks send web pages that are called xls, and some apps give no name at all.
import { readDirectory, unpack } from './zip.js';

const OPEN = 'application/vnd.oasis.opendocument', NEW = 'application/vnd.openxmlformats-officedocument', EXCEL = 'application/vnd.ms-excel', POWERPOINT = 'application/vnd.ms-powerpoint';

// Each with the name that other apps know it by.
const FORMATS = {
  word: {
    docx: `${NEW}.wordprocessingml.document`, docm: 'application/vnd.ms-word.document.macroEnabled.12', dotx: `${NEW}.wordprocessingml.template`, dotm: 'application/vnd.ms-word.template.macroEnabled.12',
    doc: 'application/msword', odt: `${OPEN}.text`, fodt: `${OPEN}.text-flat-xml`, rtf: 'application/rtf', txt: 'text/plain', html: 'text/html',
  },
  cell: {
    xlsx: `${NEW}.spreadsheetml.sheet`, xlsm: `${EXCEL}.sheet.macroEnabled.12`, xltx: `${NEW}.spreadsheetml.template`, xltm: `${EXCEL}.template.macroEnabled.12`,
    xlsb: `${EXCEL}.sheet.binary.macroEnabled.12`, xls: EXCEL, ods: `${OPEN}.spreadsheet`, fods: `${OPEN}.spreadsheet-flat-xml`, csv: 'text/csv', table: EXCEL,
  },
  slide: {
    pptx: `${NEW}.presentationml.presentation`, pptm: `${POWERPOINT}.presentation.macroEnabled.12`, ppsx: `${NEW}.presentationml.slideshow`, ppsm: `${POWERPOINT}.slideshow.macroEnabled.12`,
    potx: `${NEW}.presentationml.template`, potm: `${POWERPOINT}.template.macroEnabled.12`, ppt: POWERPOINT, odp: `${OPEN}.presentation`,
  },
  pdf: { pdf: 'application/pdf' }, // it has a page of its own, and the converter never gets it
};
const typeOf = (ext) => Object.keys(FORMATS).find((type) => ext in FORMATS[type]) ?? null;
const format = (ext) => (ext ? { ext, type: typeOf(ext) } : null);

export const mimeOf = (ext) => FORMATS[typeOf(ext)][ext];

/** Whether it is a file that the app cannot write again as it was. */
export const isForeign = (ext) => !['docx', 'xlsx', 'pptx', 'pdf'].includes(ext);

/**
 * @returns {{ext: string, type: 'word'|'cell'|'slide'|'pdf'|null}|null} null: none that the app can open
 *   ext: the usual ending of such a file, or 'locked': it has a password. Then its name must tell the type, or nothing does.
 *   'table': a web page with tables
 */
export function formatOf(name, bytes) {
  const ending = name.toLowerCase().match(/\.(\w+)$/)?.[1] ?? '';
  const begins = (...start) => start.every((byte, i) => bytes[i] === byte);
  const pdf = String.fromCharCode(...bytes.subarray(0, 1024)).indexOf('%PDF-'); // some programs write something before it
  if (pdf === 0 || (pdf > 0 && ending === 'pdf')) return format('pdf');
  try {
    if (begins(0x50, 0x4b, 3, 4)) return format(formatOfZip(bytes));
    if (begins(0xd0, 0xcf, 0x11, 0xe0)) {
      const streams = topStreams(bytes);
      if (streams.includes('EncryptedPackage')) return { ext: 'locked', type: typeOf(ending) };
      const [, ext] = [['WordDocument', 'doc'], ['PowerPoint Document', 'ppt'], ['Workbook', 'xls'], ['Book', 'xls']].find(([stream]) => streams.includes(stream)) ?? [];
      return format(ext);
    }
  } catch {
    return null; // it breaks off
  }
  if (!isText(bytes)) return null;
  return format(formatOfText(ending, decode(bytes.subarray(0, 4000), bytes.length > 4000)));
}

function formatOfZip(bytes) {
  const entries = readDirectory(bytes);
  const read = (name) => {
    const entry = entries.find((one) => one.name === name);
    return entry ? new TextDecoder().decode(unpack(bytes, entry)) : '';
  };
  const ofOpenDocument = read('mimetype').match(/^application\/vnd\.oasis\.opendocument\.(text|spreadsheet|presentation)(-template)?\s*$/);
  if (ofOpenDocument) return { text: 'odt', spreadsheet: 'ods', presentation: 'odp' }[ofOpenDocument[1]];

  const main = read('[Content_Types].xml').match(/"application\/vnd\.(?:openxmlformats-officedocument\.(\w+)ml|ms-(word|excel|powerpoint))\.([\w.]+)\.main(?:\+xml)?"/);
  if (!main) return null;
  const letter = { wordprocessing: 'doc', word: 'doc', spreadsheet: 'xls', excel: 'xls', presentation: 'ppt', powerpoint: 'ppt' }[main[1] ?? main[2]];
  const kind = main[3].toLowerCase(), hasMacros = kind.includes('macroenabled');
  if (kind.includes('binary')) return 'xlsb';
  const first = kind.startsWith('template') ? { doc: 'dot', xls: 'xlt', ppt: 'pot' }[letter] : kind.startsWith('slideshow') ? 'pps' : letter;
  return first && first + (hasMacros ? 'm' : 'x');
}

function formatOfText(ending, start) {
  if (start.startsWith('{\\rtf')) return 'rtf';
  const program = start.match(/<\?mso-application\s+progid="(Word|Excel)\./)?.[1];
  if (program || /<(\w+:)?(Workbook|wordDocument)\s[^>]*schemas-microsoft-com|<w:wordDocument\s/.test(start)) return program === 'Word' || /<w:wordDocument\s/.test(start) ? 'doc' : 'xls';
  const flat = start.match(/<office:document\s[^>]*office:mimetype="application\/vnd\.oasis\.opendocument\.(text|spreadsheet)"/)?.[1];
  if (flat) return { text: 'fodt', spreadsheet: 'fods' }[flat];
  const isPage = /^\s*<(!doctype html|html|head|body|meta|style|table|div|p|!--)[\s>-]/i.test(start);
  if (/^(xlsx?|csv)$/.test(ending)) return isPage ? 'table' : start.includes('<?xml') || start.startsWith('MIME-Version') ? null : 'csv';
  if (/^(tsv|tab)$/.test(ending)) return 'csv';
  if (/^(html?|xhtml)$/.test(ending) || (isPage && /^docx?$/.test(ending))) return 'html';
  if (/^(txt|text|log|md)$/.test(ending)) return 'txt';
  return null;
}

// ---- compound files, as Windows programs wrote them until 2007 ----

const NONE = 0xfffffffa; // from there on numbers mean something else than a place

/** The names of the streams at the top. Those of things inside of the document lie in folders. */
function topStreams(bytes) {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  const size = 2 ** data.getUint16(30, true), perSector = size / 4;
  const place = (sector) => (sector + 1) * size;
  const known = Array.from({ length: 109 }, (_, i) => data.getUint32(76 + 4 * i, true)); // sectors that say what follows what
  for (let sector = data.getUint32(68, true); sector < NONE && known.length < bytes.length / size; sector = data.getUint32(place(sector) + size - 4, true))
    for (let i = 0; i < perSector - 1; i++) known.push(data.getUint32(place(sector) + 4 * i, true));

  const entries = [];
  for (let sector = data.getUint32(48, true); sector < NONE; sector = data.getUint32(place(known[Math.floor(sector / perSector)]) + 4 * (sector % perSector), true)) {
    if (entries.length * 128 > bytes.length) throw new RangeError('the directory has no end');
    for (let at = place(sector); at < place(sector) + size; at += 128) entries.push(at);
  }
  const names = [], seen = new Set(), next = [data.getUint32(entries[0] + 76, true)];
  while (next.length) {
    const number = next.pop(), at = entries[number];
    if (at === undefined || seen.has(number)) continue;
    seen.add(number);
    next.push(data.getUint32(at + 68, true), data.getUint32(at + 72, true));
    if (bytes[at + 66] === 2) names.push(new TextDecoder('utf-16le').decode(bytes.subarray(at, at + data.getUint16(at + 64, true) - 2)));
  }
  return names;
}

// ---- text ----

const hasMark16 = (bytes) => (bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff);
const isText = (bytes) => hasMark16(bytes) || !bytes.subarray(0, 4000).some((byte) => byte < 9 || (byte > 13 && byte < 32 && byte !== 27));

/** Text in the encodings that are met: UTF-8, what Excel calls "Unicode text", and the one of old Windows programs.
 *  @param {boolean} [isPart] the last letter may be cut */
export function decode(bytes, isPart = false) {
  if (hasMark16(bytes)) return new TextDecoder(bytes[0] === 0xff ? 'utf-16le' : 'utf-16be').decode(bytes);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes, { stream: isPart });
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}
