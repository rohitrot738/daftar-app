// Office file ↔ the engine's own format, done by x2t. Each call needs a fresh x2t: it
// keeps its files and its memory, and after an error nothing in it can be trusted.
import { TYPES } from '../files.js';
import { ConvertError } from './error.js';
import { decode, formatOf } from './foreign.js';
import { nameFiles, putAside, setAside } from './embedded.js';
import { keep, MARK, putAnchors, putBack } from './keep.js';
import { lettersOf } from './letters.js';
import { sheetsOf } from './list.js';
import { escape } from './office.js';
import { indexOf, inspect, inspectOwn, STRANGE_PICTURES, utf16 } from './parts.js';
import { documentOf } from './plain-text.js';
import { withPictures, withStyles } from './plainer.js';
import { prepare } from './prepare.js';
import { putRules } from './rules.js';
import { rowsOfCsv, rowsOfPage, sheetOf } from './table.js';
import { apart, soundsOf, tidyTransitions } from './transitions.js';
import { rewrite } from './zip.js';

// One transparent dot, for pictures that cannot be had. Without any picture Word would call the file damaged.
const EMPTY_PICTURE = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (letter) => letter.charCodeAt(0));
// x2t's name for all pictures that are not in the file: they are linked, or missing. The engine gets it as a PNG
// and also gives it to those without a name (engine/addon/adapter.js).
const MISSING = 'image-1.png', MISSING_IN_X2T = [MISSING.length, 0, 0, 0, ...utf16('image-1.jpg')];
const SVG = utf16('.svg');
const FOLDERS = ['/working', '/working/media', '/working/fonts', '/working/themes', '/working/changes'];

// ---- files that are no docx, xlsx or pptx (foreign.js) ----

const LOCKED = 2050, INSIDE = 2055; // what x2t calls a file with a password, and any docx, xlsx or pptx (converter/patches/only-the-password.patch)

/**
 * @param {{ext: string, type: string}} format  what formatOf() says
 * @returns {Uint8Array} a file that toEditor() takes
 */
export function toModern(x2t, bytes, { ext, type }, password) {
  if (ext === 'locked') {
    if (password === undefined) throw new ConvertError('password');
    return convert(x2t, bytes, 'locked.bin', 'file.bin', { more: `${formats(LOCKED, INSIDE)}<m_sPassword>${escape(password)}</m_sPassword>` });
  }
  if (/^(doc|dot|xls|xlt|ppt|pps|pot)[xm]$/.test(ext)) return bytes;
  if (ext === 'csv') return sheetOf(rowsOfCsv(decode(bytes)));
  if (ext === 'table') return sheetOf(rowsOfPage(decode(bytes)));
  if (ext === 'txt') return documentOf(decode(bytes));
  const more = ext === 'html' ? '<m_nCsvTxtEncoding>46</m_nCsvTxtEncoding>' : password === undefined ? '' : `<m_sPassword>${escape(password)}</m_sPassword>`;
  try {
    return convert(x2t, ext === 'html' ? inUtf8(bytes) : bytes, `file.${ext}`, `file.${TYPES[type].ext}`, { more });
  } catch (error) {
    if (error.code === 'failed') throw new ConvertError('damaged', error.message);
    throw error;
  }
}

/** A web page can say of itself what its letters are. That is wrong afterwards, and often before. */
const inUtf8 = (page) => new TextEncoder().encode(`\ufeff${decode(page).replace(/<meta\b[^>]*charset[^>]*>/gi, '')}`);

/** Puts a password on a docx, xlsx or pptx. */
export function lock(x2t, bytes, password) {
  return convert(x2t, bytes, 'file.bin', 'locked.bin', { more: `${formats(INSIDE, LOCKED)}<m_sSavePassword>${escape(password)}</m_sSavePassword>` });
}

// These differ from a docx or pptx only in what the file says it is.
const ONLY_CALLED = {
  dotx: ['.document.main+xml', '.template.main+xml'], ppsx: ['.presentation.main+xml', '.slideshow.main+xml'], potx: ['.presentation.main+xml', '.template.main+xml'],
};

/**
 * The file for people with another program, or as a template.
 * @param {Uint8Array} bytes  the docx, xlsx or pptx
 * @param {'odt'|'rtf'|'dotx'|'ods'|'xltx'|'odp'|'ppsx'|'potx'} ext
 * @param {{name, title, picture}[]} [charts]  see plainer.js
 */
export function toOther(x2t, bytes, type, ext, charts = []) {
  if (ext in ONLY_CALLED) return rewrite(bytes, (name) => name === '[Content_Types].xml' && ((types) => types.replace(...ONLY_CALLED[ext])));
  x2t.onStrangePicture = (path) => x2t.FS.writeFile(path, EMPTY_PICTURE); // else x2t gives up
  let made = convert(x2t, withStyles(withPictures(bytes, charts, type)), `file.${TYPES[type].ext}`, `file.${ext}`);
  if (ext === 'rtf') made = corrected(made);
  if (formatOf('', made)?.ext !== ext) throw new ConvertError('failed', `did not become a file of the kind ${ext}`);
  return made;
}

/**
 * What x2t writes wrongly into an rtf, which has nothing but ASCII: old drawings (wmf) as small as nothing; the smallest number
 * there is for the room around a drawing about which nothing is said, so that text boxes are not seen; a zero at the end; and
 * the names of fonts and styles in a way that LibreOffice does not read. It does not say either which fonts have signs in the
 * place of letters. Then other programs show boxes for the dots of a list.
 */
const WRONG = /\\picscalex0\\picscaley0(?=\\)|\{\\sp\{\\sn \w+\}\{\\sv -2147483648\}\}|\0+$/g;
const NAMES = /(\\fnil)?(\\fprq\d(?:\{[^{}]*\})?)? \{\\uc1((?:\\u\d+\*)+)\};/g, SIGN_FONTS = /^(Symbol|Webdings|Wingdings( [23])?)$/;
const corrected = (rtf) => new TextEncoder().encode(new TextDecoder('latin1').decode(rtf)
  .replace(WRONG, (wrong) => (wrong.startsWith('\\pic') ? '\\picscalex100\\picscaley100' : ''))
  .replace(NAMES, (all, font, more = '', letters) => {
    const name = letters.replace(/\\u(\d+)\*/g, (_, code) => String.fromCharCode(code));
    return /^[^\\{};\x7f-\uffff]+$/.test(name) ? `${font ?? ''}${font && SIGN_FONTS.test(name) ? '\\fcharset2' : ''}${more} ${name};` : all;
  }));

// ---- a letter to many people. x2t has no part in it, but a list can be long ----

/** @returns {{name: string, rows: Array[]}[]} see list.js */
export function toList(x2t, bytes) {
  try {
    return sheetsOf(bytes);
  } catch (error) {
    throw new ConvertError('damaged', String(error.stack));
  }
}

/** @returns {{bytes: Uint8Array, count: number}} see letters.js */
export function letters(x2t, bytes, people, options) {
  const made = lettersOf(bytes, people, options);
  inspectOwn(made.bytes);
  return made;
}

// ---- the engine's format ----

/**
 * @returns {{bin: Uint8Array, media: Record<string, Uint8Array>, parts: string[], kept: import('./keep.js').Kept}}
 *   parts: also has every picture that x2t does not know or find. A saved file will not have it.
 *   kept: what fromEditor() needs to put into the file that is saved
 */
export function toEditor(x2t, bytes, type) {
  const found = inspect(bytes);
  if (found.type !== type) throw new ConvertError('unsupported', `this is a ${found.type}, not a ${type}`);
  const strange = new Set();
  x2t.onStrangePicture = (path) => strange.add(STRANGE_PICTURES + path.split('/').pop());
  const { bytes: prepared, files, known } = setAside(prepare(bytes)), bin = convert(x2t, prepared, `file.${TYPES[type].ext}`, 'doc.bin');
  const media = {};
  for (const name of x2t.FS.readdir('/working/media')) if (!name.startsWith('.')) media[name] = x2t.FS.readFile(`/working/media/${name}`);
  for (const name in media) if (name.endsWith('.svg')) media[name] = withSize(media[name]);
  for (let at = indexOf(bin, MISSING_IN_X2T); at >= 0; at = indexOf(bin, MISSING_IN_X2T, at + 1)) {
    bin.set(utf16(MISSING), at + 4);
    media[MISSING] = EMPTY_PICTURE;
    strange.add(STRANGE_PICTURES + MISSING);
  }
  putAside(media, files);
  if (type === 'slide') Object.assign(media, soundsOf(bytes));
  return { bin, media, parts: [...found.parts, ...strange], kept: { ...keep(bytes), files: known } };
}

/** @returns {Uint8Array} the docx, xlsx or pptx */
export function fromEditor(x2t, bin, media, type, kept) {
  x2t.onStrangePicture = (path) => x2t.FS.writeFile(path, EMPTY_PICTURE); // else x2t gives up
  const [known, sounds] = apart(media), made = convert(x2t, nameDrawings(bin, known), 'doc.bin', `file.${TYPES[type].ext}`, { media: { ...known, [MISSING]: EMPTY_PICTURE } });
  const bytes = nameFiles(putBack(type === 'slide' ? tidyTransitions(made, sounds) : made, kept), kept?.files);
  if (inspectOwn(bytes).type !== type) throw new ConvertError('failed', `did not become a ${type}`);
  if (type === 'cell') return putRules(bytes);
  return type === 'word' && indexOf(bin, utf16(MARK)) >= 0 ? putAnchors(bytes) : bytes;
}

/**
 * How large a drawing in a sheet is x2t does not know, and makes it one dot large. Up to at least version 111 Chrome
 * draws lines as wide as that dot, and so nothing but one of them is seen.
 */
function withSize(svg) {
  const text = new TextDecoder().decode(svg), larger = text.replace(/^(<svg [^>]*) width="1" height="1">/, '$1 width="400" height="400" viewBox="0 0 1 1">');
  return larger === text ? svg : new TextEncoder().encode(larger);
}

/**
 * Of a drawing made by a Windows program, image1.wmf or .emf, x2t makes a picture that browsers can show, image1.svg.
 * The engine names the one that it shows, but the drawing itself belongs into the file. Both names are equally long.
 */
function nameDrawings(bin, media) {
  const endings = new Map(Object.keys(media).filter((name) => /\.[we]mf$/.test(name)).map((name) => [name.slice(0, -4), utf16(name.slice(-4))]));
  if (!endings.size) return bin;
  const named = bin.slice(), letters = new TextDecoder('utf-16le');
  for (let at = indexOf(named, SVG); at >= 0; at = indexOf(named, SVG, at + 1)) {
    const [name] = letters.decode(named.subarray(Math.max(at % 2, at - 100), at)).match(/\w*$/);
    named.set(endings.get(name) ?? [], at);
  }
  return named;
}

/**
 * @param {Uint8Array} pages  what engine.pages() gives
 * @param {Record<string, Uint8Array>} fonts  what readFonts() gives. The PDF takes what it needs of them into itself.
 * @returns {Uint8Array} the PDF
 */
export function toPdf(x2t, pages, media, fonts) {
  if (!pages.length) throw new ConvertError('failed', 'no pages'); // x2t would make an empty PDF
  const bytes = convert(x2t, pages, 'pages.bin', 'file.pdf', { media: { ...media, [MISSING]: EMPTY_PICTURE }, fonts, more: formats(8196, 513) });
  const find = (text) => indexOf(bytes, [...text].map((letter) => letter.charCodeAt(0)));
  if (find('%PDF-') !== 0) throw new ConvertError('failed', 'did not become a PDF');
  if (find('/Kids [ ]') > 0) throw new ConvertError('empty', 'there is no page'); // a presentation can be without slides
  return bytes;
}

/**
 * Puts marks into a PDF. All that was in the file stays there as it was, with the new things behind it.
 * @param {Uint8Array} bytes  the file
 * @param {Uint8Array} changes  what the engine's Save() gave
 * @param {string} [password]  that opens the file. It goes on doing that
 * @param {Record<string, Uint8Array>} [fonts]  what readFonts() gives. A text whose font is not there would be in the file, but nobody could see it.
 * @returns {Uint8Array} the PDF
 */
export function markPdf(x2t, bytes, changes, password = '', fonts = {}) {
  const word = escape(password);
  const more = `${formats(513, 513)}<m_bFromChanges>true</m_bFromChanges><m_bDontSaveAdditional>true</m_bDontSaveAdditional>${password && `<m_sPassword>${word}</m_sPassword><m_sSavePassword>${word}</m_sSavePassword>`}`;
  return convert(x2t, bytes, 'file.pdf', 'marked.pdf', { changes, fonts, more });
}

const formats = (from, to) => `<m_nFormatFrom>${from}</m_nFormatFrom><m_nFormatTo>${to}</m_nFormatTo>`;

// What x2t's numbers mean (core/Common/OfficeFileErrorDescription.h).
const CODES = { 86: 'damaged', 90: 'password', 91: 'wrongPassword', 93: 'memory' };

/** @param {string} more  parameters for x2t, as XML */
function convert({ FS, ccall }, bytes, from, to, { media = {}, fonts = {}, changes, more = '' } = {}) {
  for (const folder of FOLDERS) FS.mkdir(folder);
  for (const name in media) FS.writeFile(`/working/media/${name}`, media[name]);
  for (const name in fonts) FS.writeFile(`/working/fonts/${name}.ttf`, fonts[name]);
  if (changes) FS.writeFile('/working/changes/0', changes);
  FS.writeFile(`/working/${from}`, bytes);
  FS.writeFile('/working/params.xml', `<?xml version="1.0" encoding="utf-8"?>
<TaskQueueDataConvert xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema">
<m_sFileFrom>/working/${from}</m_sFileFrom><m_sFileTo>/working/${to}</m_sFileTo>${more}
<m_sFontDir>/working/fonts/</m_sFontDir><m_sThemeDir>/working/themes</m_sThemeDir><m_bIsNoBase64>true</m_bIsNoBase64>
</TaskQueueDataConvert>`);
  let result;
  try {
    result = ccall('main1', 'number', ['string'], ['/working/params.xml']);
  } catch (error) {
    throw new ConvertError(/memory (?!access)|OOM|bad_alloc/i.test(error) ? 'memory' : 'failed', String(error.stack ?? error));
  }
  if (result !== 0) throw new ConvertError(CODES[result] ?? 'failed', `x2t: ${result}`);
  try {
    return FS.readFile(`/working/${to}`);
  } catch {
    throw new ConvertError('failed', 'x2t wrote no file');
  }
}
