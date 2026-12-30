// What is inside a docx, xlsx or pptx. All three are zip files with XML parts.
//
// The converter opens a damaged file without a word and leaves out what it can't read, so
// inspect() looks at every byte first: nobody should save half a document over the whole one.
import { ConvertError } from './error.js';
import { readDirectory, unpack } from './zip.js';

const OLD_OFFICE = [0xd0, 0xcf, 0x11, 0xe0];
const ZIP = [0x50, 0x4b, 0x03, 0x04];
const PROTECTED = utf16('EncryptedPackage');

const MAIN_PART = {
  word: /(wordprocessingml|ms-word)\.[\w.]+\.main\+xml/,
  cell: /(spreadsheetml|ms-excel)\.[\w.]+\.main\+xml/,
  slide: /(presentationml|ms-powerpoint)\.[\w.]+\.main\+xml/,
};

/** The format forbids it. Somebody writes it to make programs stop, and the converter leaves such a part out. */
const OWN_RULES = /^\s*(<\?[^]*?\?>\s*|<!--[^]*?-->\s*)*<!DOCTYPE\b/;

const WRITTEN = /^word\/(document|footnotes|endnotes|header\d*|footer\d*)\.xml$/; // not the styles: perhaps nobody uses them

// Things inside a part that the engine makes simpler: in which parts, and how to find them.
const INSIDE = {
  background: [/^xl\/worksheets\/_rels\//, /\/relationships\/image"/], // a picture behind the cells
  charts: [/\/charts\/chart\d*\.xml$/, /<(\w+:)?(area3D|bubble|line3D|ofPie)Chart[ >]/],
  changes: [WRITTEN, /<w:(cellIns|cellDel|cellMerge|sectPrChange) /], // recorded ones, of cells and of pages
  commentExtras: [/^word\/_rels\/comments\.xml\.rels$/, /\/relationships\/(image|hyperlink)"/],
  letters: [WRITTEN, /<w:(shadow|emboss|imprint|outline)(\s*\/>| w:val="(1|true|on)")|<w:(bdr|em|effect) [^>]*w:val="(?!(none|nil)")|<w:fitText /],
  readings: [WRITTEN, /<w:ruby>/], // small letters above others that say how to read them; prepare.js keeps the others
  underlines: [/^(word\/(document|styles|footnotes|endnotes|header\d*|footer\d*)|ppt\/slides\/slide\d+)\.xml$/,
    /<w:u [^>]*w:val="(?!(none|single)")|<a:\w+Pr [^>]*\bu="(?!(none|sng)")/],
  views: [/^xl\/workbook\.xml$/, /<customWorkbookView /],
};

const NUMBERS = 'numbers/'; // the small table that belongs to a chart is listed there, too

/**
 * Checks the whole file. → {type: 'word'|'cell'|'slide', parts: names}, or a ConvertError. Something INSIDE a part is
 * listed like a part of its own: inside/charts/word/charts/chart1.xml
 */
export function inspect(bytes) {
  if (bytes.length === 0) throw new ConvertError('damaged', 'empty file');
  if (startsWith(bytes, OLD_OFFICE)) throw new ConvertError(indexOf(bytes, PROTECTED) >= 0 ? 'password' : 'unsupported');
  if (!startsWith(bytes, ZIP)) throw new ConvertError('unsupported', 'not a zip file');

  const entries = readDirectory(bytes);
  const parts = entries.map(({ name }) => name);
  let types = '';
  for (const entry of entries) {
    const { name } = entry;
    if (name.includes('/media/')) continue; // a damaged picture stays as it is, the text can still be opened
    const content = unpack(bytes, entry);
    if (/^(word|xl|ppt)\/.*\.xml$/.test(name) && OWN_RULES.test(new TextDecoder().decode(content.subarray(0, 1000)))) throw new ConvertError('damaged', `${name} has a DOCTYPE`);
    if (name === '[Content_Types].xml') types = new TextDecoder().decode(content);
    const wanted = Object.entries(INSIDE).filter(([, [where]]) => where.test(name)), isOfChart = /\/charts\/_rels\//.test(name);
    if (wanted.length === 0 && !isOfChart) continue;
    const xml = new TextDecoder().decode(content);
    if (isOfChart) parts.push(...[...xml.matchAll(/ Target="[^"]*\/(embeddings\/[^"]+)"/g)].map(([, table]) => NUMBERS + name.split('/')[0] + '/' + table));
    for (const [feature, [, what]] of wanted)
      if (what.test(xml)) parts.push(`inside/${feature}/${name}`);
  }
  const type = Object.keys(MAIN_PART).find((name) => MAIN_PART[name].test(types));
  if (!type) throw new ConvertError('unsupported', 'no document inside');
  return { type, parts };
}

/** Like inspect(), and every XML part must reach its end. For files that the app itself wrote. */
export function inspectOwn(bytes) {
  for (const entry of readDirectory(bytes)) {
    if (!/\.(xml|rels)$/.test(entry.name) || /^customXml\/item\d+\./.test(entry.name)) continue; // data of other programs goes back as it came
    if (!isComplete(unpack(bytes, entry))) throw new ConvertError('failed', `${entry.name} breaks off`);
  }
  return inspect(bytes);
}

export function isComplete(xml) {
  const start = new TextDecoder().decode(xml.subarray(0, 5000)).replace(/<\?.*?\?>/s, '');
  const [root, name] = start.match(/<([\w:.-]+)[^>]*>/) ?? [];
  if (!root) return false;
  return root.endsWith('/>') || new TextDecoder().decode(xml.subarray(-200)).trimEnd().endsWith(`</${name}>`);
}

// ---- features that a saved file no longer has ----

export const STRANGE_PICTURES = 'inside/pictures/'; // core.js lists those there that x2t does not know or find

const FEATURES = {
  charts: /\/charts\/chartEx\d*\.xml$/, // the kinds that came with Office 2016
  chartsheets: /^xl\/chartsheets\/[^/]*\.xml$/, // they become ordinary sheets with the chart in them
  comments: /^(word\/comments\.xml|xl\/(comments\d*\.xml|workbookComments\.bin|threadedComments\/)|ppt\/comments\/)/,
  embedded: /\/(embeddings|activeX|ctrlProps)\/(?!_rels\/)/,
  fonts: /^(word|ppt)\/fonts\//,
  ink: /\/ink\//,
  macros: /\/(vbaProject\.bin|macrosheets\/|dialogsheets\/)/,
  media: /\/media\/.*\.(mp4|m4v|mov|avi|wmv|mpe?g|webm|mp3|m4a|wav|wma|aac)$/i,
  pictures: /\/media\/.*\.(pdf|eps|pct|pict)$/i, // the formats of a Mac
  powerpivot: /^xl\/model\//,
  powerquery: /^xl\/(connections\.xml|queryTables\/)/,
  slicers: /^xl\/(slicers|slicerCaches|timelines|timelineCaches)\//,
};

// Parts that people change in the app, or that every program writes in its own way.
const ORDINARY = new RegExp([
  String.raw`(^|/)_rels/`, String.raw`^\[Content_Types\]\.xml$`, '^doc(Props|Metadata)/', '^customXml/', '/media/', '/printerSettings/',
  String.raw`^(word|xl|ppt)/(theme|charts|chartsheets|chartStyles|drawings|diagrams)/`,
  String.raw`^word/(document|styles|stylesWithEffects|settings|webSettings|fontTable|numbering|footnotes|endnotes|header|footer|people|comments\w+)\d*\.xml$`,
  '^word/glossary/', '^word/vbaData',
  String.raw`^xl/(workbook|styles|sharedStrings|calcChain|metadata)\.xml$`, '^xl/(worksheets|tables|pivotTables|pivotCache|persons|externalLinks)/',
  String.raw`^ppt/(presentation|presProps|viewProps|tableStyles|commentAuthors|authors|revisionInfo)\.xml$`,
  '^ppt/(slides|slideLayouts|slideMasters|notesSlides|notesMasters|handoutMasters|tags|changesInfos)/',
].join('|'));

// From so many MB of text a cheap phone needs half a minute or a gigabyte of memory (docs/TESTS.md).
const HEAVY = { word: 10, cell: 40, slide: 10 };

/** Whether a phone may have trouble with a file. Its pictures hardly matter, its text and its cells do. */
export function isHeavy(bytes, type) {
  let entries;
  try {
    entries = readDirectory(bytes);
  } catch {
    return false; // inspect() says what is wrong with it
  }
  const text = entries.filter(({ name }) => /^(word|xl|ppt)\/.*\.xml$/.test(name));
  return text.reduce((sum, { size }) => sum + size, 0) > HEAVY[type] * 1e6;
}

function featureOf(part) {
  if (part.startsWith('inside/')) return part.split('/')[1];
  if (part.startsWith(NUMBERS)) return null;
  return Object.keys(FEATURES).find((name) => FEATURES[name].test(part)) ?? (ORDINARY.test(part) ? null : 'other');
}

const NONE = { comments: 0, slicers: 0, media: 0 };

/**
 * Which features have fewer parts than before.
 * @param {{comments: number, slicers: number, media?: number}[]} [counts]  how many sheets or slides had comments, how many parts belonged to slicers and how many drawings had sound or video, as the
 *   engine sees it, and how many now. What is missing there was taken away by a person.
 */
export function lostFeatures(before, after, [had, has] = [NONE, NONE]) {
  const count = (parts, feature) => parts.filter((part) => featureOf(part) === feature && !parts.includes(NUMBERS + part)).length;
  const less = (what) => before.filter((part) => what.test(part)).length - after.filter((part) => what.test(part)).length;
  const isWithoutNumbers = less(/^numbers\//) > Math.max(0, less(/^\w+\/charts\/chart\d*\.xml$/)); // a chart may go, but not its table alone
  const takenAway = {
    comments: had.comments ? (had.comments - has.comments) * Math.ceil(count(before, 'comments') / had.comments) : 0, // there may be several parts for one sheet
    slicers: had.slicers - has.slicers,
    media: (had.media ?? 0) - (has.media ?? 0),
  };
  return [...Object.keys({ ...FEATURES, ...INSIDE }).sort(), 'other']
    .filter((feature) => count(before, feature) - count(after, feature) > Math.max(0, takenAway[feature] ?? 0) || (feature === 'embedded' && isWithoutNumbers));
}

// ---- bytes ----

/** English text as Windows programs and the engine write it: two bytes a letter. */
export function utf16(text) {
  return [...text].flatMap((letter) => [letter.charCodeAt(0), 0]);
}

function startsWith(bytes, start) {
  return start.every((byte, i) => bytes[i] === byte);
}

export function indexOf(bytes, wanted, from = 0) {
  for (let at = bytes.indexOf(wanted[0], from); at >= 0; at = bytes.indexOf(wanted[0], at + 1))
    if (wanted.every((byte, i) => bytes[at + i] === byte)) return at;
  return -1;
}
