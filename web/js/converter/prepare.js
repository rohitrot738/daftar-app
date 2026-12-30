// Word and Excel can write a few things in ways that the converter or the engine leaves out, together with the text or
// the number in them. Before a file is converted, prepare() writes them in a more ordinary way that means the same.
import { MAPS } from './keep.js';
import { withoutSounds } from './transitions.js';
import { attributesOf } from './xml.js';
import { readDirectory, rewrite, unpack } from './zip.js';

const DOCUMENT = /^word\/document\d*\.xml$/, LINKS = /^word\/_rels\/document\d*\.xml\.rels$/;
const LOOKS = /^word\/(styles|numbering)\.xml$/;
const TEXT = /^word\/(document\d*|header\d*|footer\d*|footnotes|endnotes|comments|glossary\/document)\.xml$/, SHEET = /^xl\/worksheets\/[^/]*\.xml$/;
const SLIDE = /^ppt\/(slides|slideLayouts|slideMasters|notesSlides|diagrams)\/[^/]*\.xml$/, TO_SLIDE = 'ppaction://hlinksldjump';
const CHART = /^(word|xl|ppt)\/charts\/chart[^/]*\.xml$/;
const RARE = /<w:(customXml|ruby|fldSimple|ptab|commentReference|sdtContent>\s*<w:tc)\b|<w14:scene3d>|\st="d"|<(\w+:)?MapInfo\b|"ppaction:\/\/hlinksldjump"|<p:snd(Ac|Tgt)\b|<c:chartSpace\b/;

// The engine begins to read this part of a workbook at a wrong place: it loses all of it, or stops, and the workbook does not open.
// What stands there comes back when the workbook is saved, see keep.js.
const NO_MAPS = '<MapInfo xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" SelectionNamespaces=""/>';

/** @returns {Uint8Array} the same bytes when there is nothing to do */
export function prepare(bytes) {
  const entries = readDirectory(bytes);
  const read = (part) => {
    const entry = entries.find(({ name }) => part.test(name));
    return entry ? new TextDecoder().decode(unpack(bytes, entry)) : '';
  };
  const ways = (name) => {
    if (SHEET.test(name)) return (xml) => withNumbers(xml, /\sdate1904="(1|true)"/.test(read(/^xl\/workbook\.xml$/)));
    if (LOOKS.test(name)) return withScenes;
    if (name === MAPS) return () => NO_MAPS;
    if (CHART.test(name)) return (xml) => (!xml.includes('<c:dispBlanksAs') && /<AppVersion>\s*12\./.test(read(/^docProps\/app\.xml$/)) ? withGaps(xml) : xml);
    if (SLIDE.test(name)) return (xml) => withoutSounds(withPlaces(xml, name, read), /<p:snd(Ac|Tgt)\b/.test(xml) ? read(only(name.replace(/[^/]*$/, '_rels/$&.rels'))) : '');
    if (TEXT.test(name)) return (xml) => withComments(withTabs(controlsInCells(withLongFields(withScenes(withoutReadings(withoutTags(xml))))), name, read));
    return null;
  };
  return rewrite(bytes, ways, RARE);
}

/** @param {[from: number, to: number, text: string][]} changes the text that goes to each place */
function edit(xml, changes) {
  let result = '', at = 0;
  for (const [from, to, text] of changes.sort((a, b) => a[0] - b[0] || a[1] - b[1])) {
    result += xml.slice(at, from) + text;
    at = to;
  }
  return result + xml.slice(at);
}

// ---- words between tags of other programs ----

/** Word itself has ignored these tags since 2010, but programs that read scanned pages still write them. */
const withoutTags = (xml) => xml.replace(/<w:customXmlPr(?:\s[^>]*)?(?:\/>|>[^]*?<\/w:customXmlPr>)|<\/?w:customXml(?:\s[^>]*)?\/?>/g, '');

// ---- words with their reading above them, as in Japanese ----

/** Only the words themselves stay. parts.js knows that the readings get lost. */
function withoutReadings(xml) {
  return xml.replace(/<w:ruby>[^]*?<\/w:ruby>/g, (ruby, at) => {
    const [, words = ''] = ruby.match(/<w:rubyBase>([^]*)<\/w:rubyBase>/) ?? [];
    return `</w:r>${words}<w:r>${lookAt(xml, Math.max(xml.lastIndexOf('<w:r>', at), xml.lastIndexOf('<w:r ', at)))}`;
  });
}

// What was changed in a look while changes were recorded has the older look inside.
const LOOK = /<w:r(?:\s[^>]*)?>(<w:rPr>(?:(?!<\/w:rPr>|<w:rPrChange)[^])*(?:<w:rPrChange[^]*?<\/w:rPrChange>)?<\/w:rPr>)/y;

/** How the letters of the run look that begins at this place, or '' when there is none, or it says nothing about them. */
function lookAt(xml, place) {
  LOOK.lastIndex = place;
  return LOOK.exec(xml)?.[1] ?? '';
}

// ---- letters in 3-D ----

/** The converter knows the camera and the light of a scene only by the names that they have in drawings. */
function withScenes(xml) {
  return xml.replace(/<w14:scene3d>([^]*?)<\/w14:scene3d>/g, (scene, inside) =>
    `<w14:scene3d xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${inside.replace(/(<\/?)w14:/g, '$1a:')}</w14:scene3d>`);
}

// ---- fields that fill themselves, like the name of the file ----

/**
 * There are two ways to write a field. In the shorter one the engine knows a few kinds and makes a reference of every
 * other: when Word fills it the next time it shows an error. A field in the longer way stays as it is.
 */
function withLongFields(xml) {
  const looks = []; // of the fields that are open
  const run = (look, inside) => `<w:r>${look}${inside}</w:r>`, sign = (kind, look, more = '') => run(look, `<w:fldChar w:fldCharType="${kind}"${more}/>`);
  return xml.replace(/<w:fldSimple(?:\s+[\w:]+\s*=\s*(?:"[^"]*"|'[^']*'))*\s*(\/?)>|<\/w:fldSimple>/g, (tag, isEmpty, at) => {
    if (tag.startsWith('</')) return sign('end', looks.pop());
    const { 'w:instr': code = '', ...more } = attributesOf(tag), look = isEmpty ? '' : lookAt(xml, at + tag.length);
    if (!isEmpty) looks.push(look);
    return sign('begin', look, Object.entries(more).map(([name, value]) => ` ${name}="${value}"`).join(''))
      + run(look, `<w:instrText xml:space="preserve">${code}</w:instrText>`) + sign('separate', look) + (isEmpty && sign('end', look));
  });
}

// ---- controls of a form ----

/**
 * A control that is alone in the cell of a table, like a list to choose from, may stand around the cell in the file. The
 * engine leaves such a control out. It means the same when it stands inside, around all that the cell has.
 */
function controlsInCells(xml) {
  const open = [], changes = [];
  for (const { 0: tag, 1: closes, 2: name, 3: isEmpty, index } of xml.matchAll(/<(\/?)w:(sdt|sdtContent|tr|tc|tcPr)(?=[\s/>])[^>]*?(\/?)>/g)) {
    const end = index + tag.length;
    if (!closes && !isEmpty) {
      open.push({ name, from: index, inside: end, cells: [] });
      continue;
    }
    const it = isEmpty ? { name } : open.pop(), around = open.at(-1);
    if (name === 'tcPr' && around?.name === 'tc') around.inside = end;
    if (name === 'tc' && around?.name === 'sdtContent') around.cells.push({ ...it, to: index, end });
    if (name === 'sdtContent' && around) around.cells = it.cells;
    if (name !== 'sdt' || it.cells?.length !== 1) continue;
    const [cell] = it.cells;
    changes.push([it.from, cell.from, ''], [cell.inside, cell.inside, xml.slice(it.from, cell.from)]);
    changes.push([cell.to, cell.to, xml.slice(cell.end, end)], [cell.end, end, '']);
  }
  return changes.length ? controlsInCells(edit(xml, changes)) : xml; // again, for controls around controls
}

// ---- charts ----

/** Office 2007 leaves out that the line of a chart has a gap where a value is missing. All later programs, and the engine, take it for 0 then. */
const withGaps = (xml) => xml.replace(/<c:plotVisOnly\b[^>]*?(?:\/>|><\/c:plotVisOnly>)|(?=<\/c:chart>)/, '$&<c:dispBlanksAs val="gap"/>');

// ---- paragraphs ----

/**
 * @typedef {object} Paragraph
 * @property {number} at where it begins, after its tag
 * @property {[from: number, to: number]} [look] where its properties are
 * @property {{name: string, xml: string, place: [from: number, to: number]}[]} tabs
 *
 * @typedef {object} Mark of a comment
 * @property {string} name
 * @property {string} id
 * @property {[from: number, to: number]} place
 * @property {Paragraph} [paragraph] none when it is between two of them
 * @property {number} next which paragraph comes after it
 * @property {number} run where the run begins that it is in
 */

/** @returns {{paragraphs: Paragraph[], marks: Mark[]}} */
function piecesOf(xml) {
  const paragraphs = [], marks = [], open = []; // paragraphs, and null for a text box in one
  let run = 0, looks = 0;
  for (const { 0: tag, 1: closes, 2: name, 3: isEmpty, index } of xml.matchAll(PIECE)) {
    const place = [index, index + tag.length], paragraph = open.at(-1);
    if (name === 'p' || name === 'txbxContent') {
      if (closes) open.pop();
      else if (!isEmpty) open.push(name === 'p' ? { at: place[1], tabs: [] } : null);
      if (name === 'p' && !closes && !isEmpty) paragraphs.push(open.at(-1));
    } else if (name === 'pPr') { // what changed in the properties has such properties inside
      if (paragraph && !paragraph.look) paragraph.look = [...place];
      looks += isEmpty ? 0 : closes ? -1 : 1;
      if (paragraph && closes && looks === 0) paragraph.look[1] = place[1];
    } else if (name === 'r') {
      if (!closes) run = index;
    } else if (name.endsWith('tab')) {
      if (looks === 0) paragraph?.tabs.push({ name, xml: tag, place });
    } else {
      marks.push({ name, id: attributesOf(tag)['w:id'], place, paragraph, next: paragraphs.length, run });
    }
  }
  return { paragraphs, marks };
}
const PIECE = /<(\/?)w:(p|txbxContent|pPr|r|tab|ptab|commentRangeStart|commentRangeEnd|commentReference)(?=[\s/>])[^>]*?(\/?)>/g;

// ---- comments ----

/**
 * The engine keeps a comment only when it begins and ends inside of paragraphs. Word also knows some that begin or end
 * between two of them, and some that have a sign in the text but belong to no words.
 */
function withComments(xml) {
  if (!xml.includes('<w:commentReference')) return xml;
  const { paragraphs, marks } = piecesOf(xml), changes = [];
  const all = (kind) => new Map(marks.filter(({ name }) => name === kind).map((mark) => [mark.id, mark]));
  const starts = all('commentRangeStart'), stops = all('commentRangeEnd');
  for (const [id, sign] of all('commentReference')) {
    const from = starts.get(id), to = stops.get(id);
    if (from?.paragraph && to?.paragraph && from.place[0] < to.place[0]) continue;
    const next = from && !from.paragraph ? paragraphs[from.next] : null;
    const start = from?.paragraph ? from.place[0] : next ? next.look?.[1] ?? next.at : sign.run;
    for (const mark of [from, to]) if (mark) changes.push([...mark.place, '']);
    const [begins, ends] = ['Start', 'End'].map((name) => `<w:commentRange${name} w:id="${id}"/>`);
    if (start < sign.run) changes.push([start, start, begins], [sign.run, sign.run, ends]);
    else changes.push([sign.run, sign.run, begins + ends]);
  }
  return edit(xml, changes);
}

// ---- tabs that know the margins ----

const UNITS = { '': 1, pt: 20, in: 1440, cm: 1440 / 2.54, mm: 144 / 2.54, pc: 240 };
/** A length in twentieths of a point, as most files have it. Others name the unit. */
function twips(text = '0') {
  const [, number, unit] = text.match(/^(-?[\d.]+)([a-z]*)$/) ?? [0, 0, ''];
  return Math.round(number * (UNITS[unit] ?? 1));
}

/**
 * The left, the middle and the right of Word's own headers are apart by tabs that end in the middle of the line, or at
 * its end, whatever size the page has. They become ordinary ones, for the size that the page has now.
 */
function withTabs(xml, name, read) {
  if (!xml.includes('<w:ptab')) return xml;
  const changes = [], width = DOCUMENT.test(name) ? widthIn(xml) : widthFor(name, read);
  const styles = new Map((read(/^word\/styles\.xml$/).match(/<w:style\s[^]*?<\/w:style>/g) ?? []).map((style) => [attributesOf(style)['w:styleId'], style]));
  for (const { at, look = [at, at], tabs } of piecesOf(xml).paragraphs) {
    if (!tabs.some((tab) => tab.name === 'ptab')) continue;
    const before = xml.slice(...look), full = width(at);
    // Other places where a tab of this paragraph may end stay only when it has other tabs.
    const stops = tabs.some((tab) => tab.name === 'tab') ? stopsIn(before) : clearedStops(before, styles);
    for (const { name, xml: tab, place } of tabs) {
      if (name !== 'ptab') continue;
      changes.push([...place, '<w:tab/>']);
      const { 'w:alignment': alignment, 'w:leader': leader } = attributesOf(tab), end = { center: full / 2, right: full }[alignment];
      const dots = leader && leader !== 'none' ? ` w:leader="${leader}"` : '';
      if (end) stops.set(Math.round(end), `<w:tab w:val="${alignment}"${dots} w:pos="${Math.round(end)}"/>`);
    }
    changes.push([...look, withStops(before, stops)]);
  }
  return edit(xml, changes);
}

const STOPS = /<w:tabs>([^]*?)<\/w:tabs>/;
/** @returns {Map<number, string>} */
const stopsIn = (look) => new Map([...(look.replace(/<w:pPrChange[^]*/, '').match(STOPS)?.[1] ?? '').matchAll(/<w:tab [^>]*>/g)]
  .map(([stop]) => [twips(attributesOf(stop)['w:pos']), stop]));

/** @param {string} look the properties of a paragraph, or nothing  @param {Map<number, string>} stops where its tabs may end */
function withStops(look, stops) {
  const [change = '</w:pPr>'] = look.match(/<w:pPrChange[^]*/) ?? [], now = look.replace(/<w:pPrChange[^]*/, '');
  const list = `<w:tabs>${[...stops].sort(([a], [b]) => a - b).map(([, stop]) => stop).join('')}</w:tabs>`;
  const inside = now.replace(STOPS, '').replace(/^<w:pPr\s*\/>$|^<w:pPr>|<\/w:pPr>$/g, '');
  return `<w:pPr>${list}${inside}${change}`;
}

/** The tabs that come with the style of a paragraph end elsewhere, for another size of page, and would come first. */
function clearedStops(look, styles) {
  const value = (xml, name) => attributesOf(xml.match(new RegExp(`<w:${name}\\s[^>]*>`))?.[0] ?? '<none/>')['w:val'];
  const stops = new Map(), seen = new Set();
  for (let id = value(look, 'pStyle'); styles.has(id) && !seen.has(id); id = value(styles.get(id), 'basedOn')) {
    seen.add(id);
    for (const [place, stop] of stopsIn(styles.get(id))) if (attributesOf(stop)['w:val'] !== 'clear') stops.set(place, `<w:tab w:val="clear" w:pos="${place}"/>`);
  }
  return stops;
}

const sectionsOf = (xml) => [...xml.matchAll(/<w:sectPr(?:\s[^>]*)?>[^]*?<\/w:sectPr>/g)].map(({ 0: section, index }) => {
  const value = (tag, name) => twips(attributesOf(section.match(new RegExp(`<w:${tag}\\s[^>]*>`))?.[0] ?? '<none/>')[`w:${name}`]);
  return { xml: section, index, width: value('pgSz', 'w') - value('pgMar', 'left') - value('pgMar', 'right') - value('pgMar', 'gutter') };
});

/** How wide the text is at a place of the document. */
function widthIn(xml) {
  const sections = sectionsOf(xml);
  return (at) => (sections.find(({ index }) => index > at) ?? sections.at(-1))?.width ?? 0;
}

/** The same in a header, a footer or a note: as wide as in the first section that has it, or in the last of all. */
function widthFor(name, read) {
  const links = [...read(LINKS).matchAll(/<Relationship\s[^>]*>/g)].map(([link]) => attributesOf(link));
  const ids = links.filter(({ Target }) => Target?.split('/').pop() === name.split('/').pop()).map(({ Id }) => Id);
  const sections = sectionsOf(read(DOCUMENT));
  const its = sections.find(({ xml }) => [...xml.matchAll(/<w:(?:header|footer)Reference\s[^>]*>/g)].some(([tag]) => ids.includes(attributesOf(tag)['r:id'])));
  return () => (its ?? sections.at(-1))?.width ?? 0;
}

// ---- dates ----

/** Excel's strict files, and some programs, write a date as 1990-01-01. Everywhere else it is the number of a day. */
function withNumbers(xml, from1904) {
  return xml.replace(/<((?:\w+:)?c)(\s[^>]*?)?\st="d"([^>/]*)>([^]*?)<\/\1>/g, (_, name, before = '', after, content) => {
    let kind = '';
    const cell = content.replace(/(<(?:\w+:)?v>)([^<]*)/, (_, tag, text) => {
      const number = dayOf(text.trim(), from1904);
      if (number === null) kind = ' t="str"';
      return tag + (number ?? text);
    });
    return `<${name}${before}${kind}${after}>${cell}</${name}>`;
  });
}

const DATE = /^(?:(\d{4})-(\d\d)-(\d\d))?(?:(?:^|T)(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?Z?)?$/, DAY = 86400;

/** 1 is the first day of 1900. Excel believes that there was a 29th of February in that year. */
function dayOf(text, from1904) {
  const [found, year, month, day, hours = 0, minutes = 0, seconds = 0] = text.match(DATE) ?? [];
  if (!found || (year && year < 1899)) return null;
  const time = (hours * 3600 + minutes * 60 + Number(seconds)) / DAY;
  if (!year) return time;
  const days = (Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / DAY / 1000;
  if (from1904) return days - 1462 + time;
  return (days < 61 ? Math.max(days - 1, 0) : days) + time;
}

// ---- links to slides ----

/** The converter tells of a link to a slide only the name of its part, and on a layout not even that. So the link says itself which slide it is, see engine/addon/slide-links.js. */
function withPlaces(xml, name, read) {
  const linksOf = (part) => new Map(tagsOf(read(only(part.replace(/[^/]*$/, '_rels/$&.rels'))), 'Relationship').map(({ Id, Target }) => [Id, Target.split('/').at(-1)]));
  const parts = linksOf('ppt/presentation.xml'), slides = tagsOf(read(only('ppt/presentation.xml')), 'sldId').map((slide) => parts.get(slide['r:id'])), links = linksOf(name);
  return xml.replace(/<a:hlink\w+\s[^>]*"ppaction:\/\/hlinksldjump"[^>]*>/g, (tag) => {
    const place = slides.indexOf(links.get(attributesOf(tag)['r:id']));
    return place < 0 ? tag : tag.replace(TO_SLIDE, `${TO_SLIDE}?slide=${place}`);
  });
}
const only = (name) => new RegExp(`^${name.replace(/[.]/g, '\\.')}$`);
const tagsOf = (xml, name) => [...xml.matchAll(new RegExp(`<(?:\\w+:)?${name}\\s[^>]*>`, 'g'))].map(([tag]) => attributesOf(tag));
