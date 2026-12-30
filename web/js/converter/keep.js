// What only Office itself knows: which font a design has for Hindi, like which version of Word a document wants to be
// laid out, whether a file may hold the names of its writers, how sharp pictures stay … The engine carries none of this,
// and the converter makes something up in its place. So keep() takes it out of a file that is opened, and putBack()
// writes it into what is saved.
import { MEDIA_TYPES } from './media-types.js';
import { escape } from './office.js';
import { attributesOf, TAG, takeApart } from './xml.js';
import { readDirectory, rewrite, unpack } from './zip.js';

const DESIGN = /\/theme\/theme\d+\.xml$/, PRESENTATION = 'ppt/presentation.xml', WORKBOOK = 'xl/workbook.xml', TABLES = 'ppt/tableStyles.xml', CHART = /\/charts\/chart\d+\.xml$/, BEHIND = /^ppt\/(slideLayouts|slideMasters|notesSlides|diagrams)\/_rels\//;
const DIAGRAM = /^(word|xl|ppt)\/diagrams\/drawing\d+\.xml$/, WITH_FRAMES = /^(ppt\/(slides|slideLayouts|slideMasters)|xl\/drawings)\/\w+\.xml$/;
export const MAPS = 'xl/xmlMaps.xml';
const SLIDE = /^ppt\/slides\/slide\d+\.xml$/, MEDIA = /^ppt\/media\/.+\.(\w+)$/, TYPES = '[Content_Types].xml';

/**
 * @typedef {object} Kept JSON
 * @property {{path: string, id: string, fonts: string}[]} designs
 * @property {Record<string, {name: string, xml: string}[]>} settings of a document or a presentation, by their part
 * @property {{name: string, value: string}[]} [properties] of a workbook
 * @property {string} [maps] how a workbook fills cells from XML and writes them back to it
 * @property {string[]} [veryHidden] the names of its sheets that Excel does not offer to show, as they are in the XML
 * @property {Group[]} [sections] of a presentation
 * @property {Group[]} [shows] of a presentation, that hold only some of its slides, perhaps in another order
 * @property {{usual: string, all: {id: string, xml: string}[]}} [tables] the designs of its tables, and which one new tables get
 *
 * @typedef {{name: string, id: string, slides: number[]}} Group slides: their places in the presentation
 */

/** @returns {Kept} */
export function keep(bytes) {
  const kept = { designs: [], settings: {} };
  for (const entry of readDirectory(bytes)) {
    const read = () => new TextDecoder().decode(unpack(bytes, entry));
    if (DESIGN.test(entry.name)) {
      const { id, fonts } = designOf(read());
      if (fonts && isClear(fonts, ['a'])) kept.designs.push({ path: entry.name, id, fonts });
    } else if (entry.name in SETTINGS) {
      const xml = read(), settings = settingsOf(xml, SETTINGS[entry.name]);
      if (settings) kept.settings[entry.name] = settings;
      if (entry.name === PRESENTATION) Object.assign(kept, groupsOf(xml));
    } else if (entry.name === TABLES) {
      kept.tables = tablesOf(read());
    } else if (entry.name === MAPS) {
      kept.maps = read();
    } else if (entry.name === WORKBOOK) {
      const xml = read(), deep = sheetTags(xml).filter((tag) => attributesOf(tag).state === 'veryHidden').map((tag) => attributesOf(tag).name);
      kept.properties = propertiesOf(xml).filter(({ name }) => !CARRIED_PROPERTIES.includes(name));
      if (deep.length) kept.veryHidden = deep;
    }
  }
  return kept;
}

/** @param {Kept} [kept] what keep() found in the file that was opened */
export function putBack(bytes, kept = { designs: [], settings: {} }) {
  const names = readDirectory(bytes).map(({ name }) => name), hasDiagrams = names.some((name) => DIAGRAM.test(name));
  const media = new Set(names.map((name) => MEDIA.exec(name)?.[1].toLowerCase()).filter((ending) => ending in MEDIA_TYPES));
  return rewrite(bytes, (name) => {
    const put = DESIGN.test(name) ? putFonts : name in SETTINGS ? putSettings : name === WORKBOOK ? putIntoBook : name === MAPS ? putMaps : name === TABLES ? putTables : CHART.test(name) ? tidyChart
      : BEHIND.test(name) ? tidyLinks : DIAGRAM.test(name) ? tidyDiagram : hasDiagrams && WITH_FRAMES.test(name) ? tidyFrames : null;
    if (media.size && name === TYPES) return (xml) => tidyTypes(xml, media);
    if (media.size && SLIDE.test(name)) return (xml) => tidyMedia(put ? put(xml, kept, name) : xml);
    return put && ((xml) => put(xml, kept, name));
  });
}

/** The converter gives a tag an attribute that it cannot have. */
const tidyChart = (xml) => xml.replace(/(<c:separator)\s+xml:space="preserve"/g, '$1');

/** Of a link to a slide the converter gives the name as slides have it. That is wrong for what lies in another folder. */
const tidyLinks = (xml) => xml.replace(/ Target="(slide\d+\.xml)"/g, ' Target="../slides/$1"');

/** A SmartArt was a group for the converter. Its frame cannot have the measures of one, */
const tidyFrames = (xml) => xml.replace(/<(p|xdr):xfrm\b[^>]*>(?:(?!<\/\1:xfrm>)[^])*<\/\1:xfrm>/g, (frame) => frame.replace(/<a:ch(Off|Ext)\b[^>]*?(\/>|>\s*<\/a:ch\1>)/g, ''));
/** nor its drawing. Office gives a line in it no room for words: with some, LibreOffice draws such a line far too long. */
const tidyDiagram = (xml) => xml.replace(/<dsp:grpSpPr\b[^>]*>(?:(?!<\/dsp:grpSpPr>)[^])*<\/dsp:grpSpPr>/, '<dsp:grpSpPr/>')
  .replace(/(<a:rect l="0" t="0") r="r" b="b"(\s*(?:\/>|><\/a:rect>)\s*<a:pathLst>\s*<a:path(?![^>]* w=))/g, '$1 r="0" b="0"$2');

// ---- sound and video ----

/** The converter does not know what kind some of them are. */
const tidyTypes = (xml, media) => [...media].filter((ending) => !new RegExp(`Extension="${ending}"`, 'i').test(xml))
  .reduce((all, ending) => all.replace(/<Types\b[^>]*>/, (tag) => `${tag}<Default Extension="${ending}" ContentType="${MEDIA_TYPES[ending]}"/>`), xml)
  .replace(/(<Default\s+Extension="(\w+)"\s+ContentType=")\w+\/unknown"/g, (tag, start, ending) => (MEDIA_TYPES[ending.toLowerCase()] ? `${start}${MEDIA_TYPES[ending.toLowerCase()]}"` : tag));

/** PowerPoint plays only what the times of a slide speak of. What was put there with this app is missing in them. */
function tidyMedia(xml) {
  const known = new Set([...xml.matchAll(/<p:(video|audio)\b(?:(?!<\/p:\1>)[^])*?\sspid="(\d+)"/g)].map(([, , id]) => id));
  const missing = [...xml.matchAll(/<p:pic>(?:(?!<\/p:pic>)[^])*<\/p:pic>/g)]
    .map(([picture]) => ({ kind: /<a:videoFile\b/.test(picture) ? 'video' : /<a:(audioFile|wavAudioFile)\b/.test(picture) ? 'audio' : null, id: /<p:cNvPr\b[^>]*?\sid="(\d+)"/.exec(picture)?.[1] }))
    .filter(({ kind, id }) => kind && id && !known.has(id));
  if (!missing.length) return xml;
  let number = Math.max(1, ...[...xml.matchAll(/<p:cTn\b[^>]*?\sid="(\d+)"/g)].map(([, id]) => Number(id)));
  const nodes = missing.map(({ kind, id }) => `<p:${kind}><p:cMediaNode vol="80000"><p:cTn id="${++number}" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn>`
    + `<p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl></p:cMediaNode></p:${kind}>`).join('');
  if (/<p:timing\b/.test(xml)) return xml.replace(/<p:cTn\b[^>]*\snodeType="tmRoot"[^>]*>\s*<p:childTnLst>/, (root) => root + nodes);
  const times = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${nodes}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  return xml.replace(/(<p:extLst>(?:(?!<p:extLst>)[^])*<\/p:extLst>\s*)?<\/p:sld>\s*$/, (end) => times + end);
}

// ---- places of pictures ----

export const MARK = '#daftar-'; // engine/addon/anchors.js
const ANCHOR = /(<wp:anchor [^>]*>)((?:(?!<wp:docPr )[^])*<wp:docPr [^>]*\bname="[^"]*?)#daftar-(o?)(l?)#"/g;

/** In a document, two things about pictures that are at the end of their names until now. */
export function putAnchors(bytes) {
  const put = (_, anchor, name, apart, locked) => `${set(set(anchor, 'allowOverlap', !apart), 'locked', locked)}${name}"`;
  return rewrite(bytes, (name) => /^word\/\w+\.xml$/.test(name) && ((xml) => xml.replace(ANCHOR, put)), new RegExp(MARK));
}

const set = (tag, name, is) => tag.replace(new RegExp(` ${name}="[^"]*"`), ` ${name}="${is ? 1 : 0}"`);

// ---- XML ----

const RELATIONSHIPS = '/officeDocument/2006/relationships"'; // names of this kind lead to other parts of the file

/** The beginnings of names, like p14 in p14:media, that the piece uses where it does not explain them. '' for no beginning. */
function unexplained(xml) {
  const missing = new Set(), around = [new Set(['xml'])]; // what each open element explains, or one around it
  const beginning = (name) => name.slice(0, Math.max(name.indexOf(':'), 0));
  for (const { 0: tag, 1: closes, 2: name, 3: isEmpty } of xml.matchAll(TAG)) {
    if (!name) continue;
    if (closes) { around.pop(); continue; }
    const attributes = [...tag.replace(/"[^"]*"|'[^']*'/g, '').matchAll(/\s([\w:.-]+)\s*=/g)].map(([, attribute]) => attribute);
    const explained = new Set([...around.at(-1), ...attributes.filter((attribute) => /^xmlns(:|$)/.test(attribute)).map((attribute) => attribute.slice(6))]);
    const used = [name, ...attributes.filter((attribute) => /^(?!xmlns:).*:/.test(attribute))].map(beginning);
    used.filter((one) => !explained.has(one)).forEach((one) => missing.add(one));
    if (!isEmpty) around.push(explained);
  }
  return [...missing];
}

/** Whether a piece means the same in every file that explains the names of `known`. */
const isClear = (xml, known) => !xml.includes(RELATIONSHIPS) && unexplained(xml).every((prefix) => known.includes(prefix));

// ---- designs ----

const FONTS = /<a:fontScheme\b[^]*?<\/a:fontScheme>/;

/**
 * The engine knows six fonts of a design: for English, for the Far East and for scripts like Hindi, in headings and in
 * text. Mostly the last two have no name, and a list says which font each script has. The engine drops this list and
 * says "Arial". id: the design's name and the six fonts, by which it is found again.
 */
function designOf(xml) {
  const [fonts = ''] = xml.match(FONTS) ?? [], [, name] = xml.match(/<a:theme [^>]*\bname="([^"]*)"/) ?? [];
  const faces = [...fonts.matchAll(/<a:(?:latin|ea|cs) [^>]*?\btypeface="([^"]*)"/g)].map(([, face]) => face || 'Arial');
  return { id: JSON.stringify([name, ...faces]), fonts };
}

function putFonts(xml, { designs }, path) {
  const { id } = designOf(xml), alike = designs.filter((design) => design.id === id);
  const design = alike.find((design) => design.path === path) ?? alike[0];
  return design ? xml.replace(FONTS, () => design.fonts) : xml;
}

/** The converter writes only the designs that a table of the file has, and not all of what is in them. */
function tablesOf(xml) {
  const all = [...xml.matchAll(/<a:tblStyle [^>]*\bstyleId="([^"]*)"[^>]*>(?:(?!<\/a:tblStyle>)[^])*<\/a:tblStyle>/g)].map(([design, id]) => ({ id, xml: design }));
  return { usual: xml.match(/<a:tblStyleLst\b[^>]*\bdef="([^"]*)"/)?.[1] ?? '', all: all.filter((design) => isClear(design.xml, ['a'])) };
}

function putTables(xml, { tables: { usual, all } = { usual: '', all: [] } }) {
  const now = tablesOf(xml).all, ids = all.map(({ id }) => id);
  const designs = [...all, ...now.filter(({ id }) => !ids.includes(id))].map((design) => design.xml).join('');
  if (!designs || !/<a:tblStyleLst\b/.test(xml)) return xml;
  return xml.replace(/(<a:tblStyleLst\b[^>]*?)\s*(?:\/>|>[^]*)/, (list, start) => `${usual ? start.replace(/\bdef="[^"]*"/, `def="${usual}"`) : start}>${designs}</a:tblStyleLst>`);
}

// ---- settings ----

const list = (names) => names.trim().split(/\s+/);

/**
 * Parts with one element for each setting, in the only order that Office allows.
 * known: names that need no explanation in such a part
 * carried: what the engine carries, or the converter writes for something that the engine carries
 * gone: marks of the text as it was: which of it is spelled right, and when it was written
 */
const SETTINGS = {
  'word/settings.xml': {
    root: /<w:settings [^>]*xmlns:w="http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main"/,
    known: ['w'],
    order: list(`writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries displayBackgroundShape
  printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts saveSubsetFonts saveFormsData
  mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors
  activeWritingStyle proofState formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge
  revisionView trackRevisions doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride styleLockTheme styleLockQFSet
  defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle
  defaultTableStyle evenAndOddHeaders bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing
  drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery doNotUseMarginsForDrawingGridOrigin
  drawingGridHorizontalOrigin drawingGridVerticalOrigin doNotShadeFormData noPunctuationKerning characterSpacingControl printTwoOnOne
  strictFirstAndLastChars noLineBreaksAfter noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml
  ignoreMixedContent alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly useXSLTWhenSaving saveThroughXslt showXMLTags
  alwaysMergeEmptyNamespace updateFields hdrShapeDefaults footnotePr endnotePr compat docVars rsids mathPr uiCompat97To2003 attachedSchema
  themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown
  smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator`),
    carried: list(`writeProtection displayBackgroundShape mirrorMargins gutterAtTop trackRevisions documentProtection defaultTabStop autoHyphenation
  consecutiveHyphenLimit hyphenationZone doNotHyphenateCaps evenAndOddHeaders footnotePr endnotePr mathPr clrSchemeMapping shapeDefaults
  decimalSymbol listSeparator`),
    gone: ['proofState', 'rsids'],
  },
  'ppt/presProps.xml': {
    root: /<p:presentationPr [^>]*xmlns:p="http:\/\/schemas\.openxmlformats\.org\/presentationml\/2006\/main"/,
    known: ['p', 'a'],
    order: list('htmlPubPr webPr prnPr showPr clrMru extLst'),
    carried: ['showPr'],
    gone: [],
  },
  [PRESENTATION]: {
    root: /<p:presentation [^>]*xmlns:p="http:\/\/schemas\.openxmlformats\.org\/presentationml\/2006\/main"/,
    known: ['p', 'a'],
    order: list(`sldMasterIdLst notesMasterIdLst handoutMasterIdLst sldIdLst sldSz notesSz smartTags embeddedFontLst custShowLst photoAlbum
      custDataLst kinsoku defaultTextStyle modifyVerifier extLst`),
    carried: list('sldMasterIdLst notesMasterIdLst sldIdLst sldSz notesSz defaultTextStyle'),
    gone: [],
  },
};

const isKept = ({ order, carried }, name) => order.includes(name) && !carried.includes(name);

/** @returns {{name: string, xml: string}[] | undefined} undefined when they are written in a way unknown here */
function settingsOf(xml, kind) {
  const { start, children } = takeApart(xml) ?? {};
  if (!start || !kind.root.test(start)) return undefined;
  return children.filter(({ name }) => isKept(kind, name) && !kind.gone.includes(name))
    .map(({ name, xml }) => ({ name, xml: name === 'extLst' ? extensionsOf(xml, kind, start) : xml }))
    .filter(({ xml }) => xml && isClear(xml, kind.known));
}

/** Later versions of Office put their settings into such a list. What the file says about their names goes with them. */
function extensionsOf(xml, { known }, root) {
  const explained = takeApart(xml).children.map(({ xml }) => {
    const names = unexplained(xml).filter((prefix) => !known.includes(prefix)).map((prefix) => root.match(new RegExp(`\\sxmlns:${prefix}="[^"]*"`))?.[0] ?? '');
    return xml.replace('>', () => `${names.filter((name) => !name.endsWith(RELATIONSHIPS)).join('')}>`);
  });
  const clear = explained.filter((xml) => isClear(xml, known) && !xml.includes(':sectionLst'));
  return clear.length ? `<p:extLst>${clear.join('')}</p:extLst>` : '';
}

function putSettings(xml, kept, path) {
  const kind = SETTINGS[path], { start, children, end } = takeApart(xml) ?? {};
  let settings = kept.settings[path];
  if (!settings || !start) return xml;
  if (path === PRESENTATION) settings = withGroups(settings, kept, children);
  const place = ({ name }) => (kind.order.includes(name) ? kind.order.indexOf(name) : kind.order.length);
  const all = [...children.filter(({ name }) => !isKept(kind, name)), ...settings].sort((a, b) => place(a) - place(b));
  return start + all.map((setting) => setting.xml).join('') + end;
}

// ---- groups of slides ----

/** @returns {{id: string, link: string}[]} link: the name by which other lists of the same file know the slide */
const slidesOf = (parts) => takeApart(parts.find(({ name }) => name === 'sldIdLst')?.xml ?? '')?.children.map(({ xml }) => {
  const { id, ...others } = attributesOf(xml);
  return { id, link: others[Object.keys(others).find((name) => name.endsWith(':id'))] };
}) ?? [];

/** @returns {{sections?: Group[], shows?: Group[]}} */
function groupsOf(xml) {
  const { children } = takeApart(xml) ?? { children: [] }, slides = slidesOf(children);
  const read = (list, places) => list && takeApart(list).children.map(({ xml }) => {
    const { name, id } = attributesOf(xml), members = [...xml.matchAll(/<\w+:sld(?:Id)?\s[^>]*>/g)].map(([slide]) => Object.values(attributesOf(slide))[0]);
    return { name, id, slides: members.map((member) => places.indexOf(member)).filter((place) => place >= 0) };
  });
  return {
    sections: read(xml.match(/<(\w+):sectionLst\b[^]*?<\/\1:sectionLst>/)?.[0], slides.map(({ id }) => id)),
    shows: read(children.find(({ name }) => name === 'custShowLst')?.xml, slides.map(({ link }) => link)),
  };
}

function withGroups(settings, { sections, shows }, children) {
  const slides = slidesOf(children), all = [...settings];
  if (shows) {
    const list = shows.map(({ name, id, slides: places }) => `<p:custShow name="${name}" id="${id}"><p:sldLst>${
      places.map((place) => `<p:sld r:id="${slides[place].link}"/>`).join('')}</p:sldLst></p:custShow>`);
    all.push({ name: 'custShowLst', xml: `<p:custShowLst>${list.join('')}</p:custShowLst>` });
  }
  if (sections?.flatMap((section) => section.slides).length === slides.length) { // else a slide has none, or two
    const list = sections.map(({ name, id, slides: places }) => `<p14:section name="${name}" id="${id}"><p14:sldIdLst>${
      places.map((place) => `<p14:sldId id="${slides[place].id}"/>`).join('')}</p14:sldIdLst></p14:section>`);
    const extension = '<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
      + `${list.join('')}</p14:sectionLst></p:ext>`;
    const at = all.findIndex(({ name }) => name === 'extLst'), [others] = at < 0 ? [] : all.splice(at, 1);
    all.push({ name: 'extLst', xml: (others?.xml ?? '<p:extLst></p:extLst>').replace('>', () => `>${extension}`) });
  }
  return all;
}

const SIGNS = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
const unescape = (text) => text.replace(/&(?:#(x?)([\da-f]+)|(\w+));/gi, (all, isHex, code, name) => (name ? SIGNS[name] ?? all : String.fromCodePoint(parseInt(code, isHex ? 16 : 10))));
/** The own shows of a file as it was opened, for the engine. */
export const showsOf = (kept) => (kept?.shows ?? []).map(({ id, name, slides }) => ({ id: Number(id), name: unescape(name), slides }));
/** The same for its sections. */
export const sectionsOf = (kept) => (kept?.sections ?? []).map((section) => ({ ...section, name: unescape(section.name) }));

/**
 * Each slide in one section. One that is among those of another section now belongs to that, and so does a new one.
 * @param {Group[]} sections  of each those of its slides that are still there, with the places that they have now
 * @param {number} count  how many slides there are
 */
export function sectionsNow(sections, count) {
  const before = Array.from({ length: count }, (_, slide) => sections.findIndex(({ slides }) => slides.includes(slide))), staying = mostInOrder(before);
  let last = before.find((_, slide) => staying.has(slide)) ?? 0;
  const now = before.map((section, slide) => (staying.has(slide) ? last = section : last));
  return sections.map((section, i) => ({ ...section, slides: now.flatMap((its, slide) => (its === i ? [slide] : [])) }));
}

/**
 * The same with the shows and the sections that the presentation has now.
 * @param {Kept} [kept]
 * @param {{count: number, shows: Group[], sections: Group[]}} now  count: how many slides there are
 */
export function arrange(kept, { count, shows, sections }) {
  if (!shows.length && !sections.length && !kept?.shows && !kept?.sections) return kept;
  const written = (groups) => (groups.length ? groups.map((one) => ({ ...one, name: escape(one.name) })) : undefined);
  return { ...kept, shows: written(shows), sections: written(sectionsNow(sections, count)) };
}

/** The places of as many numbers as possible of which none is smaller than the one before. Those below 0 don't count. */
function mostInOrder(numbers) {
  const best = []; // for each place: how many end there, and where the one before is
  let last = -1;
  numbers.forEach((number, i) => {
    if (number < 0) return;
    best[i] = { count: 1, before: -1 };
    for (let j = 0; j < i; j++) if (best[j] && numbers[j] <= number && best[j].count >= best[i].count) best[i] = { count: best[j].count + 1, before: j };
    if (last < 0 || best[i].count > best[last].count) last = i;
  });
  const places = new Set();
  for (; last >= 0; last = best[last].before) places.add(last);
  return places;
}

// ---- workbooks ----

const PROPERTIES = /(<(?:\w+:)?workbookPr\b)([^>]*?)(\/?>)/;
const CARRIED_PROPERTIES = ['codeName', 'date1904', 'dateCompatibility', 'hidePivotFieldList', 'showPivotChartFilter', 'updateLinks'];

const propertiesOf = (xml) => [...(xml.match(PROPERTIES)?.[2] ?? '').matchAll(/\s(\w+)="([^"]*)"/g)].map(([, name, value]) => ({ name, value }));

const sheetTags = (xml) => xml.match(/<(?:\w+:)?sheet\s[^>]*>/g) ?? [];

const putMaps = (xml, { maps = xml }) => maps;

function putIntoBook(xml, { properties = [], veryHidden = [] }) {
  const own = propertiesOf(xml).map(({ name }) => name);
  const more = properties.filter(({ name }) => !own.includes(name)).map(({ name, value }) => ` ${name}="${value}"`).join('');
  // The engine takes this beginning off the names of Excel's own, and forgets one of them when it puts it back.
  return xml.replace(/<definedName(?=[^>]*\slocalSheetId=)[^>]*\sname="(?=Print_Titles")/g, '$&_xlnm.')
    .replace(PROPERTIES, (_, start, attributes, end) => start + attributes.trimEnd() + more + end)
    .replace(/<sheet\s[^>]*\sstate="hidden"[^>]*>/g, (tag) => (veryHidden.includes(attributesOf(tag).name) ? tag.replace('state="hidden"', 'state="veryHidden"') : tag));
}
