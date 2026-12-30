import assert from 'node:assert/strict';
import { test } from 'node:test';
import { arrange, keep, putAnchors, putBack, sectionsOf, showsOf } from '../../web/js/converter/keep.js';
import { strToU8, zipSync } from '../../web/js/vendor/fflate.js';
import { unzip } from '../support/office.mjs';

const file = (parts) => zipSync(Object.fromEntries(Object.entries(parts).map(([name, xml]) => [name, strToU8(xml)])));
/** What a part is after it was opened as `before`, and saved by the converter as `after`. */
function saved(part, before, after) {
  const kept = JSON.parse(JSON.stringify(keep(file({ [part]: before })))); // a backup is stored like this
  return unzip(putBack(file({ [part]: after }), kept)).xml(part);
}

// ---- fonts of a design ----

const design = (fonts, { name = 'Office', latin = 'Calibri' } = {}) => {
  const all = `<a:latin typeface="${latin}"/>${fonts}`;
  return `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${name}"><a:themeElements><a:clrScheme name="1"/>`
    + `<a:fontScheme name="2"><a:majorFont>${all}</a:majorFont><a:minorFont>${all}</a:minorFont></a:fontScheme></a:themeElements></a:theme>`;
};
const fromOffice = (font) => `<a:ea typeface=""/><a:cs typeface=""/><a:font script="Deva" typeface="${font}"/>`;
const FROM_CONVERTER = '<a:ea typeface="Arial"></a:ea><a:cs typeface="Arial"></a:cs>';

test('a design gets its fonts for all scripts back', () => {
  for (const folder of ['word', 'xl', 'ppt'])
    assert.equal(saved(`${folder}/theme/theme1.xml`, design(fromOffice('Mangal')), design(FROM_CONVERTER)), design(fromOffice('Mangal')));
});

test('designs that differ only in such fonts each get their own back: they are known by their names, or by their places', () => {
  const two = (first, second) => file({ 'ppt/theme/theme1.xml': first, 'ppt/theme/theme2.xml': second });
  for (const [names, namesAfter, expected] of [[['A', 'B'], ['B', 'A'], ['Kokila', 'Mangal']], [['A', 'A'], ['A', 'A'], ['Mangal', 'Kokila']]]) {
    const kept = keep(two(design(fromOffice('Mangal'), { name: names[0] }), design(fromOffice('Kokila'), { name: names[1] })));
    const { xml } = unzip(putBack(two(...namesAfter.map((name) => design(FROM_CONVERTER, { name }))), kept));
    assert.deepEqual([1, 2].map((number) => xml(`ppt/theme/theme${number}.xml`)), expected.map((font, i) => design(fromOffice(font), { name: namesAfter[i] })));
  }
});

test('other fonts that the design got meanwhile stay', () => {
  const after = design('<a:ea typeface="Arial"/><a:cs typeface="Nirmala UI"/>');
  assert.equal(saved('ppt/theme/theme1.xml', design(fromOffice('Mangal')), after), after);
});

test('tables keep their designs as the file had them, those that no table has too, and new ones come along', () => {
  const list = (usual, ...designs) => `<?xml version="1.0"?>\n<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${usual}">${designs.join('')}</a:tblStyleLst>`;
  const one = (id, inside) => `<a:tblStyle styleId="${id}" styleName="${id}"><a:firstRow>${inside}</a:firstRow></a:tblStyle>`;
  const bold = '<a:tcTxStyle b="on"/><a:tcStyle/>', plain = '<a:tcStyle></a:tcStyle>', withPicture = '<a:tcStyle><a:fill><a:blipFill><a:blip r:embed="rId1"/></a:blipFill></a:fill></a:tcStyle>';
  const put = (before, after) => saved('ppt/tableStyles.xml', before, after);
  assert.equal(put(list('{1}', one('{1}', bold), one('{2}', bold)), list('{2}', one('{2}', plain), one('{3}', plain))), list('{1}', one('{1}', bold), one('{2}', bold), one('{3}', plain)));
  assert.equal(put(list('{1}', one('{1}', bold)), list('{5}')), list('{1}', one('{1}', bold)), 'no table is left');
  assert.equal(put(list('{1}', one('{1}', bold)), list('{5}').replace('></a:tblStyleLst>', '/>')), list('{1}', one('{1}', bold)));
  assert.equal(put(list('{1}'), list('{5}')), list('{5}'), 'without designs the engine knows best');
  assert.equal(put(list('{1}', one('{1}', withPicture)), list('{1}', one('{1}', plain))), list('{1}', one('{1}', plain)), 'a picture has another number now');
});

// ---- settings of a document ----

const settings = (inside, namespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main') =>
  `<?xml version="1.0" encoding="UTF-8"?>\n<w:settings xmlns:w="${namespace}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${inside}</w:settings>`;
const settled = (before, after) => saved('word/settings.xml', settings(before), settings(after));

test('settings that only Word knows come back, each in its place', () => {
  const before = '<w:zoom w:percent="120"/>\n  <w:removePersonalInformation/>\n <w:trackRevisions/><!-- <w:view/> --><w:defaultTabStop w:val="720"/>'
    + '<w:characterSpacingControl w:val="compressPunctuation"/><w:compat><w:growAutofit/><w:compatSetting w:name="a>b" w:uri="u" w:val="1"/></w:compat>'
    + '<w:docVars><w:docVar w:name="x" w:val="r:id &lt;1&gt;"/></w:docVars><m:mathPr/><w:themeFontLang w:val="en-US" w:bidi="hi-IN"/><w:listSeparator w:val=";"/>';
  const after = '<w:zoom w:percent="100"></w:zoom><w:trackRevisions w:val="false"></w:trackRevisions><w:defaultTabStop w:val="708"></w:defaultTabStop>'
    + '<w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="c" w:uri="u" w:val="12"/></w:compat>'
    + '<m:mathPr></m:mathPr><w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/><w:shapeDefaults/><w:listSeparator w:val=","/><w:somethingNew/>';
  assert.equal(settled(before, after), settings('<w:zoom w:percent="120"/><w:removePersonalInformation/><w:trackRevisions w:val="false"></w:trackRevisions>'
    + '<w:defaultTabStop w:val="708"></w:defaultTabStop><w:characterSpacingControl w:val="compressPunctuation"/>'
    + '<w:compat><w:growAutofit/><w:compatSetting w:name="a>b" w:uri="u" w:val="1"/></w:compat><w:docVars><w:docVar w:name="x" w:val="r:id &lt;1&gt;"/></w:docVars>'
    + '<m:mathPr></m:mathPr><w:themeFontLang w:val="en-US" w:bidi="hi-IN"/><w:shapeDefaults/><w:listSeparator w:val=","/><w:somethingNew/>'));
});

test('what the converter makes up goes', () => {
  assert.equal(settled('', '<w:zoom w:percent="100"/><w:defaultTabStop w:val="708"/><w:themeFontLang w:eastAsia="zh-CN"/>'), settings('<w:defaultTabStop w:val="708"/>'));
});

test('marks of the text as it was, and links to parts that are gone, stay away', () => {
  assert.equal(settled('<w:proofState w:spelling="clean"/><w:attachedTemplate r:id="rId1"/><w:hdrShapeDefaults><o:shapedefaults/></w:hdrShapeDefaults>'
    + '<w:rsids><w:rsidRoot w:val="1"/></w:rsids><w14:docId w14:val="1"/>', '<w:defaultTabStop w:val="708"/>'), settings('<w:defaultTabStop w:val="708"/>'));
});

test('settings in another form of the format stay as the converter wrote them', () => {
  const after = settings('<w:zoom w:percent="100"/>');
  assert.equal(saved('word/settings.xml', settings('<w:zoom w:percent="120"/>', 'http://purl.oclc.org/ooxml/wordprocessingml/main'), after), after);
});

// ---- settings of a presentation ----

const NAMESPACES = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
  + 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const P14 = 'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"', P15 = 'xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"';
const show = (inside, more = '') => `<p:presentationPr ${NAMESPACES}${more}>${inside}</p:presentationPr>`;
const DPI = `<p:ext uri="{D3}"><p14:defaultImageDpi ${P14} val="32767"/></p:ext>`;

test('how sharp the pictures of a presentation stay, its last colours and what is printed come back', () => {
  const before = show(`<p:prnPr prnWhat="handouts6"/><p:showPr loop="1"><p:present/></p:showPr><p:clrMru><a:srgbClr val="D0C9C3"/></p:clrMru><p:extLst>${DPI}</p:extLst>`);
  assert.equal(saved('ppt/presProps.xml', before, show('<p:showPr loop="0"><p:present></p:present></p:showPr>')),
    show(`<p:prnPr prnWhat="handouts6"/><p:showPr loop="0"><p:present></p:present></p:showPr><p:clrMru><a:srgbClr val="D0C9C3"/></p:clrMru><p:extLst>${DPI}</p:extLst>`));
});

test('what a name means may be said at the beginning of the file', () => {
  const inside = (more) => `<p:extLst><p:ext uri="{D3}"${more}><p14:a ${P14}/><p14:defaultImageDpi val="32767"/></p:ext></p:extLst>`;
  assert.equal(saved('ppt/presProps.xml', show(inside(''), ` ${P14}`), show('')), show(inside(` ${P14}`)));
});

test('settings of a presentation that lead to other parts, or whose names mean nothing, stay away', () => {
  const unclear = ['<x:y/>', `<x:y xmlns:x="u"/><x:y/>`, '<y/>', `<p14:media ${P14} r:embed="rId9"/>`].map((inside) => `<p:ext uri="{1}">${inside}</p:ext>`);
  assert.equal(saved('ppt/presProps.xml', show(`<p:htmlPubPr r:id="rId3"/><p:extLst>${unclear.join('')}</p:extLst>`), show('')), show(''));
  const clear = '<p:extLst><p:ext uri="{1}"><y xmlns="u"><z/></y></p:ext></p:extLst>';
  assert.equal(saved('ppt/presProps.xml', show(clear), show('')), show(clear));
});

const deck = (ids, more = '') => `<p:presentation ${NAMESPACES}><p:sldIdLst>${ids.map((id, i) => `<p:sldId id="${id}" r:id="rId${i + 7}"/>`).join('')}</p:sldIdLst>`
  + `<p:sldSz cx="9144000" cy="6858000"/>${more}</p:presentation>`;
const GUIDES = `<p:ext uri="{EF}"><p15:sldGuideLst ${P15}><p15:guide id="1" pos="335"><p15:clr><a:srgbClr val="A4A3A4"/></p15:clr></p15:guide></p15:sldGuideLst></p:ext>`;
const sections = (all) => `<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst ${P14}>${Object.entries(all).map(([name, ids]) =>
  `<p14:section name="${name}" id="{${name.length}}"><p14:sldIdLst>${ids.map((id) => `<p14:sldId id="${id}"/>`).join('')}</p14:sldIdLst></p14:section>`).join('')}</p14:sectionLst></p:ext>`;
const long = (xml) => xml.replace(/<([\w:]+)([^<>]*)\/>/g, '<$1$2></$1>'); // as some programs write it

test('the lines that help to place things on slides come back, and so does the password for changes', () => {
  const inside = `<p:modifyVerifier cryptProviderType="rsaAES" spinCount="100000" saltData="a+b==" hashData="c/d="/><p:extLst>${GUIDES}</p:extLst>`;
  assert.equal(saved('ppt/presentation.xml', deck([256, 257], inside), deck([256])), deck([256], inside));
});

/** What the engine has when only these of the old slides are there, in this order. -1: a new one */
function nowOf(kept, origins) {
  const moved = (groups) => groups.map((one) => ({ ...one, slides: one.slides.map((place) => origins.indexOf(place)).filter((place) => place >= 0) }));
  return { count: origins.length, shows: moved(showsOf(kept)), sections: moved(sectionsOf(kept)) };
}

// The slides 1 to 6 are in the sections A (three slides), B (two), one without any, and D.
const SECTIONS = { 'A &gt; 1': [421, 422, 430], B: [423, 424], 'खाली': [], 'D  ': [467] };
for (const [what, order, expected] of [
  ['nothing has changed', [1, 2, 3, 4, 5, 6], [3, 2, 0, 1]],
  ['some were deleted', [1, 3, 4, 5], [2, 2, 0, 0]],
  ['one was added behind the third', [1, 2, 3, 0, 4, 5, 6], [4, 2, 0, 1]],
  ['one was added in front of all', [0, 1, 2, 3, 4, 5, 6], [4, 2, 0, 1]],
  ['the last came to the front', [6, 1, 2, 3, 4, 5], [4, 2, 0, 0]],
  ['the first went to the end', [2, 3, 4, 5, 6, 1], [2, 2, 0, 2]],
  ['none of the old ones is left', [0, 0], [2, 0, 0, 0]],
]) test(`slides stay in their sections when ${what}`, () => {
  const before = deck([421, 422, 430, 423, 424, 467], `<p:extLst>${long(sections(SECTIONS))}${GUIDES}</p:extLst>`);
  const kept = JSON.parse(JSON.stringify(keep(file({ 'ppt/presentation.xml': before }))));
  const ids = order.map((_, i) => 256 + i), names = Object.keys(SECTIONS), now = {};
  let at = 0;
  names.forEach((name, i) => { now[name] = ids.slice(at, at += expected[i]); });
  const after = putBack(file({ 'ppt/presentation.xml': deck(ids) }), arrange(kept, nowOf(kept, order.map((number) => number - 1))));
  assert.equal(unzip(after).xml('ppt/presentation.xml'), deck(ids, `<p:extLst>${sections(now)}${GUIDES}</p:extLst>`));
});

test('sections that do not fit the slides stay away', () => {
  const kept = keep(file({ 'ppt/presentation.xml': deck([421, 422], `<p:extLst>${sections({ A: [421, 422] })}</p:extLst>`) }));
  assert.equal(unzip(putBack(file({ 'ppt/presentation.xml': deck([256]) }), kept)).xml('ppt/presentation.xml'), deck([256]));
});

test('shows that hold only some of the slides find them again', () => {
  const shows = (all) => `<p:custShowLst>${Object.entries(all).map(([name, slides], id) =>
    `<p:custShow name="${name}" id="${id}"><p:sldLst>${slides.map((slide) => `<p:sld r:id="rId${slide + 6}"/>`).join('')}</p:sldLst></p:custShow>`).join('')}</p:custShowLst>`;
  const kept = JSON.parse(JSON.stringify(keep(file({ 'ppt/presentation.xml': deck([421, 422, 430], shows({ 'A &amp; B': [3, 1, 3], C: [2] })) }))));
  const after = putBack(file({ 'ppt/presentation.xml': deck([256, 257, 258]) }), arrange(kept, nowOf(kept, [-1, 0, 2]))); // a new one, and the second is gone
  assert.equal(unzip(after).xml('ppt/presentation.xml'), deck([256, 257, 258], shows({ 'A &amp; B': [3, 2, 3], C: [] })));
});

test('own shows are written as they are now, whatever the file had', () => {
  const show = '<p:custShowLst><p:custShow name="A &amp;amp; &quot;B&quot;" id="4"><p:sldLst><p:sld r:id="rId7"/></p:sldLst></p:custShow></p:custShowLst>'.replace('&amp;amp;', '&amp;');
  const kept = keep(file({ 'ppt/presentation.xml': deck([421, 422], show) }));
  assert.deepEqual(showsOf(kept), [{ id: 4, name: 'A & "B"', slides: [0] }]);
  const after = (shows) => unzip(putBack(file({ 'ppt/presentation.xml': deck([256, 257]) }), arrange(kept, { count: 2, shows, sections: [] }))).xml('ppt/presentation.xml');
  assert.equal(after(showsOf(kept)), deck([256, 257], show));
  assert.equal(after([]), deck([256, 257]));
  assert.deepEqual(showsOf(undefined), []);
});

test('sections are written as they are now, whatever the file had', () => {
  const kept = keep(file({ 'ppt/presentation.xml': deck([421, 422], `<p:extLst>${sections({ 'A &amp; B': [421, 422] })}</p:extLst>`) }));
  assert.deepEqual(sectionsOf(kept).map(({ name, slides }) => [name, slides]), [['A & B', [0, 1]]]);
  const after = (now) => unzip(putBack(file({ 'ppt/presentation.xml': deck([256, 257]) }), arrange(kept, { count: 2, shows: [], sections: now }))).xml('ppt/presentation.xml');
  assert.equal(after([]), deck([256, 257]));
  assert.equal(after([{ name: '<1>', id: '{9}', slides: [0] }, { name: 'दो', id: '{2}', slides: [1] }]), deck([256, 257], `<p:extLst>${sections({ '&lt;1&gt;': [256], 'दो': [257] })}</p:extLst>`));
});

test('a file without sections, and one that is no presentation, has nothing to arrange', () => {
  for (const kept of [undefined, keep(file({ 'ppt/presentation.xml': deck([421]) }))]) {
    assert.equal(arrange(kept, { count: 1, shows: [], sections: [] }), kept);
  }
});

// ---- properties of a workbook ----

test('a workbook still says whether it may hold names and small pictures, and its dates are those of the app', () => {
  const book = (properties) => `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${properties}<sheets/></workbook>`;
  const before = book('<workbookPr filterPrivacy="1" autoCompressPictures="0" date1904="1" codeName="ThisWorkbook"/>');
  assert.equal(saved('xl/workbook.xml', before, book('<workbookPr date1904="0"/>')), book('<workbookPr date1904="0" filterPrivacy="1" autoCompressPictures="0"/>'));
  assert.equal(saved('xl/workbook.xml', before, book('<workbookPr filterPrivacy="0"></workbookPr>')), book('<workbookPr filterPrivacy="0" autoCompressPictures="0"></workbookPr>'));
});

test('a sheet that was hidden from the lists of Excel stays so, until somebody shows it', () => {
  const book = (...states) => `<workbook><sheets>${states.map((state, i) => `<sheet name="S&amp;${i}" sheetId="${i + 1}"${state && ` state="${state}"`} r:id="rId${i}"/>`).join('')}</sheets></workbook>`;
  assert.equal(saved('xl/workbook.xml', book('', 'veryHidden', 'hidden', 'veryHidden'), book('', 'hidden', 'hidden', '')), book('', 'veryHidden', 'hidden', ''));
  assert.equal(saved('xl/workbook.xml', book('', 'hidden'), book('hidden', 'hidden')), book('hidden', 'hidden'));
});

test('the plan by which cells are filled from XML comes back letter by letter', () => {
  const plan = `<MapInfo SelectionNamespaces="xmlns:ns1='urn:a'">\r\n<Schema ID="Schema1">\t<schema/></Schema></MapInfo>`;
  assert.equal(saved('xl/xmlMaps.xml', plan, '<MapInfo SelectionNamespaces=""></MapInfo>'), plan);
});

test('what every printed page of a sheet repeats has the name that Excel knows, also in a new workbook', () => {
  const book = (...names) => `<workbook><definedNames>${names.map((name) => `<definedName ${name}>Sheet!$1:$1</definedName>`).join('')}</definedNames></workbook>`;
  const after = file({ 'xl/workbook.xml': book('name="Print_Titles" localSheetId="0"', 'localSheetId="1" hidden="0" name="Print_Titles"', 'name="Print_Titles"', 'name="_xlnm.Print_Area" localSheetId="0"', 'name="My_Print_Titles" localSheetId="0"') });
  for (const kept of [undefined, keep(after)]) {
    assert.equal(unzip(putBack(after, kept)).xml('xl/workbook.xml'),
      book('name="_xlnm.Print_Titles" localSheetId="0"', 'localSheetId="1" hidden="0" name="_xlnm.Print_Titles"', 'name="Print_Titles"', 'name="_xlnm.Print_Area" localSheetId="0"', 'name="My_Print_Titles" localSheetId="0"'));
  }
});

test('a file without anything to put back stays byte by byte as it is', () => {
  const bytes = file({ 'word/document.xml': '<w:document/>' });
  assert.equal(putBack(bytes, undefined), bytes);
  assert.equal(putBack(bytes, keep(bytes)), bytes);
});

// ---- places of pictures ----

test('marks at the end of a name become what they mean, each for its own picture, and are gone', () => {
  const anchor = (name, locked, overlap) => `<wp:anchor distT="0" locked="${locked}" layoutInCell="1" allowOverlap="${overlap}"><wp:extent/><wp:docPr id="1" name="${name}" descr="a"/><a:graphic/></wp:anchor>`;
  const xml = (...pictures) => `<w:document><w:body>${pictures.join('<w:p/>')}</w:body></w:document>`;
  const before = xml(anchor('One', 0, 1), anchor('Two#daftar-o#', 0, 1), anchor('#daftar-l#', 0, 1), anchor('Four#daftar-ol#', 0, 1));
  const { xml: part } = unzip(putAnchors(file({ 'word/document.xml': before, 'word/header1.xml': before, 'word/media/image.xml': before })));
  const after = xml(anchor('One', 0, 1), anchor('Two', 0, 0), anchor('', 1, 1), anchor('Four', 1, 0));
  assert.deepEqual(['word/document.xml', 'word/header1.xml', 'word/media/image.xml'].map((name) => part(name) === after), [true, true, false]);
});

// ---- charts ----

test('a SmartArt has the place that Office can read, and its drawing none of its own', () => {
  const place = (tag, inside = '') => `<${tag}><a:off x="5" y="6"></a:off><a:ext cx="7" cy="8"></a:ext>${inside}</${tag}>`, WITHIN = '<a:chOff x="0" y="0"></a:chOff><a:chExt cx="7" cy="8"></a:chExt>';
  const frame = (tag, inside) => `<p:cSld><p:grpSpPr>${place('a:xfrm', WITHIN)}</p:grpSpPr><p:graphicFrame>${place(tag, inside)}<a:graphic/></p:graphicFrame></p:cSld>`;
  const drawing = (own) => `<dsp:spTree><dsp:nvGrpSpPr/>${own}<dsp:sp><dsp:spPr bwMode="auto">${place('a:xfrm')}</dsp:spPr></dsp:sp></dsp:spTree>`;
  const own = `<dsp:grpSpPr bwMode="auto">${place('a:xfrm', WITHIN)}</dsp:grpSpPr>`, DRAWING = 'diagrams/drawing1.xml';
  for (const [folder, part, tag] of [['ppt', 'slides/slide1.xml', 'p:xfrm'], ['ppt', 'slideLayouts/slideLayout1.xml', 'p:xfrm'], ['xl', 'drawings/drawing1.xml', 'xdr:xfrm']]) {
    const { xml } = unzip(putBack(file({ [`${folder}/${part}`]: frame(tag, WITHIN), [`${folder}/${DRAWING}`]: drawing(own) })));
    assert.equal(xml(`${folder}/${part}`), frame(tag, ''));
    assert.equal(xml(`${folder}/${DRAWING}`), drawing('<dsp:grpSpPr/>'));
  }
  assert.equal(unzip(putBack(file({ [`word/${DRAWING}`]: drawing(own) }))).xml(`word/${DRAWING}`), drawing('<dsp:grpSpPr/>'));
});

test('a line in a SmartArt has no room for words, as Office writes it: LibreOffice made such lines far too long', () => {
  const line = (room, path) => `<dsp:sp><dsp:spPr><a:custGeom><a:rect l="0" t="0" r="${room[0]}" b="${room[1]}"/><a:pathLst><a:path${path} fill="norm"></a:path></a:pathLst></a:custGeom></dsp:spPr></dsp:sp>`;
  const after = (one) => unzip(putBack(file({ 'ppt/diagrams/drawing1.xml': one }))).xml('ppt/diagrams/drawing1.xml');
  assert.equal(after(line('rb', '') + line('rb', '')), line('00', '') + line('00', ''));
  assert.equal(after(line('rb', ' w="9" h="9"')), line('rb', ' w="9" h="9"'), 'a form with a size of its own stays');
});

test('what stands between the parts of a label has no attribute: Office knows none there', () => {
  assert.equal(saved('word/charts/chart1.xml', '<c:chartSpace/>', '<c:chartSpace><c:separator xml:space="preserve">, </c:separator></c:chartSpace>'), '<c:chartSpace><c:separator>, </c:separator></c:chartSpace>');
});

// ---- sound and video ----

test('PowerPoint gets what it needs to play sound and video', () => {
  const picture = (id, kind) => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name=""/><p:nvPr><a:${kind}File r:link="rId4"/><p:extLst><p:ext/></p:extLst></p:nvPr></p:nvPicPr></p:pic>`;
  const slide = (inside, times = '', end = '') => `<p:sld><p:cSld>${inside}</p:cSld>${times}${end}</p:sld>`;
  const put = (xml) => unzip(putBack(file({ 'ppt/slides/slide1.xml': xml, 'ppt/media/media1.mp4': '', 'ppt/media/media2.ogg': '', '[Content_Types].xml': '<Types><Default  Extension="mp4" ContentType="video/unknown"/></Types>' })));
  const played = (xml) => [...xml.matchAll(/<p:(video|audio)>.*?<p:cTn id="(\d+)".*?spid="(\d+)"/g)].map(([, ...all]) => all.join(' '));

  const fresh = put(slide(picture(4, 'video') + picture(7, 'audio') + '<p:pic><p:cNvPr id="9"/></p:pic>', '<p:transition/>', '<p:extLst><p:ext/></p:extLst>'));
  const xml = fresh.xml('ppt/slides/slide1.xml');
  assert.deepEqual(played(xml), ['video 2 4', 'audio 3 7']);
  assert.match(xml, /<p:transition\/><p:timing>.*<\/p:timing><p:extLst><p:ext\/><\/p:extLst><\/p:sld>$/);
  assert.equal(fresh.xml('[Content_Types].xml'), '<Types><Default Extension="ogg" ContentType="audio/ogg"/><Default Extension="mp4" ContentType="video/mp4"/></Types>');

  const times = '<p:timing><p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst><p:seq><p:cTn id="8"/></p:seq><p:video><p:cMediaNode vol="1"><p:cTn id="5"/><p:tgtEl><p:spTgt  spid="4"/></p:tgtEl></p:cMediaNode></p:video></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>';
  const known = slide(picture(4, 'video'), times);
  assert.equal(new TextDecoder().decode(put(known).bytes('ppt/slides/slide1.xml')), known, 'what is known stays as it is');
  assert.deepEqual(played(put(slide(picture(4, 'video') + picture(7, 'audio'), times)).xml('ppt/slides/slide1.xml')), ['audio 9 7', 'video 5 4']);
});
