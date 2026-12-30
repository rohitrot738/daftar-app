// What few files need, Word and Excel write in ways that the converter or the engine would leave out: with it words, dates
// and settings would be gone from the saved file.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { before, test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { changeEntries, replaceEntries } from '../../web/js/converter/zip.js';
import { openEditor } from '../support/editor.mjs';
import { cellLook, cells, tableText, unzip, wordText } from '../support/office.mjs';

const fixture = (name) => new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));

/** What the app writes over a file: change() is what somebody does with it before. */
async function save(type, bytes, change = () => {}) {
  const editor = await openEditor(type, toEditor(await loadX2t(), bytes, type));
  try {
    await editor.page.evaluate(change);
    return await editor.save();
  } finally {
    assert.deepEqual(editor.problems, []);
    await editor.close();
  }
}

let word, document, original;
before(async () => {
  word = await save('word', fixture('rare.docx'));
  document = unzip(word).xml('word/document.xml');
  original = unzip(fixture('rare.docx'));
});

test('text in tags of other programs, and words with their reading above them', () => {
  assert.deepEqual(wordText(word).slice(0, 2), ['कागज़ से पढ़ा हुआ', '漢字']);
});

test('a field that fills itself, and a list to choose from around a cell', () => {
  const field = document.match(/<w:p[ >](?:(?!<\/w:p>).)*हिसाब\.docx.*?<\/w:p>/s)[0];
  assert.deepEqual([...field.matchAll(/<w:instrText[^>]*>([^<]*)</g)].map(([, code]) => code.trim()), ['FILENAME \\* MERGEFORMAT']);
  const cell = document.match(/<w:tc>(?:(?!<\/w:tc>).)*दो.*?<\/w:tc>/s)[0];
  assert.deepEqual([...cell.matchAll(/<w:listItem w:displayText="([^"]*)"/g)].map(([, text]) => text), ['दो', 'चार']);
});

test('comments that belong to no words, or begin and end between paragraphs', () => {
  const comments = unzip(word).xml('word/comments.xml');
  const text = (xml) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(([, words]) => words).join('');
  const found = [...comments.matchAll(/<w:comment [^>]*?w:id="(\d+)".*?<\/w:comment>/gs)]
    .map(([comment, id]) => [text(comment), text(document.match(new RegExp(`<w:commentRangeStart w:id="${id}".*<w:commentRangeEnd w:id="${id}"`, 's'))[0])]);
  assert.deepEqual(found, [['बिना शब्दों की', ''], ['दो पैराग्राफ़ की', 'पहलादूसरा']]);
});

test('the left, the middle and the right of a header, where the page has them', () => {
  const file = unzip(word), header = file.xml(file.names.find((name) => /header\d*\.xml$/.test(name)));
  const text = [...header.matchAll(/<w:t(?: [^>]*)?>([^<]*)<|<w:tab\s*\/>/g)].map(([, words = '\t']) => words).join('');
  assert.equal(text, 'बाएँ\tबीच में\tदाएँ');
  const stops = [...header.matchAll(/<w:tab [^>]*w:val="(\w+)"[^>]*w:pos="(\d+)"/g)].map(([, kind, place]) => `${kind} ${place}`);
  assert.deepEqual(stops, ['center 4320', 'clear 4680', 'right 8640', 'clear 9360']);
});

/** The kinds of lines in a piece of the document: {side: kind} */
const lines = (xml) => Object.fromEntries([...xml.matchAll(/<w:(top|left|bottom|right|insideH|insideV)\s[^>]*?w:val="(\w+)"/g)].map(([, side, kind]) => [side, kind]));

/** All elements of a name, each as a list of its tags with their attributes, whatever the order: [['w:w val=80'], …] */
function pieces(xml, name) {
  const found = xml.match(new RegExp(`<${name}(?=[\\s/>])[^>]*/>|<${name}(?=[\\s/>])[^]*?</${name}>`, 'g')) ?? [];
  return found.map((piece) => [...piece.matchAll(/<([\w:]+)([^>]*?)\s*\/?>/g)].map(([, tag, attributes]) => [tag, ...[...attributes.matchAll(/\w+:(\w+)="([^"]*)"/g)]
    .map(([, key, value]) => `${key}=${{ false: 0, true: 1 }[value] ?? value}`).filter((attribute) => attribute !== 'val=1').sort()].join(' ')));
}

const KEPT = ['w:w', 'w:kern', 'w:snapToGrid', 'w14:glow', 'w14:shadow', 'w14:reflection', 'w14:scene3d', 'w14:props3d', 'w14:numForm',
  'w14:numSpacing', 'w14:cntxtAlts', 'w:docGrid', 'w:bidi', 'w:tcFitText', 'w:hideMark'];

test('what the engine does not know about letters, cells and pages comes back as it was', () => {
  for (const part of ['word/document.xml', 'word/styles.xml']) for (const name of KEPT)
    assert.deepEqual(pieces(unzip(word).xml(part), name), pieces(original.xml(part), name), `${name} in ${part}`);
});

test('letters keep their glow when some of them get another look', async () => {
  const xml = original.xml('word/document.xml'), run = xml.match(/<w:r><w:rPr>(?:(?!<\/w:r>).)*<w14:glow .*?<\/w:r>/s)[0];
  const small = replaceEntries(fixture('rare.docx'), { 'word/document.xml': new TextEncoder().encode(xml.replace(/<w:body>.*<\/w:body>/s, `<w:body><w:p>${run}</w:p></w:body>`)) });
  const saved = unzip(await save('word', small, () => {
    window.engine.selectWord();
    window.engine.api.put_TextPrBold(true);
  })).xml('word/document.xml');
  const runs = [...saved.matchAll(/<w:r>.*?<\/w:r>/gs)].map(([piece]) => [piece.match(/<w:t[^>]*>([^<]*)</)?.[1], /<w:b\s*\/>/.test(piece), piece.includes('<w14:glow ')]).filter(([text]) => text);
  assert.deepEqual(runs, [['चमक', true, true], [' वाले अक्षर', false, true]]);
});

test('double, dashed and other lines around paragraphs, tables and cells', () => {
  assert.deepEqual(lines(document.match(/<w:pBdr><w:top.*?<\/w:pBdr>/s)[0]), { top: 'dashed', bottom: 'double' });
  assert.deepEqual(lines(document.match(/<w:tblBorders>.*?<\/w:tblBorders>/s)[0]), { top: 'double', bottom: 'thinThickSmallGap', insideH: 'dotted', insideV: 'single' });
  assert.deepEqual(lines(document.match(/<w:tcBorders><w:bottom.*?<\/w:tcBorders>/s)[0]), { bottom: 'wave' });
  const inStyles = (file) => file.xml('word/styles.xml').match(/ w:val="double"/g).length;
  assert.equal(inStyles(unzip(word)), inStyles(original));
});

test('a border of little pictures around the page, with its shadow', () => {
  const page = document.match(/<w:pgBorders.*?<\/w:pgBorders>/s)[0];
  assert.deepEqual(lines(page), { top: 'apples', left: 'apples', bottom: 'apples', right: 'apples' });
  assert.equal(page.match(/w:shadow="(1|true|on)"/g)?.length, 4);
});

test('a table that runs from right to left', () => {
  assert.match(document, /<w:tblPr>.*?<w:bidiVisual\s*\/>.*?<\/w:tblPr>/s);
  assert.deepEqual(tableText(document), [['एक', 'दो'], ['तीन', 'चार']]);
});

test('a picture that nothing may lie over, and one that is locked to its paragraph', async () => {
  const file = fixture('drawings.docx'), xml = unzip(file).xml('word/document.xml');
  const [paragraph] = xml.match(/<w:p>(?:(?!<\/w:p>).)*<wp:inline.*?<\/w:p>/s);
  const floating = (id, more) => paragraph.replace(/<wp:inline[^>]*>/, `<wp:anchor simplePos="0" relativeHeight="${id}" behindDoc="0" layoutInCell="1" ${more}><wp:simplePos x="0" y="0"/>
    <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>`)
    .replace('</wp:inline>', '</wp:anchor>').replace('<wp:docPr ', '<wp:wrapSquare wrapText="bothSides"/><wp:docPr ').replace(/(<wp:docPr )[^>]*>/, `$1id="${id}" name="Photo ${id}"/>`);
  const body = floating(1, 'locked="0" allowOverlap="0"') + floating(2, 'locked="1" allowOverlap="1"') + floating(3, 'locked="1" allowOverlap="0"') + floating(4, 'locked="0" allowOverlap="1"');
  const saved = await save('word', replaceEntries(file, { 'word/document.xml': new TextEncoder().encode(xml.replace(/<w:body>.*<\/w:body>/s, `<w:body>${body}</w:body>`)) }));
  const found = [...unzip(saved).xml('word/document.xml').matchAll(/<wp:anchor ([^>]*)>.*?<wp:docPr [^>]*name="([^"]*)"/gs)];
  assert.deepEqual(found.map(([, attributes, name]) => [name, ...['locked', 'allowOverlap'].map((one) => attributes.match(new RegExp(`${one}="(\\d)"`))[1])]),
    [['Photo 1', '0', '0'], ['Photo 2', '1', '1'], ['Photo 3', '1', '0'], ['Photo 4', '0', '1']]);
});

test('dates in a sheet that are written as such, and the rows and columns that every printed page repeats', async () => {
  const cell = await save('cell', fixture('rare.xlsx'));
  assert.deepEqual(cells(cell), { A1: 'दिन', B1: 'समय', A2: 46381, B2: 46381.75 });
  const names = [...unzip(cell).xml('xl/workbook.xml').matchAll(/<definedName [^>]*name="([^"]*)"[^>]*>([^<]*)</g)].map(([, name, place]) => [name, place]);
  assert.deepEqual(names, [['_xlnm.Print_Titles', 'Sheet!$1:$1,Sheet!$A:$B']]);
});

test('a workbook with cells that are filled from XML opens, and the plan for that comes back letter by letter', async () => {
  const names = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', before = fixture('rare.xlsx'), { xml } = unzip(before);
  const plan = `<MapInfo xmlns="${names}" SelectionNamespaces="xmlns:ns1='${names}'"><Schema ID="Schema1" Namespace="${names}">`
    + `<xsd:schema targetNamespace="${names}" xmlns:xsd="http://www.w3.org/2001/XMLSchema">\r\n\t<xsd:element name="MapInfo" type="xsd:string"/></xsd:schema></Schema>`
    + '<Map ID="2" Name="MapInfo_mapping" RootElement="MapInfo" SchemaID="Schema1" ShowImportExportValidationErrors="false" AutoFit="true" Append="false" PreserveSortAFLayout="true" PreserveFormat="true"/></MapInfo>';
  const after = await save('cell', changeEntries(before, Object.fromEntries(Object.entries({
    'xl/xmlMaps.xml': plan,
    'xl/_rels/workbook.xml.rels': xml('xl/_rels/workbook.xml.rels').replace('</Relationships>', '<Relationship Id="rIdMaps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/xmlMaps" Target="xmlMaps.xml"/></Relationships>'),
  }).map(([name, text]) => [name, new TextEncoder().encode(text)]))));
  assert.equal(unzip(after).xml('xl/xmlMaps.xml'), plan);
  assert.deepEqual(cells(after), cells(await save('cell', before)));
});

test('how a text stands in its cell, in all ways that Excel has', async () => {
  const file = fixture('rare.xlsx'), ways = ['left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'].map((way) => `horizontal="${way}"`)
    .concat(['top', 'center', 'justify', 'distributed'].map((way) => `vertical="${way}"`));
  const styles = unzip(file).xml('xl/styles.xml').replace(/<cellXfs.*<\/cellXfs>/s, `<cellXfs count="${ways.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${
    ways.map((way) => `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment ${way}/></xf>`).join('')}</cellXfs>`);
  const rows = ways.map((way, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${i + 1}"><v>${i}</v></c></row>`).join('');
  const sheet = unzip(file).xml('xl/worksheets/sheet1.xml').replace(/<sheetData>.*<\/sheetData>/s, `<sheetData>${rows}</sheetData>`);
  const bytes = (text) => new TextEncoder().encode(text);
  const saved = await save('cell', replaceEntries(file, { 'xl/styles.xml': bytes(styles), 'xl/worksheets/sheet1.xml': bytes(sheet) }));
  assert.deepEqual(ways.filter((way, i) => !cellLook(saved, `A${i + 1}`).align?.includes(way)), []);
});

/** All elements of a name in a slide, as they are written, whatever the order of their attributes. */
function drawn(xml, name) {
  const found = xml.match(new RegExp(`<${name}(?=[\\s/>])[^>]*/>|<${name}(?=[\\s/>])[^]*?</${name}>`, 'g')) ?? [];
  return found.map((piece) => [...piece.matchAll(/<([\w:]+)([^>]*?)\s*\/?>/g)].map(([, tag, attributes]) => [tag, ...[...attributes.matchAll(/(?<![\w:])(\w+)="([^"]*)"/g)]
    .filter(([, key]) => key !== 'rotWithShape').map(([, key, value]) => `${key}=${{ false: '0', true: '1' }[value] ?? value.toLowerCase()}`).sort()].join(' ')));
}

const LOOKS = ['a:effectLst', 'a:uFill', 'a:sym', 'a:scene3d', 'a:sp3d', 'a:lnTlToBr', 'a:lnBlToTr'];
/** What the first slide says about letters, lines and tables in single words. */
const words = (xml) => ['kern="1200"', 'noProof="(1|true)"', 'normalizeH="(1|true)"', 'fontAlgn="ctr"', 'hangingPunct="(0|false)"',
  'eaLnBrk="(0|false)"', 'latinLnBrk="(1|true)"', 'rtl="(1|true)"'].filter((word) => new RegExp(`<a:[^>]* ${word}`).test(xml)).length;
/** How a slide follows the one before it. */
const follows = (xml) => xml.match(/<p:transition[^>]*>\s*<([\w:]+)([^>]*?)\s*\/?>/)?.slice(1).join('').trim();
const slidesOf = (file) => [...file.names].filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name)).sort().map((name) => file.xml(name));

test('letters, shapes, groups and tables on a slide keep the looks that the engine does not know', async () => {
  const [before] = slidesOf(unzip(fixture('rare.pptx')));
  const [after] = slidesOf(unzip(await save('slide', fixture('rare.pptx'))));
  for (const name of LOOKS) {
    assert.notEqual(drawn(before, name).length, 0, name);
    assert.deepEqual(drawn(after, name), drawn(before, name), name);
  }
  assert.deepEqual([words(before), words(after)], [8, 8]);
});

test('lines of a table that are not plain, in its cells and in its design, and letters that stand', async () => {
  const names = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"', design = '{0A1B2C3D-0000-4000-8000-000000000001}', slide = 'ppt/slides/slide1.xml';
  const line = (name, dash, more = 'cap="flat" cmpd="sng" algn="ctr"', join = '<a:round/>') => `<a:${name} w="25400" ${more}><a:solidFill><a:srgbClr val="CC0000"/></a:solidFill><a:prstDash val="${dash}"/>${join}`
    + `<a:headEnd type="none" w="med" len="med"/><a:tailEnd type="none" w="med" len="med"/></a:${name}>`;
  const cells = [
    `<a:tcPr vert="vert">${line('lnL', 'dash')}${line('lnR', 'sysDot', 'cap="rnd" cmpd="sng" algn="in"')}${line('lnT', 'solid', 'cap="flat" cmpd="dbl" algn="ctr"', '<a:miter lim="800000"/>')}${line('lnB', 'lgDashDotDot')}</a:tcPr>`,
    '<a:tcPr vert="wordArtVert"><a:lnT w="12700" cmpd="sng"><a:noFill/></a:lnT></a:tcPr>', '<a:tcPr vert="eaVert"/>', '<a:tcPr vert="vert270"/>',
  ];
  const file = fixture('rare.pptx'), xml = unzip(file).xml(slide).replace(/<a:tcPr\s*\/>|<a:tcPr[^>]*>[^]*?<\/a:tcPr>/g, () => cells.shift())
    .replace(/<a:tableStyleId>[^<]*</, `<a:tableStyleId>${design}<`);
  assert.equal(cells.length, 0);
  const designs = `<a:tblStyleLst ${names} def="${design}"><a:tblStyle styleId="${design}" styleName="Own"><a:wholeTbl><a:tcTxStyle/><a:tcStyle><a:tcBdr>`
    + `<a:insideH>${line('ln', 'sysDash')}</a:insideH><a:insideV>${line('ln', 'solid', 'cap="flat" cmpd="thickThin" algn="ctr"')}</a:insideV></a:tcBdr></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>`;
  const bytes = (text) => new TextEncoder().encode(text);
  const saved = unzip(await save('slide', replaceEntries(file, { [slide]: bytes(xml), 'ppt/tableStyles.xml': bytes(designs) }), () => window.engine.api.DublicateSlide()));
  for (const name of ['a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'])
    assert.deepEqual(drawn(saved.xml(slide), name), drawn(xml, name), name);
  const ways = (text) => [...text.matchAll(/<a:tcPr[^>]* vert="(\w+)"/g)].map(([, way]) => way);
  assert.deepEqual(ways(saved.xml(slide)), ['vert', 'wordArtVert', 'eaVert', 'vert270']);
  const [, copy] = slidesOf(saved);
  assert.deepEqual([ways(copy), drawn(copy, 'a:lnR')], [ways(xml), drawn(xml, 'a:lnR')]);
  const [own] = saved.xml('ppt/tableStyles.xml').match(/<a:tblStyle [^>]*styleName="Own"[^]*?<\/a:tblStyle>/); // the engine adds that there is no line on the outside
  for (const name of ['a:insideH', 'a:insideV'])
    assert.deepEqual(drawn(own, name), drawn(designs, name), name);
});

test('letters that take their font from the design go on doing so, on slides and in charts', async () => {
  const fonts = (text) => [...text.matchAll(/<a:(latin|ea|cs) typeface="(\+m[^"]*)"/g)].map(([, script, name]) => script + name).sort();
  const theme = '<a:latin typeface="+mj-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mj-cs"/>', slide = 'ppt/slides/slide1.xml';
  const after = async (type, name, part, xml) => unzip(await save(type, replaceEntries(fixture(name), { [part]: new TextEncoder().encode(xml) }))).xml(part);
  const xml = unzip(fixture('rare.pptx')).xml(slide).replaceAll('<a:r><a:t>', `<a:r><a:rPr lang="hi-IN">${theme}</a:rPr><a:t>`);
  assert.ok(fonts(xml).length > 6);
  assert.deepEqual(fonts(await after('slide', 'rare.pptx', slide, xml)), fonts(xml));
  for (const [type, name, folder] of [['word', 'details.docx', 'word'], ['cell', 'details.xlsx', 'xl'], ['slide', 'details.pptx', 'ppt']]) {
    const part = `${folder}/charts/chart1.xml`, chart = unzip(fixture(name)).xml(part)
      .replace(/<c:txPr>[^]*?<\/c:txPr>/, `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900">${theme}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`);
    assert.equal(fonts(chart).length, 3, name);
    assert.deepEqual(fonts(await after(type, name, part, chart)), fonts(chart), name);
  }
});

test('a shape with a gradient that has no colours does not become black', async () => {
  const name = 'ppt/slides/slide1.xml', shape = '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Empty"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
    + '<a:gradFill flip="none" rotWithShape="1"><a:lin ang="2700000" scaled="1"/><a:tileRect/></a:gradFill></p:spPr></p:sp>';
  const xml = unzip(fixture('rare.pptx')).xml(name).replace('</p:spTree>', `${shape}</p:spTree>`);
  const saved = unzip(await save('slide', replaceEntries(fixture('rare.pptx'), { [name]: new TextEncoder().encode(xml) }))).xml(name);
  assert.match(saved, /name="Empty"(?:(?!<\/p:sp>)[^])*<\/a:prstGeom>\s*<a:noFill/);
});

test('a copied slide has these looks as well, and slides follow each other as before', async () => {
  const saved = slidesOf(unzip(await save('slide', fixture('rare.pptx'), () => window.engine.api.DublicateSlide())));
  assert.deepEqual(saved.map(follows), ['p:dissolve', 'p:dissolve', 'p:blinds dir="vert"', 'p14:vortex dir="r"', 'p:wipe dir="r"']);
  assert.match(saved[1], /<p:transition(?=[^>]* advTm="4000")[^>]* spd="med"/);
  for (const name of LOOKS)
    assert.deepEqual(drawn(saved[1], name), drawn(saved[0], name), name);
  assert.equal(words(saved[1]), 8);
});

test('a presentation whose master names its layouts without numbers opens and is saved', async () => {
  const name = 'ppt/slideMasters/slideMaster1.xml', xml = unzip(fixture('rare.pptx')).xml(name);
  const bytes = replaceEntries(fixture('rare.pptx'), { [name]: new TextEncoder().encode(xml.replace(/<p:sldLayoutId id="\d+"/g, '<p:sldLayoutId')) });
  assert.equal(slidesOf(unzip(await save('slide', bytes))).length, 4);
});
