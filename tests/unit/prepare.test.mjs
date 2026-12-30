import assert from 'node:assert/strict';
import { test } from 'node:test';
import { prepare } from '../../web/js/converter/prepare.js';
import { strToU8, zipSync } from '../../web/js/vendor/fflate.js';
import { unzip } from '../support/office.mjs';

const file = (parts) => zipSync(Object.fromEntries(Object.entries(parts).map(([name, xml]) => [name, strToU8(xml)])));
const prepared = (part, xml, others = {}) => unzip(prepare(file({ ...others, [part]: xml }))).xml(part);
const body = (xml) => prepared('word/document.xml', `<w:document><w:body>${xml}</w:body></w:document>`).replace(/^<w:document><w:body>|<\/w:body><\/w:document>$/g, '');

const [ONE, TWO] = ['<w:r><w:t>1</w:t></w:r>', '<w:r><w:t>2</w:t></w:r>'];

test('a file without anything rare stays as it is, byte by byte', () => {
  for (const [part, xml] of [['word/document.xml', '<w:p><w:r><w:tab/><w:t>क</w:t></w:r></w:p>'], ['xl/worksheets/sheet1.xml', '<c r="A1" t="s"><v>0</v></c>'], ['other.xml', '<w:ptab/>']]) {
    const bytes = file({ [part]: xml });
    assert.equal(prepare(bytes), bytes);
  }
});

test('text between tags of other programs stays, only the tags go', () => {
  const before = '<w:customXml w:uri="urn:x" w:element="page"><w:customXmlPr><w:attr w:name="n" w:val="1"/></w:customXmlPr><w:p><w:r>1</w:r>'
    + '<w:customXml w:element="word"><w:customXmlPr/><w:r>2</w:r></w:customXml></w:p></w:customXml><w:customXmlInsRangeStart w:id="1"/><w:customXml w:element="none"/>';
  assert.equal(body(before), '<w:p><w:r>1</w:r><w:r>2</w:r></w:p><w:customXmlInsRangeStart w:id="1"/>');
});

test('a word with its reading above it stays, and the text after it looks as before', () => {
  const ruby = '<w:ruby><w:rubyPr><w:hps w:val="10"/></w:rubyPr><w:rt><w:r><w:t>かん</w:t></w:r></w:rt><w:rubyBase><w:r><w:rPr><w:b/></w:rPr><w:t>漢</w:t></w:r></w:rubyBase></w:ruby>';
  assert.equal(body(`<w:p><w:r><w:t>1</w:t></w:r><w:r w:rsidR="1"><w:rPr><w:i/></w:rPr>${ruby}<w:t>2</w:t></w:r></w:p>`),
    '<w:p><w:r><w:t>1</w:t></w:r><w:r w:rsidR="1"><w:rPr><w:i/></w:rPr></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>漢</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>2</w:t></w:r></w:p>');
  assert.equal(body(`<w:p><w:r>${ruby}</w:r></w:p>`), '<w:p><w:r></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>漢</w:t></w:r><w:r></w:r></w:p>');
  const changed = '<w:rPr><w:i/><w:rPrChange w:id="1"><w:rPr><w:u/></w:rPr></w:rPrChange></w:rPr>';
  assert.equal(body(`<w:p><w:r>${changed}${ruby}<w:t>2</w:t></w:r></w:p>`), `<w:p><w:r>${changed}</w:r><w:r><w:rPr><w:b/></w:rPr><w:t>漢</w:t></w:r><w:r>${changed}<w:t>2</w:t></w:r></w:p>`);
});

test('a field that fills itself keeps what it says, in the longer way of writing it', () => {
  const sign = (kind, look = '', more = '') => `<w:r>${look}<w:fldChar w:fldCharType="${kind}"${more}/></w:r>`;
  const code = (text, look = '') => `<w:r>${look}<w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
  const LOOK = '<w:rPr><w:b/></w:rPr>', bold = `<w:r w:rsidR="1">${LOOK}<w:t>1.docx</w:t></w:r>`;
  assert.equal(body(`<w:p><w:fldSimple w:instr=" FILENAME \\* &quot;a&quot; ">${bold}${ONE}</w:fldSimple>${TWO}</w:p>`),
    `<w:p>${sign('begin', LOOK)}${code(' FILENAME \\* &quot;a&quot; ', LOOK)}${sign('separate', LOOK)}${bold}${ONE}${sign('end', LOOK)}${TWO}</w:p>`);
  assert.equal(body(`<w:p><w:fldSimple w:instr='IF "a"' w:fldLock="1" w:dirty="true"><w:fldSimple w:instr="AUTHOR"/>${bold}</w:fldSimple></w:p>`),
    `<w:p>${sign('begin', '', ' w:fldLock="1" w:dirty="true"')}${code('IF &quot;a&quot;')}${sign('separate')}${sign('begin')}${code('AUTHOR')}${sign('separate')}${sign('end')}${bold}${sign('end')}</w:p>`);
});

test('the scene of letters in 3-D has the names that the converter knows', () => {
  const light = '<w14:lightRig w14:rig="flat" w14:dir="t"><w14:rot w14:lat="0"/></w14:lightRig>', other = '<w14:props3d><w14:bevelT/></w14:props3d>';
  const run = (scene) => `<w:p><w:r><w:rPr><w14:glow w14:rad="1"/>${scene}${other}</w:rPr><w:t>1</w:t></w:r></w:p>`;
  assert.equal(body(run(`<w14:scene3d><w14:camera w14:prst="front"/>${light}</w14:scene3d>`)), run('<w14:scene3d xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    + '<a:camera w14:prst="front"/><a:lightRig w14:rig="flat" w14:dir="t"><a:rot w14:lat="0"/></a:lightRig></w14:scene3d>'));
  for (const part of ['styles', 'numbering']) assert.match(prepared(`word/${part}.xml`, '<w:rPr><w14:scene3d><w14:camera/></w14:scene3d></w:rPr>'), /<a:camera\/>/);
});

test('a control around a cell of a table is one around all that is in the cell', () => {
  const control = (inside, id = 1) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:date/></w:sdtPr><w:sdtEndPr/><w:sdtContent>${inside}</w:sdtContent></w:sdt>`;
  const cell = (inside, look = '<w:tcPr><w:tcW w:w="1"/></w:tcPr>') => `<w:tc>${look}${inside}</w:tc>`, row = (inside) => `<w:tbl><w:tr>${inside}</w:tr></w:tbl>`;
  const P = `<w:p>${ONE}</w:p>`, MARK = '<w:bookmarkEnd w:id="1"/>';
  assert.equal(body(row(cell(P) + control(cell(P) + MARK) + control(cell(P + P, '')))), row(cell(P) + cell(control(P + MARK)) + cell(control(P + P), '')));
  assert.equal(body(row(control(control(cell(P), 2)))), row(cell(control(control(P, 2)))));
  assert.equal(body(row(control(cell(row(control(cell(P), 2)) + P)))), row(cell(control(row(cell(control(P, 2))) + P))));
  for (const other of [row(control(cell(P) + cell(P))), control(row(cell(P))), `<w:tbl>${control(`<w:tr>${cell(P)}</w:tr>`)}</w:tbl>`, row(cell(control(P) + P)), `<w:p>${control(ONE)}</w:p>`]) assert.equal(body(other), other);
});

// ---- comments ----

const from = (id) => `<w:commentRangeStart w:id="${id}"/>`, to = (id) => `<w:commentRangeEnd w:id="${id}"/>`;
const sign = (id) => `<w:r w:rsidR="1"><w:rPr><w:rStyle w:val="1"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
const LOOK = '<w:pPr><w:jc w:val="center"/><w:pPrChange><w:pPr/></w:pPrChange></w:pPr>';

test('a comment that says where it begins and ends stays as it is', () => {
  for (const xml of [`<w:p>${from(0)}${ONE}${to(0)}${sign(0)}</w:p>`, `<w:p>${from(0)}${ONE}</w:p><w:p>${from(1)}${TWO}${to(0)}${sign(0)}${to(1)}${sign(1)}</w:p>`]) assert.equal(body(xml), xml);
});

test('a comment that belongs to no words belongs to the place of its sign', () => {
  assert.equal(body(`<w:p>${ONE}${sign(7)}${TWO}</w:p>`), `<w:p>${ONE}${from(7)}${to(7)}${sign(7)}${TWO}</w:p>`);
  assert.equal(body(`<w:p>${ONE}${to(7)}${sign(7)}${TWO}</w:p>`), `<w:p>${ONE}${from(7)}${to(7)}${sign(7)}${TWO}</w:p>`);
  assert.equal(body(`<w:p>${to(7)}${ONE}${TWO}${from(7)}${sign(7)}</w:p>`), `<w:p>${ONE}${TWO}${from(7)}${to(7)}${sign(7)}</w:p>`);
});

test('a comment that begins or ends between two paragraphs begins or ends in one', () => {
  assert.equal(body(`${from(7)}<w:p/><w:p>${LOOK}${ONE}</w:p><w:p>${TWO}${sign(7)}</w:p>${to(7)}`), `<w:p/><w:p>${LOOK}${from(7)}${ONE}</w:p><w:p>${TWO}${to(7)}${sign(7)}</w:p>`);
  assert.equal(body(`<w:p>${from(7)}${ONE}</w:p>${to(7)}<w:p>${LOOK}${sign(7)}</w:p>`), `<w:p>${from(7)}${ONE}</w:p><w:p>${LOOK}${to(7)}${sign(7)}</w:p>`);
  assert.equal(body(`${from(7)}<w:p>${ONE}</w:p><w:p>${TWO}${to(7)}${sign(7)}</w:p>`), `<w:p>${from(7)}${ONE}</w:p><w:p>${TWO}${to(7)}${sign(7)}</w:p>`);
  const box = (inside) => `<w:p><w:r><w:pict><w:txbxContent>${inside}</w:txbxContent></w:pict></w:r></w:p>`;
  assert.equal(body(box(`${from(7)}<w:p>${ONE}${to(7)}${sign(7)}</w:p>`)), box(`<w:p>${from(7)}${ONE}${to(7)}${sign(7)}</w:p>`));
});

// ---- tabs that know the margins ----

const toMargin = (alignment, more = '') => `<w:r><w:ptab w:relativeTo="margin" w:alignment="${alignment}" w:leader="none"${more}/></w:r>`;
const LETTER = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1080" w:gutter="360"/>';
const STYLES = '<w:styles><w:style w:type="paragraph" w:styleId="Head"><w:basedOn w:val="Any"/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:pos="9026" w:val="right"/></w:tabs></w:pPr></w:style>'
  + '<w:style w:type="paragraph" w:styleId="Any"><w:pPr><w:tabs><w:tab w:val="left" w:pos="100"/><w:tab w:val="clear" w:pos="200"/></w:tabs></w:pPr></w:style></w:styles>';

test('the left, the middle and the right of a header stay apart: their tabs end at places that fit the page', () => {
  const others = {
    'word/document.xml': `<w:document><w:p><w:pPr><w:sectPr><w:headerReference w:type="first" r:id="rId8"/><w:pgSz w:w="20000"/><w:pgMar w:left="0" w:right="0"/></w:sectPr></w:pPr></w:p><w:sectPr><w:headerReference r:id="rId9"/>${LETTER}</w:sectPr></w:document>`,
    'word/_rels/document.xml.rels': '<Relationships><Relationship Target="header1.xml" Id="rId8"/><Relationship Id="rId9" Target="/word/header2.xml"/></Relationships>',
    'word/styles.xml': STYLES,
  };
  const header = (look) => `<w:hdr><w:p>${look}${ONE}${toMargin('center')}${TWO}${toMargin('right')}</w:p></w:hdr>`;
  const TAB = '<w:r><w:tab/></w:r>', after = (look) => `<w:hdr><w:p>${look}${ONE}${TAB}${TWO}${TAB}</w:p></w:hdr>`;
  const stop = (kind, place) => `<w:tab w:val="${kind}" w:pos="${place}"/>`;
  assert.equal(prepared('word/header2.xml', header('<w:pPr><w:pStyle w:val="Head"/></w:pPr>'), others),
    after(`<w:pPr><w:tabs>${stop('clear', 100)}${stop('clear', 4513)}${stop('center', 4680)}${stop('clear', 9026)}${stop('right', 9360)}</w:tabs><w:pStyle w:val="Head"/></w:pPr>`));
  assert.equal(prepared('word/header1.xml', header(''), others), after(`<w:pPr><w:tabs>${stop('center', 10000)}${stop('right', 20000)}</w:tabs></w:pPr>`));
  assert.equal(prepared('word/header1.xml', header('<w:pPr/>'), others), after(`<w:pPr><w:tabs>${stop('center', 10000)}${stop('right', 20000)}</w:tabs></w:pPr>`));
});

test('a header finds its page also when the document has another name', () => {
  const others = {
    'word/document2.xml': `<w:document><w:sectPr><w:headerReference r:id="rId1"/><w:pgSz w:w="500"/></w:sectPr><w:sectPr><w:pgSz w:w="700"/></w:sectPr></w:document>`,
    'word/_rels/document2.xml.rels': '<Relationships><Relationship Target="header1.xml" Id="rId1"/></Relationships>',
  };
  assert.match(prepared('word/header1.xml', `<w:hdr><w:p>${toMargin('right')}</w:p></w:hdr>`, others), /<w:tab w:val="right" w:pos="500"\/>/);
});

test('many comments take no more time than their number', () => {
  const count = 20000, xml = Array.from({ length: count }, (_, id) => `<w:p>${from(id)}${ONE}${to(id)}${sign(id)}</w:p>`).join('');
  const started = performance.now();
  assert.equal(body(xml), xml);
  assert.ok(performance.now() - started < 5000);
});

test('such a tab in the text fits the page that it is on, keeps its dots, and leaves other tabs of the line alone', () => {
  // Where a tab of the paragraph ends that nothing in it uses would catch the text before it comes to the margin.
  assert.equal(body(`<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="300"/></w:tabs></w:pPr>${toMargin('right')}</w:p><w:sectPr><w:pgSz w:w="500"/></w:sectPr>`),
    '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="500"/></w:tabs></w:pPr><w:r><w:tab/></w:r></w:p><w:sectPr><w:pgSz w:w="500"/></w:sectPr>');
  const own = '<w:pPr><w:tabs><w:tab w:val="left" w:pos="300"/></w:tabs><w:pPrChange><w:pPr><w:tabs><w:tab w:val="left" w:pos="1"/></w:tabs></w:pPr></w:pPrChange></w:pPr>';
  const line = `<w:p>${own}<w:r><w:tab/></w:r>${toMargin('right').replace('none', 'dot')}</w:p>`;
  const page = (width) => `<w:p><w:pPr><w:sectPr><w:pgSz w:w="${width}"/><w:pgMar w:left="1in" w:right="1in"/></w:sectPr></w:pPr></w:p>`;
  const after = `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="300"/><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs>${own.slice(own.indexOf('<w:pPrChange'))}<w:r><w:tab/></w:r><w:r><w:tab/></w:r></w:p>`;
  assert.equal(body(page('20000') + line + page('612pt')), page('20000') + after + page('612pt'));
});

// ---- dates ----

test('a date in a sheet that is written as one becomes a number', () => {
  const sheet = (cells) => `<worksheet><sheetData><row r="1">${cells}</row></sheetData></worksheet>`;
  const book = (more) => ({ 'xl/workbook.xml': `<workbook><workbookPr ${more}/></workbook>` });
  const number = (text, more = '') => prepared('xl/worksheets/sheet1.xml', sheet(`<c r="A1" s="1" t="d"><f>B1</f><v>${text}</v></c><c r="B1"/>`), book(more))
    .match(/<c r="A1" s="1"><f>B1<\/f><v>([^<]*)<\/v><\/c><c r="B1"\/>/)?.[1];
  assert.equal(number('1990-01-01'), '32874');
  assert.equal(number('2026-12-25T18:00:00'), '46381.75');
  assert.equal(number('2026-12-25T18:00:00.000Z'), '46381.75');
  assert.equal(number('1900-01-01'), '1');
  assert.equal(number('1900-03-01'), '61');
  assert.equal(number('12:00:00'), '0.5');
  assert.equal(number('1899-12-30T06:00:00'), '0.25');
  assert.equal(number('1899-12-31T06:00:00'), '0.25');
  assert.equal(number('1990-01-01', 'date1904="1"'), '31412');
  assert.equal(number('1990-01-01', 'date1904="false"'), '32874');
  const strange = prepared('xl/worksheets/sheet1.xml', sheet('<c r="A1" t="d"><v>कल</v></c><c t="d" r="B1"/><x:c r="C1" t="d"><x:v>1990-01-01</x:v></x:c>'), book(''));
  assert.equal(strange, sheet('<c r="A1" t="str"><v>कल</v></c><c t="d" r="B1"/><x:c r="C1"><x:v>32874</x:v></x:c>'));
});

test('of a plan for filling cells from XML the engine gets nothing but that there is one', () => {
  const plan = `<?xml version="1.0"?>\n<MapInfo xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" SelectionNamespaces="xmlns:ns1='urn:a'"><Schema ID="Schema1"><schema/></Schema></MapInfo>`;
  assert.equal(unzip(prepare(file({ 'xl/xmlMaps.xml': plan }))).xml('xl/xmlMaps.xml'),
    '<MapInfo xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" SelectionNamespaces=""/>');
});

test('a link to a slide says which one it is: by the order of the slides and not by the names of their parts', () => {
  const relations = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', link = (id, action) => `<a:hlinkClick r:id="${id}" action="ppaction://${action}"/>`;
  const rels = (...targets) => `<Relationships>${targets.map((target, i) => `<Relationship Id="rId${i + 1}" Type="${relations}/slide" Target="${target}"/>`).join('')}</Relationships>`;
  const { xml } = unzip(prepare(file({
    'ppt/presentation.xml': '<p:presentation><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/><p:sldId id="258" r:id="rId1"/></p:sldIdLst></p:presentation>',
    'ppt/_rels/presentation.xml.rels': rels('slides/slide1.xml', 'slides/slide2.xml', '/ppt/slides/slide30.xml'),
    'ppt/slides/slide2.xml': `${link('rId1', 'hlinksldjump')}${link('rId2', 'hlinksldjump')}${link('', 'hlinkshowjump?jump=nextslide')}${link('rId3', 'hlinksldjump')}`,
    'ppt/slides/_rels/slide2.xml.rels': rels('slide1.xml', 'slide30.xml', 'slide99.xml'),
    'ppt/slideLayouts/slideLayout1.xml': link('rId1', 'hlinksldjump'),
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels('../slides/slide2.xml'),
  })));
  assert.equal(xml('ppt/slides/slide2.xml'), `${link('rId1', 'hlinksldjump?slide=2')}${link('rId2', 'hlinksldjump?slide=1')}${link('', 'hlinkshowjump?jump=nextslide')}${link('rId3', 'hlinksldjump')}`);
  assert.equal(xml('ppt/slideLayouts/slideLayout1.xml'), link('rId1', 'hlinksldjump?slide=0'));
});

test('a chart of Office 2007 says that a missing value is a gap, as that program meant it', () => {
  const chart = (inside) => `<c:chartSpace><c:chart><c:plotArea/>${inside}</c:chart></c:chartSpace>`, version = (number) => ({ 'docProps/app.xml': `<Properties><AppVersion>${number}</AppVersion></Properties>` });
  for (const part of ['ppt/charts/chart3.xml', 'word/charts/chart1.xml', 'xl/charts/chart1.xml']) {
    assert.equal(prepared(part, chart('<c:plotVisOnly val="1"/>'), version('12.0000')), chart('<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>'));
    assert.equal(prepared(part, chart(''), version('12.0000')), chart('<c:dispBlanksAs val="gap"/>'));
  }
  for (const [inside, number] of [['<c:plotVisOnly val="1"/>', '14.0000'], ['<c:dispBlanksAs val="span"/>', '12.0000']]) {
    const bytes = file({ 'ppt/charts/chart1.xml': chart(inside), 'docProps/app.xml': version(number)['docProps/app.xml'] });
    assert.equal(prepare(bytes), bytes);
  }
});
