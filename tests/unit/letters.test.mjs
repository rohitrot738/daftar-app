// One letter becomes a letter for each person of a list (web/js/converter/letters.js).
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { lettersOf } from '../../web/js/converter/letters.js';
import { packOffice } from '../../web/js/converter/office.js';
import { inspectOwn } from '../../web/js/converter/parts.js';
import { unzip, wordText } from '../support/office.mjs';

const NAMES = ['w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', 'w14', 'http://schemas.microsoft.com/office/word/2010/wordml'];
const XMLNS = [0, 2, 4, 6].map((i) => `xmlns:${NAMES[i]}="${NAMES[i + 1]}"`).join(' '), WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const run = (text, look = '') => `<w:r>${look && `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const char = (type) => `<w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (text) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const field = (inner, shown = '', look = '<w:i/>') => `${char('begin')}${inner}${char('separate')}${shown && run(shown, look)}${char('end')}`;
const column = (name) => field(code(` MERGEFIELD ${name} `), `«${name}»`);
const p = (inner, more = '') => `<w:p>${more && `<w:pPr>${more}</w:pPr>`}${inner}</w:p>`;
const SECTION = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440"/><w:cols w:space="708"/></w:sectPr>';

/** A docx. others: {header1: xml …} */
function letter(body, others = {}, section = SECTION) {
  const main = `<w:document ${XMLNS}><w:body>${body}${section}</w:body></w:document>`;
  const kind = (name) => name.replace(/\d+$/, '');
  return packOffice('word/document.xml', `${WORD}.document.main+xml`, main, Object.entries(others).map(([name, xml]) => [kind(name), `${name}.xml`, `${WORD}.${kind(name)}+xml`, xml]));
}
const people = (...list) => list.map((person, i) => ({ record: i + 1, person: Object.fromEntries(Object.entries(person).map(([key, text]) => [key, typeof text === 'string' ? { text } : text])) }));
const RAM = { name: 'राम', city: 'पटना' }, GITA = { name: 'गीता & Co', city: '' };
const make = (file, list = people(RAM, GITA), options = {}) => {
  const { bytes, count } = lettersOf(file, list, { isOneEach: true, ...options });
  inspectOwn(bytes);
  return { ...unzip(bytes), count, texts: wordText(bytes), document: unzip(bytes).xml('word/document.xml') };
};

test('everybody gets a letter with their own words, on a page of their own', () => {
  const { count, texts, document } = make(letter(p(run('प्रिय ') + column('Name') + run(',')) + p(run('शहर: ') + column('"city"'))));
  assert.equal(count, 2);
  assert.deepEqual(texts, ['प्रिय राम,', 'शहर: पटना', 'प्रिय गीता & Co,', 'शहर: ']);
  assert.doesNotMatch(document, /fldChar|instrText/);
  assert.match(document, /<w:r><w:rPr><w:i\/><\/w:rPr><w:t xml:space="preserve">राम<\/w:t><\/w:r>/); // it looks as the field did
  const [first, last] = [...document.matchAll(/<w:sectPr>.*?<\/w:sectPr>/g)];
  assert.ok(first.index < document.indexOf('गीता') && document.slice(0, first.index).endsWith('<w:pPr>'));
  assert.ok(document.endsWith(`${last[0]}</w:body></w:document>`));
  for (const [section] of [first, last]) assert.match(section, /<w:pgMar [^>]*\/><w:pgNumType w:start="1"\/><w:cols /); // each begins with page 1
});

test('fields that Word keeps in one piece, and those inside of others', () => {
  const simple = `<w:fldSimple w:instr=" MERGEFIELD &quot;name&quot; \\* Upper"><w:r><w:rPr><w:b/></w:rPr><w:t>«na</w:t></w:r><w:r><w:t>me»</w:t></w:r></w:fldSimple>`;
  const choice = field(code('IF ') + column('city') + code(' = "" "बाहर" "') + column('city') + code(' में"'), 'पुराना');
  const { texts, document } = make(letter(p(simple) + p(choice)));
  assert.deepEqual(texts, ['राम', 'पटना में', 'गीता & CO', 'बाहर']);
  assert.match(document, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">राम</);
});

test('all other fields stay, and what a link asks for is filled in', () => {
  const page = field(code(' PAGE '), '1'), unknown = column('mobile');
  const link = field(code(' HYPERLINK "mailto:') + field(code('MERGEFIELD name'), 'x') + code('" '), 'मेल');
  const { document } = make(letter(p(page) + p(unknown) + p(link)), people(RAM));
  assert.ok(document.includes(page) && document.includes(unknown));
  assert.match(document.replace(/<\/?w:r>|<w:rPr>.*?<\/w:rPr>|<w:fldChar w:fldCharType="(separate|end)"\/>(?=.*mailto)/g, ''), /mailto:<\/w:instrText>.*<w:instrText xml:space="preserve">राम<\/w:instrText>.*" </);
});

test('lines and tabs of a cell come into the letter', () => {
  const { document } = make(letter(p(column('name'))), people({ name: 'गली 1\nपटना\tबिहार' }));
  assert.match(document, /<w:t xml:space="preserve">गली 1<\/w:t><w:br\/><w:t xml:space="preserve">पटना<\/w:t><w:tab\/><w:t xml:space="preserve">बिहार<\/w:t>/);
});

test('a line is left out when nothing in it is filled in, as Word does it', () => {
  const lines = [column('name'), column('floor') + run(' '), run('मंज़िल: ') + column('floor'), '', field(code('IF ') + column('floor') + code(' = 2 "हाँ" ""')), column('strange'), column('city')].map((line) => p(line)).join('');
  const { texts } = make(letter(`${lines}<w:tbl><w:tr><w:tc>${p(column('floor'))}</w:tc></w:tr></w:tbl>${p(column('floor'))}`), people({ ...RAM, floor: '' }));
  assert.deepEqual(texts, ['राम', 'मंज़िल: ', '', '«strange»', 'पटना', '', '']); // of a cell and of the letter the last one has to stay
});

test('several people on one page, as on labels: the rest of the last page is empty', () => {
  const next = field(code('NEXT'), '«Next Record»');
  const file = letter(p(column('name')) + p(next + column('name') + run('!')) + p(next + column('name')));
  const { texts, count } = make(file, people(...['अ', 'आ', 'इ', 'ई'].map((name) => ({ name }))));
  assert.equal(count, 2);
  assert.deepEqual(texts, ['अ', 'आ!', 'इ', 'ई', '!', '']);
});

test('who is left out gets no letter, and the numbers go on', () => {
  const skip = field(code('SKIPIF ') + column('city') + code(' = ""')), about = field(code('MERGEREC'), '1') + run('/') + field(code('MERGESEQ'), '1');
  const { texts, count } = make(letter(p(skip + about)), people(GITA, RAM, GITA, RAM));
  assert.equal(count, 2);
  assert.deepEqual(texts, ['2/1', '4/2']);
  assert.throws(() => make(letter(p(skip)), people(GITA)), { code: 'nobody' });
});

test('one after the other on the same page, for a list', () => {
  const { document, texts } = make(letter(p(column('name'))), people(RAM, GITA), { isOneEach: false });
  assert.deepEqual(texts, ['राम', 'गीता & Co']);
  assert.equal(document.match(/<w:sectPr/g).length, 1);
  assert.match(document, new RegExp(`${SECTION}</w:body>`));
});

test('header and footer have the words of each letter', () => {
  const header = `<w:hdr ${XMLNS}>${p(column('name'))}</w:hdr>`, footer = `<w:ftr ${XMLNS}>${p(run('सबका'))}</w:ftr>`;
  const section = SECTION.replace('<w:pgSz', '<w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/><w:pgSz');
  const made = make(letter(p(run('x')), { header1: header, footer1: footer }, section));
  const links = made.xml('word/_rels/document.xml.rels'), used = [...made.document.matchAll(/<w:headerReference w:type="default" r:id="(\w+)"\/>/g)].map(([, id]) => links.match(new RegExp(`Id="${id}"[^>]*Target="([^"]*)"`))[1]);
  assert.deepEqual(used.map((name) => made.xml(`word/${name}`).match(/<w:t [^>]*>([^<]*)<\/w:t>/)[1]), ['राम', 'गीता &amp; Co']);
  for (const name of used) assert.ok(made.xml('[Content_Types].xml').includes(`<Override PartName="/word/${name}" ContentType="${WORD}.header+xml"/>`));
  assert.equal(new Set(made.document.match(/<w:footerReference [^>]*>/g)).size, 1);
});

test('a header that only begins later does not come onto the first page of the next letter', () => {
  const header = `<w:hdr ${XMLNS}>${p(run('ऊपर'))}</w:hdr>`;
  const file = letter(p(run('पहला'), SECTION) + p(run('दूसरा')), { header1: header }, SECTION.replace('<w:pgSz', '<w:headerReference w:type="default" r:id="rId1"/><w:pgSz'));
  const made = make(file), sections = made.document.match(/<w:sectPr>.*?<\/w:sectPr>/g);
  assert.equal(sections.length, 4);
  const [, id] = sections[2].match(/<w:headerReference w:type="default" r:id="(\w+)"\/>/);
  const [, target] = made.xml('word/_rels/document.xml.rels').match(new RegExp(`Id="${id}"[^>]*Target="([^"]*)"`));
  assert.doesNotMatch(made.xml(`word/${target}`), /<w:t/);
  assert.doesNotMatch(sections[0], /headerReference/);
  assert.deepEqual(sections.map((section) => /pgNumType/.test(section)), [true, false, true, false]);
});

test('each letter has notes and lists of its own', () => {
  const note = (id, inner, more = '') => `<w:footnote ${more}w:id="${id}">${p(inner)}</w:footnote>`;
  const footnotes = `<w:footnotes ${XMLNS}>${note(-1, '', 'w:type="separator" ')}${note(2, column('name'))}</w:footnotes>`;
  const level = (start) => `<w:lvl w:ilvl="0"><w:start w:val="${start}"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>`;
  const numbering = `<w:numbering ${XMLNS}><w:abstractNum w:abstractNumId="4">${level(3)}</w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="4"/></w:num></w:numbering>`;
  const file = letter(p(run('a') + '<w:r><w:footnoteReference w:id="2"/></w:r>', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>'), { footnotes, numbering });
  const { document, xml } = make(file);
  const notes = [...document.matchAll(/footnoteReference w:id="(\d+)"/g)].map(([, id]) => xml('word/footnotes.xml').match(new RegExp(`<w:footnote w:id="${id}">.*?<w:t [^>]*>([^<]*)<`))[1]);
  assert.deepEqual(notes, ['राम', 'गीता &amp; Co']);
  const [first, second] = [...document.matchAll(/<w:numId w:val="(\d+)"/g)].map(([, id]) => id);
  assert.equal(first, '7');
  assert.match(xml('word/numbering.xml'), new RegExp(`<w:num w:numId="${second}"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride></w:num></w:numbering>$`));
});

test('nothing in the file is there twice under the same name', () => {
  const place = '<w:bookmarkStart w:id="3" w:name="यहाँ"/><w:bookmarkEnd w:id="3"/>', drawing = '<w:r><w:drawing><wp:inline><wp:docPr id="1" name="a"/></wp:inline></w:drawing></w:r>';
  const link = `<w:hyperlink w:anchor="यहाँ">${run('ऊपर')}</w:hyperlink>`, page = field(code(' PAGEREF यहाँ \\h '), '1');
  const box = `<w:sdt><w:sdtPr><w:id w:val="55"/></w:sdtPr><w:sdtContent>${run('डिब्बा')}</w:sdtContent></w:sdt>`;
  const { document } = make(letter(`<w:p w14:paraId="1A2B3C4D" w14:textId="77777777">${place}${drawing}${link}${page}${box}</w:p>`));
  const all = (pattern) => [...document.matchAll(pattern)].map(([, value]) => value);
  assert.deepEqual(all(/bookmarkStart w:id="(\d+)"/g), all(/bookmarkEnd w:id="(\d+)"/g));
  for (const pattern of [/bookmarkStart w:id="(\d+)"/g, /w:name="([^"]*)"/g, /w:anchor="([^"]*)"/g, /PAGEREF (\S+)/g, /docPr id="(\d+)"/g]) assert.equal(new Set(all(pattern)).size, 2, pattern);
  assert.deepEqual(all(/w:anchor="([^"]*)"/g), all(/w:name="([^"]*)"/g));
  assert.equal(document.match(/w14:paraId/g).length, 1);
  assert.equal(document.match(/<w:id w:val="55"\/>/g).length, 1);
});

test('each letter has its own chart', () => {
  const picture = '<w:r><w:drawing><wp:inline><c:chart xmlns:c="c" r:id="rId1"/></wp:inline></w:drawing></w:r>';
  const { document, xml } = make(letter(p(picture), { chart1: '<c:chartSpace xmlns:c="c"><c:chart/></c:chartSpace>' }));
  const parts = [...document.matchAll(/<c:chart [^>]*r:id="(\w+)"/g)].map(([, id]) => xml('word/_rels/document.xml.rels').match(new RegExp(`Id="${id}"[^>]*Target="([^"]*)"`))[1]);
  assert.equal(new Set(parts).size, 2);
  for (const name of parts) assert.match(xml(`word/${name}`), /chartSpace/);
});

test('comments are not sent along, and the file is no longer tied to a list', () => {
  const comment = '<w:commentRangeStart w:id="0"/>' + run('a') + '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>';
  const comments = `<w:comments ${XMLNS}><w:comment w:id="0" w:author="x">${p(run('छिपी बात'))}</w:comment></w:comments>`;
  const settings = `<w:settings ${XMLNS}><w:zoom w:percent="100"/><w:mailMerge><w:mainDocumentType w:val="formLetters"/></w:mailMerge><w:compat/></w:settings>`;
  const { document, names, xml } = make(letter(p(comment), { comments, settings }));
  assert.doesNotMatch(document, /comment/);
  for (const name of names.filter((one) => one.endsWith('.xml'))) assert.doesNotMatch(xml(name), /छिपी|mailMerge/);
});

test('fields in a text box, and a table at the end', () => {
  const box = `<w:r><w:pict><v:shape xmlns:v="v"><v:textbox><w:txbxContent>${p(column('name'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  const table = `<w:tbl><w:tblPr/><w:tr><w:tc>${p(column('city'))}</w:tc></w:tr></w:tbl>`;
  const { document } = make(letter(p(box) + table));
  assert.deepEqual([...document.matchAll(/<w:t [^>]*>([^<]*)</g)].map(([, text]) => text), ['राम', 'पटना', 'गीता &amp; Co']);
  assert.match(document, /<\/w:tbl><w:p><w:pPr><w:sectPr>/); // Word needs a paragraph after it
});
