import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { inspect, inspectOwn, isComplete, isHeavy, lostFeatures } from '../../web/js/converter/parts.js';
import { unzipSync, zipSync } from '../../web/js/vendor/fflate.js';
import { readDirectory, replaceEntries, unpack } from '../../web/js/converter/zip.js';

const fixture = (name) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const text = (value) => new TextEncoder().encode(value);

/** Where the packed content of a part begins, found without the code under test. */
function contentOf(bytes, part) {
  const data = Buffer.from(bytes), at = data.indexOf(part) - 30;
  return at + 30 + data.readUInt16LE(at + 26) + data.readUInt16LE(at + 28);
}

test('the type comes from the content', () => {
  assert.equal(inspect(fixture('sample.docx')).type, 'word');
  assert.equal(inspect(fixture('sample.xlsx')).type, 'cell');
  assert.equal(inspect(fixture('sample.pptx')).type, 'slide');
});

test('all parts of a file are found', () => {
  const { parts } = inspect(fixture('sample.docx'));
  for (const part of ['[Content_Types].xml', 'word/document.xml', 'word/media/image1.png']) assert.ok(parts.includes(part), part);
});

test('a file in the 64-bit form of zip is fine', () =>
  assert.deepEqual(inspect(fixture('zip64.xlsx')), inspect(fixture('sample.xlsx'))));

for (const [what, bytes, code] of [
  ['a download that stopped halfway', fixture('sample.docx').slice(0, 25000), 'damaged'],
  ['an empty file', new Uint8Array(), 'damaged'],
  ['a password-protected file', fixture('password.docx'), 'password'],
  ['an old .doc', fixture('old.doc'), 'unsupported'],
  ['a web page saved as .docx', text('<!DOCTYPE html><html><body>Sign in</body></html>'), 'unsupported'],
]) {
  test(`${what} is "${code}"`, () => assert.throws(() => inspect(bytes), { name: 'ConvertError', code }));
}

test('a wrong byte anywhere in the text is noticed', () => {
  const good = fixture('sample.docx'), start = contentOf(good, 'word/document.xml');
  for (let at = start; at < start + 1260; at += 5) {
    const bytes = good.slice();
    bytes[at] ^= 0x04;
    assert.throws(() => inspect(bytes), { code: 'damaged' }, `byte ${at - start}`);
  }
});

test('a part that brings its own rules for XML is refused, as Office does: the converter would leave out its text', () => {
  const bytes = fixture('sample.xlsx'), entry = readDirectory(bytes).find(({ name }) => name === 'xl/workbook.xml'), xml = new TextDecoder().decode(unpack(bytes, entry)).replace(/^\s*<\?.*?\?>/, '');
  const withStart = (start) => replaceEntries(bytes, { [entry.name]: text(start + xml) });
  assert.throws(() => inspect(withStart('<?xml version="1.0"?>\n<!-- a -->\n<!DOCTYPE lolz [\n <!ENTITY lol "lol">\n]>\n')), { code: 'damaged' });
  assert.equal(inspect(withStart('<?xml version="1.0"?>\n<!-- no <!DOCTYPE -->\n')).type, 'cell');
});

test('a damaged picture does not keep the text from opening', () => {
  const bytes = fixture('sample.docx');
  bytes[contentOf(bytes, 'word/media/image1.png') + 40] ^= 0x55;
  assert.equal(inspect(bytes).type, 'word');
});

test('a file with very much text is heavy for a phone, one with large pictures is not', () => {
  const withPart = (sample, name, megabytes) => replaceEntries(fixture(sample), { [name]: new Uint8Array(megabytes * 1e6) });
  assert.equal(isHeavy(fixture('sample.docx'), 'word'), false);
  assert.equal(isHeavy(withPart('sample.docx', 'word/media/image1.png', 60), 'word'), false);
  assert.equal(isHeavy(withPart('sample.docx', 'word/document.xml', 9), 'word'), false);
  assert.equal(isHeavy(withPart('sample.docx', 'word/document.xml', 11), 'word'), true);
  assert.equal(isHeavy(withPart('sample.xlsx', 'xl/worksheets/sheet1.xml', 38), 'cell'), false);
  assert.equal(isHeavy(withPart('sample.xlsx', 'xl/worksheets/sheet1.xml', 42), 'cell'), true);
  assert.equal(isHeavy(withPart('sample.pptx', 'ppt/slides/slide1.xml', 11), 'slide'), true);
});

test('XML that breaks off is not complete', () => {
  assert.ok(isComplete(text('<?xml version="1.0"?>\n<w:document a="1"><w:body/></w:document>\n')));
  assert.ok(isComplete(text('<?xml version="1.0"?><Relationships xmlns="x"/>')));
  assert.ok(!isComplete(text('<?xml version="1.0"?><w:document a="1"><w:body><w:p/>')));
  assert.ok(!isComplete(text('')));
});

test('data of other programs inside a file can be in any encoding', () => {
  assert.equal(inspectOwn(fixture('custom-data.xlsx')).type, 'cell');
});

for (const [name, features] of [
  ['simpler.docx', ['commentExtras', 'underlines']],
  ['simpler.xlsx', ['background', 'charts']],
  ['simpler.pptx', ['charts', 'underlines']],
]) test(`things inside a part that the engine makes simpler are found: ${name}`, () => {
  const { parts } = inspect(fixture(name));
  assert.deepEqual(lostFeatures(parts, parts.filter((part) => !part.startsWith('inside/'))), features);
});

/** What is found inside a part of the sample when this stands in it. */
function foundIn(sample, part, piece) {
  const xml = new TextDecoder().decode(unpack(fixture(sample), readDirectory(fixture(sample)).find(({ name }) => name === part)));
  const { parts } = inspect(replaceEntries(fixture(sample), { [part]: text(xml.replace(/<\/[\w:]+>\s*$/, (end) => piece + end)) }));
  return parts.filter((name) => name.startsWith('inside/')).map((name) => name.split('/')[1]);
}

for (const [sample, part, piece, features] of [
  ['sample.docx', 'word/document.xml', '<w:ruby><w:rt/></w:ruby>', ['readings']],
  ['sample.docx', 'word/document.xml', '<w:rPr><w:shadow/></w:rPr>', ['letters']],
  ['sample.docx', 'word/document.xml', '<w:rPr><w:emboss w:val="true"/></w:rPr>', ['letters']],
  ['sample.docx', 'word/document.xml', '<w:rPr><w:bdr w:val="single" w:sz="4"/></w:rPr>', ['letters']],
  ['sample.docx', 'word/document.xml', '<w:rPr><w:em w:val="dot"/></w:rPr>', ['letters']],
  ['sample.docx', 'word/document.xml', '<w:rPr><w:fitText w:val="960"/></w:rPr>', ['letters']],
  ['sample.docx', 'word/document.xml', '<w:rPr><w:shadow w:val="0"/><w:outline w:val="false"/><w:bdr w:val="none"/><w:em w:val="none"/><w:effect w:val="none"/></w:rPr>', []],
  ['sample.docx', 'word/styles.xml', '<w:rPr><w:shadow/></w:rPr>', []], // perhaps nobody uses this style
  ['sample.docx', 'word/document.xml', '<w:sectPrChange w:id="1"/>', ['changes']],
  ['sample.docx', 'word/document.xml', '<w:tcPr><w:cellIns w:id="1"/></w:tcPr>', ['changes']],
  ['sample.xlsx', 'xl/workbook.xml', '<customWorkbookViews><customWorkbookView name="a"/></customWorkbookViews>', ['views']],
]) test(`${piece} in ${part}: ${features.join() || 'nothing to tell'}`, () => assert.deepEqual(foundIn(sample, part, piece), features));

const lost = (before, after) => lostFeatures(before, after);

test('losing Power Query is noticed', () => assert.deepEqual(
  lost(['xl/workbook.xml', 'xl/connections.xml', 'xl/queryTables/queryTable1.xml'], ['xl/workbook.xml']), ['powerquery']));
test('losing the data model is noticed', () => assert.deepEqual(lost(['xl/model/item.data'], []), ['powerpivot']));
test('losing macros is noticed', () => assert.deepEqual(
  lost(['word/document.xml', 'word/vbaProject.bin'], ['word/document.xml']), ['macros']));
test('losing a font that is inside the file is noticed', () => assert.deepEqual(
  [lost(['word/fonts/font1.odttf'], []), lost(['ppt/fonts/font1.fntdata'], [])], [['fonts'], ['fonts']]));
test('losing one of two embedded files is noticed', () => assert.deepEqual(
  lost(['ppt/embeddings/a.xlsx', 'ppt/embeddings/b.xlsx'], ['ppt/embeddings/oleObject1.xlsx']), ['embedded']));
test('losing a video is noticed, a renamed picture is not a loss', () => assert.deepEqual(
  lost(['ppt/media/media1.mp4', 'ppt/media/image7.png'], ['ppt/media/image1.png']), ['media']));
test('losing one of the newer charts is noticed', () => assert.deepEqual(
  lost(['word/charts/chart1.xml', 'word/charts/chartEx1.xml', 'word/charts/style1.xml'], ['word/charts/chart1.xml']), ['charts']));
test('a chart that had a whole sheet for itself is told', () => assert.deepEqual(
  lost(['xl/chartsheets/sheet1.xml', 'xl/chartsheets/_rels/sheet1.xml.rels'], ['xl/worksheets/sheet2.xml']), ['chartsheets']));
test('several losses are each named once', () => assert.deepEqual(
  lost(['xl/slicers/slicer1.xml', 'xl/slicerCaches/slicerCache1.xml', 'xl/comments1.xml', 'word/ink/ink1.xml'], []),
  ['comments', 'ink', 'slicers']));
// How many sheets or slides had comments, as the engine sees it, and how many have some now
for (const [what, before, after, places, features] of [
  ['the last comment of a sheet goes', ['xl/comments1.xml'], [], [1, 0], []],
  ['the comments of one of two sheets go', ['xl/comments1.xml', 'xl/comments2.xml'], ['xl/comments1.xml'], [2, 1], []],
  ['a sheet with a talk loses its comments', ['xl/comments1.xml', 'xl/threadedComments/threadedComment1.xml', 'xl/comments2.xml'], ['xl/comments1.xml'], [2, 1], []],
  ['the comments of the whole workbook go', ['xl/workbookComments.bin'], [], [1, 0], []],
  ['the engine still has a comment that is not in the file', ['ppt/comments/comment1.xml'], [], [1, 1], ['comments']],
  ['the engine never had them', ['ppt/comments/comment1.xml'], [], [0, 0], ['comments']],
  ['one of two is lost', ['ppt/comments/comment1.xml', 'ppt/comments/comment2.xml', 'ppt/comments/comment3.xml'], ['ppt/comments/comment1.xml'], [3, 2], ['comments']],
]) test(`${what}: ${features.join() || 'nothing to tell'}`, () => assert.deepEqual(lostFeatures(before, after, places.map((comments) => ({ comments, slicers: 0 }))), features));
// How many parts the slicers had, as the engine sees it, and how many they have now
for (const [what, before, after, counts, features] of [
  ['the last slicer goes', ['xl/slicers/slicer1.xml', 'xl/slicerCaches/slicerCache1.xml'], [], [2, 0], []],
  ['one of two slicers goes', ['xl/slicers/slicer1.xml', 'xl/slicerCaches/slicerCache1.xml', 'xl/slicerCaches/slicerCache2.xml'], ['xl/slicers/slicer1.xml', 'xl/slicerCaches/slicerCache1.xml'], [3, 2], []],
  ['one goes, and another is not in the file', ['xl/slicers/slicer1.xml', 'xl/slicerCaches/slicerCache1.xml', 'xl/slicerCaches/slicerCache2.xml'], [], [3, 2], ['slicers']],
  ['one goes, and a timeline is lost', ['xl/slicers/slicer1.xml', 'xl/slicerCaches/slicerCache1.xml', 'xl/timelines/timeline1.xml', 'xl/timelineCaches/timelineCache1.xml'], [], [2, 0], ['slicers']],
]) test(`${what}: ${features.join() || 'nothing to tell'}`, () => assert.deepEqual(lostFeatures(before, after, counts.map((slicers) => ({ comments: 0, slicers }))), features));
test('an unknown part is a loss too', () => assert.deepEqual(lost(['xl/somethingNew/data.bin'], []), ['other']));
test('parts that are only rewritten are not reported', () => assert.deepEqual(
  lost(['docProps/app.xml', 'word/webSettings.xml', 'xl/calcChain.xml', 'docProps/thumbnail.jpeg', '_rels/.rels'], []), []));

test('a chart that a person takes away takes its table of numbers along, and nothing is lost', () => {
  const chart = (i) => ({
    [`word/charts/chart${i}.xml`]: text('<c:chartSpace><c:barChart/></c:chartSpace>'), [`word/embeddings/Microsoft_Excel_Worksheet${i}.xlsx`]: new Uint8Array(9),
    [`word/embeddings/_rels/Microsoft_Excel_Worksheet${i}.xlsx.rels`]: text('<Relationships/>'),
    [`word/charts/_rels/chart${i}.xml.rels`]: text(`<Relationships><Relationship Id="rId1" Type="x/package" Target="../embeddings/Microsoft_Excel_Worksheet${i}.xlsx"/></Relationships>`),
  });
  const partsWith = (more) => inspect(zipSync({ ...unzipSync(fixture('sample.docx')), ...more })).parts;
  const other = { 'word/embeddings/oleObject1.bin': new Uint8Array(9) };
  const none = partsWith({}), one = partsWith(chart(1)), two = partsWith({ ...chart(1), ...chart(2) });
  assert.deepEqual([lostFeatures(one, none), lostFeatures(two, one), lostFeatures(one, two)], [[], [], []]);
  assert.deepEqual(lostFeatures(partsWith({ ...chart(1), ...other }), one), ['embedded']);
  assert.deepEqual(lostFeatures(partsWith({ ...chart(1), ...other }), none), ['embedded']);
  const { 'word/charts/chart1.xml': alone } = chart(1);
  assert.deepEqual(lostFeatures(one, partsWith({ 'word/charts/chart1.xml': alone })), ['embedded'], 'the chart is there, its numbers are not');
});

test('a video that a person has taken away is not told as lost', () => {
  const with1 = ['ppt/slides/slide1.xml', 'ppt/media/media1.mp4'], without = ['ppt/slides/slide1.xml'], counts = (...all) => all.map((media) => ({ comments: 0, slicers: 0, media }));
  assert.deepEqual(lostFeatures(with1, without, counts(1, 0)), []);
  assert.deepEqual(lostFeatures(with1, without, counts(1, 1)), ['media']);
  assert.deepEqual(lostFeatures(with1, without, [{ comments: 0, slicers: 0 }, { comments: 0, slicers: 0 }]), ['media'], 'a backup of an older version');
});
