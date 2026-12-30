import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { fromEditor, toEditor } from '../../web/js/converter/core.js';
import { keep } from '../../web/js/converter/keep.js';
import { inspect, lostFeatures } from '../../web/js/converter/parts.js';
import { changeEntries } from '../../web/js/converter/zip.js';
import { cells, drawings, pictures, slideText, textWith, unzip, wordText } from '../support/office.mjs';
import { DRAWINGS } from '../support/picture.mjs';

const fixture = (name) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const start = (bytes) => Buffer.from(bytes.slice(0, 5)).toString('latin1');

const REPORT = ['मासिक रिपोर्ट', 'यह एक परीक्षण दस्तावेज़ है। मोटा और तिरछा text in English.', 'बीच में', 'पहला', 'दूसरा',
  'नाम', 'संख्या', 'शहर', 'राम', '12', 'दिल्ली', ''];

test('a document opens and is saved with its text, picture and header', async () => {
  const { bin, media, parts } = toEditor(await loadX2t(), fixture('sample.docx'), 'word');
  assert.equal(start(bin), 'DOCY;');
  assert.deepEqual(Object.keys(media), ['image1.png']);
  assert.ok(parts.includes('word/header1.xml'));
  const saved = fromEditor(await loadX2t(), bin, media, 'word');
  assert.deepEqual(wordText(saved), REPORT);
  assert.deepEqual(unzip(saved).bytes(pictures(saved)[0]), media['image1.png']);
  assert.match(unzip(saved).xml('word/header1.xml'), /ऊपर की पंक्ति/);
});

test('a picture that nobody here can read does not keep the rest from being saved, and its loss is known', async () => {
  const { bin, media, parts } = toEditor(await loadX2t(), fixture('strange-picture.docx'), 'word');
  const saved = fromEditor(await loadX2t(), bin, media, 'word');
  assert.deepEqual(wordText(saved), REPORT);
  assert.equal(Buffer.from(unzip(saved).bytes(pictures(saved)[0]).slice(1, 4)).toString(), 'PNG');
  assert.deepEqual(lostFeatures(parts, inspect(saved).parts), ['pictures']);
});

test('drawings that Windows programs make get a picture that a browser can show, and stay in the file as they were', async () => {
  for (const [type, name] of [['word', 'drawings.docx'], ['slide', 'drawings.pptx']]) {
    const { bin, media, parts } = toEditor(await loadX2t(), fixture(name), type);
    const shown = Object.keys(media).filter((file) => file.endsWith('.svg')).map((file) => Buffer.from(media[file]).toString().match(/fill="(.*?)"/)[1]);
    assert.deepEqual(shown.sort(), DRAWINGS.map(([red, green, blue]) => `rgb(${red}, ${green}, ${blue})`).sort());
    const engineBin = Buffer.from(bin).toString('latin1').replace(/\.\0[we]\0m\0f\0/g, '.\0s\0v\0g\0'); // it names what it shows
    const saved = fromEditor(await loadX2t(), new Uint8Array(Buffer.from(engineBin, 'latin1')), media, type);
    assert.deepEqual(drawings(saved), drawings(fixture(name)));
    assert.deepEqual(lostFeatures(parts, inspect(saved).parts), []);
  }
});

test('a drawing in a sheet has a real size, for older phones draw the lines of a small one over all of it', async () => {
  const { media } = toEditor(await loadX2t(), fixture('drawings.xlsx'), 'cell');
  const heads = Object.keys(media).filter((file) => file.endsWith('.svg')).map((file) => Buffer.from(media[file]).toString().match(/ width=.*?>/)[0]);
  assert.deepEqual(heads, Array(4).fill(' width="400" height="400" viewBox="0 0 1 1">'));
});

test('a web page inside a document becomes a part of its text', async () => {
  const { bin, media } = toEditor(await loadX2t(), fixture('web-page.docx'), 'word');
  const saved = fromEditor(await loadX2t(), bin, media, 'word'), file = unzip(saved);
  assert.deepEqual(wordText(saved), ['पहले', 'वेब पेज से मोटा', 'बाद में']);
  const [, bold] = file.xml('word/styles.xml').match(/<w:style w:type="character" w:styleId="([^"]+)" w:customStyle="1"><w:name [^>]*><w:rPr><w:b\/>/);
  assert.equal(textWith(file.xml('word/document.xml'), new RegExp(`<w:rStyle w:val="${bold}"`)), 'मोटा');
});

test('nothing is lost from a document with an ordinary picture', async () => {
  const { bin, media, parts } = toEditor(await loadX2t(), fixture('sample.docx'), 'word');
  assert.deepEqual(lostFeatures(parts, inspect(fromEditor(await loadX2t(), bin, media, 'word')).parts), []);
});

test('what only Office knows is in the saved file again', async () => {
  for (const [type, name] of [['word', 'settings.docx'], ['slide', 'settings.pptx']]) {
    const { bin, media, kept } = toEditor(await loadX2t(), fixture(name), type);
    const { designs, settings } = keep(fromEditor(await loadX2t(), bin, media, type, kept));
    assert.deepEqual(settings, kept.settings);
    assert.deepEqual(new Set(designs.map(({ fonts }) => fonts)), new Set(kept.designs.map(({ fonts }) => fonts)));
  }
});

test('slides open and are saved with their text and picture', async () => {
  const { bin, media } = toEditor(await loadX2t(), fixture('sample.pptx'), 'slide');
  assert.equal(start(bin), 'PPTY;');
  const saved = fromEditor(await loadX2t(), bin, media, 'slide');
  assert.deepEqual(slideText(saved), [['नमस्ते भारत', 'दूसरी पंक्ति'], ['सूची', 'पहला बिंदु', 'दूसरा बिंदु']]);
  assert.equal(pictures(saved).length, 1);
});

// A sheet can't go straight back: x2t stores a cell's row counted from 1 and reads it as
// counted from 0. The engine ignores that number and writes rows its own way, so this file
// is what the engine made of sample.xlsx.
test('a sheet opens, and what the engine makes of it is saved cell by cell', async () => {
  assert.equal(start(toEditor(await loadX2t(), fixture('sample.xlsx'), 'cell').bin), 'XLSY;');
  const saved = fromEditor(await loadX2t(), fixture('engine-cell.bin'), {}, 'cell');
  assert.deepEqual(cells(saved, 1), {
    A1: 'माह', B1: 'राशि', D1: 'जोड़ा हुआ', A2: 'जनवरी', B2: 1200, A3: 'फ़रवरी', B3: 1500.5, A4: 'मार्च', B4: 900, A5: 'कुल', B5: '=SUM(B2:B4)',
  });
  assert.deepEqual(cells(saved, 2), { A1: "='बिक्री'!B5*2" });
});

test('a sheet with the name of a document is not opened as one', async () => {
  const x2t = await loadX2t();
  assert.throws(() => toEditor(x2t, fixture('sample.xlsx'), 'word'), { code: 'unsupported' });
});

test('something the engine did not write cannot become a file', async () => {
  const x2t = await loadX2t();
  assert.throws(() => fromEditor(x2t, new TextEncoder().encode('DOCY;v10;0;'), {}, 'slide'), { name: 'ConvertError' });
});

test('the sound of an effect stays, with its name', async () => {
  const text = (words) => new TextEncoder().encode(words), sample = fixture('sample.pptx'), its = unzip(sample), slide = 'ppt/slides/slide1.xml', links = 'ppt/slides/_rels/slide1.xml.rels', sound = text('RIFF....WAVEfmt ');
  const id = its.xml(slide).match(/<p:sp>.*?<p:cNvPr id="(\d+)"/s)[1], target = `<p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl>`, now = '<p:stCondLst><p:cond delay="0"/></p:stCondLst>';
  const audio = '<p:subTnLst><p:audio><p:cMediaNode><p:cTn display="0" masterRel="sameClick"><p:stCondLst><p:cond evt="begin" delay="0"><p:tn val="5"/></p:cond></p:stCondLst><p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn>'
    + '<p:tgtEl><p:sndTgt r:embed="rId99" name="घंटी &amp; शोर.wav"/></p:tgtEl></p:cMediaNode></p:audio></p:subTnLst>';
  const effect = `<p:par><p:cTn id="5" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect">${now}<p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold">${now}</p:cTn>${target}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst>${audio}</p:cTn></p:par>`;
  const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold">${now}<p:childTnLst>${effect}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>`
    + `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  const file = changeEntries(sample, {
    [slide]: text(its.xml(slide).replace(/<p:timing.*?<\/p:timing>/s, '').replace(/(<p:extLst>(?:(?!<\/p:extLst>).)*<\/p:extLst>)?<\/p:sld>/s, (end) => timing + end)), 'ppt/media/audio1.wav': sound,
    [links]: text(its.xml(links).replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" Target="../media/audio1.wav"/>$&')),
    '[Content_Types].xml': text(its.xml('[Content_Types].xml').replace(/<Types[^>]*>/, '$&<Default Extension="wav" ContentType="audio/x-wav"/>')),
  });
  const { bin, media, kept } = toEditor(await loadX2t(), file, 'slide'), saved = unzip(fromEditor(await loadX2t(), bin, media, 'slide', kept)), xml = saved.xml(slide);
  const [, link] = xml.match(/<\/p:cTn><p:tgtEl><p:sndTgt r:embed="(\w+)" name="घंटी &amp; शोर\.wav"\/><\/p:tgtEl><\/p:cMediaNode><\/p:audio>/);
  assert.doesNotMatch(xml, /daftar/);
  assert.match(xml, /evt="onStopAudio"[^>]*><p:tgtEl><p:sldTgt\/>/, 'what ends it stays');
  assert.deepEqual(saved.bytes(`ppt/${saved.xml(links).match(new RegExp(`Id="${link}"[^>]*Target="\\.\\./([^"]*)"`))[1]}`), sound);
});

test('the sound of a transition stays, with its name, and so does a transition that only a newer PowerPoint knows', async () => {
  const text = (words) => new TextEncoder().encode(words), sample = fixture('sample.pptx'), its = unzip(sample), slide = 'ppt/slides/slide1.xml', links = 'ppt/slides/_rels/slide1.xml.rels', sound = text('RIFF....WAVEfmt ');
  const file = (transition) => changeEntries(sample, {
    [slide]: text(its.xml(slide).replace(/<p:transition.*?(\/>|<\/p:transition>)/s, '').replace('</p:clrMapOvr>', `$&${transition}`)), 'ppt/media/audio1.wav': sound,
    [links]: text(its.xml(links).replace('</Relationships>', '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" Target="../media/audio1.wav"/>$&')),
    '[Content_Types].xml': text(its.xml('[Content_Types].xml').replace(/<Types[^>]*>/, '$&<Default Extension="wav" ContentType="audio/x-wav"/>')),
  });
  const again = async (transition) => {
    const { bin, media, kept } = toEditor(await loadX2t(), file(transition), 'slide');
    return unzip(fromEditor(await loadX2t(), bin, media, 'slide', kept));
  };
  const bell = '<p:sndAc><p:stSnd loop="1"><p:snd r:embed="rId99" name="घंटी &amp; शोर.wav"/></p:stSnd></p:sndAc>';
  const saved = await again(`<p:transition spd="slow"><p:fade/>${bell}</p:transition>`), xml = saved.xml(slide), [, id] = xml.match(/<p:fade>?\s*(?:<\/p:fade>|\/>)<p:sndAc><p:stSnd loop="1"><p:snd r:embed="(\w+)" name="घंटी &amp; शोर\.wav"\/>/);
  const [, target] = saved.xml(links).match(new RegExp(`Id="${id}"[^>]*Target="\\.\\./([^"]*)"`));
  assert.deepEqual(saved.bytes(`ppt/${target}`), sound);
  assert.match((await again(`<p:transition>${bell}</p:transition>`)).xml(slide), /<p:cut\s*\/><p:sndAc><p:stSnd loop="1">/, 'alone it needs a transition that shows nothing');
  assert.match((await again('<p:transition><p:sndAc><p:endSnd/></p:sndAc></p:transition>')).xml(slide), /<p:sndAc><p:endSnd\/><\/p:sndAc>/);
  const newer = (await again('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" Requires="p15"><p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" p14:dur="1250"><p15:prstTrans prst="airplane"/></p:transition></mc:Choice><mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>')).xml(slide);
  assert.match(newer, /<mc:Choice[^>]* xmlns:p15="[^"]*" Requires="p15"><p:transition[^>]* p14:dur="1250"><p15:prstTrans prst="airplane">/);
  for (const nothing of ['<p:transition/>', '<p:transition spd="slow" advClick="1"></p:transition>']) assert.doesNotMatch((await again(nothing)).xml(slide), /p:transition|AlternateContent/);
  for (const time of ['advClick="0"', 'advTm="3000"']) assert.match((await again(`<p:transition ${time}/>`)).xml(slide), new RegExp(`<p:transition[^>]* ${time}`));
});
