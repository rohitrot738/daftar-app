import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, endApp, fixture, newPhoneForEachTest, newestFile, openFile, page, phone, ready, save, says, start, startNew, tap, write } from '../support/app.mjs';
import { unzip } from '../support/office.mjs';

newPhoneForEachTest();

const flat = (xml) => xml.replace(/>\s+</g, '><');
/** The fonts of the design: by them Office knows in which one to show Hindi that has no font of its own. */
const fonts = (bytes) => {
  const { names, xml } = unzip(bytes);
  return names.filter((name) => /\/theme\/theme\d+\.xml$/.test(name)).map((name) => flat(xml(name).match(/<a:fontScheme.*?<\/a:fontScheme>/s)[0]));
};

/** The file of the phone after a word was typed into it and it was saved. */
async function changed(type, name) {
  await openFile(type, await phone.addFile(name, fixture(name)));
  await ready();
  await start[type]();
  await phone.wait();
  await phone.insert('नया');
  await phone.wait();
  await button('सेव').tap();
  await says('सेव है');
  assert.notDeepEqual((await phone.files())[name], fixture(name));
  return (await phone.files())[name];
}

test('a document keeps its font for Hindi, and the settings that only Word knows', async () => {
  const saved = await changed('word', 'settings.docx');
  assert.deepEqual(fonts(saved), fonts(fixture('settings.docx')));
  const [, inside] = flat(unzip(saved).xml('word/settings.xml')).match(/^.*?<w:settings [^>]*>(.*)<\/w:settings>$/s);
  const [, before] = flat(unzip(fixture('settings.docx')).xml('word/settings.xml')).match(/<w:settings [^>]*>(.*)<\/w:settings>/s);
  const setting = (xml, name) => xml.match(new RegExp(`<w:${name}(?: [^>]*)?(?:/>|>.*?</w:${name}>)`, 's'))?.[0];
  for (const name of ['removePersonalInformation', 'bordersDoNotSurroundHeader', 'characterSpacingControl', 'compat', 'docVars', 'themeFontLang', 'doNotAutoCompressPictures'])
    assert.equal(setting(inside, name), setting(before, name), name);
  assert.equal(setting(inside, 'proofState'), undefined);
});

// LibreOffice reads "not automatic" as no space at all under the last line of a list.
test('the space around all paragraphs of a document is a number and nothing else', async () => {
  const [, spacing] = unzip(await changed('word', 'sample.docx')).xml('word/styles.xml').match(/<w:pPrDefault>.*?<w:spacing ([^>]*?)\s*\/>/s);
  assert.deepEqual(spacing.split(' ').sort(), ['w:after="200"', 'w:before="0"', 'w:line="276"', 'w:lineRule="auto"']);
});

test('a sheet keeps its fonts, and whether it may hold names and small pictures', async () => {
  const saved = await changed('cell', 'settings.xlsx');
  assert.ok(fonts(saved).includes(fonts(fixture('settings.xlsx'))[0]));
  const [, properties] = unzip(saved).xml('xl/workbook.xml').match(/<workbookPr([^>]*)>/);
  assert.match(properties, / filterPrivacy="1"/);
  assert.match(properties, / autoCompressPictures="0"/);
});

test('a presentation keeps its font for Hindi', async () => {
  const saved = await changed('slide', 'settings.pptx');
  assert.ok(fonts(saved).includes(fonts(fixture('settings.pptx'))[0]));
});

/** Its sections and its shows, by name, with the places of their slides. */
function groups(xml) {
  const slides = [...xml.matchAll(/<p:sldId id="(\d+)" r:id="(\w+)"/g)], one = (element) => [...xml.matchAll(new RegExp(`<\\w+:${element} name="([^"]*)".*?</\\w+:${element}>`, 'gs'))];
  const places = (list, pattern, name) => [...list.matchAll(pattern)].map(([, slide]) => 1 + slides.findIndex((all) => all[name] === slide));
  return [
    one('section').map(([list, name]) => [name, places(list, /:sldId id="(\d+)"/g, 1)]),
    one('custShow').map(([list, name]) => [name, places(list, /:sld r:id="(\w+)"/g, 2)]),
  ];
}

test('a presentation keeps its sections and shows when slides come and go, its guide lines, and how it is printed', async () => {
  const before = unzip(fixture('settings.pptx'));
  assert.deepEqual(groups(before.xml('ppt/presentation.xml')), [[['शुरुआत', [1]], ['हिसाब &amp; काम', [2]]], [['ग्राहक के लिए', [2]]]]);
  await openFile('slide', await phone.addFile('settings.pptx', fixture('settings.pptx')));
  await ready();
  await tap('addSlide'); // behind the first
  await phone.wait();
  await endApp();
  await page.locator('#drafts').getByRole('link').tap();
  await ready();
  await button('सेव').tap();
  await says('सेव है');
  const { xml } = unzip((await phone.files())['settings.pptx']);
  assert.deepEqual(groups(xml('ppt/presentation.xml')), [[['शुरुआत', [1, 2]], ['हिसाब &amp; काम', [3]]], [['ग्राहक के लिए', [3]]]]);
  const part = (file, element) => flat(file.match(new RegExp(`<${element}[ >].*?</${element}>`, 's'))?.[0] ?? '');
  assert.equal(part(xml('ppt/presentation.xml'), 'p15:sldGuideLst'), part(before.xml('ppt/presentation.xml'), 'p15:sldGuideLst'));
  for (const element of ['p:clrMru', 'p:extLst']) assert.equal(part(xml('ppt/presProps.xml'), element), part(before.xml('ppt/presProps.xml'), element), element);
  assert.match(xml('ppt/presProps.xml'), /<p:prnPr prnWhat="handouts3"\/>/);
});

test('a new file says in which font Hindi is shown', async () => {
  for (const type of ['word', 'cell', 'slide']) {
    await phone.page.goto('/');
    await startNew(type);
    await write(type, 'नया');
    await save(type);
    const file = await newestFile();
    assert.match(fonts(file)[0], /^(?:.*<a:cs typeface="Mangal"\/><a:font script="Deva" typeface="Mangal"\/>){2}/, type);
    if (type === 'word') assert.match(unzip(file).xml('word/settings.xml'), /<w:themeFontLang w:val="en-IN" w:bidi="hi-IN"\/>/);
  }
});
