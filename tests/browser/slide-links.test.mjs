// Links in a presentation: those to a slide lead to the same slide after others came, went or moved, and those that the
// engine does not know stay in the file.
import assert from 'node:assert/strict';
import { after, before, test } from 'node:test';
import { readFileSync } from 'node:fs';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { replaceEntries } from '../../web/js/converter/zip.js';
import { openEditor } from '../support/editor.mjs';
import { unzip } from '../support/office.mjs';

const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', TITLES = ['दुकान की बिक्री', 'क्या बिका', 'कहाँ', 'धन्यवाद'];
const partOf = (number) => `ppt/slides/slide${number}.xml`, relsOf = (number) => `ppt/slides/_rels/slide${number}.xml.rels`;
const talk = new Uint8Array(readFileSync(new URL('../fixtures/talk.pptx', import.meta.url)));
/** The presentation of the tests with links in its first slide, on the title and on the box below it: {action, slide, address, tip} */
function withLinks({ title, box }) {
  const { xml } = unzip(talk), encoder = new TextEncoder();
  const link = (its, id) => (its ? `<a:hlinkClick r:id="${its.slide || its.address ? id : ''}"${its.action ? ` action="${its.action}"` : ''}${its.tip ? ` tooltip="${its.tip}"` : ''}/>` : '');
  const relation = (its, id) => (its?.slide ? `<Relationship Id="${id}" Type="${RELATIONS}/slide" Target="slide${its.slide}.xml"/>`
    : its?.address ? `<Relationship Id="${id}" Type="${RELATIONS}/hyperlink" Target="${its.address}" TargetMode="External"/>` : '');
  return replaceEntries(talk, {
    [partOf(1)]: encoder.encode(xml(partOf(1)).replace('<a:r><a:t>', `<a:r><a:rPr>${link(title, 'rId50')}</a:rPr><a:t>`).replace('<p:cNvPr id="3" name="Subtitle 2"/>', `<p:cNvPr id="3" name="Subtitle 2">${link(box, 'rId51')}</p:cNvPr>`)),
    [relsOf(1)]: encoder.encode(xml(relsOf(1)).replace('</Relationships>', `${relation(title, 'rId50')}${relation(box, 'rId51')}</Relationships>`)),
  });
}
/** The links on the slide with this title in a saved file, in the order of the file: {action, to}. to: the title of a slide, or an address */
function linksIn(bytes, title = TITLES[0]) {
  const { names, xml } = unzip(bytes), textOf = (part) => xml(part).match(/<a:t>([^<]*)<\/a:t>/)?.[1];
  const number = names.map((name) => name.match(/^ppt\/slides\/slide(\d+)\.xml$/)?.[1]).find((number) => number && textOf(partOf(number)) === title);
  return [...xml(partOf(number)).matchAll(/<a:hlinkClick\s([^>]*)>/g)].map(([, tag]) => {
    const id = tag.match(/r:id="([^"]*)"/)?.[1], action = tag.match(/action="([^"]*)"/)?.[1] ?? null;
    const relation = id ? xml(relsOf(number)).match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`))[0] : null, target = relation?.match(/Target="([^"]*)"/)[1];
    return { action, to: !relation ? null : /relationships\/slide"/.test(relation) ? textOf(`ppt/slides/${target}`) : target };
  });
}
const SLIDE = 'ppaction://hlinksldjump';
let editor;
const openBytes = async (bytes) => {
  editor = await openEditor('slide', toEditor(await loadX2t(), bytes, 'slide'));
  await editor.page.evaluate(() => window.Daftar.showSlides(window.engine.api, 'below')); // the engine lets slides be chosen in its list only
};
const open = async (links) => { await editor?.close(); await openBytes(withLinks(links)); };
const run = (action, ...values) => editor.page.evaluate(action, ...values);
before(() => open({ title: { action: SLIDE, slide: 4 }, box: { action: SLIDE, slide: 2 } }));
after(() => editor?.close());

test('a link to a slide leads to the same slide when others come, move and go', async () => {
  const both = (last, second) => [{ action: SLIDE, to: last }, { action: SLIDE, to: second }].sort((one, other) => TITLES.indexOf(other.to) - TITLES.indexOf(one.to));
  const links = async () => linksIn(await editor.save()).sort((one, other) => TITLES.indexOf(other.to) - TITLES.indexOf(one.to));
  assert.deepEqual(await links(), both(TITLES[3], TITLES[1]));
  await run(() => { window.engine.api.goToPage(0); window.engine.api.AddSlide(6); }); // between the first and the second
  assert.deepEqual(await links(), both(TITLES[3], TITLES[1]));
  await run(() => { const { api } = window.engine; window.Daftar.chooseSlides(api, [4]); api.asc_moveSelectedSlidesToStart(); }); // the last one
  assert.deepEqual(await links(), both(TITLES[3], TITLES[1]));
  await run(() => { const { api } = window.engine; window.Daftar.chooseSlides(api, [2]); api.DeleteSlide(); }); // the empty one
  assert.deepEqual(await links(), both(TITLES[3], TITLES[1]));
});

test('it goes there in the app as well', async () => {
  const current = () => run(() => window.engine.api.getCurrentPage()), go = (index) => run((index) => { const { api } = window.engine; api.goToPage(1); api.sync_HyperlinkClickCallback(window.Daftar.linkToSlide(api, index)); }, index);
  for (const index of [0, 3, 2]) { await go(index); assert.equal(await current(), index); }
  assert.deepEqual(await run(() => {
    const { api } = window.engine, { linkToSlide, slideOfLink } = window.Daftar;
    return [slideOfLink(api, linkToSlide(api, 2)), slideOfLink(api, 'https://example.com'), slideOfLink(api, 'ppaction://hlinkshowjump?jump=nextslide')];
  }), [2, undefined, undefined]);
});

test('a link to a slide that is gone does nothing, until the slide is back', async () => {
  await open({ title: { action: SLIDE, slide: 4 }, box: { action: 'ppaction://hlinkshowjump?jump=lastslide' } });
  await run(() => { const { api } = window.engine; api.goToPage(3); api.DeleteSlide(); });
  const gone = linksIn(await editor.save());
  assert.deepEqual(gone.map(({ action }) => action).sort(), ['ppaction://hlinkshowjump?jump=lastslide', 'ppaction://noaction']);
  assert.ok(gone.every(({ to }) => !to));
  await run(() => window.engine.api.Undo());
  assert.deepEqual(linksIn(await editor.save()).find(({ action }) => action === SLIDE), { action: SLIDE, to: TITLES[3] });
});

test('a copy of a slide has the same links, and a link leads to the slide and not to its copy', async () => {
  await open({ title: { action: SLIDE, slide: 2 }, box: { action: SLIDE, slide: 3 } });
  await run(() => { const { api } = window.engine; api.goToPage(1); api.DublicateSlide(); api.goToPage(0); api.DublicateSlide(); });
  const { xml } = unzip(await editor.save()), targets = (number) => [...xml(relsOf(number)).matchAll(/<Relationship [^>]*relationships\/slide"[^>]*>/g)].map(([tag]) => tag.match(/Target="([^"]*)"/)[1]).sort();
  assert.deepEqual(targets(1), ['slide3.xml', 'slide5.xml']);
  assert.deepEqual(targets(2), ['slide3.xml', 'slide5.xml']);
});

test('what is copied brings its links to slides of the same file, and none into another file', async () => {
  await open({ box: { action: SLIDE, slide: 4 } });
  const copied = await run(() => {
    const { api } = window.engine, { chooseSlides, chooseDrawings, drawings } = window.Daftar;
    chooseDrawings(api, [drawings(api)[1].id]);
    const { html } = window.engine.copy();
    chooseSlides(api, [1]);
    api.DeleteSlide();
    return html;
  });
  const paste = async () => {
    await run((html) => { const { api } = window.engine; window.Daftar.chooseSlides(api, [1]); return window.engine.paste('', html); }, copied);
    return linksIn(await editor.save(), await run(() => window.Daftar.slides(window.engine.api)[1].title));
  };
  assert.deepEqual(await paste(), [{ action: SLIDE, to: TITLES[3] }]);
  await open({});
  assert.deepEqual(await paste(), []);
});

test('what a link says when a finger or a mouse rests on it stays in the file', async () => {
  await open({ title: { address: 'https://example.com', tip: 'दुकान की साइट' }, box: { action: SLIDE, slide: 2, tip: 'पूरी सूची' } });
  const tips = [...unzip(await editor.save()).xml(partOf(1)).matchAll(/<a:hlinkClick\s[^>]*tooltip="([^"]+)"/g)].map(([, tip]) => tip).sort();
  assert.deepEqual(tips, ['दुकान की साइट', 'पूरी सूची']);
  await open({ title: { address: 'https://example.com' }, box: { action: SLIDE, slide: 2 } });
  assert.doesNotMatch(unzip(await editor.save()).xml(partOf(1)), /tooltip=/);
});

test('it does not matter how the slides are called in the file', async () => {
  const { xml } = unzip(talk), presentation = 'ppt/presentation.xml', ids = xml(presentation).match(/<p:sldId [^>]*>/g), order = [ids[3], ids[2], ids[1], ids[0]];
  const turned = xml(presentation).replace(/<p:sldId [^>]*>/g, () => order.shift());
  await editor?.close();
  await openBytes(replaceEntries(withLinks({ title: { action: SLIDE, slide: 4 }, box: { action: SLIDE, slide: 3 } }), { [presentation]: new TextEncoder().encode(turned) }));
  assert.deepEqual(await run(() => window.Daftar.slides(window.engine.api).map(({ title }) => title)), TITLES.slice().reverse());
  assert.deepEqual(linksIn(await editor.save()).map(({ to }) => to).sort(), [TITLES[2], TITLES[3]].sort());
});

test('a link on a layout leads to its slide', async () => {
  await open({});
  const layout = 'ppt/slideLayouts/slideLayout6.xml', rels = 'ppt/slideLayouts/_rels/slideLayout6.xml.rels', encoder = new TextEncoder(), { xml } = unzip(talk);
  const bytes = replaceEntries(talk, {
    [layout]: encoder.encode(xml(layout).replace(/(<p:cNvPr id="2" name="[^"]*")\s*\/>/, `$1><a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${RELATIONS}" r:id="rId70" action="${SLIDE}"/></p:cNvPr>`)),
    [rels]: encoder.encode(xml(rels).replace('</Relationships>', `<Relationship Id="rId70" Type="${RELATIONS}/slide" Target="../slides/slide4.xml"/></Relationships>`)),
  });
  await editor.close();
  await openBytes(bytes);
  await run(() => { const { api } = window.engine; window.Daftar.chooseSlides(api, [1]); api.DeleteSlide(); });
  const saved = unzip(await editor.save()), name = saved.names.find((name) => /^ppt\/slideLayouts\/slideLayout/.test(name) && saved.xml(name).includes('hlinksldjump'));
  assert.ok(name, 'the link is gone');
  const target = saved.xml(name.replace('slideLayouts/', 'slideLayouts/_rels/') + '.rels').match(/<Relationship [^>]*relationships\/slide"[^>]*>/)[0].match(/Target="([^"]*)"/)[1];
  assert.equal(target, '../slides/slide3.xml');
});

for (const [title, box] of [
  [{ action: 'ppaction://customshow?id=0&amp;return=true' }, { action: 'ppaction://macro?name=Go' }],
  [{ action: 'ppaction://noaction' }, { action: 'ppaction://program', address: 'file:///C:/calc.exe' }],
  [{ action: 'ppaction://hlinkpres?slideindex=3', address: 'other.pptx' }, { action: 'ppaction://media' }],
  [{ address: 'https://example.com/a?b=1&amp;c=2' }, { address: 'mailto:ram@example.com' }],
]) {
  test(`others stay as they are: ${title.action ?? 'an address'}, ${box.action ?? 'an address'}`, async () => {
    await open({ title, box });
    const plain = ({ action = null, address = null }) => ({ action, to: address });
    const saved = linksIn(await editor.save());
    assert.deepEqual(saved.map((link) => JSON.stringify(link)).sort(), [title, box].map(plain).map((link) => JSON.stringify(link)).sort());
    assert.deepEqual(editor.problems, []);
  });
}
