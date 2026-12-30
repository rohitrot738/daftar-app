// The menu "layout" of a document. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, enter, inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { chooseAll, isOff, isOn, pick, saved, undo, write as writeIn } from '../support/menu-word.mjs';

oneEditor('word');

const write = (...lines) => writeIn('layout', ...lines);
/** The attributes of the first (or another) element of this name in the saved document, or null. */
async function look(name, at = 0) {
  const tag = [...(await saved()).matchAll(new RegExp(`<w:${name}(?= |/|>)[^>]*>`, 'g'))].at(at)?.[0];
  return tag ? Object.fromEntries([...tag.matchAll(/w:(\w+)="([^"]*)"/g)].map(([, key, value]) => [key, isNaN(value) ? value : Number(value)])) : null;
}
const about = (value, wanted, name) => assert.ok(Math.abs(value - wanted) <= 1, `${name ?? ''} ${value}, not ${wanted}`);
const cm = (value) => Math.round(value * 1440 / 2.54);

// ---- margins ----

test('margins: the usual ones, the name of the chosen ones, and one step to undo', async () => {
  await write('पाठ');
  assert.equal(await valueOf('margins'), 'सामान्य');
  await pick('margins', 'margins-narrow');
  assert.equal(await valueOf('margins'), 'पतले');
  const { top, bottom, left, right } = await look('pgMar');
  assert.deepEqual([top, bottom, left, right], [720, 720, 720, 720]);
  await undo();
  assert.equal(await valueOf('margins'), 'सामान्य');
});

test('margins for two sides of a sheet', async () => {
  await write('पाठ');
  await pick('margins', 'margins-mirrored');
  assert.deepEqual([(await look('pgMar')).left, (await look('pgMar')).right], [1800, 1440]);
  assert.match(await saved('settings'), /<w:mirrorMargins/);
  await pick('margins', 'margins-normal');
  assert.doesNotMatch(await saved('settings'), /<w:mirrorMargins( *\/>| w:val="(1|true)")/);
});

test('margins of one\'s own, and the room for the binding', async () => {
  await write('पाठ');
  await use('marginsOwn');
  assert.equal(await valueOf('marginLeft'), '2.54');
  for (const [id, value] of [['marginTop', '3'], ['marginBottom', '1,5'], ['marginLeft', '4'], ['marginRight', '2.25'], ['gutter', '1']]) await enter(id, value);
  const { top, bottom, left, right, gutter } = await look('pgMar');
  for (const [name, is, wanted] of [['top', top, 3], ['bottom', bottom, 1.5], ['left', left, 4], ['right', right, 2.25], ['gutter', gutter, 1]]) about(is, cm(wanted), name);
  await use('gutterTop', 'mirrorMargins');
  assert.ok(await isOn('gutterTop') && await isOn('mirrorMargins'));
  const settings = await saved('settings');
  assert.match(settings, /<w:gutterAtTop/);
  assert.match(settings, /<w:mirrorMargins/);
  await back();
  assert.equal(await valueOf('margins'), 'अपना');
});

// ---- the paper ----

test('the page lies on its side, and stands again', async () => {
  await write('पाठ');
  assert.ok(await isOn('upright'));
  await use('sideways');
  assert.ok(await isOn('sideways'));
  const lying = await look('pgSz');
  assert.deepEqual([lying.w, lying.h, lying.orient], [16838, 11906, 'landscape']);
  await use('upright');
  const standing = await look('pgSz');
  assert.deepEqual([standing.w, standing.h], [11906, 16838]);
});

test('sizes of paper, also for a page on its side, and one\'s own', async () => {
  await write('पाठ');
  assert.equal(await valueOf('pageSize'), 'A4');
  await pick('pageSize', 'size-A5');
  assert.equal(await valueOf('pageSize'), 'A5');
  let { w, h } = await look('pgSz');
  about(w, cm(14.8)); about(h, cm(21));
  await use('sideways');
  await pick('pageSize', 'size-Letter');
  ({ w, h } = await look('pgSz'));
  about(w, 15840); about(h, 12240);
  await use('pageSizeOwn');
  await enter('pageWidth', '20');
  await enter('pageHeight', '10');
  ({ w, h } = await look('pgSz'));
  about(w, cm(20)); about(h, cm(10));
  await back();
  assert.equal(await valueOf('pageSize'), 'अपना');
});

// ---- columns ----

test('columns: two, a narrow one beside a wide one, and one again', async () => {
  await write('पाठ');
  assert.equal(await valueOf('columns'), 'एक');
  await pick('columns', 'columns-two');
  assert.equal((await look('cols')).num, 2);
  assert.equal(await valueOf('columns'), 'दो');
  await pick('columns', 'columns-left');
  const [first, second] = [await look('col', 0), await look('col', 1)];
  assert.ok(first.w * 1.9 < second.w, `${first.w} beside ${second.w}`);
  assert.equal(await valueOf('columns'), 'बायाँ पतला');
  await pick('columns', 'columns-right');
  assert.equal(await valueOf('columns'), 'दायाँ पतला');
  await pick('columns', 'columns-one');
  assert.equal((await look('cols'))?.num ?? 1, 1);
});

test('columns of one\'s own: how many, the room and a line between them, and the width of each', async () => {
  await write('पाठ');
  await use('columnsOwn');
  assert.ok(await isOff('columnsLine'));
  await enter('columnsCount', '4');
  await use('columnsLine');
  await enter('columnsGap', '0.5');
  const columns = await look('cols');
  assert.deepEqual([columns.num, Boolean(columns.sep)], [4, true]);
  about(columns.space, cm(0.5));
  await use('columnsEqual');
  await enter('columnWidth-0', '2');
  await enter('columnGap-1', '1');
  const each = [];
  for (let i = 0; i < 4; i++) each.push(await look('col', i));
  about(each[0].w, cm(2)); about(each[1].space, cm(1));
  about(each.reduce((sum, { w, space = 0 }) => sum + w + space, 0), cm(21 - 5.08), 'all together');
  await use('columnsEqual');
  const again = await look('cols');
  assert.deepEqual([again.num, again.equalWidth], [4, 1]);
});

test('columns only for the chosen lines', async () => {
  await write('एक', 'दो', 'तीन');
  await back();
  for (const key of ['ArrowUp', 'Home', 'Shift+End']) await page.keyboard.press(key);
  await openMenu('layout');
  await pick('columns', 'columns-two');
  const document = await saved();
  const sections = document.split('<w:sectPr').slice(1).map((section) => Number(section.match(/<w:cols [^>]*w:num="(\d)"/)?.[1] ?? 1));
  assert.deepEqual(sections, [1, 2, 1]);
});

// ---- breaks ----

test('breaks: a page, a column, below a picture, and four kinds of sections', async () => {
  const breakAt = async (id) => { await write('पहले'); await pick('breaks', `break-${id}`); await phone.type('बाद'); return saved(); };
  assert.match(await breakAt('page'), /<w:br w:type="page"/);
  assert.match(await breakAt('column'), /<w:br w:type="column"/);
  assert.match(await breakAt('below'), /<w:br [^>]*w:clear="all"/);
  for (const [id, kind] of [['nextPage', null], ['continuous', 'continuous'], ['even', 'evenPage'], ['odd', 'oddPage']]) {
    const document = await breakAt(id);
    assert.equal(document.match(/<w:sectPr/g).length, 2, id);
    const last = document.slice(document.lastIndexOf('<w:sectPr'));
    assert.equal(last.match(/<w:type w:val="(\w+)"/)?.[1] ?? 'nextPage', kind ?? 'nextPage', id);
  }
});

test('a change goes to the section with the caret, or to the whole file', async () => {
  await write('पहले');
  assert.ok(await isOff('allPages'));
  await inMenu('allPages').tap({ force: true });
  await message('एक ही सेक्शन');
  await pick('breaks', 'break-nextPage');
  await phone.type('बाद');
  await openMenu('layout');
  await use('sideways');
  const both = async () => [...(await saved()).matchAll(/<w:pgSz [^>]*>/g)].map(([tag]) => /landscape/.test(tag));
  assert.deepEqual(await both(), [false, true]);
  await use('allPages');
  await use('upright');
  assert.deepEqual(await both(), [false, false]);
  await use('sideways');
  assert.deepEqual(await both(), [true, true]);
  await undo();
  assert.deepEqual(await both(), [false, false]);
  await pick('margins', 'margins-narrow');
  await pick('columns', 'columns-two');
  await pick('lineNumbers', 'lineNumbers-page');
  const document = await saved();
  for (const tag of [/<w:pgMar [^>]*w:left="720"/g, /<w:cols [^>]*w:num="2"/g, /<w:lnNumType /g]) assert.equal(document.match(tag)?.length, 2, String(tag));
  await use('allPages');
});

// ---- the numbers of the lines, and words that are divided ----

test('numbers of the lines', async () => {
  await write('पाठ');
  assert.equal(await valueOf('lineNumbers'), 'नहीं');
  assert.ok(await isOff('lineNumbersOwn'));
  await pick('lineNumbers', 'lineNumbers-through');
  assert.equal((await look('lnNumType')).restart, 'continuous');
  assert.equal(await valueOf('lineNumbers'), 'शुरू से अंत तक');
  await use('lineNumbersOwn');
  await enter('lineFrom', '10');
  await enter('lineEvery', '5');
  await enter('lineDistance', '1');
  const { countBy, start, distance } = await look('lnNumType');
  assert.deepEqual([countBy, start], [5, 9]);
  about(distance, cm(1));
  await back();
  await pick('lineNumbers', 'lineNumbers-section');
  assert.deepEqual([(await look('lnNumType')).restart, (await look('lnNumType')).countBy], ['newSection', 5]);
  await pick('lineNumbers', 'lineNumbers-none');
  assert.equal(await look('lnNumType'), null);
});

test('words are divided at the end of a line', async () => {
  await write('पाठ');
  await use('hyphens');
  await use('hyphensOn', 'hyphensCaps');
  await enter('hyphensRoom', '1');
  await enter('hyphensLimit', '2');
  assert.ok(await isOn('hyphensOn') && !await isOn('hyphensCaps'));
  const settings = await saved('settings');
  assert.match(settings, /<w:autoHyphenation( w:val="(1|true)")? *\/>/);
  assert.match(settings, /<w:doNotHyphenateCaps/);
  assert.match(settings, /<w:consecutiveHyphenLimit w:val="2"/);
  assert.match(settings, new RegExp(`<w:hyphenationZone w:val="${cm(1)}"`));
  await back();
  assert.equal(await valueOf('hyphens'), 'चालू');
});

// ---- the paragraph ----

test('the room around a paragraph', async () => {
  await write('पाठ');
  for (const [id, value] of [['indentLeft', '1'], ['indentRight', '2'], ['spaceBefore', '6'], ['spaceAfter', '12']]) await enter(id, value);
  const ind = await look('ind'), spacing = await look('spacing');
  about(ind.left ?? ind.start, cm(1)); about(ind.right ?? ind.end, cm(2));
  assert.deepEqual([spacing.before, spacing.after], [120, 240]);
});

test('nothing in the menu is without a test', async () => {
  await write('');
  assert.deepEqual(await untested('#menu'), []);
});
