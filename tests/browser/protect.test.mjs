// The group "protection" of the menu "review": what may be done with a document, and who may change that.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, dialog, hasKeyboard, inMenu, message, newPhoneForEachTest, offers, openMenu, page, phone, says, untested, use, valueOf } from '../support/app.mjs';
import { isOff, isOn, undo } from '../support/menu-word.mjs';
import { open, saved, select, tapOn } from '../support/opened-word.mjs';
import { hashOf } from '../support/word-password.mjs';

newPhoneForEachTest();

const FILE = 'first.docx', SALT = 'c2FsdCBmb3IgYSB0ZXN0IQ==', FREE = 'सब कुछ';
const HASHED = (password) => `w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="1000" \
w:hash="${hashOf(password, SALT, 1000)}" w:salt="${SALT}"`;
/** Opens the file as Word leaves it when it has protected it. */
const openProtected = (edit, password, more = {}) => open(FILE, 'review', {
  'word/settings.xml': (xml) => xml.replace('<w:defaultTabStop', `<w:documentProtection w:edit="${edit}" w:enforcement="1" ${password ? HASHED(password) : ''}/><w:defaultTabStop`), ...more,
});
const body = (content) => ({ 'word/document.xml': (xml) => xml.replace(/<w:body>.*(?=<w:sectPr)/s, () => `<w:body>${content}`) });
const paragraph = (text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const protection = ({ xml }) => xml('word/settings.xml').match(/<w:documentProtection\s+([^>]*?)\s*\/>/)?.[1] ?? '';
const attribute = (text, name) => text.match(new RegExp(`w:${name}="([^"]*)"`))?.[1];
const text = () => page.evaluate(() => {
  const { editor } = window.Asc;
  editor.asc_EditSelectAll();
  return editor.asc_GetSelectedText().trim().split(/[\r\n]+/);
});
const LINES = ['योजना', 'पहली पंक्ति में एक बात है', 'आख़िर'];
const close = () => button('मेनू बंद करें').tap();
/** Taps into a line of the text and types there. */
async function typeInto(line, letters) {
  if (await page.locator('#menu').isVisible()) await close();
  await tapOn(line, 1);
  await phone.wait();
  if (await hasKeyboard()) await phone.type(letters);
  await phone.wait();
}
/** What can be changed, as the menu says it. */
async function allowed() {
  const isPageOpen = await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).isVisible();
  if (isPageOpen) await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  return valueOf('protect');
}
/** Answers the question for a password. */
async function answer(name, password) {
  await dialog().waitFor();
  if (password) await dialog().locator('input').fill(password);
  await dialog().getByRole('button', { name }).tap();
}
async function protectEnd(password) {
  await use('protectEnd');
  await answer('रोक हटाएँ', password);
  await message('रोक हट गई');
}
/** From the menu, or from its page about this. */
async function protect(kind, password) {
  if (!await inMenu('protectMake').isVisible()) {
    await openMenu('review');
    await use('protect');
  }
  await use(`protect-${kind}`, 'protectMake');
  await answer(password ? 'पासवर्ड के साथ' : 'बिना पासवर्ड', password);
  await message('रोक लग गई');
}

test('a file that Word has made read-only cannot be changed, and says why', async () => {
  await openProtected('readOnly', 'raaz');
  await says('सिर्फ़ पढ़ने के लिए');
  await openMenu('home');
  assert.equal(await isOff('bold'), true);
  await inMenu('bold').tap({ force: true });
  await message('रोक है');
  await openMenu('review');
  assert.deepEqual([await isOff('commentNew'), await isOff('tracking'), await isOff('compare')], [true, true, true]);
  await typeInto(LINES[0], 'नहीं');
  assert.deepEqual(await text(), LINES);
});

test('only the right password ends that', async () => {
  await openProtected('readOnly', 'राज़ 1');
  assert.equal(await allowed(), 'सिर्फ़ पढ़ना');
  await use('protect', 'protectEnd');
  await answer('रोक हटाएँ', 'raaz');
  await dialog().filter({ hasText: 'सही नहीं' }).waitFor();
  await answer('रोक हटाएँ', 'राज़ 1');
  await message('रोक हट गई');
  await typeInto(LINES[0], 'हाँ');
  assert.match((await text())[0], /हाँ/);
  assert.equal(attribute(protection(await saved()), 'edit') ?? 'none', 'none');
});

test('nobody has to know anything when there is no password', async () => {
  await openProtected('readOnly');
  await use('protect', 'protectEnd');
  await message('रोक हट गई');
  assert.equal(await allowed(), FREE);
});

test('read-only with a password, as Word would write it', async () => {
  await open(FILE, 'review');
  assert.equal(await allowed(), FREE);
  await protect('readOnly', 'राज़ Raaz 12345678');
  assert.equal(await allowed(), 'सिर्फ़ पढ़ना');
  await typeInto(LINES[0], 'नहीं');
  assert.deepEqual(await text(), LINES);
  const written = protection(await saved());
  assert.equal(attribute(written, 'edit'), 'readOnly');
  assert.match(attribute(written, 'enforcement'), /^(1|true)$/);
  assert.equal(attribute(written, 'cryptAlgorithmSid'), '14');
  assert.equal(attribute(written, 'hash'), hashOf('राज़ Raaz 12345678', attribute(written, 'salt'), Number(attribute(written, 'cryptSpinCount'))));
});

test('without a password nothing about one is written, and going back changes nothing', async () => {
  await open(FILE, 'review');
  await use('protect', 'protect-readOnly', 'protectMake');
  await answer('अभी नहीं');
  assert.equal(await inMenu('protectMake').isVisible(), true);
  await use('protectMake');
  await answer('बिना पासवर्ड');
  await message('रोक लग गई');
  const written = protection(await saved());
  assert.equal(attribute(written, 'edit'), 'readOnly');
  assert.equal(attribute(written, 'hash') ?? '', '');
});

test('only comments: they can be written, the text stays', async () => {
  await open(FILE, 'review');
  await protect('comments');
  await says('सिर्फ़ टिप्पणी');
  await typeInto(LINES[0], 'नहीं');
  assert.deepEqual(await text(), LINES);
  await openMenu('review');
  assert.equal(await isOff('commentNew'), false);
  await use('commentNew');
  await inMenu('commentText').locator('textarea').fill('देखें');
  await use('commentMake');
  const parts = await saved();
  assert.match(parts.xml('word/comments.xml'), /देखें/);
  assert.equal(attribute(protection(parts), 'edit'), 'comments');
});

test('only with recorded changes: nobody can switch that off or decide', async () => {
  await openProtected('trackedChanges');
  await says('बदलाव दर्ज हो रहे हैं');
  await openMenu('review');
  assert.deepEqual([await isOn('tracking'), await isOff('tracking')], [true, true]);
  await typeInto(LINES[2], 'नया');
  await openMenu('review');
  assert.equal(await valueOf('changes'), '1');
  assert.deepEqual([await isOff('changesAccept'), await isOff('changesReject')], [true, true]);
  assert.match((await saved()).xml('word/document.xml'), /<w:ins\s/);
});

test('only forms: the fields can be filled, the rest stays', async () => {
  const field = (id, inside) => `<w:p><w:r><w:t xml:space="preserve">नाम: </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="${id}"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>${inside}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;
  await openProtected('forms', undefined, body(paragraph('फ़ॉर्म') + field(11, 'यहाँ') + paragraph('आख़िर')));
  await says('सिर्फ़ फ़ॉर्म');
  await typeInto('यहाँ', 'मोहन');
  assert.match((await text())[1], /मोहन/);
  await typeInto('फ़ॉर्म', 'नहीं');
  assert.equal((await text())[0], 'फ़ॉर्म');
});

test('a part can stay open for everybody', async () => {
  await open(FILE, 'review');
  await use('protect');
  assert.equal(await isOff('protectOpen'), true); // nothing is chosen
  await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  await close();
  await select(LINES[1]);
  await openMenu('review');
  await use('protect', 'protectOpen');
  assert.equal(await isOn('protectOpen'), true);
  await use('protectOpen');
  assert.equal(await isOn('protectOpen'), false);
  await use('protectOpen', 'protect-readOnly', 'protectMake');
  await answer('बिना पासवर्ड');
  await message('रोक लग गई');
  await typeInto('पंक्ति', 'हाँ');
  await typeInto(LINES[2], 'नहीं');
  const [first, second, third] = await text();
  assert.deepEqual([first, third], [LINES[0], LINES[2]]);
  assert.match(second, /हाँ/);
  const xml = (await saved()).xml('word/document.xml');
  assert.match(xml, /<w:permStart\s[^>]*w:edGrp="everyone"/);
  assert.match(xml, /<w:permEnd\s/);
});

test('chosen cells stay open, and only they', async () => {
  const cell = (inside) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${paragraph(inside)}</w:tc>`, row = (...cells) => `<w:tr>${cells.map(cell).join('')}</w:tr>`;
  await open(FILE, undefined, body(`<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
${row('नाम', 'राम')}${row('उम्र', 'तीस')}</w:tbl>${paragraph('नीचे')}`));
  await tapOn('राम', 1);
  await openMenu('table');
  await use('chooseColumn');
  await openMenu('review');
  await use('protect', 'protectOpen');
  assert.equal(await isOn('protectOpen'), true);
  await use('protect-readOnly', 'protectMake');
  await answer('बिना पासवर्ड');
  await message('रोक लग गई');
  for (const inside of ['राम', 'तीस', 'उम्र']) await typeInto(inside, 'क');
  const parts = await saved(), xml = parts.xml('word/document.xml');
  const cells = [...xml.matchAll(/<w:tc>.*?<\/w:tc>/gs)].map(([one]) => [[...one.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)</g)].map(([, text]) => text).join(''), (one.match(/<w:perm(?:Start|End)\s/g) ?? []).length]);
  assert.deepEqual(cells.map(([text, marks]) => [text.replace('क', ''), text.includes('क'), marks]), [['नाम', false, 0], ['राम', true, 2], ['उम्र', false, 0], ['तीस', true, 2]]);
});

test('the parts that are open are found one after the other, and something can be pasted there', async () => {
  const part = (id, inside) => `<w:p><w:permStart w:id="${id}" w:edGrp="everyone"/><w:r><w:t>${inside}</w:t></w:r><w:permEnd w:id="${id}"/></w:p>`;
  await openProtected('readOnly', undefined, body(part(1, 'पहला') + paragraph('बंद') + part(2, 'दूसरा') + paragraph('-').repeat(3) + paragraph('नीचे')));
  await use('protect', 'protectNext');
  assert.equal(await page.evaluate(() => window.Asc.editor.asc_GetSelectedText()), 'पहला');
  await use('protectNext');
  assert.equal(await page.evaluate(() => window.Asc.editor.asc_GetSelectedText()), 'दूसरा');
  await use('protectNext');
  assert.equal(await page.evaluate(() => window.Asc.editor.asc_GetSelectedText()), 'पहला');
  await close();
  await tapOn('दूसरा');
  assert.ok((await offers()).includes('पेस्ट'));
  await tapOn('नीचे');
  assert.ok(!(await offers()).includes('पेस्ट'));
});

test('"undo" does not leave a lock behind that the file does not have', async () => {
  await open(FILE, 'review');
  await protect('comments');
  await undo();
  assert.equal(await allowed(), FREE);
  await typeInto(LINES[0], 'हाँ');
  assert.match((await text())[0], /हाँ/);
});

test('a protected file beside this one does not lock this one', async () => {
  await openProtected('readOnly');
  const locked = Buffer.from((await phone.files())[FILE]);
  await open('second.docx', 'review');
  await use('compare');
  const chooser = page.waitForEvent('filechooser');
  await use('compareFile');
  await (await chooser).setFiles({ name: 'locked.docx', mimeType: 'application/octet-stream', buffer: locked });
  await message('बदलाव मिले');
  assert.equal(await allowed(), FREE);
  await typeInto('योजना', 'हाँ');
  assert.match((await text())[0], /हाँ/);
});

test('settings that are not in force forbid nothing', async () => {
  await open(FILE, 'review', { 'word/settings.xml': (xml) => xml.replace('<w:defaultTabStop', '<w:documentProtection w:edit="readOnly" w:enforcement="0"/><w:defaultTabStop') });
  assert.equal(await allowed(), FREE);
  await typeInto(LINES[0], 'हाँ');
  assert.match((await text())[0], /हाँ/);
});

test('another protection leaves nothing of the first one behind', async () => {
  await open(FILE, 'review');
  await protect('forms', 'raaz');
  await protectEnd('raaz');
  await protect('tracking');
  assert.equal(await allowed(), 'बदलाव, जो दर्ज होते रहें');
  assert.equal(await isOn('tracking'), true);
  const parts = await saved();
  assert.equal(attribute(protection(parts), 'edit'), 'trackedChanges');
  assert.equal(attribute(protection(parts), 'hash') ?? '', ''); // the old password is gone
  assert.match(parts.xml('word/settings.xml'), /<w:trackRevisions/);
});

test('every part has a test', async () => {
  await open(FILE, 'review');
  await use('protect');
  assert.deepEqual(await untested('#menu'), []);
});
