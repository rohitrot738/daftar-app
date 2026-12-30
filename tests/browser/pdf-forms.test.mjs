// Forms in a PDF, and what can be written, ticked and signed on a page without fields. The form is made by make_fixtures.py.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { isDeepStrictEqual } from 'node:util';
import { back, button, dialog, endApp, fixture, isHome, message, newestFile, newPhoneForEachTest, openFile, page, phone, ready, says, status, tool } from '../support/app.mjs';
import { lookInto } from '../support/pdf.mjs';

newPhoneForEachTest();
const NAME = 'फ़ॉर्म.pdf', HEIGHT = 841.89;

async function openPdf(bytes = fixture('form.pdf')) {
  const id = await phone.addFile(NAME, bytes);
  await openFile('pdf', id);
  await ready();
  return id;
}
const fields = () => page.evaluate(() => window.Daftar.fieldsInPdf(window.Asc.editor));
/** What is in fields: a text, the chosen options, or whether it is ticked. For several with the same name what each of them has. */
async function values(...names) {
  const all = await fields();
  return names.map((name) => {
    const found = all.filter((one) => one.name === name).map(({ text, chosen, isOn }) => text ?? chosen ?? isOn);
    return found.length === 1 ? found[0] : found;
  });
}
/** What a field shows, which its format has made of the value. */
const shown = (name) => page.evaluate((name) => window.inside.Asc.editor.DocumentRenderer.getPDFDoc().widgets.find((field) => field.GetFullName() === name).GetFormatValue().trim(), name);
/** Where a field is in the window, as {left, top, right, bottom}. */
const seen = (id) => page.evaluate((id) => {
  const box = window.Daftar.pdfFieldSeen(window.Asc.editor, id), { x, y } = document.getElementById('holder').getBoundingClientRect();
  return { left: box.left + x, top: box.top + y, right: box.right + x, bottom: box.bottom + y };
}, id);
async function tapField(name, i = 0) {
  const { id } = (await fields()).filter((one) => one.name === name)[i];
  await page.evaluate((id) => window.Daftar.goToPdfField(window.Asc.editor, id), id);
  await phone.wait(100);
  const { left, top, right, bottom } = await seen(id);
  await phone.tap((left + right) / 2, (top + bottom) / 2);
}
const input = () => dialog().locator('input:not([type=date]), textarea');
const answer = (name) => dialog().getByRole('button', { name, exact: true }).tap();
const ok = async () => {
  await answer('ठीक है');
  await dialog().waitFor({ state: 'detached' });
};
const label = (text) => dialog().getByRole('heading', { name: text, exact: true }).waitFor();
async function fillField(name, text) {
  await tapField(name);
  await input().fill(text);
  await ok();
}
/** A tap is over before the app has done what it is for. */
async function soon(read, expected) {
  for (let i = 0; i < 40 && !isDeepStrictEqual(await read(), expected); i++) await phone.wait(50);
  assert.deepEqual(await read(), expected);
}
const numbers = async (...names) => (await values(...names)).map(Number);
const marks = () => page.evaluate(() => window.Daftar.marksInPdf(window.Asc.editor));
const popup = (id) => page.locator(`.popup [data-tool="${id}"]`);
const frame = () => page.locator('.frame');
/** Where a place of a page is in the window. x and y in points from the upper left corner of the page as it was before it was turned. */
const spot = (x, y, number = 1) => page.evaluate(([number, x, y]) => {
  const { x: left, y: top } = document.getElementById('holder').getBoundingClientRect(), matrix = window.inside.Asc.editor.DocumentRenderer.getPDFDoc().pagesTransform[number - 1].invert;
  return [left + matrix.TransformPointX(x, y), top + matrix.TransformPointY(x, y)];
}, [number, x, y]);
async function save() {
  await button('सेव').tap();
  await message('सेव हो गई');
  await says('सेव है');
  return newestFile();
}
/** How much of a box another program paints, from 0 to 1. box: points from the lower left corner, as in the file */
function painted(bytes, [left, bottom, right, top], number = 1) {
  const folder = mkdtempSync(join(tmpdir(), 'daftar-')), size = [Math.round(right - left), Math.round(top - bottom)];
  try {
    writeFileSync(join(folder, 'a.pdf'), bytes);
    const picture = execFileSync('pdftoppm', ['-r', 72, '-f', number, '-l', number, '-x', Math.round(left), '-y', Math.round(HEIGHT - top), '-W', size[0], '-H', size[1], '-gray', join(folder, 'a.pdf')].map(String), { maxBuffer: 1e8 });
    const dots = picture.subarray(picture.length - size[0] * size[1]);
    return dots.filter((dot) => dot < 160).length / dots.length;
  } finally {
    rmSync(folder, { recursive: true });
  }
}

test('a form is filled in with the phone\'s keyboard, and all of it is in the saved file', async () => {
  const id = await openPdf();
  await message('यह भरने वाला फ़ॉर्म है');
  await tool('fill').tap();
  assert.deepEqual(await phone.tooTight(), []);
  await tool('fields').tap();
  await label('पूरा नाम');
  await dialog().getByText('यह खाना भरना ज़रूरी है').waitFor();
  const [sheet, box, hint] = await Promise.all([dialog(), input(), dialog().getByText('यह खाना भरना ज़रूरी है')].map((part) => part.boundingBox()));
  assert.ok(box.width > sheet.width - 60, `there is room for a name: ${box.width} of ${sheet.width}`);
  assert.ok(box.y + box.height <= hint.y, 'the box covers nothing');
  assert.ok(await dialog().getByRole('button', { name: 'पिछला खाना' }).isDisabled());
  await page.locator('.here').waitFor();
  assert.deepEqual(await phone.tooTight(), []);
  for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, name);
  await input().fill('क्षितिज श्रीवास्तव');
  await answer('अगला खाना');
  await label('पिन कोड');
  await dialog().getByText('ज़्यादा से ज़्यादा 6 अक्षर').waitFor();
  await input().fill('८००००१');
  await input().press('Enter');
  await label('पता');
  await input().fill('गांधी मैदान 🏠\nपटना');
  await answer('पिछला खाना');
  await label('पिन कोड');
  assert.equal(await input().inputValue(), '८००००१');
  await ok();
  assert.deepEqual(await values('name', 'pin', 'address'), ['क्षितिज श्रीवास्तव', '८००००१', 'गांधी मैदान 🏠\nपटना']);
  await page.locator('.here').waitFor({ state: 'hidden' });
  await says('सेव नहीं हुई');
  await tool('done').tap();
  await tool('fill').waitFor();

  const bytes = await save();
  assert.ok(Buffer.from(bytes).subarray(0, fixture('form.pdf').length).equals(fixture('form.pdf')), 'the old part of the file is as it was');
  for (const box of [[200, 720, 400, 742], [200, 690, 300, 712], [200, 650, 300, 682]]) assert.ok(painted(bytes, box) > 0.02, `another program shows ${box}: ${painted(bytes, box)}`);
  const { texts } = await lookInto(bytes);
  assert.deepEqual([texts.name, texts.pin, texts.address], ['क्षितिज श्रीवास्तव', '८००००१', 'गांधी मैदान 🏠\nपटना']);
  await back();
  await isHome();
  await openFile('pdf', id);
  await ready();
  assert.deepEqual(await values('name', 'pin', 'address'), ['क्षितिज श्रीवास्तव', '८००००१', 'गांधी मैदान 🏠\nपटना']);
  assert.equal(await status(), 'सेव है');
});

test('numbers are taken as people write them, and the form counts', async () => {
  await openPdf();
  await fillField('bill.amount', '₹ 1,234.50');
  await message('इस फ़ॉर्म का कोई हिसाब समझ नहीं आया'); // the field "odd", said once
  assert.equal(await shown('bill.amount'), '₹ 1,234.50');
  await fillField('bill.fee', '-5');
  assert.deepEqual((await values('bill.total')).map(Number), [1229.5]);
  assert.equal(await shown('bill.total'), '₹ 1,229.50');
  await fillField('count', '२');
  assert.deepEqual((await values('count', 'product')).map(Number), [2, 2469]);
  assert.deepEqual(await values('odd'), ['?']);
  await fillField('bill.amount', '12,345.5'); // and with groups as in India
  assert.deepEqual((await values('bill.total', 'product')).map(Number), [12340.5, 24691]);
  await fillField('tax', '18%');
  assert.deepEqual((await values('tax')).map(Number), [0.18]);
  assert.equal(await shown('tax'), '18%');

  await page.locator('#undo').tap(); // the tax
  await page.locator('#undo').tap(); // the amount, together with what was counted from it
  await soon(() => numbers('tax', 'bill.amount', 'bill.total', 'product'), [0, 1234.5, 1229.5, 2469]);
  await page.locator('#redo').tap();
  await soon(() => numbers('bill.total', 'product'), [12340.5, 24691]);

  await tapField('bill.total');
  await message('इस खाने का हिसाब फ़ॉर्म ख़ुद लगाता है');
  await tapField('office');
  await message('यह खाना सिर्फ़ पढ़ने के लिए है');
  const { texts } = await lookInto(await save());
  assert.deepEqual([texts['bill.amount'], texts['bill.total'], texts.product].map(Number), [12345.5, 12340.5, 24691]);
});

test('what the form does not take is said, and the field stays as it was', async () => {
  await openPdf();
  await tapField('bill.amount');
  await input().fill('बहुत');
  await answer('ठीक है');
  await dialog().getByRole('alert').getByText('यहाँ संख्या लिखें').waitFor();
  assert.deepEqual(await phone.tooTight(), []);
  await input().fill('200000');
  await answer('अगला खाना');
  await dialog().getByRole('alert').getByText('संख्या 0 से 100000 के बीच').waitFor();
  assert.deepEqual(await values('bill.amount', 'bill.total'), ['', '']);
  await input().fill('100000');
  await ok();
  assert.deepEqual((await values('bill.amount', 'bill.total')).map(Number), [100000, 100000]);
  await tapField('born');
  await dialog().getByText('ऐसे लिखें: dd/mm/yyyy').waitFor();
  await input().fill('कल');
  await back(); // it is still tried, and said
  await message('ऐसे लिखें: dd/mm/yyyy');
  assert.deepEqual(await values('born'), ['']);
  await tapField('born');
  await dialog().locator('input[type=date]').fill('1994-08-05');
  assert.equal(await input().inputValue(), '05/08/1994');
  await back();
  await soon(() => values('born'), ['05/08/1994']);
});

test('boxes, choices and lists', async () => {
  const id = await openPdf();
  await tapField('agree');
  await tapField('paid', 2);
  await soon(() => values('agree', 'paid'), [true, [false, false, true]]);
  await tapField('paid', 2); // one of them stays
  await phone.wait(500);
  assert.deepEqual(await values('paid'), [[false, false, true]]);
  await tapField('state');
  await dialog().getByRole('button', { name: 'दिल्ली' }).tap(); // and the sheet closes
  await dialog().waitFor({ state: 'detached' });
  await tapField('town'); // an own text is allowed
  await dialog().getByRole('button', { name: 'Kochi' }).waitFor();
  assert.deepEqual(await phone.tooTight(), []);
  await input().fill('गया');
  await ok();
  await tapField('tongues');
  await dialog().getByText('एक से ज़्यादा चुन सकते हैं').waitFor();
  await answer('Tamil');
  await answer('Hindi'); // no longer
  await answer('English');
  await ok();
  await fillField('twice', 'एक बार');
  const now = [true, [false, false, true], 'दिल्ली', 'गया', [1, 2], ['एक बार', 'एक बार']];
  assert.deepEqual(await values('agree', 'paid', 'state', 'town', 'tongues', 'twice'), now);
  const bytes = await save();
  const ticks = [[202, 512, 212, 522], [303, 513, 311, 521], [243, 513, 251, 521]].map((box) => painted(bytes, box)); // within their borders
  assert.ok(ticks[0] > 0.1 && ticks[1] > 0.1 && ticks[2] < 0.02, `another program shows the ticks: ${ticks}`);
  await openFile('pdf', id);
  await ready();
  assert.deepEqual(await values('agree', 'paid', 'state', 'town', 'tongues', 'twice'), now);
  await tapField('again'); // the button of the form that empties it
  await soon(() => values('agree', 'state', 'town', 'twice'), [false, '', '', ['', '']]);
  await page.locator('#undo').tap();
  await soon(() => values('agree', 'state', 'town', 'twice'), [true, 'दिल्ली', 'गया', ['एक बार', 'एक बार']]);
});

test('a page on its side is filled in too, and nothing is lost when the app closes', async () => {
  await openPdf();
  await tapField('remark');
  await label('टिप्पणी');
  await input().fill('सब ठीक है');
  await ok();
  await says('सेव नहीं हुई');
  await endApp();
  await page.locator('#drafts').getByRole('link', { name: 'फ़ॉर्म' }).tap();
  await ready();
  assert.deepEqual(await values('remark'), ['सब ठीक है']);
});

// ---- a page without fields ----

test('text, ticks and the date are put on a page, changed, moved and saved', async () => {
  const id = await openPdf(fixture('pages.pdf'));
  await tool('fill').tap();
  assert.equal(await tool('fields').count(), 0);
  await tool('text').tap();
  await message('जहाँ लिखना है');
  await phone.tap(...await spot(100, 400));
  await dialog().locator('textarea').fill('क्षितिज 👍\nदूसरी लाइन');
  assert.equal(await dialog().getByRole('textbox').count(), 1); // nobody's name is asked for a text on the page
  assert.deepEqual(await phone.tooTight(), []);
  await answer('पन्ने पर लिखें');
  await popup('larger').waitFor();
  assert.deepEqual(await phone.tooTight(), []);
  await popup('larger').tap();
  await popup('colour-1E88E5').tap();
  const text = async () => (await marks()).find((mark) => mark.kind === 'text');
  await soon(async () => { const { text: words, size, color, said } = await text(); return [words, size, color, said]; }, ['क्षितिज 👍\nदूसरी लाइन', 14, '1E88E5', []]);

  const before = await frame().boundingBox(), at = [before.x + before.width / 2, before.y + before.height / 2];
  await phone.drag([at], [[at[0] + 20, at[1] + 40]], [[at[0] + 40, at[1] + 90]], 50);
  await phone.wait(300);
  const after = await frame().boundingBox();
  assert.ok(Math.abs(after.x - before.x - 40) < 3 && Math.abs(after.y - before.y - 90) < 3 && Math.abs(after.width - before.width) < 3, JSON.stringify([before, after]));
  await phone.tap(after.x + after.width / 2, after.y + after.height / 2); // a tap on the chosen text changes it
  assert.equal(await dialog().locator('textarea').inputValue(), 'क्षितिज 👍\nदूसरी लाइन');
  await dialog().locator('textarea').fill('बदला हुआ');
  await answer('बदलाव लगाएँ');
  await soon(async () => (await text()).text, 'बदला हुआ');
  await page.locator('#undo').tap();
  await soon(async () => (await text()).text, 'क्षितिज 👍\nदूसरी लाइन');

  await tool('tick').tap();
  await phone.tap(...await spot(400, 500));
  await phone.tap(...await spot(400, 540));
  await tool('cross').tap();
  await phone.tap(...await spot(400, 580));
  await soon(async () => (await marks()).filter((mark) => mark.kind === 'ink').length, 3); // fast, and close to each other
  await tool('cross').tap(); // no more
  await tool('date').tap();
  await phone.tap(...await spot(300, 640));
  await popup('larger').waitFor();
  const written = (await marks()).filter((mark) => mark.kind === 'text').map((mark) => mark.text);
  assert.match(written.at(-1), /^\d\d\/\d\d\/\d{4}$/);

  await back(); // the popup
  await back(); // no more filling in
  await tool('fill').waitFor();
  const bytes = await save();
  assert.ok(painted(bytes, [394, HEIGHT - 506, 406, HEIGHT - 494]) > 0.05, 'another program shows a tick');
  assert.ok(painted(bytes, [290, HEIGHT - 650, 360, HEIGHT - 630]) > 0.03, 'another program shows the date');
  await openFile('pdf', id);
  await ready();
  assert.deepEqual((await marks()).map(({ kind, text, size, color }) => [kind, text, size, color]).filter(([kind]) => kind === 'text'), [['text', 'क्षितिज 👍\nदूसरी लाइन', 14, '1E88E5'], ['text', written.at(-1), 14, '1E88E5']]); // the phone keeps the last size and colour
});

test('a finger signs, the signature gets larger, and the phone keeps it for the next time', async () => {
  await openPdf(fixture('pages.pdf'));
  await tool('fill').tap();
  await tool('sign').tap();
  await phone.tap(...await spot(300, 500));
  assert.ok(await dialog().getByRole('button', { name: 'ये साइन रखें' }).isDisabled());
  assert.deepEqual(await phone.tooTight(), []);
  const pad = await page.locator('.pad').boundingBox();
  await phone.drag([[pad.x + 40, pad.y + 120]], [[pad.x + 90, pad.y + 40]], [[pad.x + 140, pad.y + 120]], [[pad.x + 240, pad.y + 60]], 50);
  await answer('ये साइन रखें');
  await popup('remove').waitFor();
  const [ink] = await marks(), before = await frame().boundingBox(), [x, y] = await spot(300, 500);
  assert.deepEqual([ink.kind, ink.color], ['ink', '1A237E']);
  assert.ok(Math.abs(before.x + before.width / 2 - x) < 4 && Math.abs(before.y + before.height / 2 - y) < 4, 'where the finger was');
  assert.deepEqual(await phone.tooTight(), []);
  const corner = [before.x + before.width + 6, before.y + before.height + 6];
  await phone.drag([corner], [[corner[0] + 30, corner[1] + 12]], [[corner[0] + 60, corner[1] + 24]], 50);
  await phone.wait(300);
  const after = await frame().boundingBox();
  assert.ok(after.width > before.width * 1.3 && Math.abs(after.x - before.x) < 3 && Math.abs(after.y - before.y) < 3, JSON.stringify([before, after]));
  assert.ok(Math.abs(after.width / after.height - before.width / before.height) < 0.4, 'it is not pulled out of shape');

  await back();
  await phone.tap(...await spot(300, 760)); // the tool is off after one
  assert.equal((await marks()).length, 1);
  await tool('sign').tap();
  await phone.tap(...await spot(300, 700));
  await dialog().getByRole('button', { name: 'साइन 1', exact: true }).tap();
  await popup('remove').waitFor();
  assert.equal((await marks()).length, 2);
  await back();
  await tool('sign').tap();
  await phone.tap(...await spot(100, 760));
  await dialog().getByRole('button', { name: 'साइन 1 फ़ोन से हटाएँ' }).tap();
  await dialog().getByText('यहाँ उँगली से साइन करें').waitFor(); // none is left
});

test('a signature goes into the field for it, also on a page that lies on its side', async () => {
  await openPdf();
  await tapField('signature');
  const pad = await page.locator('.pad').boundingBox();
  await phone.drag([[pad.x + 40, pad.y + 60]], [[pad.x + 200, pad.y + 110]], 50);
  await answer('ये साइन रखें');
  await popup('remove').waitFor();
  const { id } = (await fields()).find((one) => one.name === 'signature'), field = await seen(id), box = await frame().boundingBox();
  assert.ok(box.x > field.left - 3 && box.x + box.width < field.right + 3 && box.y > field.top - 3 && box.y + box.height < field.bottom + 3, JSON.stringify([field, box]));
  await tapField('name'); // the signature does not keep a finger from the fields
  await label('पूरा नाम');
  await back();

  await page.evaluate(() => window.Daftar.goToPdfField(window.Asc.editor, window.Daftar.fieldsInPdf(window.Asc.editor).at(-1).id));
  await tool('fill').tap();
  await tool('text').tap();
  const [x, y] = await spot(150, 400, 2);
  await phone.tap(x, y);
  await dialog().locator('textarea').fill('आड़ा पन्ना');
  await answer('पन्ने पर लिखें');
  await popup('larger').waitFor();
  const before = await frame().boundingBox();
  assert.ok(before.width > before.height * 1.5, `the text is level on the screen: ${JSON.stringify(before)}`);
  assert.ok(Math.abs(before.x - x) < 6 && Math.abs(before.y + before.height / 2 - y) < 6, 'it begins where the finger was');
  const at = [before.x + before.width / 2, before.y + before.height / 2];
  await phone.drag([at], [[at[0] + 15, at[1] + 20]], [[at[0] + 30, at[1] + 40]], 50);
  await phone.wait(300);
  const after = await frame().boundingBox();
  assert.ok(Math.abs(after.x - before.x - 30) < 3 && Math.abs(after.y - before.y - 40) < 3, JSON.stringify([before, after]));
  assert.ok((await lookInto(await save())).marks >= 2);
});
