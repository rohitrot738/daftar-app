// What the sheet behind the name of the file makes of it, and where that goes.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { back, button, dialog, fixture, newPhoneForEachTest, openFile, page, phone, ready, says, startNew, status, write } from '../support/app.mjs';
import { wordText } from '../support/office.mjs';

newPhoneForEachTest();
const folder = mkdtempSync(join(tmpdir(), 'daftar-sheet-'));
after(() => rmSync(folder, { recursive: true }));

function textOf(pdf) {
  const path = join(folder, 'a.pdf');
  writeFileSync(path, pdf);
  return execFileSync('pdftotext', [path, '-'], { encoding: 'utf8' });
}
async function choose(name) {
  await page.locator('#file').tap();
  await button(name).tap();
}
/** What the phone got for sending or printing: {name, mime, bytes}. */
async function got(what) {
  await page.waitForFunction((what) => window[what], what);
  const { name, mime, bytes } = await page.evaluate((what) => ({ ...window[what], bytes: window[what].bytes.toBase64() }), what);
  return { name, mime, bytes: new Uint8Array(Buffer.from(bytes, 'base64')) };
}
async function openSample(name = 'बिल.docx', state) {
  await openFile('word', await phone.addFile(name, fixture('sample.docx'), state));
  await ready();
}

test('the sheet has a line for each thing that can become of the file, big enough for a finger', async () => {
  await openSample();
  await page.locator('#file').tap();
  assert.deepEqual(await dialog().getByRole('button').allInnerTexts(), ['कॉपी सेव करें', 'PDF बनाएँ', 'फ़ाइल भेजें', 'PDF भेजें', 'प्रिंट करें', 'पासवर्ड लगाएँ']);
  for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, name);
  assert.deepEqual(await phone.tooTight(), []);
});

test('a PDF is put where the person wants it, with the changes that are not saved yet', async () => {
  await openSample();
  await write('word', 'Nayaa ');
  await choose('PDF बनाएँ');
  await page.locator('.toast.shown', { hasText: 'PDF सेव हो गई' }).waitFor();
  const files = await phone.files();
  assert.deepEqual(Object.keys(files).sort(), ['बिल.docx', 'बिल.pdf']);
  assert.match(textOf(files['बिल.pdf']), /Nayaa/);
  assert.equal(await status(), 'सेव नहीं हुई');
  assert.equal(await dialog().count(), 0);
});

test('the file goes out as it is, or with the changes that are not saved yet', async () => {
  await openSample();
  await choose('फ़ाइल भेजें');
  const same = await got('daftarSent');
  assert.equal(same.name, 'बिल.docx');
  assert.match(same.mime, /wordprocessingml/);
  assert.deepEqual(Buffer.from(same.bytes), fixture('sample.docx'));

  await page.evaluate(() => { delete window.daftarSent; });
  await write('word', 'नया ');
  await choose('फ़ाइल भेजें');
  assert.match(wordText((await got('daftarSent')).bytes).join('\n'), /नया/);
  await dialog().waitFor({ state: 'detached' });
  assert.equal(await status(), 'सेव नहीं हुई');
});

test('the PDF can be sent and printed at once', async () => {
  await startNew('cell');
  await write('cell', 'Kul');
  await choose('PDF भेजें');
  const sent = await got('daftarSent');
  assert.deepEqual([sent.name, sent.mime], ['नई शीट.pdf', 'application/pdf']);
  assert.match(textOf(sent.bytes), /Kul/);
  await dialog().waitFor({ state: 'detached' });
  await choose('प्रिंट करें');
  const printed = await got('daftarPrinted');
  assert.equal(printed.name, 'नई शीट');
  assert.match(textOf(printed.bytes), /Kul/);
});

test('while it is made the sheet says so, and the back key calls it off', async () => {
  await openSample();
  await choose('PDF भेजें');
  await dialog().getByText('PDF बन रही है…').waitFor();
  assert.equal(await back(), true);
  await phone.wait(3000);
  assert.equal(await page.evaluate(() => window.daftarSent), undefined);
  assert.equal(await dialog().count(), 0);
  await write('word', 'और ');
  await says('सेव नहीं हुई');
});

test('when no PDF can be made or kept, the app says why and the work stays', async () => {
  await openSample();
  await write('word', 'मेरा ');
  await page.evaluate(async () => {
    const platform = await (await import('/js/platform.js')).getPlatform();
    const { PlatformError } = await import('/js/platform.js');
    platform.writeFile = async () => { throw new PlatformError('full'); };
  });
  await choose('PDF बनाएँ');
  await dialog().getByText('जगह नहीं बची').waitFor();
  assert.match(await dialog().innerText(), /"बिल" की PDF नहीं बनी/);
  await button('ठीक है').tap();
  assert.equal(await status(), 'सेव नहीं हुई');
});
