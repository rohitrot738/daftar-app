import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { afterEach, beforeEach, test } from 'node:test';
import { openPhone } from '../support/phone.mjs';

let phone, page;
beforeEach(async () => {
  phone = await openPhone('/');
  page = phone.page;
  await page.locator('main[aria-busy=false]').waitFor();
});
afterEach(async () => {
  assert.deepEqual(phone.problems, []);
  await phone.close();
});

/** Goes to a page and waits until its lists are there. */
async function go(path) {
  await page.goto(path);
  if (path === '/') await page.locator('main[aria-busy=false]').waitFor();
}
const fixture = (name) => readFileSync(`tests/fixtures/${name}`);
const button = (name) => page.getByRole('button', { name });
const dialog = () => page.getByRole('dialog');

/** Chooses this file in the phone's own screen for choosing files. */
async function choose(name, buffer) {
  const chooser = page.waitForEvent('filechooser');
  await button('फ़ोन से फ़ाइल खोलें').tap();
  await (await chooser).setFiles({ name, mimeType: 'application/octet-stream', buffer });
}

/** Unfinished work and recent files as they are after some days of use. */
async function usedPhone() {
  const id = await phone.addFile('हिसाब #1 "कच्चा" 100%.xlsx', fixture('sample.xlsx'));
  await page.evaluate(async (id) => {
    const platform = await (await import('/js/platform.js')).getPlatform();
    const recents = (await import('/js/recents.js')).createRecents(platform);
    const drafts = (await import('/js/drafts.js')).createDrafts(platform);
    await recents.add({ id: 'browser:gone', name: 'पुरानी चिट्ठी.docx' }, 'word');
    await recents.add({ id, name: 'हिसाब #1 "कच्चा" 100%.xlsx' }, 'cell');
    await drafts.write({ id: 'one', type: 'slide', name: 'बैठक <1>', file: null, original: null, bin: Uint8Array.of(1), media: {} });
  }, id);
  await go('/');
  return id;
}

for (const [type, name] of [['word', 'नया दस्तावेज़'], ['cell', 'नई शीट'], ['slide', 'नया प्रेज़ेंटेशन']])
  test(`the home screen starts a new file: ${name}`, async () => {
    await page.getByRole('link', { name }).tap();
    await page.waitForURL(new RegExp(`/editor/page/main/index\\.html\\?type=${type}&new=1$`));
  });

test('a file chosen from the phone opens in the editor for its kind', async () => {
  await choose('हिसाब 2026.XLSX', fixture('sample.xlsx'));
  await page.waitForURL(/\?type=cell&file=browser%3A/);
});

test('a file whose name says nothing is known by its content', async () => {
  await choose('DOC-20261224-WA0003', fixture('sample.pptx'));
  await page.waitForURL(/\?type=slide&file=browser%3A/);
});

test('old files and those of other programs open in the editor for their kind', async () => {
  for (const [name, type] of [['old.doc', 'word'], ['old.ods', 'cell'], ['old.ppt', 'slide']]) {
    await choose(name, fixture(name));
    await page.waitForURL(new RegExp(`\\?type=${type}&file=browser%3A`));
    await go('/');
  }
});

test('a file that cannot be opened is explained at once', async () => {
  await choose('चिट्ठी', fixture('password.docx'));
  assert.match(await dialog().innerText(), /"चिट्ठी" नहीं खुली[\s\S]+नाम के अंत में \.docx/);
  await button('ठीक है').tap();
  await choose('तस्वीर.png', Buffer.from('\x89PNG\r\n', 'latin1'));
  assert.match(await dialog().innerText(), /"तस्वीर\.png" नहीं खुली[\s\S]+इनमें से नहीं है/);
  await button('ठीक है').tap();
  assert.equal(await dialog().count(), 0);
  assert.equal(new URL(page.url()).pathname, '/');
});

test('going back from choosing a file changes nothing', async () => {
  const chooser = page.waitForEvent('filechooser');
  await button('फ़ोन से फ़ाइल खोलें').tap();
  await (await chooser).element().dispatchEvent('cancel');
  await phone.wait(100);
  assert.equal(new URL(page.url()).pathname, '/');
});

test('a phone without its app for choosing files says what to do', async () => {
  await page.evaluate(async () => {
    const { getPlatform, PlatformError } = await import('/js/platform.js');
    (await getPlatform()).pickFile = async () => { throw new PlatformError('picker'); };
  });
  await button('फ़ोन से फ़ाइल खोलें').tap();
  assert.match(await dialog().innerText(), /फ़ाइल नहीं खुली[\s\S]+Files/);
});

test('after the phone had to close an open file, the home screen says once where the work is', async () => {
  await page.goto('/index.html?fault=1');
  assert.match(await dialog().innerText(), /बीच में बंद हो गई[\s\S]+सेव किया हुआ काम फ़ाइल में/);
  await button('ठीक है').tap();
  await usedPhone();
  await page.goto('/index.html?fault=1');
  assert.match(await dialog().innerText(), /बीच में बंद हो गई[\s\S]+"अधूरा काम" में/);
  await button('ठीक है').tap();
  await page.reload();
  await page.locator('main[aria-busy=false]').waitFor();
  assert.equal(await dialog().count(), 0);
});

test('the first start says what will be listed here', async () => {
  assert.equal(await page.getByRole('heading', { name: 'अधूरा काम' }).count(), 0);
  assert.equal(await page.getByText('आप जो फ़ाइल बनाएँगे या खोलेंगे, वह यहाँ दिखेगी।').isVisible(), true);
});

test('unfinished work and recent files are listed with the exact name, and open', async () => {
  const id = await usedPhone();
  assert.deepEqual(await page.locator('[data-name]').allInnerTexts(), ['बैठक <1>', 'हिसाब #1 "कच्चा" 100%.xlsx', 'पुरानी चिट्ठी.docx']);
  await page.getByRole('link', { name: 'बैठक <1>' }).tap();
  await page.waitForURL(/\?type=slide&draft=one$/);
  await go('/');
  await page.getByRole('link', { name: /^हिसाब #1/ }).tap();
  await page.waitForURL((url) => url.searchParams.get('type') === 'cell' && url.searchParams.get('file') === id);
});

test('a recent file that is gone can be taken off the list', async () => {
  await usedPhone();
  await page.getByRole('link', { name: /^पुरानी चिट्ठी/ }).tap();
  assert.match(await dialog().innerText(), /"पुरानी चिट्ठी\.docx" नहीं मिली/);
  await dialog().getByRole('button', { name: 'सूची से हटाएँ' }).tap();
  await page.getByRole('link', { name: /^पुरानी चिट्ठी/ }).waitFor({ state: 'detached' });
  await go('/');
  assert.deepEqual(await page.locator('[data-name]').allInnerTexts(), ['बैठक <1>', 'हिसाब #1 "कच्चा" 100%.xlsx']);
});

test('unfinished work is only thrown away after asking', async () => {
  await usedPhone();
  await button('"बैठक <1>" का अधूरा काम हटाएँ').tap();
  await button('रहने दें').tap();
  assert.equal(await page.getByRole('link', { name: 'बैठक <1>' }).count(), 1);
  await button('"बैठक <1>" का अधूरा काम हटाएँ').tap();
  await dialog().getByRole('button', { name: 'हटाएँ' }).tap();
  await page.getByRole('heading', { name: 'अधूरा काम' }).waitFor({ state: 'detached' });
  await go('/');
  assert.equal(await page.getByRole('link', { name: 'बैठक <1>' }).count(), 0);
});

test('the back key closes an open question, and otherwise leaves the app', async () => {
  await usedPhone();
  assert.equal(await page.evaluate(() => window.daftarBack()), false);
  await button('"बैठक <1>" का अधूरा काम हटाएँ').tap();
  assert.equal(await page.evaluate(() => window.daftarBack()), true);
  assert.equal(await dialog().count(), 0);
  assert.equal(await page.getByRole('link', { name: 'बैठक <1>' }).count(), 1);
});

/** Every text of the page with Hindi letters, except names of files, the app's name and the switch itself. */
const hindi = () => page.evaluate(() => {
  const isOwn = (element) => !element.closest('[data-name], h1, #language, script, style');
  const texts = [...document.querySelectorAll('body *')].filter(isOwn).flatMap((element) => [
    ...[...element.childNodes].filter((node) => node.nodeType === Node.TEXT_NODE).map((node) => node.data),
    ...['aria-label', 'title', 'placeholder', 'alt'].map((name) => element.getAttribute(name) ?? ''),
  ]);
  const nameless = (text) => text.replace(/"[^"]*("[^"]*"[^"]*)?"/, ''); // a file name inside a sentence
  return texts.filter((text) => /[\u0900-\u097f]/.test(nameless(text)));
});

test('the language switch changes every text, everywhere, and is remembered', async () => {
  await usedPhone();
  assert.ok((await hindi()).length > 5);
  await button('English').tap();
  await button('हिंदी').waitFor();
  for (let i = 0; i < 30 && (await hindi()).length; i++) await phone.wait(100); // the lists are read again first
  assert.deepEqual(await hindi(), []);
  assert.equal(await page.evaluate(() => document.documentElement.lang), 'en');
  await go('/');
  assert.deepEqual(await hindi(), []);
  await go('/about.html');
  await page.getByText('Test version').waitFor();
  assert.deepEqual(await hindi(), []);
  await go('/');
  await button('हिंदी').tap();
  await button('English').waitFor();
  assert.ok((await hindi()).length > 5);
});

test('about: what the app is built on, its licence and where its code is', async () => {
  await page.getByRole('link', { name: 'इस ऐप के बारे में' }).tap();
  await page.waitForURL(/about\.html$/);
  await page.getByText('टेस्ट वर्शन').waitFor();
  const text = await page.locator('main').innerText();
  assert.match(text, /ONLYOFFICE/);
  assert.match(text, /बदलाव/);
  assert.match(text, /AGPL-3\.0/);
  assert.match(text, /https:\/\/github\.com\/rohitrot738\/daftar-app/);
  for (const name of await page.locator('[data-file]').evaluateAll((buttons) => buttons.map((button) => button.dataset.file)))
    assert.equal(await page.evaluate(async (name) => (await fetch(`/licenses/${name}.txt`)).status, name), 200, name);
  await button(/^GNU Affero/).tap();
  assert.match(await dialog().innerText(), /GNU AFFERO GENERAL PUBLIC LICENSE/);
  assert.equal(await page.evaluate(() => window.daftarBack()), true);
  assert.equal(await dialog().count(), 0);
  assert.equal(await page.evaluate(() => window.daftarBack()), true);
  await page.waitForURL(/\/(index\.html)?$/);
});

test('every text has its place on narrow phones too, in both languages', async () => {
  await usedPhone();
  for (const language of ['hi', 'en']) {
    if (language === 'en') await button('English').tap();
    await page.locator(`html[lang=${language}]`).waitFor();
    for (const width of [412, 360, 320]) {
      await page.setViewportSize({ width, height: 800 });
      assert.deepEqual(await phone.tooTight(), [], `${language} ${width}`);
    }
  }
});

test('with the largest letters of Android every text still has its place', async () => {
  await usedPhone();
  assert.deepEqual(await phone.tooTight(), []);
  await phone.enlargeLetters(1.3);
  assert.deepEqual(await phone.tooTight(), [], 'large');
  await phone.enlargeLetters(2 / 1.3);
  assert.deepEqual(await phone.tooTight(), [], 'the largest');
  await go('/about.html');
  await phone.enlargeLetters(2);
  assert.deepEqual(await phone.tooTight(), [], 'about');
});

test('the file with the icons can be read', async () => {
  const problem = await page.evaluate(async () => {
    const text = await (await fetch('/icons/sprite.svg')).text();
    return new DOMParser().parseFromString(text, 'image/svg+xml').querySelector('parsererror')?.textContent;
  });
  assert.equal(problem, undefined);
});

test('whatever can be tapped has a name and is big enough for a finger', async () => {
  await usedPhone();
  const check = async () => {
    const controls = await phone.controls();
    assert.ok(controls.length > 0);
    assert.deepEqual(controls.filter(({ name, width, height }) => !name || width < 48 || height < 48), []);
  };
  await check();
  await button('"बैठक <1>" का अधूरा काम हटाएँ').tap();
  await check();
  await go('/about.html');
  await page.getByText('टेस्ट वर्शन').waitFor();
  await check();
});
