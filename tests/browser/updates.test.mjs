// A new version of the app: how the first page tells of it, and how it comes. What Android does with it, see UpdatesTest.kt.
import assert from 'node:assert/strict';
import { afterEach, beforeEach, test } from 'node:test';
import { openPhone } from '../support/phone.mjs';

const FOUND = { version: '99.1.0', size: 27_400_000, notes: { hi: 'पहली बात\nदूसरी बात', en: 'One thing' } };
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
/** What the internet knows from now on, on every page. */
async function news(what, path = '/') {
  await page.addInitScript((what) => { window.daftarNews = what; }, what);
  await page.evaluate(async () => { // as if the last question was long ago
    const platform = await (await import('/js/platform.js')).getPlatform();
    await (await import('/js/settings.js')).createSettings(platform).set('news', null);
  });
  await page.goto(path);
}
const button = (name) => page.getByRole('button', { name, exact: true });
const slip = () => page.locator('#news');
const status = (text) => page.getByRole('status').filter({ hasText: text }).waitFor();
const isInstalled = () => page.evaluate(() => Boolean(window.daftarInstalled));

test('without a new version the first page says nothing', async () => {
  await page.waitForTimeout(300);
  assert.equal(await slip().isVisible(), false);
  await news({ isOffline: true });
  await page.waitForTimeout(300);
  assert.equal(await slip().isVisible(), false);
});

test('the first page tells of a new version, what is new in it, and puts it in', async () => {
  await news({ found: FOUND, isTaken: true });
  await slip().waitFor();
  assert.match(await slip().innerText(), /नया version 99\.1\.0 आ गया है\s+28 MB/);
  await button('इसमें नया क्या है').tap();
  assert.match(await page.getByRole('dialog').innerText(), /पहली बात\nदूसरी बात/);
  await page.evaluate(() => window.daftarBack());
  await button('अपडेट करें').tap();
  await page.waitForFunction(() => document.querySelector('progress')?.value > 30);
  await status('अब Android इसे लगा रहा है।');
  assert.equal(await isInstalled(), true);
});

test('it is known the next time too, also without internet, and in the other language', async () => {
  await news({ found: FOUND });
  await slip().waitFor();
  await page.addInitScript(() => { window.daftarNews = { isOffline: true }; });
  await page.goto('/');
  await slip().waitFor();
  await button('English').tap();
  await page.getByText('Version 99.1.0 is here').waitFor();
  await button('What is new').tap();
  await page.getByText('One thing').waitFor();
});

test('a version that is not later than this one is not told of', async () => {
  const later = await page.evaluate(async () => {
    const { isLater } = await import('/js/updates.js');
    return [['0.10.0', '0.9.1'], ['1.0.0', '0.9.9'], ['0.6.10', '0.6.9'], ['0.7.1', '0.6.20'], ['0.6.1', '0.6.1'], ['0.5.0', '0.6.1'], ['0.9.1', '0.10.0']].map(([a, b]) => isLater(a, b));
  });
  assert.deepEqual(later, [true, true, true, true, false, false, false]);
  await page.evaluate(async () => { // the phone was told of it before the app was updated
    const platform = await (await import('/js/platform.js')).getPlatform();
    const found = { version: '0.1.0', size: 1, notes: { hi: '', en: '' } };
    await (await import('/js/settings.js')).createSettings(platform).set('news', { at: Date.now(), found });
  });
  await page.goto('/');
  await page.waitForTimeout(300);
  assert.equal(await slip().isVisible(), false);
});

test('closing the sheet stops it', async () => {
  await news({ found: FOUND, isTaken: true });
  await button('अपडेट करें').tap();
  await page.locator('progress').waitFor();
  await page.evaluate(() => window.daftarBack());
  await page.waitForFunction(() => window.daftarDropped);
  await page.waitForTimeout(400);
  assert.equal(await isInstalled(), false);
  assert.equal(await page.getByRole('dialog').count(), 0);
});

test('a person who says no to Android is back on the first page', async () => {
  await news({ found: FOUND });
  await button('अपडेट करें').tap();
  await page.waitForFunction(() => window.daftarInstalled);
  await page.locator('dialog').waitFor({ state: 'detached' });
  assert.equal(await slip().isVisible(), true);
});

for (const [problem, text] of [['offline', 'इंटरनेट से जवाब नहीं आया।'], ['full', 'फ़ोन में जगह कम है।'], ['damaged', 'अपडेट पूरा नहीं आया'], ['refused', 'Android ने इसे नहीं लगाया।']]) {
  test(`a fault is told in words: ${problem}`, async () => {
    await news({ found: FOUND, problem });
    await button('अपडेट करें').tap();
    await page.getByRole('dialog').filter({ hasText: text }).waitFor();
    await button('ठीक है').tap();
    assert.equal(await isInstalled(), false);
  });
}

test('the page about the app looks for a new version when it is asked to', async () => {
  await news({}, '/about.html');
  await button('नया version देखें').tap();
  await status('आपके पास सबसे नया version है।');
  await news({ isOffline: true }, '/about.html');
  await button('नया version देखें').tap();
  await page.getByRole('dialog').filter({ hasText: 'इंटरनेट से जवाब नहीं आया।' }).waitFor();
  await news({ found: FOUND, isTaken: true }, '/about.html');
  await button('नया version देखें').tap();
  await page.getByRole('dialog').filter({ hasText: 'दूसरी बात' }).waitFor();
  await button('बाद में').tap();
  assert.equal(await page.getByRole('dialog').count(), 0);
  await button('नया version देखें').tap();
  await button('अपडेट करें').tap();
  await page.waitForFunction(() => window.daftarInstalled);
});
