// How long large files take on a cheap phone, and how much memory. Chromium runs only a quarter of the time, so that
// everything in it is four times as slow, the converter's worker too (DevTools slows down nothing but the page).
// usage: python3 tests/sizes/make_files.py <folder> && npm run build && node tests/sizes/sizes.mjs <folder>
import { spawn } from 'node:child_process';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { chromium, devices } from 'playwright-core';
import { TYPES } from '../../web/js/files.js';
import { serve } from '../support/serve.mjs';

const TIMES_SLOWER = 4, MINUTES = 60_000;
const [folder, only = ''] = process.argv.slice(2);

const PAUSES = `const rest = new Int32Array(new SharedArrayBuffer(4)), group = -process.argv[1];
for (;;) for (const [signal, ms] of [['SIGSTOP', ${10 * (TIMES_SLOWER - 1)}], ['SIGCONT', 10]]) { process.kill(group, signal); Atomics.wait(rest, 0, 0, ms); }`;

const server = await serve();

/** Opens a file in a browser of its own, types a word into it and saves it. */
async function measure(name) {
  const browser = await chromium.launch({ executablePath: process.env.CHROMIUM ?? '/opt/pw-browsers/chromium' });
  const context = await browser.newContext({ ...devices['Pixel 7'], baseURL: server.url, locale: 'hi-IN' });
  context.setDefaultTimeout(10 * MINUTES);
  const page = await context.newPage(), device = await context.newCDPSession(page), problems = [];
  page.on('pageerror', (error) => problems.push(error.message));
  const processes = (await (await browser.newBrowserCDPSession()).send('SystemInfo.getProcessInfo')).processInfo;
  const { id: group } = processes.find(({ type }) => type === 'browser');
  const [type] = Object.entries(TYPES).find(([, { ext }]) => name.endsWith(`.${ext}`));

  await page.goto('/');
  const bytes = readFileSync(join(folder, name));
  await page.route('/large-file', (route) => route.fulfill({ body: bytes }));
  const file = await page.evaluate(async (name) => {
    const { addFile } = await import('/js/platform-browser.js');
    return (await addFile({ name, bytes: new Uint8Array(await (await fetch('/large-file')).arrayBuffer()) })).id;
  }, name);

  const pauses = spawn(process.execPath, ['-e', PAUSES, group], { stdio: 'ignore' });
  const seconds = async (action) => { const start = Date.now(); await action(); return (Date.now() - start) / 1000; };
  const painted = () => page.evaluate(() => new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve))));
  /** The most memory that the page and its workers had at one time, in MB. */
  const memory = async () => {
    const { processInfo } = await (await browser.newBrowserCDPSession()).send('SystemInfo.getProcessInfo');
    return Math.max(...processInfo.filter(({ type }) => type === 'renderer').map(({ id }) => readFileSync(`/proc/${id}/status`, 'latin1').match(/VmHWM:\s+(\d+)/)[1] / 1024));
  };
  const result = { name, size: bytes.length / 1e6 };
  try {
    result.open = await seconds(async () => {
      await page.goto(`/ui/editor/page/main/index.html?${new URLSearchParams({ type, file })}`);
      const isOpen = () => page.locator('#cover').waitFor({ state: 'hidden' });
      const question = page.getByRole('dialog').getByRole('button', { name: 'खोलें', exact: true }); // whether to open such a large one at all
      await Promise.race([isOpen(), question.tap().then(isOpen)]);
    });
    result.memory = await memory();
    const { x, y, width, height } = await page.locator(type === 'slide' ? '#id_main_view' : '#holder').boundingBox();
    const place = { word: [width / 2, 160], cell: [90, 60], slide: [width / 2, height / 2 - 110] }[type];
    const point = { x: x + place[0], y: y + place[1] }, start = Date.now() / 1000; // the times are those of a person, however late the page hears of them
    for (const at of type === 'word' ? [0] : [0, 0.12]) {
      await device.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [point], timestamp: start + at });
      await device.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [], timestamp: start + at + 0.03 });
    }
    await page.waitForFunction(() => document.activeElement?.matches('input, textarea'), null, { timeout: MINUTES });
    await painted();
    result.type = await seconds(async () => { await device.send('Input.insertText', { text: 'नया' }); await painted(); });
    result.save = await seconds(async () => {
      await page.locator('#save').tap();
      await page.locator('#status', { hasText: 'सेव है' }).waitFor();
    });
    result.memoryAtEnd = await memory();
  } catch (error) {
    result.error = error.message.split('\n')[0];
  }
  pauses.kill('SIGKILL');
  process.kill(-group, 'SIGCONT');
  if (process.env.SHOT) await page.screenshot({ path: join(process.env.SHOT, `${name}.png`) }).catch(() => {});
  await browser.close();
  return { ...result, problems };
}

const number = (value, digits = 0) => (value === undefined ? '–' : value.toFixed(digits));
console.log('| file | MB | opens in s | shows a word in s | saves in s | memory after opening, MB | most memory, MB |\n|---|---|---|---|---|---|---|');
for (const name of readdirSync(folder).filter((name) => name.includes(only)).sort((a, b) => statSync(join(folder, a)).size - statSync(join(folder, b)).size)) {
  const { size, open, type, save, memory, memoryAtEnd, error, problems } = await measure(name);
  console.log(`| ${name} | ${number(size, 1)} | ${number(open, 1)} | ${number(type, 1)} | ${number(save, 1)} | ${number(memory)} | ${number(memoryAtEnd)} |${error ? ` ${error}` : ''}${problems.length ? ` ${problems}` : ''}`);
}
server.close();
process.exit();
