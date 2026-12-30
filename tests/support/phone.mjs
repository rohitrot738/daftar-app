// A phone-sized Chromium with touch, for the browser tests. One browser per test file.
import { existsSync, readFileSync } from 'node:fs';
import { after } from 'node:test';
import { chromium, devices } from 'playwright-core';
import { newNames, underOldNames } from './names.mjs';
import { serve } from './serve.mjs';

// Another one than Playwright's own (npx playwright-core install --no-shell chromium).
const executablePath = process.env.CHROMIUM ?? ['/opt/pw-browsers/chromium'].find(existsSync);

// The engine's sheet has a listener for it, which only matters inside other programs.
const HARMLESS = 'Permissions policy violation: unload is not allowed in this document.';

let browser, server;

after(async () => {
  await browser?.close();
  server?.close();
});

async function newContext() {
  server ??= await serve();
  browser ??= await chromium.launch({ executablePath });
  const context = await browser.newContext({ ...devices['Pixel 7'], baseURL: server.url, locale: 'hi-IN', timezoneId: 'Asia/Kolkata' });
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: server.url });
  context.setDefaultTimeout(10_000);
  // What only these tests use and the oldest browser that the app accepts does not have (MainActivity.kt).
  await context.addInitScript(() => {
    Element.prototype.checkVisibility ??= function () { return this.getClientRects().length > 0 && getComputedStyle(this).visibility === 'visible'; };
    Uint8Array.fromBase64 ??= (text) => Uint8Array.from(atob(text), (letter) => letter.charCodeAt(0));
    Uint8Array.prototype.toBase64 ??= function () { return btoa(this.reduce((text, byte) => text + String.fromCharCode(byte), '')); };
  });
  // inside.Asc … is window.Asc … with the names of the engine's source, for what it does not give to pages.
  await context.addInitScript(`Object.defineProperty(window, 'inside', { get: () => (${underOldNames})(window, ${JSON.stringify(newNames())}[new URLSearchParams(location.search).get('type')] ?? {}) });`);
  return context;
}

const KEYBOARD = 236; // px, as on the phone of the emulator
const TOO_TIGHT = readFileSync(new URL('too-tight.js', import.meta.url), 'utf8');

/** A page without rules and content of its own. */
export const BARE = '<!doctype html><link rel="icon" href="data:,">';

/** Runs in the page: keeps in window.happened what was touched last, and what opened and closed. For the report of a test that fails. */
function noteWhatHappens() {
  if (window !== top) return; // what is pasted goes through a frame where no script may run, and Chrome calls a listener there a fault
  const happened = window.happened = [], note = (what) => { happened.push(`${Math.round(performance.now())} ${what}`); if (happened.length > 40) happened.shift(); };
  const nameOf = (element) => (element.id ? `#${element.id}` : element.dataset?.tool ?? element.dataset?.menu ?? (element.parentElement ? `${element.localName} in ${nameOf(element.parentElement)}` : element.localName ?? 'page'));
  for (const type of ['pointerdown', 'pointercancel', 'click']) addEventListener(type, ({ target }) => note(`${type} ${nameOf(target)}`), true);
  document.addEventListener('DOMContentLoaded', () => new MutationObserver((changes) => changes.forEach(({ target, attributeName, addedNodes, removedNodes }) => {
    if (attributeName) return note(`${nameOf(target)} ${target.hasAttribute(attributeName) ? '' : 'not '}${attributeName}`);
    if (target.id === 'status') return note(`status ${target.textContent}`);
    if (target === document.body) for (const [what, nodes] of [['came', addedNodes], ['went', removedNodes]]) nodes.forEach((node) => node.localName && note(`${node.localName} ${node.id || node.className} ${what}`));
  })).observe(document.body, { childList: true, subtree: true, attributes: true, attributeFilter: ['hidden', 'open'] }));
}

/** Opens a page of the app, or `html` in its place, and offers what a finger and a phone keyboard do. */
export async function openPhone(path, { html, context } = {}) {
  context ??= await newContext();
  if (html) await context.route(server.url + path, (route) => route.fulfill({ contentType: 'text/html; charset=utf-8', body: html }));
  const page = await context.newPage();
  await page.addInitScript(noteWhatHappens);

  const problems = [];
  page.on('pageerror', (error) => problems.push(`error: ${error.name} ${error.message} ${error.stack}`));
  page.on('console', (message) => message.type() === 'error' && message.text() !== HARMLESS && problems.push(`console: ${message.text()} ${message.location().url}`));
  page.on('response', (response) => response.status() >= 400 && problems.push(`${response.status()}: ${response.url()}`));

  await page.goto(path);
  let height; // of the page without the keyboard
  const device = await context.newCDPSession(page);
  const tap = (x, y) => page.touchscreen.tap(x, y);
  /** Nobody can type before the keyboard is there. */
  const keyboard = () => page.waitForFunction(() => document.activeElement?.matches('input, textarea'), null, { timeout: 5000 });
  const compose = async (text, before = 0, after = 0) => {
    await keyboard();
    const caret = (before || after) && await page.evaluate(() => document.activeElement.selectionStart);
    await device.send('Input.imeSetComposition', {
      text, selectionStart: text.length, selectionEnd: text.length, ...(caret ? { replacementStart: caret - before, replacementEnd: caret + after } : {}),
    });
  };
  const insert = async (text) => {
    await keyboard();
    await device.send('Input.insertText', { text });
  };
  const touch = (type, fingers, timestamp) => device.send('Input.dispatchTouchEvent', { type, touchPoints: fingers.map(([x, y], id) => ({ x, y, id })), timestamp });
  /** Two taps as quick as those of a person. A busy computer brings them later than that, but the events know their own time. */
  const tapTwice = async (x, y, pause) => {
    const first = Date.now() / 1000;
    for (const start of [first, first + 0.12]) {
      await touch('touchStart', [[x, y]], start);
      await touch('touchEnd', [], start + 0.03);
      if (start === first) await pause();
    }
  };
  return {
    page,
    problems,
    tap,
    /** The word being typed, still underlined. before, after: it takes the place of so many signs around the caret. */
    compose,
    /** Finished text. */
    insert,
    /** The keyboard removes so many signs before the caret, without a key: deleteSurroundingText() in Android. Only whole letters go. */
    remove: (count) => page.evaluate((count) => {
      const field = document.activeElement, caret = field.selectionStart;
      const letters = [...new Intl.Segmenter('hi').segment(field.value.slice(0, caret))].map(({ index }) => index);
      const from = letters.findLast((start) => start <= caret - count) ?? 0;
      if (from === caret) return;
      field.setSelectionRange(from, caret);
      document.execCommand('delete');
    }, count),
    /** The keyboard moves the caret so many signs back, without a key: setSelection() in Android. */
    async moveBack(count) {
      await page.evaluate((count) => {
        const field = document.activeElement, place = Math.max(field.selectionStart - count, 0);
        field.setSelectionRange(place, place);
      }, count);
      await page.waitForTimeout(50);
    },
    /** Types one word after the other the way Gboard sends them: letter by letter, underlined, then finished. */
    async type(text) {
      for (const part of text.split(/(?<= )/)) {
        const word = part.trimEnd();
        for (let end = 1; end <= word.length; end++) await compose(word.slice(0, end));
        await insert(word);
        if (part !== word) await insert(' ');
      }
    },
    /** between: what happens before the second tap */
    doubleTap: (x, y, between = () => page.waitForTimeout(90)) => tapTwice(x, y, between),
    /** On a page that is busy after the first tap and hears of the second one late. */
    lateDoubleTap: (x, y) => tapTwice(x, y, () => page.waitForTimeout(600)),
    /** A busy phone tells the page late that a finger has gone, or late that it has come. stay: how long it was there. heard: how long the page believes. In ms */
    async lateTap(x, y, { stay = 50, heard = 600 } = {}) {
      const start = Date.now() / 1000;
      await touch('touchStart', [[x, y]], start);
      await page.waitForTimeout(heard);
      await touch('touchEnd', [], start + stay / 1000);
    },
    /** A finger that stays for a moment before it goes up. */
    async hold(x, y) {
      await touch('touchStart', [[x, y]]);
      await page.waitForTimeout(600);
      await touch('touchEnd', []);
    },
    /** Fingers that go down one after the other at the places in the first step, move from step to step, and go up. A number: they stay for so many ms. A function: they stay until it is done. */
    async drag(first, ...steps) {
      for (let count = 1; count <= first.length; count++) await touch('touchStart', first.slice(0, count));
      for (const step of steps) await (typeof step === 'number' ? page.waitForTimeout(step) : typeof step === 'function' ? step() : touch('touchMove', step));
      await touch('touchEnd', []);
    },
    wait: (ms = 300) => page.waitForTimeout(ms),
    /** The keyboard takes room from the page, or gives it back. */
    async setKeyboard(isThere) {
      const { width } = page.viewportSize();
      height ??= page.viewportSize().height;
      await page.setViewportSize({ width, height: isThere ? height - KEYBOARD : height });
    },
    /** Where the caret of a document or a slide is: {x, y, width, height}. It blinks, and then it is nowhere. */
    async caret() {
      // The engine moves it when it paints the next time, which a slow computer has not done yet after a key.
      await page.evaluate(() => new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve))));
      for (let tries = 0; tries < 40; tries++) {
        const box = await page.locator('#id_target_cursor').boundingBox();
        if (box) return box;
        await page.waitForTimeout(50);
      }
      throw new Error('there is no caret');
    },
    /** Puts a file on the phone. → its id */
    addFile: (name, bytes, state) => page.evaluate(async ([name, bytes, state]) => {
      const { addFile } = await import('/js/platform-browser.js');
      return (await addFile({ name, bytes: Uint8Array.fromBase64(bytes), ...state })).id;
    }, [name, Buffer.from(bytes).toString('base64'), state]),
    /** The files on the phone: {name: bytes}, the newest one last. */
    async files() {
      const files = await page.evaluate(() => new Promise((resolve) => {
        indexedDB.open('pretend-phone').onsuccess = ({ target: { result: database } }) => {
          database.transaction('files').objectStore('files').getAll().onsuccess = ({ target }) => {
            resolve(target.result.map(({ name, bytes }) => [name, bytes.toBase64()]));
            database.close();
          };
        };
      }));
      return Object.fromEntries(files.map(([name, bytes]) => [name, new Uint8Array(Buffer.from(bytes, 'base64'))]));
    },
    /** Everything on the screen that can be tapped: [{name, width, height}]. */
    controls: () => page.evaluate(() => [...document.querySelectorAll('a[href], button, input, select, summary, [role=button]')]
      .filter((element) => element.checkVisibility({ visibilityProperty: true }))
      .map((element) => ({ element, box: element.getBoundingClientRect() }))
      .map(({ element, box }) => ({ name: (element.ariaLabel ?? element.textContent).trim(), width: box.width, height: box.height }))),
    /** Letters so many times as large. Android does that for a person who has chosen it, up to twice. They are wide too, as on some phones. */
    enlargeLetters: (times) => page.evaluate((times) => {
      const larger = (value) => value.replace(/([\d.]+)px/, (_, size) => `${size * times}px`);
      const rulesOf = (list) => [...list].flatMap((rule) => [rule, ...rulesOf(rule.cssRules ?? [])]);
      for (const { style } of [...document.styleSheets].flatMap((sheet) => rulesOf(sheet.cssRules))) {
        const name = style?.fontSize ? 'font-size' : 'font'; // with a variable in it there is only the whole
        if (style?.getPropertyValue(name)) style.setProperty(name, larger(style.getPropertyValue(name)));
      }
      document.styleSheets[0].insertRule('* { letter-spacing: .05em; }');
    }, times),
    tooTight: () => page.evaluate(TOO_TIGHT),
    /** The phone ends the app without a word, and the app is started again. */
    async restart() {
      await page.close();
      return openPhone('/', { context });
    },
    close: () => context.close(),
  };
}
