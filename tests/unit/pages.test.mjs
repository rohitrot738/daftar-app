// Checks that need no browser: what the pages and scripts refer to exists, and nothing comes from outside.
import assert from 'node:assert/strict';
import { globSync, readFileSync } from 'node:fs';
import { test } from 'node:test';
import { texts } from '../../web/js/strings.js';

const read = (path) => readFileSync(path, 'utf8');
const pages = globSync('web/**/*.html');
const scripts = globSync('web/js/**/*.js').filter((path) => !path.includes('/vendor/') && !['strings.js', 'function-texts.js'].includes(path.split('/').at(-1))); // those two have the texts in both languages
const styles = globSync('web/**/*.css');
const withoutComments = (script) => script.replace(/\/\*.*?\*\/|(?<!:)\/\/.*?$/gms, '');
const own = [...pages.map(read), ...scripts.map((path) => withoutComments(read(path)))].join('\n');

test('every text that is asked for exists, and every text is used', () => {
  const keys = [...own.matchAll(/\bt\('([\w.]+)'|\bhint: '([\w.]+)'|data-(?:text|label)="([\w.]+)"/g)].map((match) => match[1] ?? match[2] ?? match[3]);
  const groups = [...own.matchAll(/\bt\(`([\w.]+\.)\$\{/g)].map(([, start]) => start);
  keys.push(...[...own.matchAll(/\bmoreColours\('(\w+)'/g)].map(([, id]) => `tool.${id}More`));
  assert.ok(keys.length && groups.length);
  assert.deepEqual(keys.filter((key) => !(key in texts.hi)), []);
  assert.deepEqual(groups.filter((group) => !Object.keys(texts.hi).some((key) => key.startsWith(group))), []);
  assert.deepEqual(Object.keys(texts.hi).filter((key) => !keys.includes(key) && !groups.some((group) => key.startsWith(group))), []);
});

test('every icon that is asked for is in the sprite, and every icon is used', () => {
  const sprite = [...read('web/icons/sprite.svg').matchAll(/<symbol id="([\w-]+)"/g)].map(([, id]) => id);
  const used = [...own.matchAll(/sprite\.svg#([\w-]+)|\bicon\('([\w-]+)'\)|\bicon: '([\w-]+)'/g)].map((match) => match[1] ?? match[2] ?? match[3]);
  assert.deepEqual([...new Set(used)].sort(), sprite.sort());
});

test('no text is written into a page or script where it would stay in one language', () => {
  const strip = (html) => html.replace(/<(style|script|title|h1)\b.*?<\/\1>|<!--.*?-->/gs, '');
  for (const page of pages) assert.doesNotMatch(strip(read(page)), /[\u0900-\u097f]/, page);
  for (const script of scripts) assert.doesNotMatch(withoutComments(read(script)), /[\u0900-\u097f]/, script);
});

test('every page forbids whatever comes from outside', () => {
  for (const page of pages) {
    const policy = read(page).match(/http-equiv="Content-Security-Policy" content="([^"]+)"/)?.[1];
    assert.match(policy ?? '', /default-src 'none'|default-src 'self'/, page);
    assert.doesNotMatch(policy, /https?:|\*|'unsafe-eval'|script-src[^;]*'unsafe-inline'/, page);
  }
});

test('no page, script or style loads anything from outside', () => {
  for (const file of [...pages, ...scripts, ...styles]) assert.doesNotMatch(read(file), /(?:src|href)="(?:https?:)?\/\/|url\(['"]?(?:https?:)?\/\/|import[^'"]*['"]https?:|fetch\(['"]https?:/, file);
});

test('no script uses what came to browsers after the oldest one that the app runs in', () => {
  // MainActivity.kt asks for an update below Chrome 103. These came later, and a browser of today does not complain.
  const later = /\b(Map|Object)\.groupBy\b|\bPromise\.(withResolvers|try)\b|\bArray\.fromAsync\b|\.(toSorted|toReversed|toSpliced|isWellFormed|toWellFormed|intersection|difference|union|isSubsetOf|isSupersetOf|isDisjointFrom|showPopover)\(|\bURL\.canParse\b|\bIterator\.from\b|\bRegExp\.escape\b/;
  assert.deepEqual(scripts.filter((path) => later.test(withoutComments(read(path)))), []);
});

test('no scrollbar that nobody sees keeps a finger for itself', () => {
  // With scrollbar-width: none, Android's Chrome still has one of 3px there. A finger that begins on it moves nothing. ::-webkit-scrollbar takes it away.
  assert.deepEqual(styles.filter((path) => /scrollbar-width/.test(withoutComments(read(path)))), []);
});
