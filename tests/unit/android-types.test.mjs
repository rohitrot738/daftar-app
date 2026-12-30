// Android shows our app beside a file, and lets it be chosen in the app, by the type that Android or another app gives it.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { mimeOf } from '../../web/js/converter/foreign.js';

const read = (path) => readFileSync(`android/app/src/main/${path}`, 'utf8');
const EXTS = ['docx', 'docm', 'dotx', 'dotm', 'doc', 'odt', 'fodt', 'rtf', 'txt', 'html', 'xlsx', 'xlsm', 'xltx', 'xltm', 'xlsb', 'xls', 'ods', 'fods', 'csv',
  'pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm', 'ppt', 'odp', 'pdf'];
// Android knows types with small letters only since version 10. It does not take "rtf" and "csv" for what most others call them.
const names = (ext) => [mimeOf(ext), mimeOf(ext).toLowerCase(), ...({ rtf: ['text/rtf'], csv: ['text/comma-separated-values'] }[ext] ?? [])];

test('Android offers the app for each kind of file that it opens, but not for every text and web page', () => {
  const filters = read('AndroidManifest.xml').match(/<intent-filter>[\s\S]*?<\/intent-filter>/g).filter((filter) => filter.includes('mimeType'));
  const types = filters.map((filter) => [...filter.matchAll(/mimeType="(.*?)"/g)].map(([, type]) => type).sort());
  assert.equal(types.length, 2);
  assert.deepEqual(types[0], types[1], 'opened and sent alike');
  assert.equal(new Set(types[0]).size, types[0].length);
  for (const ext of EXTS) for (const name of names(ext)) assert.equal(types[0].includes(name), !['txt', 'html'].includes(ext), `${ext}: ${name}`);
});

test('the app lets each kind of file be chosen that it opens', () => {
  const bridge = read('java/app/daftar/office/Bridge.kt');
  const constants = Object.fromEntries([...bridge.matchAll(/const val (\w+) = "(.*?)"/g)].map(([, name, value]) => [name, value]));
  const types = [...bridge.match(/private val officeTypes = [\s\S]*?\n {4}\)/)[0].matchAll(/"([^"]+)"|\b[A-Z]{3,}\b/g)]
    .map(([name, type]) => type?.replace(/\$(\w+)/g, (_, name) => constants[name]) ?? constants[name]);
  const withSmallOnes = types.flatMap((type) => [type, type.toLowerCase()]);
  for (const ext of EXTS) for (const name of names(ext)) assert.ok(withSmallOnes.includes(name) || (name.startsWith('text/') && types.includes('text/*')), `${ext}: ${name}`);
});
