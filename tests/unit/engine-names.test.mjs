// The compiler gives the functions and properties of the engine other names. What our additions reach through a name in a
// string is not there any more then, and only the compiled app shows it: in the uncompiled one everything works.
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { test } from 'node:test';

const FOLDER = 'engine/addon';
const files = readdirSync(FOLDER).filter((name) => name.endsWith('.js')).map((name) => [name, readFileSync(`${FOLDER}/${name}`, 'utf8')]);
const found = (pattern) => files.flatMap(([name, text]) => text.split('\n').flatMap((line, i) => (pattern.test(line) ? [`${name}:${i + 1} ${line.trim()}`] : [])));

test('no function of the engine is called by a name that is chosen between two strings', () => {
  assert.deepEqual(found(/[\w)\]]\[[^\][]*\?\s*(["'`])[\w$]+\1\s*:\s*(["'`])[\w$]+\2\s*\]/), []);
});

test('nothing of the engine is looked for by a name in a string', () => {
  assert.deepEqual(found(/prototype\[(?!"\w+"\] = )|\bhasOwn(Property\.call)?\([^)]*["']/), []);
});
