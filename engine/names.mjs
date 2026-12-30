// The compiler gives what is written with a point (line.width) another name, and leaves what is written in quotes. What the
// engine has only in quotes, for the pages around it, is therefore not there for our additions when they ask with a point.
// It also gives its own functions to the pages in quotes, and a function that we put in the place of one of them is not what the
// pages get, unless we give it in quotes as well. The uncompiled engine shows none of that, and the compiler says nothing.
// This finds such names at once.
// usage: node engine/names.mjs <the source of the engine>
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { parse } from 'acorn';

const OURS = 'engine/addon', PAGES = ['web/js/editor', 'web/js/pdf'];
const engine = process.argv[2];

/** @returns {{pointed: Map<string, number>, quoted: Set<string>, own: Set<string>}} pointed: with a line where it is. own: names that the file itself gives */
function namesOf(path) {
  const found = { pointed: new Map(), quoted: new Set(), own: new Set() };
  const waiting = [parse(readFileSync(path, 'utf8'), { ecmaVersion: 'latest', locations: true })];
  const add = (key, isComputed, line) => {
    if (key.type === 'Literal') found.quoted.add(String(key.value));
    else if (!isComputed && key.type === 'Identifier') found.pointed.set(key.name, line);
  };
  while (waiting.length) {
    const node = waiting.pop(), line = node.loc.start.line;
    if (node.type === 'MemberExpression') add(node.property, node.computed, line);
    if (node.type === 'AssignmentExpression' && node.left.type === 'MemberExpression' && !node.left.computed) found.own.add(node.left.property.name);
    if (['Property', 'MethodDefinition', 'PropertyDefinition'].includes(node.type)) add(node.key, node.computed, line);
    if (node.type === 'ObjectExpression') for (const { key, computed } of node.properties) if (key?.type === 'Identifier' && !computed) found.own.add(key.name);
    for (const child of Object.values(node).flat()) if (typeof child?.type === 'string') waiting.push(child);
  }
  return found;
}

const pages = PAGES.flatMap((folder) => readdirSync(folder, { recursive: true }).filter((file) => file.endsWith('.js')).map((file) => readFileSync(`${folder}/${file}`, 'utf8'))).join('\n');
const asked = new Set(Array.from(pages.matchAll(/\bapi\.([\w$]+)/g), ([, name]) => name)); // by the pages

const known = new Map();
const names = (path) => known.get(path) ?? known.set(path, namesOf(path)).get(path);
const wrong = new Set(), hidden = new Set();
for (const editor of ['word', 'cell', 'slide']) {
  const { sdk } = JSON.parse(readFileSync(`${engine}/configs/${editor}.json`, 'utf8'));
  const its = [sdk.min, sdk.common, sdk.exclude_mobile, sdk.desktop.min, sdk.desktop.common].flat().map((file) => `${engine}/${file}`).filter(existsSync).map(names);
  const ours = JSON.parse(readFileSync(`${OURS}/configs/${editor}.json`, 'utf8')).sdk.common.map((file) => `${OURS}/${file}`);
  const [pointed, quoted, own] = [its.map((one) => one.pointed), its.map((one) => one.quoted), ours.map((file) => names(file).own)];
  const has = (all, name) => all.some((one) => one.has(name));
  for (const file of ours) for (const [name, line] of names(file).pointed) {
    if (!has(quoted, name)) continue;
    if (!has(pointed, name) && !has(own, name)) wrong.add(`${file}:${line} .${name}`);
    if (asked.has(name) && names(file).own.has(name) && !names(file).quoted.has(name)) hidden.add(`${file}:${line} .${name}`);
  }
}
for (const [what, found] of [['The engine has these names only in quotes', wrong], ['The pages still get what the engine has here', hidden]]) {
  if (!found.size) continue;
  console.error(`${what}:\n${[...found].join('\n')}`);
  process.exitCode = 1;
}
