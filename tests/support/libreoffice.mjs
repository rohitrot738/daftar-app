// What LibreOffice finds in an Office file, as lines that can be compared. It is a witness from outside:
// tests that read a file with the app's own code would share its mistakes.
import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';

/** With this begins what is part of a chart. */
export const IN_CHART = 'chart | ';

const FLAT = { docx: 'fodt', xlsx: 'fods', pptx: 'fodp' }; // its own formats, each in one XML file

/**
 * @param {Uint8Array[]} files all of one kind
 * @returns {Promise<string[][]>} for each file one line for each thing in it, with its look
 */
export async function look(files, kind) {
  const folder = mkdtempSync(join(tmpdir(), 'witness-'));
  try {
    const paths = files.map((bytes, i) => join(folder, `${i}.${kind}`));
    files.forEach((bytes, i) => writeFileSync(paths[i], bytes));
    await promisify(execFile)('soffice', [`-env:UserInstallation=file://${folder}/profile`, '--headless', '--convert-to', FLAT[kind], '--outdir', `${folder}/out`, ...paths]);
    return files.map((_, i) => linesOf(childrenOf(parse(readFileSync(join(folder, 'out', `${i}.${FLAT[kind]}`), 'utf8')), 'office:document')[0]));
  } finally {
    rmSync(folder, { recursive: true });
  }
}

/** The lines that only one of them has. */
export function difference(before, after) {
  const without = (lines, others, isSame) => {
    const left = [...others];
    return lines.filter((line) => { const at = left.findIndex((other) => isSame(line, other)); if (at >= 0) left.splice(at, 1); return at < 0; });
  };
  const isSame = (one, other) => one === other, gone = without(before, after, isSame), added = without(after, before, isSame);
  return { gone: without(gone, added, isNear), added: without(added, gone, isNear) };
}

const NUMBER = /(?<![\w#.])-?\d+(?:\.\d+)?(?=pt|deg|\b)/g;
/** Whether two lines differ only in how lengths were rounded, by half a point at most, or an angle by a degree, or in full turns of it. */
function isNear(one, other) {
  if (one.replace(NUMBER, '') !== other.replace(NUMBER, '')) return false;
  const now = [...other.matchAll(NUMBER)];
  if (now.length !== [...one.matchAll(NUMBER)].length) return false;
  return [...one.matchAll(NUMBER)].every(({ 0: number, index }, i) => {
    const by = Math.abs(number - now[i][0]), isLength = one.startsWith('pt', index + number.length), isAngle = /(rotate \(|angle=)$/.test(one.slice(0, index));
    return by === 0 || (isLength && by <= 0.5) || (isAngle && Math.abs(by - 360 * Math.round(by / 360)) <= 1);
  });
}

/** For a report: what is different in lines that are alike, each only once, and the others whole. */
export function explain(gone, added) {
  const parts = (line) => line.trim().replace(/[<>]/g, '').split(/ (?=[\w-]+=)/), left = gone.map(parts), found = {};
  const say = (text) => { found[text] = (found[text] ?? 0) + 1; };
  for (const line of added) {
    const now = parts(line), alike = left.map((before) => (before[0].split(' ')[0] === now[0].split(' ')[0] ? before.filter((part) => now.includes(part)).length : 0));
    const at = alike.indexOf(Math.max(1, ...alike));
    if (at < 0) { say(`new: ${line.trim()}`); continue; }
    const [before] = left.splice(at, 1);
    say(`${now[0].split(' ')[0]}: ${before.filter((part) => !now.includes(part)).map((part) => `-${part}`).join(' ')} ${now.filter((part) => !before.includes(part)).map((part) => `+${part}`).join(' ')}`);
  }
  for (const before of left) say(`missing: ${before.join(' ')}`);
  return Object.entries(found).map(([text, count]) => `${count} × ${text.slice(0, 500)}`);
}

// ---- XML ----

const ENTITIES = { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' };
const plain = (text) => text.replace(/&(?:(\w+)|#(\d+)|#x([\da-f]+));/gi, (_, name, decimal, hex) => ENTITIES[name] ?? String.fromCodePoint(decimal ?? parseInt(hex, 16)));

function parse(xml) {
  const root = { name: '', attributes: {}, children: [] }, open = [root];
  for (const [, close, name, attributes, isEmpty, text] of xml.matchAll(/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+="[^"]*")*)\s*(\/?)>|<[?!][^>]*>|([^<]+)/g)) {
    if (text) open.at(-1).children.push(plain(text));
    if (!name) continue;
    if (close) { open.pop(); continue; }
    const element = { name, attributes: Object.fromEntries([...attributes.matchAll(/([\w:.-]+)="([^"]*)"/g)].map(([, key, value]) => [key, plain(value)])), children: [] };
    open.at(-1).children.push(element);
    if (!isEmpty) open.push(element);
  }
  return root;
}

const childrenOf = (node, name) => node.children.filter((child) => child.name === name);
/** The text of each paragraph that has any. */
const textsOf = (node) => node.children.flatMap((child) => (typeof child === 'string' ? [] : /^text:[ph]$/.test(child.name) ? [allText(child)] : textsOf(child))).filter(Boolean);
/** All elements of a name, also in groups of them. */
const within = (node, name, groups) => node.children.flatMap((child) => (child.name === name ? [child] : groups.test(child.name ?? '') && child.name !== 'table:table' ? within(child, name, groups) : []));
/** 0 → A, 26 → AA */
const columnName = (index) => (index > 25 ? columnName(Math.floor(index / 26) - 1) : '') + String.fromCharCode(65 + (index % 26));
const allText = (node) => (typeof node === 'string' ? node : node.children.map(allText).join(''));

// ---- lines ----

const IGNORED = new RegExp(`(^|:)(${[
  // the names and numbers that LibreOffice gives to everything
  'id|name|z-index|layer|nav-order|mime-type|class|user-transformed|notify-on-update-of-ranges|list-id|(paragraph-)?rsid|date-value',
  '(text-|default-cell-|visited-|cond-|next-|list-)?style-name|display-name|master-page-name|presentation-page-layout-name|auto-update',
  // what it guesses from the fonts of this computer
  'script-type|font-(family-generic|pitch|charset|style-name)(-asian|-complex)?',
  // there is no such text in the files
  '(font-(name|family|size|weight|style)|language|country)-asian|punctuation-wrap',
  // it reads the usual "linked to the cells" in a chart as "not linked"
  'link-data-style-to-source',
  // a sheet with the numbers of a chart: the app always writes one
  'external-data',
  // that a box on a slide is still empty
  'placeholder',
].join('|')})$|^calcext:value-type$`);
const USUAL = ['none', 'false', '0pt', 'normal', 'auto', 'transparent'];
const FAMILIES = { 'text:p': 'paragraph', 'text:h': 'paragraph', 'text:span': 'text', 'text:a': 'text', 'text:section': 'section', 'table:table': 'table',
  'table:table-column': 'table-column', 'table:table-row': 'table-row', 'table:table-cell': 'table-cell', 'draw:page': 'drawing-page' };
const FIELD = /^text:(page-number|page-count|date|time|sequence|title|file-name|author-name|bookmark-ref|sheet-name)$/;
const SKIPPED = /bookmark|^(text:(soft-page-break|sequence-decls|variable-decls|user-field-decls)|office:(forms|event-listeners)|draw:page-thumbnail|table:calculation-settings)$/;
const OF_LETTERS = /^(fo:(font|color|letter|language|country|text-shadow|text-transform)|style:(font|language|country|text-(underline|overline|line|outline|position|emphasize|scale|rotation|blinking)|letter|use-window|font-relief))/;
const POINTS = { in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pt: 1, pc: 12, px: 0.75 };

/** Lengths in half points: the formats round them in different ways. */
const tidy = (value) => value.replace(/(?<![\w.#-])(-?[\d.]+)(in|cm|mm|pt|pc|px)(?!\w)/g, (_, number, unit) => `${Math.round(number * POINTS[unit] * 2) / 2}pt`);
const show = (properties) => Object.entries(properties).filter(([, value]) => !USUAL.includes(value)).map(([key, value]) => `${key.replace(/^\w+:/, '')}=${value}`).sort().join(' ');
const cared = (attributes) => Object.fromEntries(Object.entries(attributes).filter(([key]) => !IGNORED.test(key)).map(([key, value]) => [key, tidy(value)]));

/** @param file the element office:document */
function linesOf(file) {
  const lines = [], lookOf = readStyles(file), isSheets = childrenOf(file, 'office:body').some((body) => childrenOf(body, 'office:spreadsheet').length);

  /** A paragraph is one line: its text in pieces of the same look. */
  function piecesOf(paragraph, base) {
    const pieces = [];
    const add = (text, look = '') => { if (pieces.at(-1)?.look === look) pieces.at(-1).text += text; else pieces.push({ text, look }); };
    const walk = (node, look) => node.children.forEach((child) => {
      const { name, attributes = {} } = child;
      if (typeof child === 'string') add(child.replace(/\s+/g, ' '), show(look));
      else if (SKIPPED.test(name)) return;
      else if (name === 'text:s') add(' '.repeat(attributes['text:c'] ?? 1), show(look));
      else if (name === 'text:tab' || name === 'text:line-break') add(name === 'text:tab' ? '\t' : '\n', show(look));
      else if (FIELD.test(name)) add(`[${name}]`, show(look));
      else if (name === 'text:span' || name === 'text:a') {
        if (name === 'text:a') add(`[${attributes['xlink:href']}]`);
        walk(child, { ...look, ...lookOf('text', attributes['text:style-name']) });
      } else { add(`{${name}}`); write(child, 9); }
    });
    walk(paragraph, base);
    return pieces.map(({ text, look }) => JSON.stringify(text) + (look && ` (${look})`)).join(' ');
  }

  /** Columns, rows and cells of a sheet with their places. What is empty and looks like all the rest is left out. */
  function writeSheet(sheet, indent) {
    const usual = lookOf('table-cell', 'Default'), all = (name) => within(sheet, name, /^table:table-(header-|row-)?(columns?|rows?|column-group|row-group)$|^table:table$/);
    const ofCell = (style) => show(Object.fromEntries(Object.entries(style ? lookOf('table-cell', style) : {}).filter(([key, value]) => usual[key] !== value)));
    const place = (from, count, name) => (count > 1 ? `${name(from)}:${name(from + count - 1)}` : name(from));
    /** Neighbours that are alike become one. */
    const joined = (nodes, repeated, describe) => {
      const found = [];
      let from = 0;
      for (const node of nodes) {
        const count = Number(node.attributes[repeated] ?? 1), text = describe(node);
        if (found.at(-1)?.text === text) found.at(-1).count += count; else found.push({ from, count, text, node });
        from += count;
      }
      return found;
    };
    const { 'table:name': name, ...rest } = sheet.attributes;
    lines.push(`${indent}sheet ${JSON.stringify(name)} ${show(cared(rest))} <${show(lookOf('table', rest['table:style-name']))}>`);
    for (const { from, count, text } of joined(all('table:table-column'), 'table:number-columns-repeated', ({ attributes }) =>
      `${show(cared({ 'table:visibility': attributes['table:visibility'] ?? 'none' }))} <${show(lookOf('table-column', attributes['table:style-name']))}> cells <${ofCell(attributes['table:default-cell-style-name'])}>`))
      lines.push(`${indent} column ${place(from, count, columnName)} ${text}`);
    let row = 1;
    for (const node of all('table:table-row')) {
      const count = Number(node.attributes['table:number-rows-repeated'] ?? 1), rows = place(row, count, String);
      const look = show(lookOf('table-row', node.attributes['table:style-name']));
      lines.push(`${indent} row ${rows} <${look}>`);
      for (const { from, count, node: cell } of joined(node.children.filter(({ name }) => /cell$/.test(name ?? '')), 'table:number-columns-repeated', (cell) => JSON.stringify({ ...cell, attributes: { ...cell.attributes, 'table:number-columns-repeated': 1 } }))) {
        const own = Object.fromEntries(Object.entries(cared(cell.attributes)).filter(([key]) => !/repeated$/.test(key))), cellLook = ofCell(cell.attributes['table:style-name']);
        if (!cell.children.length && !cellLook && !show(own)) continue;
        const texts = childrenOf(cell, 'text:p').map((paragraph) => piecesOf(paragraph, {}));
        lines.push(`${indent} ${place(from, count, columnName)} ${rows} ${show(own)} <${cellLook}> ${texts.join(' / ')}`);
        cell.children.forEach((child) => child.name && child.name !== 'text:p' && write(child, indent.length + 2));
      }
      row += count;
    }
    sheet.children.filter(({ name }) => /^(table:(shapes|named-expressions)|calcext:)/.test(name ?? '')).forEach((child) => write(child, indent.length + 1));
  }

  function write(node, depth) {
    const { name, attributes, children } = node, indent = ' '.repeat(depth);
    if (SKIPPED.test(name)) return;
    if (name === 'table:table' && attributes['table:name'] && isSheets) { writeSheet(node, indent); return; }
    // A chart is a file of its own inside the file.
    if (name === 'office:document') { lines.push(...linesOf(node).map((line) => `${indent}${IN_CHART}${line}`)); return; }
    // Office has no page for notes until there are some, and the app always has one.
    if (name === 'presentation:notes') { lines.push(...textsOf(node).map((text) => `${indent}notes ${text}`)); return; }
    if (name === 'office:binary-data') {
      const data = Buffer.from(children.join('').replace(/\s/g, ''), 'base64');
      lines.push(`${indent}${data.length} bytes ${createHash('sha1').update(data).digest('hex').slice(0, 8)}`);
      return;
    }
    const family = FAMILIES[name] ?? (attributes['presentation:style-name'] ? 'presentation' : /^(draw:|office:annotation)/.test(name) ? 'graphic' : /^chart:/.test(name) ? 'chart' : null);
    const style = ['presentation', 'draw', 'text', 'table', 'chart'].map((kind) => attributes[`${kind}:style-name`]).find(Boolean);
    const ofCells = attributes['table:default-cell-style-name']; // a column says it for its cells
    const look = Object.entries({ ...(style && family && lookOf(family, style)), ...(ofCells && lookOf('table-cell', ofCells)) }), isText = family === 'paragraph';
    const own = Object.fromEntries(isText ? look.filter(([key]) => !OF_LETTERS.test(key)) : look);
    // How the numbers beside the bars would look if there were any.
    if (family === 'chart' && !['chart:data-label-number', 'chart:data-label-text', 'chart:data-label-series'].some((key) => ![undefined, 'none', 'false'].includes(own[key])))
      for (const key of Object.keys(own)) if (OF_LETTERS.test(key) || /label-position|wrap-option/.test(key)) delete own[key];
    // Around a picture in a line Word leaves no space, whatever the file says or does not say.
    if (attributes['text:anchor-type'] === 'as-char') for (const side of ['left', 'right', 'top', 'bottom']) delete own[`fo:margin-${side}`];
    const at = lines.push('') - 1;
    lines[at] = `${indent}${name} ${show(cared(attributes))} <${show(own)}>`;
    if (isText) lines[at] += ` ${piecesOf(node, Object.fromEntries(look.filter(([key]) => OF_LETTERS.test(key))))}`;
    else children.forEach((child) => (child.name ? write(child, depth + 1) : child.trim() && lines.push(`${indent} ${child.trim()}`)));
  }

  for (const page of childrenOf(file, 'office:master-styles').flatMap((part) => childrenOf(part, 'style:master-page')))
    page.children.filter(({ name }) => /header|footer/.test(name)).forEach((part) => write(part, 0));
  childrenOf(file, 'office:body').forEach((body) => write(body, 0));
  return lines;
}

/** @returns {(family: string, name: string) => Record<string, string>} what a style and all that it is built on say together */
function readStyles(file) {
  const styles = {}, usual = {}, known = {};
  for (const style of ['office:styles', 'office:automatic-styles'].flatMap((part) => childrenOf(file, part)).flatMap((part) => part.children)) {
    const { 'style:family': family, 'style:name': name } = style.attributes ?? {};
    if (style.name === 'style:default-style') usual[family] = style;
    if (style.name === 'style:style') styles[`${family} ${name}`] = style;
  }
  // It tells fonts of one name apart, as "Cambria1", when the file says different things about them.
  const fonts = Object.fromEntries(childrenOf(file, 'office:font-face-decls').flatMap((part) => part.children).filter(({ attributes }) => attributes)
    .map(({ attributes }) => [attributes['style:name'], attributes['svg:font-family']?.replace(/^'|'$/g, '')]));
  const byName = (attributes) => Object.fromEntries(Object.entries(attributes).map(([key, value]) => [key, /^style:font-name/.test(key) ? fonts[value] ?? value : value]));
  const own = (style) => Object.assign({}, ...(style?.children ?? []).filter(({ name }) => /-properties$/.test(name)).map(({ attributes }) => cared(byName(attributes))));
  return function lookOf(family, name) {
    const style = styles[`${family} ${name}`], parent = style?.attributes['style:parent-style-name'];
    return known[`${family} ${name}`] ??= { ...(parent ? lookOf(family, parent) : family === 'text' ? {} : own(usual[family])), ...own(style) };
  };
}
