// A piece of a docx with fields in it, prepared so that it can be written for one person after the other.
import { resultOf } from './letter-fields.js';
import { escape } from './office.js';
import { attributesOf, TAG } from './xml.js';

const OURS = /^\s*(MERGEFIELD|MERGEREC|MERGESEQ|NEXT|NEXTIF|SKIPIF|IF)\b/i;
const SIGNS = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const plain = (xml) => xml.replace(/&(?:#(\d+)|#x([\da-f]+)|(\w+));/gi, (all, decimal, hex, name) => (name ? SIGNS[name] ?? all : String.fromCodePoint(decimal ? Number(decimal) : parseInt(hex, 16))));

/**
 * @typedef {{name: string, start: string, children: (Node|string)[], end: string, gone?: Field, slot?: Field, bare?: Field}} Node
 *   gone: not written when that field has a result. bare: its tags are not written then. slot: the result comes before it
 * @typedef {{code: (string|object[])[], isInCode: boolean}} Field
 */

/** @returns {(Node|string)[]} */
function parse(xml) {
  const top = { children: [] }, open = [top];
  let from = 0;
  for (const { 0: tag, 1: closes, 2: name, 3: isEmpty, index } of xml.matchAll(TAG)) {
    if (!name) continue; // a comment
    const { children } = open.at(-1);
    if (index > from) children.push(xml.slice(from, index));
    from = index + tag.length;
    if (closes) {
      open.pop().end = tag;
      continue;
    }
    const node = { name, start: tag, children: [], end: '' };
    children.push(node);
    if (!isEmpty) open.push(node);
  }
  if (from < xml.length) top.children.push(xml.slice(from));
  return top.children;
}

/** Finds the fields of one story: what stands in the runs of the text, piece by piece. A text box in it is a story of its own. */
function findFields(nodes) {
  const found = [], open = [];

  function add(node) {
    for (const field of open) field.nodes.push(node);
    const field = open.at(-1), isInCode = Boolean(field?.isCode);
    if (node.name === 'w:fldChar') {
      const { 'w:fldCharType': type } = attributesOf(node.start);
      if (type === 'begin') open.push({ code: [], inner: [], nodes: [node], isCode: true, isInCode: open.some(({ isCode }) => isCode) });
      if (type === 'separate' && field) field.isCode = false;
      if (type === 'end' && field) {
        open.pop();
        const parent = open.at(-1);
        (parent?.inner ?? found).push(field);
        if (parent?.isCode) parent.code.push(field.code);
      }
    } else if (node.name === 'w:instrText' && isInCode) {
      const text = plain(node.children.join('')), { code } = field;
      if (typeof code.at(-1) === 'string') code[code.length - 1] += text;
      else code.push(text);
    } else {
      if (field && !isInCode && node.name === 'w:t') field.place ??= node;
      findFields(node.children);
    }
  }

  function walk(children) {
    for (const node of children) {
      if (typeof node === 'string') continue;
      if (node.name === 'w:r') node.children.filter(({ name }) => name && name !== 'w:rPr').forEach(add);
      else if (node.name === 'w:fldSimple') simple(node);
      else walk(node.children);
    }
  }

  function simple(node) {
    const field = { code: [plain(attributesOf(node.start)['w:instr'] ?? '')], isInCode: false };
    if (!OURS.test(field.code[0])) return walk(node.children);
    const runs = [], look = (children) => children.forEach((child) => { if (child.name === 'w:r') runs.push(child); else if (child.children) look(child.children); });
    look(node.children);
    const pieces = runs.flatMap((run) => run.children.filter(({ name }) => name && name !== 'w:rPr'));
    node.bare = field;
    for (const piece of pieces) piece.gone = field;
    const place = pieces.find(({ name }) => name === 'w:t') ?? pieces[0];
    if (place) place.slot = field;
    else node.children.push({ name: 'w:r', start: '<w:r>', children: [{ name: '', start: '', children: [], end: '', slot: field }], end: '</w:r>', bare: undefined });
    return undefined;
  }

  function choose(field) {
    const { code, inner, nodes: own, place, isInCode } = field;
    if (typeof code[0] !== 'string' || !OURS.test(code[0])) {
      inner.forEach(choose);
      return;
    }
    for (const node of own) node.gone = field;
    (isInCode ? own[0] : place ?? own.at(-1)).slot = field;
  }

  walk(nodes);
  found.forEach(choose);
}

const textOf = (node) => (typeof node === 'string' ? node : node.start + node.children.map(textOf).join('') + node.end);

const isElement = (node) => typeof node !== 'string';
const GOES_DEEPER = new Set(['w:r', 'w:hyperlink', 'w:smartTag', 'w:sdt', 'w:sdtContent', 'w:fldSimple']), SAYS_NOTHING = new Set(['w:pPr', 'w:rPr', 'w:sdtPr', 'w:proofErr', 'w:lastRenderedPageBreak']);

/** The fields of a paragraph that has nothing else to read, or null. */
function onlyFieldsOf(paragraph) {
  const slots = new Set(), others = new Set();
  const isFree = (node) => {
    if (!isElement(node)) return !node.trim();
    if (node.slot && !node.slot.isInCode) slots.add(node.slot);
    if (node.gone) return others.add(node.gone);
    if (SAYS_NOTHING.has(node.name)) return !node.children.some((child) => child.name === 'w:sectPr');
    return node.name === 'w:t' ? node.children.every((text) => !text.trim()) : (!node.name || GOES_DEEPER.has(node.name)) && node.children.every(isFree);
  };
  if (!paragraph.children.every(isFree) || !(slots.size + others.size)) return null;
  return !slots.size || Array.from(slots).some(({ code: [start] }) => /^\s*(MERGEFIELD|IF)\b/i.test(start)) ? { slots: [...slots], others: [...others] } : null;
}

/**
 * @typedef {string|{field: Field, text?: string}|{line: Piece[], slots: Field[], others: Field[]}} Piece
 *   text: what stands there when the field has no result. Without it: where the result comes.
 *   line: a paragraph that is left out when nothing in it is filled in
 * @returns {Piece[]}
 */
export function templateOf(xml) {
  const nodes = parse(xml);
  findFields(nodes);
  let pieces;
  const add = (piece) => {
    if (typeof piece === 'string' && typeof pieces.at(-1) === 'string') pieces[pieces.length - 1] += piece;
    else pieces.push(piece);
  };
  const writeAll = (children) => children.forEach((node, i) => {
    const fields = node.name === 'w:p' && children.slice(i + 1).find(isElement)?.name === 'w:p' ? onlyFieldsOf(node) : null;
    if (!fields) return write(node);
    const around = pieces;
    pieces = [];
    write(node);
    around.push({ line: pieces, ...fields });
    pieces = around;
    return undefined;
  });
  const write = (node) => {
    if (!isElement(node)) return add(node);
    if (node.slot) add({ field: node.slot });
    if (node.gone) return add({ field: node.gone, text: textOf(node) });
    const tag = (text) => add(node.bare ? { field: node.bare, text } : text);
    tag(node.start);
    writeAll(node.children);
    return tag(node.end);
  };
  pieces = [];
  writeAll(nodes);
  return pieces;
}

export const hasFields = (template) => template.some((piece) => typeof piece !== 'string');

/** A text in a run: its lines and tabs are pieces of their own there. */
const inRun = (text) => text.split(/(\r?\n|\t)/).map((piece) => (piece === '\t' ? '<w:tab/>' : /^\r?\n$/.test(piece) ? '<w:br/>' : piece && `<w:t xml:space="preserve">${escape(piece)}</w:t>`)).join('');
const inCode = (text) => `<w:instrText xml:space="preserve">${escape(text.replace(/["\\]/g, '\\$&'))}</w:instrText>`;

/** @param {object} place  see resultOf() */
export function fill(template, place, results = new Map()) {
  const write = (piece) => {
    if (typeof piece === 'string') return piece;
    if (piece.line) {
      const line = fill(piece.line, place, results);
      return piece.slots.every((field) => results.get(field) === '') && piece.others.every((field) => results.get(field) !== null) ? '' : line;
    }
    const { field, text } = piece;
    if (!results.has(field)) results.set(field, resultOf(field.code, place));
    const result = results.get(field);
    if (result === null) return text ?? '';
    return text === undefined ? (field.isInCode ? inCode : inRun)(result) : '';
  };
  return template.map(write).join('');
}
