// The engine never sees the font files' names. It reads AllFonts.js, so these tests read
// it the way sdkjs does (common/libfont/map.js, character.js and Drawings/Externals.js).
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, before, test } from 'node:test';
import { runInNewContext } from 'node:vm';

const SOURCES = 'fonts/src';
const MASK = [0xa0, 0x66, 0xd6, 0x20, 0x14, 0x96, 0x47, 0xfa, 0x95, 0x69, 0xb8, 0x50, 0xb0, 0x41, 0x49, 0x48];

let out, list, selection;

before(() => {
  out = mkdtempSync(join(tmpdir(), 'daftar-fonts-'));
  execFileSync('python3', ['fonts/make_fonts.py', SOURCES, out]);
  list = {};
  runInNewContext(readFileSync(join(out, 'AllFonts.js'), 'utf8'), { window: list });
  selection = readSelection(list.g_fonts_selection_bin);
});

after(() => rmSync(out, { recursive: true, force: true }));

function readSelection(base64) {
  const data = Buffer.from(base64, 'base64');
  let at = 0;
  const number = () => (at += 4, data.readInt32LE(at - 4));
  const text = () => { const length = number(); return (at += length, data.toString('utf8', at - length, at)); };
  return Array.from({ length: number() }, () => {
    const end = at + number();
    const font = { name: text(), otherNames: Array.from({ length: number() }, text), file: text() };
    number(); // index inside a font collection
    Object.assign(font, { italic: number() === 1, bold: number() === 1 });
    at = end;
    return font;
  });
}

function familyOfCharacter(character) {
  const code = character.codePointAt(0), ranges = list.__fonts_ranges;
  for (let i = 0; i < ranges.length; i += 3)
    if (ranges[i] <= code && code <= ranges[i + 1]) return list.__fonts_infos[ranges[i + 2]][0];
}

function served(id) {
  const data = readFileSync(join(out, id));
  for (let i = 0; i < 32; i++) data[i] ^= MASK[i % 16];
  return data;
}

for (const [asked, shown] of [
  ['Calibri', 'Carlito'],
  ['Cambria', 'Caladea'],
  ['Cambria Math', 'STIX Two Math'],
  ['Arial', 'Liberation Sans'],
  ['Times New Roman', 'Liberation Serif'],
  ['Courier New', 'Liberation Mono'],
  ['Mangal', 'Noto Sans Devanagari'],
  ['Nirmala UI', 'Noto Sans Devanagari'],
  ['Aparajita', 'Noto Serif Devanagari'],
  ['Kokila', 'Noto Serif Devanagari'],
]) {
  test(`${asked} is shown with ${shown}`, () => {
    const answering = selection.filter((font) => font.name === asked || font.otherNames.includes(asked));
    assert.deepEqual([...new Set(answering.map((font) => font.name))], [shown]);
  });
}

test('each style of a family leads to its own file', () => {
  const [, regular, , italic, , bold, , boldItalic] = list.__fonts_infos.find(([name]) => name === 'Carlito');
  const files = [regular, italic, bold, boldItalic].map((index) => served(list.__fonts_files[index]));
  const expected = ['Regular', 'Italic', 'Bold', 'BoldItalic'].map((style) => readFileSync(`${SOURCES}/Carlito-${style}.ttf`));
  assert.ok(files.every((file, i) => file.equals(expected[i])));
});

test('a family without italics says so', () => {
  const info = list.__fonts_infos.find(([name]) => name === 'Noto Sans Devanagari');
  assert.deepEqual([info[3], info[7]], [-1, -1]);
});

test('bold and italic are marked in the selection list', () => {
  const styles = selection.filter((font) => font.name === 'Caladea').map((font) => `${font.bold}/${font.italic}`);
  assert.deepEqual(styles.sort(), ['false/false', 'false/true', 'true/false', 'true/true']);
});

test('Hindi letters come from a Devanagari font', () => assert.equal(familyOfCharacter('क'), 'Noto Sans Devanagari'));
// U+1D465, the slanted x of an equation. It is a sign of its own, and few fonts have it.
test('the letters of equations have a font', () => assert.equal(familyOfCharacter('\u{1d465}'), 'STIX Two Math'));
test('the rupee sign has a font', () => assert.ok(familyOfCharacter('₹')));
test('list bullets have their symbol font', () => assert.ok(list.__fonts_infos.some(([name]) => name === 'OpenSymbol')));

test('every font comes with its licence', () => {
  const licences = readdirSync('fonts/licenses').map((file) => file.replace(/\.txt$/, ''));
  assert.deepEqual(readdirSync(SOURCES).filter((file) => !licences.some((name) => file.startsWith(name))), []);
});
