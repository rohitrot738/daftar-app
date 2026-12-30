// The text above and below the pages of a sheet: the codes in the file, and what a person sees and writes.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { FIELDS, dress, lookOf, readWords, retype, shownOf, writeWords } from '../../web/js/editor/page-words.js';

const NAMES = { page: 'पन्ना', pages: 'कुल पन्ने', date: 'तारीख़', time: 'समय', file: 'फ़ाइल', sheet: 'शीट', folder: 'फ़ोल्डर', picture: 'तस्वीर' };
const shown = (raw) => Object.values(readWords(raw)).map((items) => shownOf(items, NAMES));
/** What comes of the text in the middle after a change. */
const middle = (change, raw = '') => writeWords({ left: [], middle: change(readWords(raw).middle), right: [] });
const typed = (text, raw) => middle((items) => retype(items, text, NAMES), raw);
const dressed = (look, raw) => middle((items) => dress(items, look), raw);

test('the three parts, in any order, and those that come twice', () => {
  assert.deepEqual(shown('&Lleft&Cmiddle&Rright'), ['left', 'middle', 'right']);
  assert.deepEqual(shown('no sign'), ['', 'no sign', '']);
  assert.deepEqual(shown('&Rone&Ltwo&R three'), ['two', '', 'one three']);
  assert.deepEqual(shown(null), ['', '', '']);
});

test('what the app fills in stands in brackets', () => {
  assert.deepEqual(shown('&LPage &P of &N&C&A&R&D &T'), ['Page [पन्ना] of [कुल पन्ने]', '[शीट]', '[तारीख़] [समय]']);
  assert.deepEqual(shown('&Z&F &G'), ['', '[फ़ोल्डर][फ़ाइल] [तस्वीर]', '']);
  assert.deepEqual(shown('R&&D &P+1'), ['', 'R&D [पन्ना]+1', '']);
  assert.deepEqual(Object.keys(FIELDS), Object.keys(NAMES));
});

test('what is written becomes codes', () => {
  assert.equal(typed('Page [पन्ना] / [कुल पन्ने]'), '&CPage &P / &N');
  assert.equal(typed('राम & श्याम [कुछ]'), '&Cराम && श्याम [कुछ]');
  assert.equal(typed(''), '');
  assert.equal(typed('एक\nदो'), '&Cएक\nदो');
  assert.equal(writeWords({ left: retype([], 'क', NAMES), middle: [], right: retype([], '[तारीख़]', NAMES) }), '&Lक&R&D');
});

test('the looks: read, changed, and written again', () => {
  const { left, middle, right } = readWords('&L&"Arial,Bold Italic"&14A&"-,Regular"B&C&KFF0000&Ered&E no&R&B&U&S&Xx');
  assert.deepEqual(left.map(({ look }) => look), [{ font: 'Arial', bold: true, italic: true, size: 14 }, { size: 14 }]);
  assert.deepEqual([middle[0].look, middle.at(-1).look], [{ colour: 'FF0000', double: true }, { colour: 'FF0000' }]);
  assert.deepEqual(right[0].look, { bold: true, underline: true, strike: true, high: true });
  assert.equal(dressed({ bold: true }, 'Total'), '&C&"-,Bold"Total');
  assert.equal(dressed({ font: 'Mangal', size: 14, colour: '0070C0', underline: true, italic: true }, 'योग'), '&C&14&K0070C0&U&"Mangal,Italic"योग');
  assert.equal(dressed({ bold: false }, '&"-,Bold"A&"Arial,Bold"B'), '&CA&"Arial,Regular"B');
  assert.equal(dressed({ size: undefined }, '&14A'), '&CA');
});

test('a look ends where it ended before', () => {
  for (const raw of ['&C&"-,Bold"A&"-,Regular"B', '&C&UA&UB', '&C&XA&X&YB', '&C&14A&11B', '&L&KFF0000A&K000000B', '&C&K01+049A', '&C&OA&O&HB'])
    assert.equal(writeWords(readWords(raw)), raw);
  // there is no code for "as usual"
  assert.equal(writeWords(readWords('&L&14A&LB'), 11), '&L&14A&11B');
  assert.equal(writeWords(readWords('&L&KFF0000A&LB')), '&L&KFF0000A&K000000B');
});

test('a number after the size does not become a part of it', () => {
  assert.equal(dressed({ size: 14 }, '2027'), '&C&14&"-,Regular"2027');
  assert.equal(dressed({ size: 14, bold: true }, '2027'), '&C&14&"-,Bold"2027');
  assert.deepEqual(shown('&14 2027'), ['', ' 2027', '']);
  assert.equal(writeWords(readWords('&14 2027')), '&C&14 2027');
});

test('new words look like those beside them, and the rest keeps its looks', () => {
  const raw = '&"-,Bold"AB&"-,Regular"CD';
  assert.equal(typed('ABxCD', raw), '&C&"-,Bold"ABx&"-,Regular"CD');
  assert.equal(typed('ABCDx', raw), '&C&"-,Bold"AB&"-,Regular"CDx');
  assert.equal(typed('xABCD', raw), '&C&"-,Bold"xAB&"-,Regular"CD');
  assert.equal(typed('AD', raw), '&C&"-,Bold"A&"-,Regular"D');
  assert.equal(typed('[पन्ना]', raw), '&C&"-,Bold"&P');
});

test('the look that all of it has', () => {
  assert.deepEqual(lookOf(readWords('&"-,Bold"&14AB').middle), { bold: true, size: 14 });
  assert.deepEqual(lookOf(readWords('&"-,Bold"&14A&"-,Regular"B').middle), { size: 14 });
  assert.deepEqual(lookOf([]), {});
});

test('codes that break off, or are unknown, do no harm', () => {
  for (const raw of ['&', '&K12', '&"Arial', '&14', '&"Arial,Bold', '&Q?', '&L&C&R']) assert.doesNotThrow(() => writeWords(readWords(raw)), raw);
  assert.deepEqual(shown('&LA&'), ['A', '', '']);
});
