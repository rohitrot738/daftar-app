// What a field of a letter becomes for one person (web/js/converter/letter-fields.js).
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { codeText, fieldNames, listOf, resultOf } from '../../web/js/converter/letter-fields.js';

const RAM = { नाम: { text: 'राम' }, city: { text: 'New Delhi' }, sex: { text: 'M' }, amount: { text: '₹1,25,000.5', number: 125000.5 }, born: { text: '05/03/2026', number: 46086 }, first_name: { text: 'Ram' }, empty: { text: '' } };

/** What the field does for the third of ten people, who is the second one that gets a letter. */
function become(code, person = RAM) {
  const did = [], place = { person, record: 3, sequence: 2, next: () => did.push('next'), skip: () => did.push('skip') };
  const text = resultOf(code, place);
  return did.length ? [text, ...did] : text;
}

test('a field has what stands in its column', () => {
  assert.equal(become([' MERGEFIELD नाम ']), 'राम');
  assert.equal(become(['MERGEFIELD "First Name" \\* MERGEFORMAT']), 'Ram'); // Word writes the same column as First_Name
  assert.equal(become(['mergefield First_Name']), 'Ram');
  assert.equal(become(['MERGEFIELD CITY']), 'New Delhi');
  assert.equal(become(['MERGEFIELD unknown']), null);
});

test('text around it is only there when it is not empty', () => {
  assert.equal(become(['MERGEFIELD city \\b "शहर: " \\f "।"']), 'शहर: New Delhi।');
  assert.equal(become(['MERGEFIELD empty \\b "शहर: " \\f "।"']), '');
});

test('letters, numbers and dates are written as the field says', () => {
  assert.equal(become(['MERGEFIELD city \\* Upper']), 'NEW DELHI');
  assert.equal(become(['MERGEFIELD city \\* lower']), 'new delhi');
  assert.equal(become(['MERGEFIELD "First Name" \\* Upper \\* MERGEFORMAT']), 'RAM');
  assert.equal(become(['MERGEFIELD city \\* FirstCap'], { city: { text: 'new delhi' } }), 'New delhi');
  assert.equal(become(['MERGEFIELD city \\* caps'], { city: { text: 'new delhi' } }), 'New Delhi');
  assert.equal(become(['MERGEFIELD amount \\# "#,##0.00"']), '1,25,000.50');
  assert.equal(become(['MERGEFIELD amount \\# "₹ 0"']), '₹ 125001');
  assert.equal(become(['MERGEFIELD amount \\# 0.0']), '125000.5');
  assert.equal(become(['MERGEFIELD city \\# "0.00"']), 'New Delhi'); // it is no number
  assert.equal(become(['MERGEFIELD born \\@ "dd-MM-yyyy"']), '05-03-2026');
  assert.equal(become(['MERGEFIELD born \\@ "d MMMM yy, dddd"']), '5 March 26, Thursday');
  assert.equal(become(['MERGEFIELD city \\@ "d MMMM"']), 'New Delhi');
});

test('one text or the other, by what is in a column', () => {
  const about = (text) => become(['IF ', ['MERGEFIELD sex'], ` ${text} "श्री" "श्रीमती"`]);
  assert.equal(about('= "M"'), 'श्री');
  assert.equal(about('= "F"'), 'श्रीमती');
  assert.equal(about('<> F'), 'श्री');
  assert.equal(about('= "?"'), 'श्री');
  assert.equal(about('= "M*"'), 'श्री');
  assert.equal(become(['IF ', ['MERGEFIELD amount'], ' > 100000 "बड़ी" "छोटी"']), 'बड़ी'); // as numbers: "1,25,000.5" is less than "100000" as a text
  assert.equal(become(['IF ', ['MERGEFIELD amount'], ' <= 9 "a" "b"']), 'b');
  assert.equal(become(['IF ', ['MERGEFIELD empty'], ' = "" "ख़ाली" "भरा"']), 'ख़ाली');
  assert.equal(become(['IF ', ['MERGEFIELD empty'], ' <> "" "', ['MERGEFIELD empty'], '"']), '');
  assert.equal(become(['IF "', ['MERGEFIELD sex'], '" = "M" "Mr \\"', ['MERGEFIELD "First Name"'], '\\"" “no”']), 'Mr "Ram"');
  assert.equal(become(['IF ', ['MERGEFIELD unknown'], ' = "M" "a" "b"']), null);
});

test('the number of the person, and the next one on the same page', () => {
  assert.equal(become(['MERGEREC']), '3');
  assert.equal(become(['MERGESEQ \\* MERGEFORMAT']), '2');
  assert.deepEqual(become([' NEXT ']), ['', 'next']);
  assert.deepEqual(become(['NEXTIF ', ['MERGEFIELD sex'], ' = "M"']), ['', 'next']);
  assert.equal(become(['NEXTIF ', ['MERGEFIELD sex'], ' = "F"']), '');
  assert.deepEqual(become(['SKIPIF ', ['MERGEFIELD sex'], ' = "M"']), ['', 'skip']);
});

test('other fields are left as they are', () => {
  for (const code of [['PAGE'], ['DATE \\@ "d"'], ['IF ', ['PAGE'], ' = 1 "a" "b"'], ['IF 1 = 1 "a" "b"'], ['TOC \\o'], ['']]) assert.equal(become(code), null);
});

test('the columns that a letter asks for', () => {
  assert.deepEqual(fieldNames(['IF ', ['MERGEFIELD "First Name" \\* Upper'], ' = "" "" "', ['MERGEFIELD शहर'], '"']), ['First Name', 'शहर']);
  assert.deepEqual(fieldNames(['PAGE']), []);
  assert.equal(codeText(['IF ', ['MERGEFIELD sex'], ' = 1']), 'IF {MERGEFIELD sex} = 1');
});

test('the list has a name for each column, and only lines with something in them', () => {
  const show = ({ value, code }) => `${value}/${code}`;
  const { names, people } = listOf([[], ['', '', ''], ['नाम', '', 'पता', 'नाम', ''], ['राम', 'x', { value: 5, code: 2 }], ['', ' ', ''], ['श्याम', '', '', 'y']], show);
  assert.deepEqual(names, ['नाम', 'B', 'पता', 'नाम 2']); // an empty column at the end is none
  assert.deepEqual(people, [
    { नाम: { text: 'राम' }, b: { text: 'x' }, पता: { text: '5/2', number: 5 }, नाम_2: { text: '' } },
    { नाम: { text: 'श्याम' }, b: { text: '' }, पता: { text: '' }, नाम_2: { text: 'y' } },
  ]);
  assert.deepEqual(listOf([], show), { names: [], people: [] });
});
