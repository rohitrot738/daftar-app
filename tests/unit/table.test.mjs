import assert from 'node:assert/strict';
import { test } from 'node:test';
import { inspectOwn } from '../../web/js/converter/parts.js';
import { rowsOfCsv, rowsOfPage, sheetOf } from '../../web/js/converter/table.js';
import { unzip } from '../support/office.mjs';

const plain = (rows) => rows.map((row) => row.map((cell) => cell?.text ?? cell ?? ''));

test('the separator is the one that makes columns of the lines', () => {
  assert.deepEqual(rowsOfCsv('नाम,राशि\nराम,"1,500.50"\n'), [['नाम', 'राशि'], ['राम', '1,500.50']]);
  assert.deepEqual(rowsOfCsv('नाम;राशि\r\nराम;1500,50\r\nश्याम;2,5'), [['नाम', 'राशि'], ['राम', '1500,50'], ['श्याम', '2,5']]);
  assert.deepEqual(rowsOfCsv('a, b\tc\nd\te, f, g'), [['a, b', 'c'], ['d', 'e, f, g']]);
  assert.deepEqual(rowsOfCsv('a|b|c\n1|2|3'), [['a', 'b', 'c'], ['1', '2', '3']]);
  assert.deepEqual(rowsOfCsv('sep=;\na,b;c'), [['a,b', 'c']]); // a line for Excel
  assert.deepEqual(rowsOfCsv('one\ntwo'), [['one'], ['two']]);
  assert.deepEqual(rowsOfCsv(''), []);
});

test('a separator, a line and a quote can stand between quotes', () => {
  assert.deepEqual(rowsOfCsv('"a,b","पहली\nदूसरी","he said ""hi"""\n"",x,5" pipe'), [['a,b', 'पहली\nदूसरी', 'he said "hi"'], ['', 'x', '5" pipe']]);
  assert.deepEqual(rowsOfCsv('a,"never ends\nb'), [['a', 'never ends\nb']]);
});

test('the tables of a web page', () => {
  const page = `<html><head><style>td {x: y}</style><title>no</title></head><body><!-- <td>no --><h1>Statement</h1>
    <table border="1"><tr><th colspan=2>खाता</th><th rowspan="2">Total &amp; more</th></tr>
    <TR><TD>1<br>2</TD><td>&#8377; 5&nbsp;x</td></TR><tr><td> a
      b <td>c</table>
    <table><tr><td style='mso-number-format:"\\@"'>007</td></tr></table>`;
  assert.deepEqual(plain(rowsOfPage(page)), [['खाता', '', 'Total & more'], ['1\n2', '₹ 5 x'], ['a b', 'c'], [], ['007']]);
  assert.equal(rowsOfPage(page)[4][0].isText, true);
});

test('of tables in tables each line comes once', () =>
  assert.deepEqual(plain(rowsOfPage('<table><tr><td>Bank<table><tr><td>1<td>2</table></td></tr><tr><td><table><tr><td>3</table></table>')), [['Bank'], ['1', '2'], ['3']]));

/** What is in the first line: [kind, value, the look of a number] */
function look(...cells) {
  const file = unzip(sheetOf([cells])), sheet = file.xml('xl/worksheets/sheet1.xml'), styles = file.xml('xl/styles.xml');
  const codes = new Map([...styles.matchAll(/<numFmt numFmtId="(\d+)" formatCode="(.*?)"/g)].map(([, id, code]) => [id, code]));
  const looks = [...styles.match(/<cellXfs.*?<\/cellXfs>/s)[0].matchAll(/<xf numFmtId="(\d+)"/g)].map(([, id]) => codes.get(id) ?? id);
  return [...sheet.matchAll(/<c r="\w+"(?: s="(\d+)")?(?: t="(\w+)")?>(?:<v>(.*?)<\/v>|<is><t xml:space="preserve">(.*?)<\/t><\/is>)<\/c>/gs)]
    .map(([, style = 0, kind, number, text]) => (kind === 'inlineStr' ? text : [Number(number), looks[style]]));
}

test('numbers become numbers, with the look that they had', () =>
  assert.deepEqual(look('12', '-3.50', '0.5', '1,500', '1,50,000.75', '₹1,500.00', '₹ 20', '12%', '7.25%'),
    [[12, '0'], [-3.5, '2'], [0.5, '0'], [1500, '3'], [150000.75, '4'], [1500, '&quot;₹&quot;#,##0.00'], [20, '&quot;₹&quot;#,##0'], [0.12, '9'], [0.0725, '10']]));

test('what only looks like a number stays as it is written', () => {
  const texts = ['00123456789', '1234567890123456', '+919876543210', '500,50', '1-2', '1.2.3', '12 Cr', '1E5', '-', '.', '0x10', 'NaN', '१२'];
  assert.deepEqual(look(...texts), texts);
  assert.deepEqual(look('="000123"', '=1+1', '=HYPERLINK("http://x")'), ['000123', '=1+1', '=HYPERLINK(&quot;http://x&quot;)']); // nothing in a table of others is worked out
});

test('dates have the day first, as here, unless the table shows that it is the month', () => {
  assert.deepEqual(look('25/12/2026', '01/02/2026', '5-3-26', '2026-12-25', '25-Dec-2026', '25/12/2026 14:30', '09:15'), [
    [46381, 'dd/mm/yyyy'], [46054, 'dd/mm/yyyy'], [46086, 'd\\-m\\-yy'], [46381, 'yyyy\\-mm\\-dd'], [46381, 'dd\\-mmm\\-yyyy'], [46381 + 14.5 / 24, 'dd/mm/yyyy hh:mm'], '09:15']);
  assert.deepEqual(look('12/25/2026', '01/02/2026').map(([day]) => day), [46381, 46024]);
  for (const text of ['31/02/2026', '25/13/2026', '25/12/1850', '10/11/12/13']) assert.deepEqual(look(text), [text]);
});

test('the sheet is a whole xlsx, with every letter and wide enough columns', () => {
  const bytes = sheetOf([['<b>&"\'', 'a\nb', '\u0000\u000bx\uffff'], [], [undefined, 'नाम '.repeat(6)]]);
  assert.equal(inspectOwn(bytes).type, 'cell');
  const xml = unzip(bytes).xml('xl/worksheets/sheet1.xml');
  assert.match(xml, /&lt;b&gt;&amp;/);
  assert.match(xml, /<t xml:space="preserve">x<\/t>/);
  assert.match(xml, /<c r="B3"/);
  const widths = [...xml.matchAll(/width="([\d.]+)"/g)].map(([, width]) => Number(width));
  assert.ok(widths[1] > 20 && widths[1] <= 60, String(widths));
  assert.equal(inspectOwn(sheetOf([])).type, 'cell');
});

test('a table that is larger than a sheet can be is not cut', () => {
  assert.throws(() => sheetOf([Array(16385).fill('x')]), { code: 'tooLarge' });
  assert.throws(() => sheetOf(Array(1048577).fill([])), { code: 'tooLarge' });
});
