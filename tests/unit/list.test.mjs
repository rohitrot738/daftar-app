// The list of people for letters: what is read of a workbook or of the table in a document (web/js/converter/list.js).
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { sheetsOf } from '../../web/js/converter/list.js';
import { documentOf } from '../../web/js/converter/plain-text.js';
import { packOffice } from '../../web/js/converter/office.js';
import { rowsOfCsv, sheetOf } from '../../web/js/converter/table.js';

const EXCEL = 'application/vnd.openxmlformats-officedocument.spreadsheetml', R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** @param {string[][]} sheets  [name, rows as XML, attributes] */
function workbook(sheets, { styles = '', shared = '', settings = '', prefix = '' } = {}) {
  const p = prefix && `${prefix}:`, xmlns = `xmlns${prefix && `:${prefix}`}="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`;
  const list = sheets.map(([name, , more = ''], i) => `<${p}sheet name="${name}" sheetId="${i + 5}" ${more} r:id="rId${i + 1}"/>`).join('');
  return packOffice('xl/workbook.xml', `${EXCEL}.sheet.main+xml`, `<${p}workbook ${xmlns} ${R}>${settings}<${p}sheets>${list}</${p}sheets></${p}workbook>`, [
    ...sheets.map(([, rows], i) => ['worksheet', `worksheets/sheet${i + 1}.xml`, `${EXCEL}.worksheet+xml`, `<${p}worksheet ${xmlns}><${p}sheetData>${rows}</${p}sheetData></${p}worksheet>`]),
    ['styles', 'styles.xml', `${EXCEL}.styles+xml`, `<styleSheet xmlns="x">${styles}</styleSheet>`],
    ...(shared && [['sharedStrings', 'sharedStrings.xml', `${EXCEL}.sharedStrings+xml`, `<sst xmlns="x">${shared}</sst>`]]),
  ]);
}

test('texts are read however they are kept', () => {
  const rows = '<row r="1"><c r="A1" t="s"><v>1</v></c><c r="C1" t="inlineStr"><is><t>शहर</t></is></c></row>'
    + '<row r="3"><c r="B3" t="str"><f>A1&amp;"!"</f><v>राम &amp; श्याम</v></c><c r="C3" t="s"><v>0</v></c></row>';
  const shared = '<si><r><rPr><b/></rPr><t>पट</t></r><r><t xml:space="preserve">ना </t></r><rPh sb="0" eb="1"><t>no</t></rPh></si><si><t>नाम</t></si>';
  assert.deepEqual(sheetsOf(workbook([['लोग', rows]], { shared })), [{ name: 'लोग', rows: [['नाम', '', 'शहर'], [], ['', 'राम & श्याम', 'पटना ']] }]);
});

test('numbers come with the way in which the sheet shows them', () => {
  const styles = '<numFmts count="1"><numFmt numFmtId="164" formatCode="[$₹-4009]#,##0.00&quot; only&quot;"/></numFmts><cellStyleXfs><xf numFmtId="9"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="14"/></cellXfs>';
  const rows = '<row><c><v>5</v></c><c s="1"><v>1.5e3</v></c><c s="2"><v>46086</v></c><c t="b"><v>1</v></c><c t="e"><v>#DIV/0!</v></c><c s="1"/><c s="1"><f>A1</f></c></row>';
  assert.deepEqual(sheetsOf(workbook([['a', rows]], { styles }))[0].rows, [[
    { value: 5, code: 0 }, { value: 1500, code: '[$₹-4009]#,##0.00" only"' }, { value: 46086, code: 14 }, 'TRUE', '#DIV/0!',
  ]]);
});

test('days are counted as in the other sheets when they begin in 1904', () => {
  const styles = '<numFmts><numFmt numFmtId="170" formatCode="d\\-mmm"/><numFmt numFmtId="171" formatCode="0&quot; days&quot;[Red]"/></numFmts><cellXfs><xf numFmtId="0"/><xf numFmtId="170"/><xf numFmtId="171"/></cellXfs>';
  const rows = '<row><c><v>1</v></c><c s="1"><v>1</v></c><c s="2"><v>1</v></c></row>';
  for (const [settings, day] of [['<workbookPr date1904="1"/>', 1463], ['<workbookPr date1904="0"/>', 1]])
    assert.deepEqual(sheetsOf(workbook([['a', rows]], { styles, settings }))[0].rows[0].map(({ value }) => value), [1, day, 1]);
});

test('every sheet that can be seen, in the order of the workbook', () => {
  const row = (text) => `<x:row><x:c t="inlineStr"><x:is><x:t>${text}</x:t></x:is></x:c></x:row>`;
  const sheets = sheetsOf(workbook([['A &amp; B', row('1')], ['hidden', row('2'), 'state="hidden"'], ['c', '']], { prefix: 'x' }));
  assert.deepEqual(sheets, [{ name: 'A & B', rows: [['1']] }, { name: 'c', rows: [] }]);
});

test('a csv file, once it is a workbook: an account number keeps its zeros', () => {
  const [{ rows }] = sheetsOf(sheetOf(rowsOfCsv('नाम,खाता,राशि,तारीख़\nराम,00123,"1,500.50",05/03/2026')));
  assert.deepEqual(rows, [['नाम', 'खाता', 'राशि', 'तारीख़'], ['राम', '00123', { value: 1500.5, code: 4 }, { value: 46086, code: 'dd/mm/yyyy' }]]);
});

test('the first table of a document is a list, too', () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', cell = (...lines) => `<w:tc><w:tcPr/>${lines.map((line) => `<w:p><w:r><w:t>${line}</w:t></w:r></w:p>`).join('')}</w:tc>`;
  const xml = `<w:document ${W}><w:body><w:p><w:r><w:t>ऊपर</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tr>${cell('नाम')}${cell('पता')}</w:tr><w:tr>${cell('राम &amp; Co')}${cell('गली 1', 'पटना')}</w:tr></w:tbl><w:tbl><w:tr>${cell('no')}</w:tr></w:tbl></w:body></w:document>`;
  const file = packOffice('word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', xml, []);
  assert.deepEqual(sheetsOf(file), [{ name: '', rows: [['नाम', 'पता'], ['राम & Co', 'गली 1\nपटना']] }]);
  assert.deepEqual(sheetsOf(documentOf('no table')), []);
});
