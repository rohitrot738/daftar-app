// Rules for looks as Excel writes them: what programs before Excel 2010 know stands in the sheet itself.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { putRules } from '../../web/js/converter/rules.js';
import { strToU8, zipSync } from '../../web/js/vendor/fflate.js';
import { unzip } from '../support/office.mjs';

const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
const EXTENSION = `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14}>`;
/** As the converter writes it. */
const rule = (cells, about, inside) => `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule ${about} id="{00B30087-0012-41D6-84CE-005A0027003E}">${inside}</x14:cfRule><xm:sqref>${cells}</xm:sqref></x14:conditionalFormatting>`;
const sheet = (rules, { before = '', after = '<pageMargins left="0.7"/>', more = '' } = {}) => `<worksheet xmlns="main"><sheetData><row r="1"/></sheetData>${before}${after}<extLst>${rules ? `${EXTENSION}<x14:conditionalFormattings>${rules}</x14:conditionalFormattings></ext>` : ''}${more}</extLst></worksheet>`;
const STYLES = '<styleSheet><cellStyles count="1"><cellStyle/></cellStyles><dxfs count="1"><dxf><font><b/></font></dxf></dxfs><tableStyles count="0"/></styleSheet>';
function put(sheets, styles = STYLES) {
  const { xml } = unzip(putRules(zipSync({ 'xl/styles.xml': strToU8(styles), ...Object.fromEntries(sheets.map((text, i) => [`xl/worksheets/sheet${i + 1}.xml`, strToU8(text)])) })));
  return { sheets: sheets.map((_, i) => xml(`xl/worksheets/sheet${i + 1}.xml`)), styles: xml('xl/styles.xml') };
}
const RED = '<x14:dxf><font><color rgb="FF9C0006"/></font></x14:dxf>', GREEN = '<x14:dxf><font><color rgb="FF006100"/></font></x14:dxf>';

test('a rule with a look stands in the sheet, and its look among the others of the file', () => {
  const { sheets: [xml], styles } = put([sheet(rule('A1:A3 C1', 'type="cellIs" priority="2" operator="greaterThan" stopIfTrue="1"', `<xm:f>B1&gt;"!"</xm:f>${RED}`), { before: '<mergeCells count="1"><mergeCell ref="F1:G1"/></mergeCells>' })]);
  assert.equal(xml, '<worksheet xmlns="main"><sheetData><row r="1"/></sheetData><mergeCells count="1"><mergeCell ref="F1:G1"/></mergeCells>'
    + '<conditionalFormatting sqref="A1:A3 C1"><cfRule type="cellIs" priority="2" operator="greaterThan" stopIfTrue="1" dxfId="1"><formula>B1&gt;"!"</formula></cfRule></conditionalFormatting>'
    + '<pageMargins left="0.7"/></worksheet>');
  assert.match(styles, /<dxfs count="2"><dxf><font><b\/><\/font><\/dxf><dxf><font><color rgb="FF9C0006"\/><\/font><\/dxf><\/dxfs><tableStyles/);
});

test('one look for several rules is there once, also in more than one sheet', () => {
  const [one, two] = [rule('A1', 'type="uniqueValues" priority="1"', RED), rule('B1', 'type="duplicateValues" priority="2"', GREEN)];
  const { sheets, styles } = put([sheet(one + two), sheet(two)], '<styleSheet><cellStyles/><dxfs count="0"></dxfs></styleSheet>');
  assert.deepEqual(sheets.map((xml) => [...xml.matchAll(/dxfId="(\d+)"/g)].map(([, id]) => id)), [['0', '1'], ['1']]);
  assert.equal(styles.match(/<dxf>/g).length, 2);
  assert.match(styles, /count="2"/);
});

test('a file without a list of such looks gets one, in its place', () => {
  const one = [sheet(rule('A1', 'type="uniqueValues" priority="1"', RED))], look = RED.replaceAll('x14:', '');
  assert.equal(put(one, '<styleSheet><cellXfs/><cellStyles/><tableStyles/></styleSheet>').styles, `<styleSheet><cellXfs/><cellStyles/><dxfs count="1">${look}</dxfs><tableStyles/></styleSheet>`);
  assert.equal(put(one, '<styleSheet><cellXfs/><cellStyles/><dxfs/></styleSheet>').styles, `<styleSheet><cellXfs/><cellStyles/><dxfs count="1">${look}</dxfs></styleSheet>`);
  assert.equal(put(one, '<styleSheet><cellXfs/><extLst/></styleSheet>').styles, `<styleSheet><cellXfs/><dxfs count="1">${look}</dxfs><extLst/></styleSheet>`);
});

test('what a sheet cannot say itself stays beside it: cells of other sheets, new signs, other extensions', () => {
  const stay = rule('A1', 'type="expression" priority="1"', `<xm:f>A1&gt;'दूसरी'!B1</xm:f>${RED}`) + rule('A1', 'type="iconSet" priority="2"', '<x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo></x14:iconSet>');
  const sparklines = '<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups/></ext>';
  const xml = sheet(stay, { more: sparklines });
  assert.deepEqual(put([xml]), { sheets: [xml], styles: STYLES });
  assert.equal(put([sheet(rule('A1', 'type="uniqueValues" priority="1"', RED), { more: sparklines })]).sheets[0].match(/<extLst>.*/)[0], `<extLst>${sparklines}</extLst></worksheet>`);
  assert.equal(put([sheet(stay + rule('A1', 'type="uniqueValues" priority="1"', RED))]).sheets[0].match(/<extLst>.*/)[0], sheet(stay).match(/<extLst>.*/)[0]);
});

test('bars are in the sheet as simple ones, and beside it with all that newer programs draw', () => {
  const bar = (limits) => rule('A1:A3', 'type="dataBar" priority="4"', `<x14:dataBar maxLength="100" minLength="0" showValue="0" gradient="0">${limits}<x14:fillColor rgb="FF63C384"/><x14:axisColor indexed="64"/></x14:dataBar>`);
  const { sheets: [xml] } = put([sheet(bar('<x14:cfvo type="autoMin"></x14:cfvo><x14:cfvo type="num"><xm:f>$B$1</xm:f></x14:cfvo>'), { after: '<conditionalFormatting sqref="C1"><cfRule type="colorScale" priority="1"/></conditionalFormatting><dataValidations/><pageMargins/>' })]);
  const id = '{00B30087-0012-41D6-84CE-005A0027003E}';
  assert.ok(xml.includes('</conditionalFormatting><conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="4"><dataBar maxLength="100" minLength="0" showValue="0"><cfvo type="min"/><cfvo type="num" val="$B$1"/><color rgb="FF63C384"/></dataBar>'
    + `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" ${X14}><x14:id>${id}</x14:id></ext></extLst></cfRule></conditionalFormatting><dataValidations/><pageMargins/>`), xml);
  assert.ok(xml.includes(`<x14:cfRule type="dataBar" id="${id}"><x14:dataBar maxLength="100" minLength="0" showValue="0" gradient="0"><x14:cfvo type="autoMin"></x14:cfvo><x14:cfvo type="num"><xm:f>$B$1</xm:f></x14:cfvo><x14:axisColor indexed="64"/></x14:dataBar></x14:cfRule>`), xml);
});

test('a file without such rules is not touched', () => {
  const bytes = zipSync({ 'xl/styles.xml': strToU8(STYLES), 'xl/worksheets/sheet1.xml': strToU8(sheet('')) });
  assert.equal(putRules(bytes), bytes);
});

const CHECKS = `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" ${X14}>`;
/** What may be typed in a cell, as the converter writes it. */
const check = (cells, about, ...formulas) => `<x14:dataValidation xr:uid="{00890075-00CB-43CE-BD7D-00CB00DA002C}" ${about}>${formulas.map((formula, i) => `<x14:formula${i + 1}><xm:f>${formula}</xm:f></x14:formula${i + 1}>`).join('')}<xm:sqref>${cells}</xm:sqref></x14:dataValidation>`;
const checks = (...all) => `${CHECKS}<x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="${all.length}" disablePrompts="0">${all.join('')}</x14:dataValidations></ext>`;

test('what may be typed in a cell is said in the sheet itself, where every program looks', () => {
  const more = checks(check('B2:B5 D1', 'type="whole" operator="between" errorTitle="&quot;क&quot; &amp; ख" showErrorMessage="1"', '1', 'A1&lt;&gt;"!"'), check('C1', 'type="list"', '&quot;हाँ,नहीं!&quot;'));
  assert.deepEqual(put([sheet('', { more, before: '<mergeCells/>', after: '<conditionalFormatting/><hyperlinks/><pageMargins/>' })]), {
    sheets: ['<worksheet xmlns="main"><sheetData><row r="1"/></sheetData><mergeCells/><conditionalFormatting/><dataValidations count="2" disablePrompts="0">'
      + '<dataValidation type="whole" operator="between" errorTitle="&quot;क&quot; &amp; ख" showErrorMessage="1" sqref="B2:B5 D1"><formula1>1</formula1><formula2>A1&lt;&gt;"!"</formula2></dataValidation>'
      + '<dataValidation type="list" sqref="C1"><formula1>&quot;हाँ,नहीं!&quot;</formula1></dataValidation></dataValidations><hyperlinks/><pageMargins/></worksheet>'],
    styles: STYLES,
  });
});

test('they stand with those that are in the sheet already, and one that asks another sheet stays beside it', () => {
  const far = check('E1', 'type="decimal"', "'दूसरी'!A1", '9'), known = '<dataValidation type="list" sqref="A1"><formula1>Sheet2!A1:A3</formula1></dataValidation>';
  const [xml] = put([sheet('', { after: `<dataValidations count="1" xWindow="5">${known}</dataValidations><pageMargins/>`, more: checks(far, check('C1', 'type="date"', '46000')) })]).sheets;
  assert.equal(xml, `<worksheet xmlns="main"><sheetData><row r="1"/></sheetData><dataValidations count="2" xWindow="5">${known}<dataValidation type="date" sqref="C1"><formula1>46000</formula1></dataValidation></dataValidations><pageMargins/>`
    + `<extLst>${checks(far)}</extLst></worksheet>`);
});

test('looks and what may be typed come back together', () => {
  const [xml] = put([sheet(rule('A1', 'type="uniqueValues" priority="1"', RED), { more: checks(check('C1', 'type="date"', '46000')) })]).sheets;
  assert.equal(xml, '<worksheet xmlns="main"><sheetData><row r="1"/></sheetData><conditionalFormatting sqref="A1"><cfRule type="uniqueValues" priority="1" dxfId="1"></cfRule></conditionalFormatting>'
    + '<dataValidations count="1" disablePrompts="0"><dataValidation type="date" sqref="C1"><formula1>46000</formula1></dataValidation></dataValidations><pageMargins left="0.7"/></worksheet>');
});
