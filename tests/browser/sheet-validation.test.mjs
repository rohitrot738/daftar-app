// What may be written in a cell: rules for numbers, days and lists, the words beside the cell, and what happens when something else is typed. The rules are read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, dialog, enter, fill, inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { boxOf, cellAt, choose, chosen, fillIn, inFile, isOff, isOn, look, pick, pull, saved, undo, write } from '../support/menu-cell.mjs';

oneEditor('cell');

/** The rules in the saved file: {type, operator, sqref …, first, second}. */
async function rules() {
  const read = (text) => text?.replaceAll('&quot;', '"').replaceAll('&apos;', "'").replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&#xA;', '\n').replaceAll('&amp;', '&');
  return [...(await saved()).matchAll(/<dataValidation\s([^>]*?)(?:\/>|>(.*?)<\/dataValidation>)/gs)].map(([, tag, inside = '']) => {
    const rule = Object.fromEntries([...tag.matchAll(/([\w:]+)="([^"]*)"/g)].map(([, name, value]) => [name, read(value)]));
    for (const [name, part] of [['first', 'formula1'], ['second', 'formula2']]) {
      const value = inside.match(new RegExp(`<${part}>(.*?)</${part}>`, 's'));
      if (value) rule[name] = read(value[1]);
    }
    return rule;
  });
}
/** Types into a cell and says that it is done. */
async function type(cell, text) {
  await choose(cell);
  await page.locator('#formula').tap();
  await page.locator('#formula').fill(text);
  await button('ठीक है').tap();
  await phone.wait(200);
}
const answer = (name) => dialog().getByRole('button', { name, exact: true }).tap();
const answers = () => dialog().getByRole('button').allInnerTexts();
const isEditing = () => page.evaluate(() => document.documentElement.dataset.editing === 'true');
const notes = () => page.locator('#menu .note').allInnerTexts();
const words = () => page.locator('#holder .cell-words');
const listed = () => page.locator('#menu .parts [data-tool^="value-"]').allInnerTexts();
/** Opens the page for these cells. */
async function page_(cells, kind) {
  await choose(cells);
  if (!await page.locator('#menu').isVisible()) await openMenu('data');
  await use('check');
  if (kind) await pick('checkKind', `checkKind-${kind}`);
}
/** A rule made in one go. fields: what is written where */
async function rule(cells, kind, fields = {}, { is } = {}) {
  await page_(cells, kind);
  if (is) await pick('checkIs', `checkIs-${is}`);
  for (const [id, text] of Object.entries(fields)) await fill(id, text);
  await use('checkMake');
}

// ---- numbers ----

test('a whole number between two others: what fits is taken, what does not is refused', async () => {
  await write('data');
  await rule('B2:B5', 'whole', { checkFirst: '1', checkSecond: '10' });
  assert.equal(await inMenu('check').isVisible(), true, 'back in the menu');
  await type('B2', '7');
  assert.equal(await dialog().count(), 0);
  await type('B3', '70');
  assert.match(await dialog().innerText(), /यहाँ यह नहीं लिख सकते/);
  assert.match(await dialog().innerText(), /पूरी संख्या.*1 से 10 तक/s);
  assert.deepEqual(await answers(), ['बदलाव छोड़ें', 'फिर से लिखें']);
  await answer('बदलाव छोड़ें');
  await phone.wait(150);
  assert.equal(await isEditing(), false);
  await type('B4', '2.5');
  await answer('बदलाव छोड़ें');
  const { B2, B3, B4 } = await inFile();
  assert.deepEqual([B2, B3, B4], [7, undefined, undefined]);
  const [one, ...more] = await rules();
  assert.deepEqual(more, []);
  assert.deepEqual([one.type, one.sqref, one.first, one.second], ['whole', 'B2:B5', '1', '10']);
  assert.deepEqual([one.allowBlank, one.showErrorMessage], ['1', '1']);
});

test('somebody who wants to write it again has the letters still there', async () => {
  await write('data');
  await rule('B2', 'whole', { checkFirst: '1', checkSecond: '10' });
  await type('B2', '70');
  await answer('फिर से लिखें');
  await phone.wait(150);
  assert.equal(await isEditing(), true);
  assert.equal(await page.locator('#formula').inputValue(), '70');
  await page.locator('#formula').fill('8');
  await button('ठीक है').tap();
  assert.equal((await inFile()).B2, 8);
});

for (const [is, operator, fits, not] of [['outside', 'notBetween', '30', '15'], ['is', 'equal', '10', '11'], ['isNot', 'notEqual', '11', '10'], ['more', 'greaterThan', '10.5', '10'], ['atLeast', 'greaterThanOrEqual', '10', '9.5'], ['less', 'lessThan', '9', '10'], ['atMost', 'lessThanOrEqual', '10', '10.5']]) {
  test(`a number and "${operator}"`, async () => {
    await write('data');
    await rule('B2', 'decimal', { checkFirst: '10', ...(is === 'outside' && { checkSecond: '20' }) }, { is });
    await type('B2', not);
    await answer('बदलाव छोड़ें');
    await type('B2', fits);
    assert.equal((await inFile()).B2, Number(fits));
    const [one] = await rules();
    assert.deepEqual([one.type, one.operator, one.first, one.second], ['decimal', operator, '10', is === 'outside' ? '20' : undefined]);
  });
}

test('the limits can be cells, and those stay the same for all rows', async () => {
  await write('data', { D1: '5\n50' });
  await rule('B2:B5', 'whole', { checkFirst: 'D1', checkSecond: 'd2' });
  await type('B5', '60');
  await answer('बदलाव छोड़ें');
  await type('B5', '20');
  await type('D1', '30');
  await type('B4', '20');
  await answer('बदलाव छोड़ें');
  const [one] = await rules();
  assert.deepEqual([one.first, one.second], ['$D$1', '$D$2']);
  await page_('B4');
  assert.deepEqual([await valueOf('checkFirst'), await valueOf('checkSecond')], ['D1', 'D2']);
});

test('a formula as a limit goes along from row to row', async () => {
  await write('data', { A2: '5\n50\n500' });
  await rule('B2:B4', 'whole', { checkFirst: '=A2' }, { is: 'atMost' });
  await type('B3', '40');
  await type('B4', '400');
  await type('B2', '40');
  await answer('बदलाव छोड़ें');
  const { B2, B3, B4 } = await inFile();
  assert.deepEqual([B2, B3, B4], [undefined, 40, 400]);
  assert.equal((await rules())[0].first, 'A2');
  await page_('B4');
  assert.equal(await valueOf('checkFirst'), '=A4', 'as it reads from the chosen cell');
});

test('what is missing or wrong in a rule is said, and nothing is made', async () => {
  await write('data', { D1: 'आम' });
  await page_('B2', 'whole');
  await use('checkMake');
  await message('संख्या लिखें');
  await fill('checkFirst', '10');
  await fill('checkSecond', '1');
  await use('checkMake');
  await message('पहला मान दूसरे से बड़ा है');
  await fill('checkSecond', 'abc');
  await use('checkMake');
  await message('संख्या लिखें');
  await fill('checkSecond', '=SUM(');
  await use('checkMake');
  await message('फ़ॉर्मूले में गलती है');
  await fill('checkSecond', 'D1');
  await use('checkMake');
  await message('संख्या लिखें');
  assert.equal(await inMenu('checkMake').isVisible(), true, 'the page stays');
  assert.deepEqual(await rules(), []);
});

// ---- days, times, lengths ----

test('a day from a calendar', async () => {
  await write('data');
  await rule('B2', 'date', { checkFirst: '2026-01-05', checkSecond: '2026-12-31' });
  await type('B2', '4/1/2026');
  assert.match(await dialog().innerText(), /तारीख़/);
  await answer('बदलाव छोड़ें');
  await type('B2', '31/12/2026');
  assert.equal(await dialog().count(), 0);
  const [one] = await rules();
  assert.deepEqual([one.type, one.first, one.second], ['date', '46027', '46387']);
  await page_('B2');
  assert.deepEqual([await valueOf('checkFirst'), await valueOf('checkSecond')], ['2026-01-05', '2026-12-31']);
});

test('a day can also come from a cell or a formula', async () => {
  await write('data', { D1: '5/1/2026' });
  await page_('B2', 'date');
  await use('checkByCells');
  await pick('checkIs', 'checkIs-atLeast');
  await fill('checkFirst', 'D1');
  await use('checkMake');
  await type('B2', '4/1/2026');
  await answer('बदलाव छोड़ें');
  await type('B2', '6/1/2026');
  assert.equal(await dialog().count(), 0);
  assert.equal((await rules())[0].first, '$D$1');
  await page_('B2');
  assert.equal(await isOn('checkByCells'), true);
  assert.equal(await valueOf('checkFirst'), 'D1');
});

test('a time', async () => {
  await write('data');
  await rule('B2', 'time', { checkFirst: '09:30', checkSecond: '18:00' });
  await type('B2', '8:15');
  assert.match(await dialog().innerText(), /9:30.*18:00/s);
  await answer('बदलाव छोड़ें');
  await type('B2', '10:15');
  assert.equal(await dialog().count(), 0);
  const [one] = await rules();
  assert.equal(one.type, 'time');
  assert.ok(Math.abs(one.first - 9.5 / 24) < 1e-9 && Number(one.second) === 0.75, `${one.first} ${one.second}`);
  await page_('B2');
  assert.deepEqual([await valueOf('checkFirst'), await valueOf('checkSecond')], ['09:30', '18:00']);
});

test('so many letters and not more', async () => {
  await write('data');
  await rule('B2', 'length', { checkFirst: '10' }, { is: 'is' });
  await type('B2', '98765');
  await answer('बदलाव छोड़ें');
  await type('B2', '9876543210');
  assert.equal(await dialog().count(), 0);
  assert.equal((await rules())[0].type, 'textLength');
});

// ---- lists ----

test('a list of words: a finger on the arrow beside the cell opens it, and a tap writes the word', async () => {
  await write('data');
  await rule('B2:B4', 'list', { checkItems: 'आम\nकेला\n\n सेब "लाल" ' });
  const [one] = await rules();
  assert.deepEqual([one.type, one.first], ['list', '"आम,केला,सेब ""लाल"""']);
  await button('मेनू बंद करें').tap();
  await choose('B3');
  const [, , right, bottom] = await boxOf(1, 2);
  await phone.tap(right + 9, bottom - 9);
  await phone.wait(300);
  assert.deepEqual(await listed(), ['आम', 'केला', 'सेब "लाल"']);
  await use('value-2');
  assert.equal(await page.locator('#menu').isVisible(), false);
  assert.equal(await chosen(), 'B3');
  assert.equal((await inFile()).B3, 'सेब "लाल"');
});

test('what is not in the list is refused, and a percentage in it is known', async () => {
  await write('data');
  await rule('B2', 'list', { checkItems: '5%\n10%' });
  await type('B2', '7%');
  assert.match(await dialog().innerText(), /सूची में से/);
  await answer('बदलाव छोड़ें');
  await type('B2', '10%');
  assert.equal(await dialog().count(), 0);
  assert.equal((await inFile()).B2, 0.1);
});

test('a list from cells of another sheet: what is added there is offered at once', async () => {
  await write('data', { D1: 'आम\nकेला\nआम\n\nसेब' });
  await page_('B2', 'list');
  await pick('checkFrom', 'checkFrom-cells');
  await fill('checkCells', 'D1:D6');
  await use('checkMake');
  await use('pickValue');
  assert.deepEqual(await listed(), ['आम', 'केला', 'सेब']);
  await back();
  await type('D6', 'अंगूर');
  await choose('B2');
  await use('pickValue', 'value-3');
  assert.equal((await inFile()).B2, 'अंगूर');
  const [one] = await rules();
  assert.equal(one.first, '$D$1:$D$6');
  await page_('B2');
  assert.equal(await valueOf('checkCells'), 'D1:D6');
});

test('the cells of the list can be chosen with a finger', async () => {
  await write('data', { D1: 'आम\nकेला' });
  await page_('B2', 'list');
  await pick('checkFrom', 'checkFrom-cells');
  await inMenu('checkCells').getByRole('button', { name: 'शीट पर चुनें' }).tap();
  await phone.wait(150);
  await pull([3, 0], [3, 1]);
  await inMenu('checkCells').getByRole('button', { name: 'शीट पर चुनें' }).tap();
  await phone.wait(150);
  assert.equal(await valueOf('checkCells'), 'D1:D2');
  await use('checkMake');
  const [one] = await rules();
  assert.deepEqual([one.sqref, one.first], ['B2', '$D$1:$D$2']);
});

test('a number and a day from a list stay what they are', async () => {
  await write('data', { D1: '12.3456\n5/1/2026' });
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_findCell('D1'); api.asc_setCellFormat('0.0'); });
  await page_('B2:B3', 'list');
  await pick('checkFrom', 'checkFrom-cells');
  await fill('checkCells', 'D1:D2');
  await use('checkMake');
  await choose('B2');
  await use('pickValue');
  assert.deepEqual(await listed(), ['12.3', '05-01-2026']);
  await use('value-0');
  await choose('B3');
  await openMenu('data');
  await use('pickValue', 'value-1');
  const { B2, B3 } = await inFile();
  assert.deepEqual([B2, B3], [12.3456, 46027]);
  assert.equal((await look('B3')).format, (await look('D2')).format);
});

test('a list without the arrow, and one whose cells may not stay empty', async () => {
  await write('data');
  await page_('B2', 'list');
  await fill('checkItems', 'हाँ\nनहीं');
  assert.deepEqual([await isOn('checkArrow'), await isOn('checkEmpty')], [true, true]);
  await use('checkArrow', 'checkEmpty', 'checkMake');
  const [one] = await rules();
  assert.equal(one.showDropDown, '1', 'that is how the file says that there is no arrow');
  assert.ok(!one.allowBlank || one.allowBlank === '0');
  await use('pickValue');
  assert.deepEqual(await listed(), ['हाँ', 'नहीं'], 'the menu has them all the same');
});

test('a list that a file cannot hold is not made', async () => {
  await write('data', { D1: 'a\tb\nc\td' });
  await page_('B2', 'list');
  await use('checkMake');
  await message('सूची ख़ाली है');
  await fill('checkItems', 'दिल्ली, भारत\nपटना');
  await use('checkMake');
  await message('अल्पविराम');
  await fill('checkItems', Array.from({ length: 40 }, (_, i) => `नाम ${i + 100}`).join('\n'));
  await use('checkMake');
  await message('बहुत लंबी');
  await pick('checkFrom', 'checkFrom-cells');
  await fill('checkCells', 'D1:E2');
  await use('checkMake');
  await message('एक ही कॉलम या पंक्ति');
  assert.deepEqual(await rules(), []);
});

test('without a rule the words of the column are offered', async () => {
  await write('data', { A1: 'फल\nसेब\nआम\nसेब' });
  await choose('A5');
  await use('pickValue');
  assert.deepEqual(await listed(), ['आम', 'फल', 'सेब']);
  await use('value-0');
  assert.equal((await inFile()).A5, 'आम');
  await choose('F9');
  await openMenu('data');
  assert.equal(await isOff('pickValue'), true);
});

test('a long list can be searched', async () => {
  await write('data', { D1: Array.from({ length: 40 }, (_, i) => `नाम ${i + 1}`).join('\n') });
  await page_('B2', 'list');
  await pick('checkFrom', 'checkFrom-cells');
  await fill('checkCells', 'D1:D40');
  await use('checkMake', 'pickValue');
  assert.equal((await listed()).length, 40);
  await enter('valueSearch', '39');
  assert.deepEqual(await listed(), ['नाम 39']);
  await use('value-38');
  assert.equal((await inFile()).B2, 'नाम 39');
});

// ---- an own formula ----

test('an own formula, written for the chosen cell, holds for all the others', async () => {
  await write('data', { B2: '1' });
  await rule('B2:B5', 'own', { checkOwn: '=COUNTIF($B$2:$B$5,B2)=1' });
  await type('B4', '1');
  await answer('बदलाव छोड़ें');
  await type('B4', '2');
  const { B4 } = await inFile();
  assert.equal(B4, 2);
  const [one] = await rules();
  assert.deepEqual([one.type, one.first], ['custom', 'COUNTIF($B$2:$B$5,B2)=1']);
  await page_('B4');
  assert.equal(await valueOf('checkOwn'), '=COUNTIF($B$2:$B$5,B4)=1');
});

test('an own formula that cannot be read', async () => {
  await write('data');
  await rule('B2', 'own', { checkOwn: '=IF(' });
  await message('फ़ॉर्मूले में गलती है');
  await fill('checkOwn', '');
  await use('checkMake');
  await message('फ़ॉर्मूला लिखें');
  assert.deepEqual(await rules(), []);
});

// ---- the words ----

test('words of its own stand beside the cell while it is chosen', async () => {
  await write('data');
  await page_('B2', 'any');
  await use('checkHint');
  await fill('hintTitle', 'उम्र');
  await fill('hintText', 'साल में लिखें,\nमहीने नहीं');
  await back();
  await use('checkMake');
  await button('मेनू बंद करें').tap();
  assert.equal(await words().innerText(), 'उम्र\nसाल में लिखें,\nमहीने नहीं');
  const box = await words().boundingBox(), [left, top, right, bottom] = await boxOf(1, 1);
  assert.ok(box.y >= bottom || box.y + box.height <= top || box.x >= right || box.x + box.width <= left, 'the cell can be seen');
  await choose('B3');
  assert.equal(await words().isVisible(), false);
  const [one] = await rules();
  assert.deepEqual([one.type ?? 'none', one.showInputMessage, one.promptTitle, one.prompt], ['none', '1', 'उम्र', 'साल में लिखें,\nमहीने नहीं']);
  await page_('B2');
  await use('checkHint');
  assert.deepEqual([await isOn('hintOn'), await valueOf('hintTitle'), await valueOf('hintText')], [true, 'उम्र', 'साल में लिखें,\nमहीने नहीं']);
  await use('hintOn');
  await back();
  await use('checkMake');
  assert.deepEqual(await rules(), [], 'a rule that says nothing and forbids nothing is none');
});

test('the words never cover a cell at the lower end', async () => {
  await write('data');
  const last = await page.evaluate(() => inside.Asc.editor.wb.getWorksheet().getVisibleRange().r2);
  await page_(`A${last}`, 'any');
  await use('checkHint');
  await fill('hintText', 'यहाँ जोड़ लिखें');
  await back();
  await use('checkMake');
  await choose(`A${last}`);
  const box = await words().boundingBox(), [left, top, right, bottom] = await boxOf(0, last - 1);
  assert.ok(box.y >= bottom || box.y + box.height <= top || box.x >= right || box.x + box.width <= left, JSON.stringify([box, left, top, right, bottom]));
});

test('own words when something is refused', async () => {
  await write('data');
  await page_('B2', 'whole');
  await fill('checkFirst', '1');
  await fill('checkSecond', '100');
  await use('checkRefusal');
  await fill('refusalTitle', 'उम्र ग़लत है');
  await fill('refusalText', '1 से 100 तक लिखें');
  await back();
  await use('checkMake');
  await type('B2', '200');
  assert.equal(await dialog().locator('h2').innerText(), 'उम्र ग़लत है');
  assert.equal(await dialog().locator('p').innerText(), '1 से 100 तक लिखें');
  await answer('बदलाव छोड़ें');
  const [one] = await rules();
  assert.deepEqual([one.errorTitle, one.error, one.errorStyle ?? 'stop'], ['उम्र ग़लत है', '1 से 100 तक लिखें', 'stop']);
});

for (const [way, style] of [['warn', 'warning'], ['inform', 'information']]) {
  test(`a rule that only gives a ${style} lets the person keep what is typed`, async () => {
    await write('data');
    await page_('B2:B3', 'whole');
    await fill('checkFirst', '1');
    await fill('checkSecond', '100');
    await use('checkRefusal');
    await pick('refusalWay', `refusalWay-${way}`);
    await back();
    await use('checkMake');
    await type('B2', '200');
    assert.deepEqual(await answers(), ['यही रखें', 'बदलाव छोड़ें', 'फिर से लिखें']);
    await answer('यही रखें');
    await phone.wait(200);
    assert.equal(await isEditing(), false);
    await type('B3', '300');
    assert.equal(await dialog().count(), 1, 'each time anew');
    await answer('बदलाव छोड़ें');
    const { B2, B3 } = await inFile();
    assert.deepEqual([B2, B3], [200, undefined]);
    assert.equal((await rules())[0].errorStyle, style);
  });
}

test('a rule that does not refuse anything', async () => {
  await write('data');
  await page_('B2', 'whole');
  await fill('checkFirst', '1');
  await fill('checkSecond', '100');
  await use('checkRefusal', 'refusalOn');
  await back();
  await use('checkMake');
  await type('B2', '200');
  assert.equal(await dialog().count(), 0);
  assert.equal((await inFile()).B2, 200);
});

// ---- cells that have a rule already ----

test('one step back takes the rule away, and one forward brings it again', async () => {
  await write('data');
  await rule('B2', 'whole', { checkFirst: '1', checkSecond: '10' });
  await undo();
  assert.deepEqual(await rules(), []);
  await button('फिर से करें').tap();
  await phone.wait(200);
  assert.equal((await rules()).length, 1);
});

test('another rule for a part of the cells: the others keep theirs, with the right formulas', async () => {
  await write('data', { A2: '5\n50\n500' });
  await rule('B2:B4', 'whole', { checkFirst: '=A2' }, { is: 'atMost' });
  await page_('B2');
  assert.deepEqual([await valueOf('checkKind'), await valueOf('checkIs')], ['पूरी संख्या', 'इतना या कम']);
  await pick('checkKind', 'checkKind-length');
  await fill('checkFirst', '3');
  await use('checkMake');
  await type('B3', '51');
  await answer('बदलाव छोड़ें');
  await type('B3', '50');
  await type('B4', '500');
  assert.equal(await dialog().count(), 0);
  assert.deepEqual((await rules()).map(({ type, sqref, first }) => [type, sqref, first]).sort(), [['textLength', 'B2', '3'], ['whole', 'B3:B4', 'A3']]);
});

test('also in the other cells with the same rule', async () => {
  await write('data');
  await rule('B2:B3', 'whole', { checkFirst: '1', checkSecond: '10' });
  await rule('D2:D3', 'whole', { checkFirst: '1', checkSecond: '10' });
  await rule('F2', 'whole', { checkFirst: '1', checkSecond: '11' });
  await page_('B2');
  await fill('checkSecond', '20');
  await use('checkEverywhere', 'checkMake');
  assert.deepEqual((await rules()).map(({ sqref, second }) => [sqref, second]).sort(), [['B2:B3', '20'], ['D2:D3', '20'], ['F2', '11']]);
});

test('cells with several rules get one for all, and the page says so', async () => {
  await write('data');
  await rule('B2', 'whole', { checkFirst: '1', checkSecond: '10' });
  await rule('B3', 'length', { checkFirst: '1', checkSecond: '10' });
  await page_('B2:B3');
  assert.match((await notes()).join(' '), /कई नियम/);
  await pick('checkKind', 'checkKind-list');
  await fill('checkItems', 'क\nख');
  await use('checkMake');
  assert.deepEqual((await rules()).map(({ type, sqref }) => [type, sqref]), [['list', 'B2:B3']]);
  await page_('B2:B5');
  assert.match((await notes()).join(' '), /कुछ सेलों में/);
  assert.equal(await valueOf('checkItems'), 'क\nख');
  await use('checkMake');
  assert.deepEqual((await rules()).map(({ type, sqref }) => [type, sqref]), [['list', 'B2:B5']]);
});

test('the rule goes, also from several groups of cells at once', async () => {
  await write('data');
  await rule('B2:B9', 'whole', { checkFirst: '1', checkSecond: '10' });
  await page.evaluate(() => { const view = inside.Asc.editor.wb.getWorksheet(); view.model.selectionRange.ranges = [new window.Asc.Range(1, 1, 1, 2), new window.Asc.Range(1, 4, 1, 5)]; });
  await use('check', 'checkRemove');
  assert.equal(await inMenu('check').isVisible(), true);
  assert.deepEqual((await rules()).map(({ sqref }) => sqref.split(' ').sort()), [['B4', 'B7:B9']]);
  await type('B3', '500');
  assert.equal(await dialog().count(), 0);
  await page_('B3');
  assert.equal(await isOff('checkRemove'), true);
});

test('several cells beside each other and apart are asked about by their name', async () => {
  await write('data');
  await page_('B2:C3', 'whole');
  assert.match((await notes()).join(' '), /B2:C3/);
});

// ---- what is wrong already ----

test('the cells that break their rule are found', async () => {
  await write('data', { B2: '5\n50\nआम\n\n7' });
  await use('wrongCells');
  assert.match((await notes()).join(' '), /कोई नहीं/);
  await back();
  await rule('B2:B6', 'whole', { checkFirst: '1', checkSecond: '10' });
  await use('wrongCells');
  assert.deepEqual(await page.locator('#menu .parts [data-tool^="wrong-"]').allInnerTexts(), ['B3\n50', 'B4\nआम']);
  await use('wrong-1');
  assert.equal(await chosen(), 'B4');
});

test('rows that are copied down take their rule along', async () => {
  await write('data', { B2: '5' });
  await rule('B2', 'whole', { checkFirst: '1', checkSecond: '10' });
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_findCell('2:2'); api.asc_insertCells(window.Asc.c_oAscInsertOptions.InsertRows); });
  assert.deepEqual((await rules()).map(({ sqref }) => sqref), ['B3']);
  const [x, y] = await cellAt('B3');
  await phone.tap(x, y);
  assert.equal(await chosen(), 'B3');
  await page.locator('#menu').waitFor({ state: 'hidden' }); // the touch closes it, a moment later
});

// ---- all of it ----

test('every part of the pages has a test', async () => {
  await write('data');
  await fillIn({ D1: 'आम\nकेला' });
  await choose('B2');
  for (const kind of ['any', 'whole', 'decimal', 'date', 'time', 'length', 'list', 'own']) {
    await page_('B2', kind);
    assert.deepEqual(await untested('#menu'), [], kind);
    await back();
  }
  for (const id of ['checkHint', 'checkRefusal']) {
    await page_('B2', 'whole');
    await use(id);
    assert.deepEqual(await untested('#menu'), [], id);
    await back();
    await back();
  }
});
