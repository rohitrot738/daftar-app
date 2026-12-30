// The menu "formulas" of a sheet, and the help while a formula is being written. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { FILE, back, button, enter, fill, inMenu, message, oneEditor, openFile, openMenu, page, phone, ready, says, untested, use, valueOf } from '../support/app.mjs';
import { cellAt, choose, chosen, file, fillIn, inFile, isOff, isOn, saved, write } from '../support/menu-cell.mjs';
import { cells } from '../support/office.mjs';

oneEditor('cell');

const FRUIT = { A1: 'फल\tदाम\tकितने\nआम\t60\t3\nकेला\t40\t12\nसेब\t120\t2\nआम\t70\t5' };
const bar = () => page.locator('#formula'), typed = () => bar().inputValue();
/** What stands in a cell. */
const shownIn = (cell) => page.evaluate((cell) => { const { editor: api } = window.Asc; api.asc_findCell(cell); return api.asc_getCellInfo().asc_getXfs() && inside.Asc.editor.wb.getWorksheet().model.getCell2(cell).getValueWithFormat(); }, cell);
const lines = () => page.locator('#menu .parts > .part, #menu .piece > .part').evaluateAll((parts) => parts.map((part) => part.querySelector('span').innerText));
const notes = () => page.locator('#menu .note').allInnerTexts();
async function pages(...ids) { await openMenu('formulas'); await use(...ids); }
/** Begins to write into a cell, letter by letter. */
async function begin(cell, text) {
  await choose(cell);
  await bar().tap();
  await page.keyboard.type(text);
  await phone.wait(150);
}
/** Chooses cells for a line of the menu by a tap on the first one. */
async function pick(id, cell) {
  await inMenu(id).getByRole('button', { name: 'शीट पर चुनें' }).tap();
  await phone.wait(150);
  const [x, y] = await page.evaluate((cell) => {
    const view = inside.Asc.editor.wb.getWorksheet(), { x, y } = document.querySelector('#holder').getBoundingClientRect(), PX = 96 / 72, column = cell.charCodeAt(0) - 65, row = cell.slice(1) - 1;
    return [x + (view.getCellLeft(column, 1) + view.getCellLeft(column + 1, 1)) / 2 * PX, y + (view.getCellTop(row, 1) + view.getCellTop(row + 1, 1)) / 2 * PX];
  }, cell);
  await phone.tap(x, y);
  await phone.wait(500);
  await inMenu(id).getByRole('button', { name: 'शीट पर चुनें' }).tap();
  await phone.wait(150);
}

// ---- adding up ----

test('the sum of a whole column stands below its numbers, that of a row behind them', async () => {
  const LIST = { A1: 'शहर\tकितने\tदाम\nपटना\t1\t10\nगया\t2\t20\nदिल्ली\t3\t30' };
  for (const [cells, sums] of [['B:B', { B5: '=SUM(B2:B4)' }], ['3:3', { D3: '=SUM(B3:C3)' }], ['A1:XFD1048576', { B5: '=SUM(B2:B4)', C5: '=SUM(C2:C4)' }]]) {
    await write('formulas', LIST);
    await choose(cells);
    await openMenu('formulas');
    await use('sum');
    const now = await inFile();
    assert.deepEqual(Object.fromEntries(Object.entries(now).filter(([, value]) => String(value).startsWith('='))), sums, cells);
  }
});
for (const [id, name] of [['sum', 'SUM'], ['averageCells', 'AVERAGE'], ['countCells', 'COUNT'], ['largest', 'MAX'], ['smallest', 'MIN']]) {
  test(`${name} proposes the cells above, and the person says yes`, async () => {
    await write('formulas', { A1: '5\n7\n9' });
    await choose('A4');
    await use(id);
    assert.equal(await page.locator('#menu').isVisible(), false);
    assert.equal(await typed(), `=${name}(A1:A3)`);
    await button('ठीक है').tap();
    assert.equal((await inFile()).A4, `=${name}(A1:A3)`);
  });
}

test('below chosen numbers the sum stands at once', async () => {
  await write('formulas', { A1: '5\n7\n9' });
  await choose('A1:A3');
  await use('sum');
  assert.equal((await inFile()).A4, '=SUM(A1:A3)');
});

// ---- the list of functions ----

test('a function is found by what it does, and each line says that', async () => {
  await write('formulas');
  await use('functions');
  assert.ok((await lines()).some((line) => line === 'SUM\nसब संख्याओं का जोड़'), String(await lines()));
  const field = inMenu('findFunction').locator('input');
  await field.tap();
  await page.keyboard.type('किस्त');
  await phone.wait(150);
  assert.ok((await lines()).includes('PMT\nक़र्ज़ की हर महीने की किस्त (EMI)'), String(await lines()));
  assert.equal(await field.evaluate((field) => document.activeElement === field), true, 'the person goes on writing');
  await field.fill('ऐसाकुछनहीं');
  await phone.wait(150);
  assert.ok((await notes()).includes('ऐसा कोई फ़ंक्शन नहीं है। दूसरा शब्द लिखकर देखें।'), String(await notes()));
});

test('they are there by their kinds, too, all that the engine has', async () => {
  await write('formulas');
  await use('functions');
  const known = [];
  for (const kind of ['money', 'logic', 'text', 'date', 'lookup', 'math', 'statistics', 'engineering', 'information', 'database', 'old']) {
    await use(`kind-${kind}`);
    known.push(...(await lines()).map((line) => line.split('\n')[0]));
    await back();
  }
  const engine = await page.evaluate(() => window.Asc.editor.asc_getFormulasInfo().flatMap((group) => group.asc_getFormulasArray().map((one) => one.asc_getName())));
  assert.deepEqual([...known].sort(), [...new Set(engine)].filter((name) => name !== 'IMPORTRANGE').sort());
});

// ---- what a function takes ----

test('a page has a line for each thing that a function takes, and shows what comes of it', async () => {
  await write('formulas', FRUIT);
  await choose('E1');
  await use('functions');
  await fill('findFunction', 'sumif');
  await use('function-SUMIF');
  assert.equal(await page.locator('#menu h2').innerText(), 'SUMIF');
  assert.deepEqual(await notes(), ['जो सेलें शर्त पर खरी हों, उनका जोड़', 'अभी बाकी है: सेलें']);
  assert.deepEqual(await lines(), ['सेलें', 'शर्त, जैसे ">5" या "चाय"', 'किसका जोड़ (ज़रूरी नहीं)', 'सेल E1 में डालें']);
  assert.equal(await isOff('functionPut'), true);
  await enter('arg-cells', 'A2:A5');
  await enter('arg-condition', 'आम');
  assert.equal(await valueOf('arg-condition'), '"आम"', 'words get their signs by themselves');
  await enter('arg-sumCells', 'c2:c5');
  assert.equal((await notes()).at(-1), 'नतीजा: 8');
  await use('functionPut');
  assert.equal(await page.locator('#menu').isVisible(), false);
  assert.equal((await inFile()).E1, '=SUMIF(A2:A5,"आम",C2:C5)');
  assert.equal(await shownIn('E1'), '8');
});

test('the cells can be chosen on the sheet, and the function still goes where it should', async () => {
  await write('formulas', FRUIT);
  await choose('E2');
  await use('functions', 'function-SUM');
  await pick('arg-number-1', 'B2');
  assert.equal(await valueOf('arg-number-1'), 'B2');
  await pick('arg-number-2', 'C3');
  assert.equal((await notes()).at(-1), 'नतीजा: 72');
  await use('functionPut');
  assert.equal(await chosen(), 'E2');
  assert.equal((await inFile()).E2, '=SUM(B2,C3)');
});

test('there is always room for one more number', async () => {
  await write('formulas');
  await use('functions', 'function-SUM');
  assert.deepEqual((await lines()).slice(0, -1), ['संख्या 1', 'संख्या 2 (ज़रूरी नहीं)']);
  await enter('arg-number-1', '५');
  await enter('arg-number-2', '2,5');
  assert.equal(await valueOf('arg-number-1'), '5', 'the digits of Hindi');
  assert.deepEqual((await lines()).slice(0, -1), ['संख्या 1', 'संख्या 2 (ज़रूरी नहीं)', 'संख्या 3 (ज़रूरी नहीं)']);
});

test('conditions, days and words are written as a formula wants them', async () => {
  await write('formulas', { A1: '10' });
  await choose('C1');
  await use('functions');
  await fill('findFunction', 'countif');
  await use('function-COUNTIF');
  await enter('arg-cells', 'A1:A5');
  for (const [typed, wanted] of [['>5', '">5"'], ['>=B1', '">="&B1'], ['A1', 'A1'], ['लाल सेब', '"लाल सेब"'], ['"x"', '"x"'], ['7', '7']]) {
    await enter('arg-condition', typed);
    assert.equal(await valueOf('arg-condition'), wanted);
  }
  await back();
  await fill('findFunction', 'days');
  await use('function-DAYS');
  await enter('arg-endDate', '15/8/2026');
  await enter('arg-startDate', '1-8-2026');
  assert.equal(await valueOf('arg-endDate'), 'DATE(2026,8,15)');
  assert.equal((await notes()).at(-1), 'नतीजा: 14');
});

test('what is wrong is said, not put into the cell', async () => {
  await write('formulas');
  await use('functions', 'function-SUM');
  await enter('arg-number-1', '1/0');
  assert.equal((await notes()).at(-1), 'नतीजा: #DIV/0!\nशून्य से भाग नहीं दिया जा सकता।');
  await enter('arg-number-1', 'SUM(1');
  assert.equal((await notes()).at(-1), 'इसमें कुछ अधूरा है।');
  await enter('arg-number-1', 'SUM(1+');
  await use('functionPut');
  await message('फ़ॉर्मूला अधूरा है');
  assert.equal(await typed(), '=SUM(SUM(1+)', 'the person can correct it in the cell');
});

test('the functions that are in a cell can be changed, also one within another', async () => {
  await write('formulas', FRUIT);
  await fillIn({ E1: '=IF(SUM(B2:B3)>50,"ज़्यादा","कम")&"!"' });
  await choose('E1');
  await use('formulaParts');
  assert.deepEqual(await lines(), ['IF(SUM(B2:B3)>50,"ज़्यादा","कम")', 'SUM(B2:B3)']);
  assert.deepEqual([await valueOf('call-0'), await valueOf('call-1')], ['ज़्यादा', '100']);
  await use('call-1');
  assert.equal(await valueOf('arg-number-1'), 'B2:B3');
  await enter('arg-number-1', 'C2:C5');
  assert.equal((await notes()).at(-1), 'नतीजा: 22');
  await use('functionPut');
  assert.equal((await inFile()).E1, '=IF(SUM(C2:C5)>50,"ज़्यादा","कम")&"!"');
  await choose('A1');
  await openMenu('formulas');
  assert.equal(await isOff('formulaParts'), true);
  await inMenu('formulaParts').tap({ force: true });
  await message('इस सेल में कोई फ़ंक्शन नहीं है');
});

test('the functions of the last time come first', async () => {
  await write('formulas');
  await use('functions');
  await fill('findFunction', 'today');
  await use('function-TODAY');
  assert.deepEqual(await lines(), ['सेल A1 में डालें']);
  await use('functionPut');
  await pages('functions');
  assert.equal(await page.locator('#menu [data-tool^=function-]').first().getAttribute('data-tool'), 'function-TODAY');
});

// ---- while a formula is being written ----

test('the sign fx opens the list from the line above the cells', async () => {
  await write(null, { A1: '3\n4' });
  await choose('B1');
  await button('फ़ंक्शन').tap();
  assert.equal(await page.locator('#menu h2').innerText(), 'फ़ंक्शन');
  await use('function-SUM');
  await enter('arg-number-1', 'A1:A2');
  await use('functionPut');
  assert.equal((await inFile()).B1, '=SUM(A1:A2)');
});

test('a function with more than one answer fills the cells below it', async () => {
  await write('formulas', { A1: '3\n4\n3\n9' });
  await choose('C1');
  await use('functions');
  await fill('findFunction', 'unique');
  await use('function-UNIQUE');
  await enter('arg-cells', 'A1:A4');
  await use('functionPut');
  const sheet = await saved(), cell = (name) => sheet.match(new RegExp(`<c r="${name}"[^>]*>.*?</c>`))[0];
  assert.match(cell('C1'), /<f t="array" ref="C1:C3">_xlfn\.UNIQUE\(A1:A4\)<\/f><v>3<\/v>/);
  assert.deepEqual(['C2', 'C3'].map(cell), ['<c r="C2"><v>4</v></c>', '<c r="C3"><v>9</v></c>'], 'as Excel writes them');
  assert.match(await saved('metadata'), /XLDAPR/, 'Excel knows by this that it is no array of the old kind');
});

test('in an open cell the function comes where the caret is', async () => {
  await write(null, { A1: '3\n4' });
  await begin('B1', '=10+');
  await button('फ़ंक्शन').tap();
  assert.equal(await page.evaluate(() => document.activeElement === document.body), true, 'the keyboard leaves its room to the list');
  await use('function-SUM');
  assert.equal(await page.locator('#menu').isVisible(), false);
  assert.equal(await typed(), '=10+SUM()');
  await page.keyboard.type('A1:A2');
  await button('ठीक है').tap();
  assert.equal((await inFile()).B1, '=10+SUM(A1:A2)');
});

test('functions that begin with the letters are offered below the cells', async () => {
  await write(null, { A1: '3\n4' });
  await begin('B1', '=aver');
  const chips = page.locator('#helps button');
  assert.deepEqual((await chips.allInnerTexts()).slice(0, 2), ['AVERAGE', 'AVERAGEA']);
  const { height } = await chips.first().boundingBox();
  assert.ok(height > 47.5, String(height));
  await chips.first().tap();
  await phone.wait(150);
  assert.equal(await typed(), '=AVERAGE(');
  assert.equal(await page.locator('#helps').isVisible(), false);
  await button('बदलाव छोड़ें').tap();
  assert.equal(await typed(), '');
});

test('what the function takes is said while it is written', async () => {
  await write(null);
  const hint = page.locator('#hint');
  assert.equal(await hint.isVisible(), false);
  await begin('B1', '=IF(');
  assert.equal(await hint.innerText(), 'IF(शर्त, जैसे A1>5, सही होने पर, [सही न होने पर])');
  assert.equal(await hint.locator('b').innerText(), 'शर्त, जैसे A1>5');
  await page.keyboard.type('A1>5,');
  assert.equal(await hint.innerText(), 'IF(शर्त…, सही होने पर, [सही न होने पर])', 'the others in few words');
  assert.equal(await hint.locator('b').innerText(), 'सही होने पर');
  await button('बदलाव छोड़ें').tap();
  assert.equal(await hint.isVisible(), false);
});

test('the keyboard of a phone writes words that are not finished yet: the help is there all the same', async () => {
  await write(null, { A1: '3\n4' });
  await phone.doubleTap(...await cellAt('B1'));
  await phone.wait(200);
  await phone.type('=');
  await phone.compose('S');
  await phone.compose('SU');
  const chip = page.locator('#helps button').filter({ hasText: /^SUM$/ });
  await chip.tap();
  await phone.wait(150);
  assert.equal(await typed(), '=SUM(');
  assert.equal(await page.locator('#hint b').innerText(), 'संख्या 1');
  await phone.type('A1:A2');
  await button('ठीक है').tap();
  assert.equal((await inFile()).B1, '=SUM(A1:A2)');
  await phone.doubleTap(...await cellAt('C1'));
  await phone.wait(200);
  await phone.type('=IF(');
  assert.equal(await page.locator('#hint b').innerText(), 'शर्त, जैसे A1>5');
  await phone.type('A1>2,');
  assert.equal(await page.locator('#hint b').innerText(), 'सही होने पर');
  await phone.type('MAX(A1:A2');
  assert.match(await page.locator('#hint').innerText(), /^MAX/);
  await phone.type(')');
  assert.equal(await page.locator('#hint').isVisible(), true);
  await button('ठीक है').tap();
  assert.equal(await page.locator('#hint').isVisible(), false);
  assert.equal((await inFile()).C1, '=IF(A1>2,MAX(A1:A2))');
});

test('a cell of another sheet is chosen by its tab while the formula is open', async () => {
  await write(null, { A1: '3\n4' });
  await button('नई शीट जोड़ें').tap();
  await phone.wait(200);
  await begin('A1', 'शब्द');
  assert.equal(await page.locator('#tabs').isVisible(), false, 'for words there is no need of them');
  await button('बदलाव छोड़ें').tap();
  await begin('A1', '=');
  await page.locator('.tab', { hasText: 'Sheet1' }).tap();
  await phone.wait(200);
  const holder = await page.locator('#holder').boundingBox();
  await phone.tap(holder.x + 60, holder.y + 28 + 20);
  await phone.wait(500);
  assert.equal(await typed(), '=Sheet1!A2');
  await button('ठीक है').tap();
  await phone.wait(200);
  assert.equal((await inFile(2)).A1, '=Sheet1!A2');
  assert.equal(await page.locator('.tab[aria-selected=true]').innerText(), 'Sheet2');
});

// ---- names ----

const names = async () => Object.fromEntries([...(await saved('workbook')).matchAll(/<definedName ([^>]*)>([^<]*)</g)].map(([, tag, cells]) => [tag.match(/name="([^"]*)"/)[1], cells + (tag.match(/localSheetId="(\d)"/)?.[1] ?? '')]));

test('cells get a name, which formulas understand', async () => {
  await write('formulas', FRUIT);
  await choose('B2:B5');
  await use('nameNew');
  assert.equal(await valueOf('nameCells'), 'B2:B5');
  assert.equal(await isOff('nameMake'), true);
  await enter('nameName', 'दाम');
  await use('nameMake');
  assert.deepEqual(await names(), { दाम: 'Sheet1!$B$2:$B$5' });
  await fillIn({ E1: '=SUM(दाम)' });
  assert.equal(await shownIn('E1'), '290');
  await choose('E2');
  await pages('names');
  assert.deepEqual([await lines(), await valueOf('name-0')], [['दाम'], 'B2:B5']);
  await use('name-0', 'nameUse');
  assert.equal(await typed(), '=दाम');
  await button('बदलाव छोड़ें').tap();
  await pages('names', 'name-0', 'nameGo');
  assert.equal(await chosen(), 'B2:B5');
});

test('a name can be changed, and the formulas change with it', async () => {
  await write('formulas', FRUIT);
  await choose('B2:B5');
  await use('nameNew');
  await enter('nameName', 'दाम');
  await use('nameMake');
  await fillIn({ E1: '=SUM(दाम)' });
  await pages('names', 'name-0');
  await enter('nameName', 'कितने');
  assert.equal(await page.locator('#menu h2').innerText(), 'कितने');
  await enter('nameCells', 'C2:C5');
  assert.deepEqual(await names(), { कितने: 'Sheet1!$C$2:$C$5' });
  assert.equal((await inFile()).E1, '=SUM(कितने)');
  assert.equal(await shownIn('E1'), '22');
  await use('nameRemove');
  assert.deepEqual((await notes()).slice(-1), ['अभी किसी सेल का नाम नहीं है।']);
  assert.deepEqual(await names(), {});
});

test('names that cannot be are refused with a reason', async () => {
  await write('formulas', FRUIT);
  await use('nameNew');
  await enter('nameName', 'दो शब्द');
  await use('nameMake');
  await message('ऐसा नाम नहीं हो सकता। वह अक्षर से शुरू हो, उसमें ख़ाली जगह न हो, और वह A1 जैसा न हो।');
  await enter('nameName', 'दाम');
  await enter('nameCells', 'क ख');
  await use('nameMake');
  await message('ऐसी कोई सेलें नहीं हैं');
  await enter('nameCells', '0.18');
  await use('nameMake');
  assert.deepEqual(await names(), { दाम: '0.18' }, 'a number can have a name');
  await use('nameNew');
  await enter('nameName', 'दाम');
  await use('nameMake');
  await message('यह नाम पहले से है');
});

test('a name can be for one sheet only', async () => {
  await write('formulas', FRUIT);
  await choose('A2');
  await use('nameNew');
  await enter('nameName', 'पहला');
  await use('nameWhere');
  await use('nameWhere-0');
  assert.equal(await valueOf('nameWhere'), 'Sheet1');
  await use('nameMake');
  assert.deepEqual(await names(), { पहला: 'Sheet1!$A$20' });
});

test('the heads of a table become names all at once', async () => {
  await write('formulas', { A1: 'माह\tचाय पत्ती\tदूध\nजन\t5\t7\nफ़र\t6\t8' });
  await choose('A1:C3');
  await use('namesFrom');
  assert.equal(await isOn('namesTop'), true);
  await use('namesLeft', 'namesMake');
  await message('4 नाम बने');
  assert.deepEqual(await names(), { चाय_पत्ती: 'Sheet1!$B$2:$B$3', दूध: 'Sheet1!$C$2:$C$3', जन: 'Sheet1!$B$2:$C$2', फ़र: 'Sheet1!$B$3:$C$3' });
});

// ---- looking at formulas ----

test('arrows show from where a formula gets its numbers and where they go', async () => {
  await write('formulas', { A1: '3\n=A1*2\n=A2+1' });
  await choose('A2');
  assert.equal(await isOff('arrowsAway'), true);
  const picture = async () => (await page.locator('#holder').screenshot()).toString('base64');
  await use('arrowsTo', 'arrowsAway'); // the engine leaves a speck where A1 was chosen, which goes with the arrows
  const none = await picture();
  await use('arrowsTo');
  assert.equal(await isOff('arrowsAway'), false);
  const one = await picture();
  await use('arrowsFrom');
  const two = await picture();
  assert.equal(new Set([none, one, two]).size, 3);
  await use('arrowsAway');
  assert.equal(await picture(), none);
  await choose('C5');
  await use('arrowsTo');
  await message('इस सेल में कोई फ़ॉर्मूला नहीं है जो दूसरी सेलें लेता हो');
});

test('the formulas can be shown in the place of the results', async () => {
  await write('formulas', { A1: '3\n=A1*2' });
  await use('showFormulas');
  assert.equal(await isOn('showFormulas'), true);
  assert.match(await saved(), /<sheetView [^>]*showFormulas="(1|true)"/);
  await use('showFormulas');
  assert.doesNotMatch(await saved(), /showFormulas="(1|true)"/);
});

test('cells with an error are listed with what is wrong', async () => {
  await write('formulas', { A1: '0\n=5/A1\n7\n=कुछनहीं+1' });
  await use('errorCells');
  assert.deepEqual(await lines(), ['A2: #DIV/0!\nशून्य से भाग नहीं दिया जा सकता।', 'A4: #NAME?\nइस नाम का कोई फ़ंक्शन या सेल नहीं है।']);
  await use('error-1');
  assert.equal(await chosen(), 'A4');
  await fillIn({ A4: '1', A1: '1' });
  assert.deepEqual(await notes(), ['इस शीट की किसी सेल में ग़लती नहीं है।']);
});

test('watched cells show what is in them wherever the person is', async () => {
  await write('formulas', { A1: '3\n=A1*2' });
  await choose('A2');
  await use('watches', 'watchAdd');
  assert.deepEqual([await lines(), await valueOf('watch-0')], [['इन पर नज़र रखें', 'A2\n=A1*2', 'सब हटाएँ'], '6']);
  await fillIn({ A1: '10' });
  assert.equal(await valueOf('watch-0'), '20');
  assert.match(await saved(), /<cellWatch r="A2"/);
  await use('watch-0');
  await use('watchGo');
  assert.equal(await chosen(), 'A2');
  await use('watchRemove');
  assert.deepEqual(await lines(), ['इन पर नज़र रखें']);
  await choose('A1:A2');
  await use('watchAdd', 'watchesClear');
  assert.doesNotMatch(await saved(), /cellWatch/);
});

// ---- calculating ----

test('numbers can wait until the person says so', async () => {
  await write('formulas', { A1: '3\n=A1*2' });
  await use('byHand');
  assert.equal(await isOn('byHand'), true);
  await fillIn({ A1: '10', A3: '=A1+1' });
  assert.deepEqual([await shownIn('A2'), await shownIn('A3')], ['6', '11'], 'a new formula is calculated, the others wait');
  assert.equal(await valueOf('calcNow'), 'कुछ बाकी है');
  await use('calcNow');
  assert.equal(await shownIn('A2'), '20');
  assert.equal(await valueOf('calcNow'), '');
  assert.match(await saved('workbook'), /<calcPr [^>]*calcMode="manual"/);
  await fillIn({ A1: '1' });
  await use('calcSheet');
  assert.equal(await shownIn('A2'), '2');
  await fillIn({ A1: '7' });
  await use('byHand');
  assert.equal(await shownIn('A2'), '14', 'by itself again, and what has waited comes first');
  assert.doesNotMatch(await saved('workbook'), /calcMode="manual"/);
});

test('a formula that needs itself is calculated again and again if the person wants that', async () => {
  await write('formulas');
  await use('iterate', 'iterateOn');
  await enter('iterateTimes', '10');
  await enter('iterateChange', '0.5');
  await fillIn({ A1: '=A1+1' });
  assert.equal(await shownIn('A1'), '10');
  assert.match(await saved('workbook'), /<calcPr (?=[^>]*iterate="(1|true)")(?=[^>]*iterateCount="10")(?=[^>]*iterateDelta="0\.5")/);
  await use('iterateOn');
  assert.equal(await isOn('iterateOn'), false);
});

test('nothing in the menu is without a test', async () => {
  await write('formulas', FRUIT);
  assert.deepEqual(await untested('#menu'), []);
  assert.deepEqual(phone.problems, []);
});

test('a file that waits to be calculated stays so', async () => {
  await write('formulas', { A1: '3\n=A1*2' });
  await use('byHand');
  await fillIn({ A1: '10' });
  const bytes = await file();
  await openFile('cell', await phone.addFile('हाथ से.xlsx', bytes));
  await ready();
  assert.equal(await shownIn('A2'), '6');
  await fillIn({ A1: '11' });
  assert.equal(await shownIn('A2'), '6');
  await openMenu('formulas');
  assert.equal(await isOn('byHand'), true);
  await use('calcNow');
  assert.equal(await shownIn('A2'), '22');
  await button('सेव').tap();
  await says('सेव है');
  assert.equal(cells((await phone.files())['हाथ से.xlsx']).A2, '=A1*2');
});
