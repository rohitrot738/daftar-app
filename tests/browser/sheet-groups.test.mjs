// Pivot tables: the items of a field in groups. Dates by months and years, numbers in steps, names as they are chosen. All is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, fill, inMenu, oneEditor, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { file, isOff, isOn, undo, write } from '../support/menu-cell.mjs';
import { cells, unzip } from '../support/office.mjs';

oneEditor('cell');

const SALES = { A1: 'राज्य\tतारीख़\tउम्र\tरकम\nबिहार\t05/01/2026\t21\t100\nकेरल\t20/01/2026\t34\t200\nगोवा\t11/02/2026\t38\t300\nपंजाब\t15/05/2026\t45\t50\nबिहार\t01/03/2027\t29\t70' };
const [STATE, DATE, AGE, MONEY] = [0, 1, 2, 3];

/** A pivot table with one field in rows and the money, and the page of that field open. */
async function pivot(field) {
  await write('insert', SALES);
  await use('pivot', 'pivotMake');
  await phone.wait(300);
  await use('pivotFields');
  for (const i of [field, MONEY]) if (!(await isOn(`pivotField-${i}`))) await use(`pivotField-${i}`);
  await back();
  // numbers go into the values by themselves
  if (field === AGE) {
    await use('pivotValues', 'pivotValues-0', 'pivotTo-rows');
    await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
    await back();
  }
  await use('pivotRows', 'pivotRows-0');
}
/** [name, sum][] as they stand in the sheet, without the head. */
async function table() {
  const now = cells(await file());
  return Object.keys(now).filter((cell) => /^A([4-9]|\d\d)$/.test(cell)).map((cell) => [now[cell], now[cell.replace('A', 'B')]]);
}
const cache = async () => unzip(await file()).xml('xl/pivotCache/pivotCacheDefinition1.xml');
const FIRST = [['बिहार', 170], ['केरल', 200], ['गोवा', 300], ['पंजाब', 50], ['कुल', 720]];
const sorted = (rows) => [...rows].sort(([a], [b]) => (a < b ? -1 : 1));

test('dates stand together by their month, and by their year', async () => {
  await pivot(DATE);
  assert.equal(await valueOf('pivotGroup'), 'नहीं');
  await use('pivotGroup');
  assert.deepEqual([await isOn('pivotPart-months'), await isOn('pivotPart-years'), await inMenu('pivotFrom').locator('input').inputValue()], [true, false, '2026-01-05']);
  await use('pivotGroupMake');
  assert.deepEqual((await table()).map(([, sum]) => sum), [300, 300, 70, 50, 720]);
  assert.equal(await valueOf('pivotGroup'), 'लगा है');
  await use('pivotGroup', 'pivotPart-years', 'pivotGroupMake');
  assert.deepEqual(await table(), [[2026, 650], ['Jan', 300], ['Feb', 300], ['May', 50], [2027, 70], ['Mar', 70], ['कुल', 720]].map(([name, sum]) => [String(name), sum]));
  await use('pivotGroup');
  assert.deepEqual([await isOn('pivotPart-months'), await isOn('pivotPart-years')], [true, true]);
  await use('pivotPart-months', 'pivotGroupMake');
  assert.deepEqual((await table()).map(([, sum]) => sum), [650, 70, 720]);
  assert.match(await cache(), /<rangePr[^>]*groupBy="years"/);
});

test('days stand together in steps, from one day on', async () => {
  await pivot(DATE);
  await use('pivotGroup', 'pivotPart-months');
  assert.equal(await isOff('pivotGroupMake'), true);
  await use('pivotPart-days');
  await fill('pivotStep', '30');
  await fill('pivotFrom', '2026-01-01');
  await use('pivotGroupMake');
  const xml = await cache();
  assert.match(xml, /<rangePr[^>]*groupInterval="30"/);
  assert.match(xml, /<rangePr[^>]*startDate="2026-01-01/);
  assert.deepEqual((await table()).map(([, sum]) => sum), [300, 300, 50, 70, 720]);
});

test('numbers stand together in steps', async () => {
  await pivot(AGE);
  await use('pivotGroup');
  assert.deepEqual([await inMenu('pivotFrom').locator('input').inputValue(), await inMenu('pivotUntil').locator('input').inputValue()], ['21', '45']);
  await fill('pivotFrom', '50');
  assert.equal(await isOff('pivotGroupMake'), true);
  await fill('pivotFrom', '20');
  await fill('pivotUntil', '50');
  await fill('pivotStep', '10');
  await use('pivotGroupMake');
  assert.deepEqual(await table(), [['20-29', 170], ['30-39', 500], ['40-50', 50], ['कुल', 720]]);
});

test('chosen names become a group, and are free again', async () => {
  await pivot(STATE);
  await use('pivotGroup', 'pivotGroupItem-0');
  assert.equal(await isOff('pivotGroupMake'), true);
  await use('pivotGroupItem-1', 'pivotGroupMake');
  const grouped = await table();
  assert.ok(grouped.some(([name, sum]) => name === 'समूह1' && sum > 0), JSON.stringify(grouped));
  assert.equal(grouped.length, 8);
  // the page still shows the states; the new field is above it
  await back();
  await use('pivotRows-0', 'pivotGroup');
  const group = await page.locator('#menu [data-tool^=pivotGroupItem-]').evaluateAll((items) => items.find((item) => item.textContent.includes('समूह1')).dataset.tool);
  await use(group, 'pivotUngroup');
  assert.deepEqual(sorted(await table()), sorted(FIRST));
  await undo();
  assert.equal((await table()).length, 8);
});

test('steps go away again', async () => {
  await pivot(DATE);
  await use('pivotGroup', 'pivotPart-years', 'pivotPart-quarters', 'pivotGroupMake', 'pivotGroup', 'pivotUngroup');
  assert.equal(await valueOf('pivotGroup'), 'नहीं');
  assert.deepEqual((await table()).map(([, sum]) => sum), [100, 200, 300, 50, 70, 720]);
  assert.doesNotMatch(await cache(), /<rangePr/);
});

test('nothing on the page is without a test', async () => {
  await pivot(DATE);
  await use('pivotGroup');
  assert.deepEqual((await untested('#menu .parts')).filter((id) => !/^pivotPart-/.test(id)), []);
});
