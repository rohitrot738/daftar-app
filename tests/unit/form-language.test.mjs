// The small part of JavaScript that forms in PDFs are written with: engine/addon/form-language.js.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';

const window = { Daftar: {} };
new Function('window', readFileSync('engine/addon/form-language.js', 'utf8'))(window);

/** Runs a script of a form with a = 3 and b = 4. @returns {{value, rc: boolean}} what it left behind */
function run(script) {
  const event = { value: '', rc: true }, part = (key) => ({ get: () => event[key], set: (value) => { event[key] = value; } });
  window.Daftar.runScript(script, new Map([
    ['event', new Map([['value', part('value')], ['rc', part('rc')]])], ['Math', new Map([['round', Math.round], ['max', Math.max]])],
    ['getField', (name) => new Map([['value', { get: () => ({ a: 3, b: 4 })[name] }]])],
  ]));
  return event;
}

for (const [script, value] of [
  ['event.value = getField("a").value * getField("b").value;', 12],
  ['/** BVCALC a*b EVCALC **/ event.value=getField("a").value*(1+getField("b").value/100)', 3.12],
  ['var t = 0; for (var i = 1; i <= 3; i++) { t += i } event.value = t', 6],
  ['if (event.value == "") event.value = "x"; else event.rc = false', 'x'],
  ['var x = [1,2,3]; event.value = x[1] + x.length + "abc".toUpperCase().substr(1,1)', '5B'],
  ['var x = new Array("a", "b"); event.value = getField(x[1]).value', 4],
  ['event.value = getField("a").value > 2 ? -5 : 1.50', -5],
  ['event.value = 2 + 3 * 4 - 6 / 2 % 2', 13],
  ['var a = 1\nvar b = a++ + ++a\nevent.value = b', 4], // without semicolons
  ['event.value = Math.round(2.4) + Math.max(1, 7) // both', 9],
  ['event.value = "\\u0928म" + \'"\'', 'नम"'],
]) test(`understands ${script}`, () => assert.deepEqual(run(script), { value, rc: true }));

for (const script of ['window.alert(1)', 'event.value = "".constructor', 'function f(){}', 'for(;;){}', 'event.value = 1 2', 'eval("1")', 'this.x', 'event.value = [].__proto__', 'getField("a")["constr" + "uctor"]']) {
  test(`does not run ${script}`, () => assert.throws(() => run(script)));
}
