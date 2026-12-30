// The compiler gives most things in the engine other names. engine/build.sh keeps the list, and with it a test finds them under
// the names that they have in the source: inside.Asc.editor.wb.getWorksheet() in place of window.Asc.editor.wb.getWorksheet().
import { existsSync, readFileSync, readdirSync } from 'node:fs';

const LISTS = new URL('../../build/engine/names/', import.meta.url), SUPPORT = new URL('.', import.meta.url);

/** The new names of what stands in this test and in what helps it, for each kind of editor. Without a compiled engine there are none. */
export function newNames() {
  if (!existsSync(LISTS)) return {};
  const texts = [process.argv[1], ...readdirSync(SUPPORT).filter((file) => file.endsWith('.mjs')).map((file) => new URL(file, SUPPORT))].map((file) => readFileSync(file, 'utf8'));
  const asked = new Set(texts.join('\n').match(/[A-Za-z_$][\w$]*/g));
  const lists = Object.fromEntries(readdirSync(LISTS).map((file) => {
    const pairs = readFileSync(new URL(file, LISTS), 'utf8').split('\n').map((line) => line.split(':'));
    return [file.split('.')[0], Object.fromEntries(pairs.filter(([name]) => asked.has(name)))];
  }));
  return { ...lists, pdf: lists.word }; // the same script
}

/** Runs in the page. Shows `it` and everything that is reached from it under the old names. What goes back into the engine is the thing itself. */
export function underOldNames(it, names) {
  const shown = new WeakMap(), hidden = new WeakMap();
  const itself = (value) => hidden.get(value) ?? value;
  const given = (value) => typeof value === 'function' && !hidden.has(value) ? (...values) => itself(value(...values.map(show))) : itself(value);
  const nameIn = (target, name) => name in target ? name : names[name] ?? name;
  function show(value) {
    if (value === null || !['object', 'function'].includes(typeof value) || hidden.has(value)) return value;
    if (!shown.has(value)) {
      const other = new Proxy(value, {
        get: (target, name) => show(target[nameIn(target, name)]),
        set: (target, name, now) => { target[nameIn(target, name)] = itself(now); return true; },
        apply: (target, self, values) => show(Reflect.apply(target, itself(self), values.map(given))),
        construct: (target, values) => show(Reflect.construct(target, values.map(given))),
      });
      shown.set(value, other);
      hidden.set(other, value);
    }
    return shown.get(value);
  }
  return show(it);
}
