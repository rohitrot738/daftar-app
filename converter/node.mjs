// The converter in Node, for the build and the tests: the same x2t.js and x2t.wasm that the
// app loads in a worker. converter/fetch.sh puts them into build/converter.
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { answerForHeif } from '../web/js/converter/heif.js';

const folder = resolve('build/converter');
let wasm, code;

export function loadX2t() {
  wasm ??= new WebAssembly.Module(readFileSync(`${folder}/x2t.wasm`));
  code ??= readFileSync(`${folder}/x2t.js`, 'utf8');
  return new Promise((loaded) => {
    const module = { exports: {} };
    const Module = {
      print() {},
      printErr() {},
      instantiateWasm(imports, done) {
        answerForHeif(imports, Module, () => instance);
        const instance = new WebAssembly.Instance(wasm, imports);
        done(instance, wasm);
        return instance.exports;
      },
      onRuntimeInitialized: () => loaded(Module),
    };
    new Function('Module', 'module', 'exports', 'require', '__filename', '__dirname', code)(
      Module, module, module.exports, createRequire(import.meta.url), `${folder}/x2t.js`, folder);
  });
}
