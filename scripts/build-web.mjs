// Puts everything the app's pages need into build/www, the web root.
import { execFileSync } from 'node:child_process';
import { cpSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { loadX2t } from '../converter/node.mjs';
import { TYPES } from '../web/js/files.js';
import { toEditor } from '../web/js/converter/core.js';
import { makeDesigns } from './designs.mjs';

const OUT = 'build/www';
const run = (command, ...args) => execFileSync(command, args, { stdio: 'inherit' });

rmSync(OUT, { recursive: true, force: true });
cpSync('web', OUT, { recursive: true });
writeFileSync(`${OUT}/js/version.js`, `export const version = '${JSON.parse(readFileSync('package.json')).version}';\n`);

// What the page about the app shows.
cpSync('fonts/licenses', `${OUT}/licenses`, { recursive: true });
for (const [name, from] of [['AGPL-3.0', 'LICENSE'], ['fflate', 'web/js/vendor/fflate.LICENSE.txt'], ['Kotlin', 'android/KOTLIN-LICENSE.txt'], ['Tabler', 'web/icons/LICENSE.txt'],
  ['hyphen-en', 'web/dictionaries/en_US/LICENSE.txt'], ['hyphen-hi', 'web/dictionaries/hi_IN/LICENSE.txt']])
  cpSync(from, `${OUT}/licenses/${name}.txt`);

// The engine, without what only other programs, other languages of the web or later versions of this app use.
run('engine/build.sh');
const LEFT_OUT = /\/(common\/(Native|serviceworker)|slide\/themes|cell\/css\/main\.css)$|_ie\.js$|\/vendor\/(?!polyfill|jquery|xregexp)[^/]+$/;
const PDF = /\/pdf(\/src(\/engine(\/(drawingfile\.js|drawingfile\.wasm|cmap\.bin))?)?)?$/; // they read the files. The rest is in the editor for documents.
cpSync('build/engine/sdkjs', `${OUT}/sdkjs`, { recursive: true, filter: (source) => (source.includes('/sdkjs/pdf') ? PDF.test(source) : !LEFT_OUT.test(source)) });
cpSync('build/engine/sdkjs/LICENSE.txt', `${OUT}/licenses/ONLYOFFICE.txt`);

run('python3', 'fonts/make_fonts.py', 'fonts/src', 'build/fonts');
cpSync('build/fonts', `${OUT}/fonts`, { recursive: true });

run('converter/fetch.sh', 'build/converter');
cpSync('build/converter', `${OUT}/converter`, { recursive: true });

// New files start as a copy of these, already in the engine's format.
run('python3', 'templates/make_templates.py', 'build/templates');
mkdirSync(`${OUT}/blank`);
for (const type of ['word', 'cell', 'slide']) {
  const { bin, kept } = toEditor(await loadX2t(), new Uint8Array(readFileSync(`build/templates/${type}.${TYPES[type].ext}`)), type);
  writeFileSync(`${OUT}/blank/${type}.bin`, bin);
  writeFileSync(`${OUT}/blank/${type}.json`, JSON.stringify(kept));
}

await makeDesigns('build/engine/sdkjs/slide/themes/src', 'build/templates/slide.pptx', `${OUT}/designs`);
