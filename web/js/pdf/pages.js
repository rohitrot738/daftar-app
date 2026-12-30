// All pages of a PDF small, on the whole screen. A tap chooses one, and a finger that rests on one carries it. What is chosen is
// turned or taken out, or becomes a PDF of its own; blank pages and those of another PDF come behind it.
import { createCarry } from '../editor/carry.js';
import { isOff } from '../editor/lock.js';
import { createState } from '../editor/state.js';
import { createRow } from '../editor/tool-row.js';
import { PDF, pdfName } from '../files.js';
import { t } from '../strings.js';
import { ask, icon, make, openSheet, toast } from '../ui.js';

const SIDE = 360; // of a picture, in dots
const MOST = 100; // so many pictures are kept
const AGAIN = 300, TIMES = 40; // ms: a font may still be on its way
const WHY = ['gone', 'readonly', 'io', 'memory', 'picker', 'full']; // what the phone can say of a file that it does not give

/** Pages as people write them, like "2-4, 7". @param {number[]} indexes  from 0, one after the other */
export function inShort(indexes) {
  const runs = [];
  for (const index of indexes) {
    if (runs.at(-1)?.[1] === index - 1) runs.at(-1)[1] = index;
    else runs.push([index, index]);
  }
  return runs.map(([first, last]) => (first === last ? `${first + 1}` : `${first + 1}-${last + 1}`)).join(', ');
}

/**
 * @param {object} pdf  see engine.js
 * @param {object} page
 * @param {() => string} page.name  of the document, without an ending
 * @param {(question: {name: string, wrong: boolean}) => Promise<string|null>} page.askPassword
 * @param {{keepPart, sendPart}} page.work  see createFileWork()
 * @param {() => Promise<{bytes: Uint8Array}|null>} page.whole  the file with everything that was done to it
 * @param {() => void} page.onClose
 */
export function openPageSheet(pdf, { platform, name, askPassword, work, whole, onClose }) {
  const chosen = new Set(), tiles = new Map(); // by the id of the page
  let pages = [];

  const title = make('h2', { role: 'status' }), list = make('div', { className: 'sorter sheets' }), bar = make('div', { className: 'tools' });
  const close = openSheet(t('pages.arrange'), make('div', { className: 'sorter-head' },
    title, make('button', { className: 'tool', ariaLabel: t('pages.close'), onclick: () => close() }, icon('x'))),
  make('p', { className: 'hint', textContent: t('pages.hint') }), list, bar);
  const dialog = list.closest('dialog');
  dialog.classList.add('whole');

  // ---- the pictures: made one after the other, for the pages that are seen ----

  const seen = new Set(), painted = new Map(); // painted: what a tile shows, the oldest first
  let timer = null;
  const watch = new IntersectionObserver((entries) => {
    for (const { target, isIntersecting } of entries) {
      if (isIntersecting) seen.add(target);
      else seen.delete(target);
    }
    paintSoon();
  }, { root: list, rootMargin: '200px' });
  const lookOf = (tile) => `${tile.dataset.turn}`;
  const isReady = (tile) => painted.get(tile) === lookOf(tile);

  function paintSoon(wait = 0) {
    timer ??= setTimeout(() => {
      timer = null;
      paint();
    }, wait);
  }
  function paint() {
    const next = [...seen].filter((tile) => tile.isConnected && !isReady(tile) && tile.tries < TIMES);
    for (const tile of next) {
      const picture = pdf.pagePicture(Number(tile.dataset.page), SIDE);
      if (!picture) {
        tile.tries++;
        continue;
      }
      tile.querySelector('.paper').replaceChildren(picture);
      painted.delete(tile);
      painted.set(tile, lookOf(tile));
      forget();
      return paintSoon(); // a finger comes first
    }
    if (next.length) paintSoon(AGAIN);
  }
  function forget() {
    for (const tile of painted.keys()) {
      if (painted.size <= MOST) return;
      if (seen.has(tile)) continue;
      tile.querySelector('.paper').replaceChildren();
      painted.delete(tile);
    }
  }

  // ---- the list ----

  const indexes = () => pages.flatMap(({ id }, i) => (chosen.has(id) ? [i] : []));
  /** Behind the last chosen page, else at the end. */
  const behind = () => (indexes().at(-1) ?? pages.length - 1) + 1;

  function tileOf({ id, turn }, i) {
    if (!tiles.has(id)) {
      const tile = make('button', { className: 'slide' }, make('span', { className: 'paper' }), make('span', { className: 'number' }), make('span', { className: 'sign' }, icon('check')));
      tile.tries = 0;
      tiles.set(id, tile);
      watch.observe(tile);
    }
    const tile = tiles.get(id);
    Object.assign(tile.dataset, { page: i, turn });
    Object.assign(tile, { ariaLabel: t('pages.page', { number: i + 1 }), ariaPressed: String(chosen.has(id)) });
    tile.querySelector('.number').textContent = String(i + 1);
    return tile;
  }
  function draw() {
    const top = list.scrollTop;
    pages = pdf.pages();
    const there = new Set(pages.map(({ id }) => id));
    for (const id of chosen) if (!there.has(id)) chosen.delete(id);
    for (const [id, tile] of tiles) {
      if (there.has(id)) continue;
      watch.unobserve(tile);
      seen.delete(tile);
      painted.delete(tile);
      tiles.delete(id);
    }
    const now = pages.map(tileOf);
    if (now.length !== list.children.length || now.some((tile, i) => tile !== list.children[i])) list.replaceChildren(...now);
    list.scrollTop = top;
    title.textContent = chosen.size ? t('pages.chosen', { count: chosen.size }) : t('pdf.pages');
    row.update();
    paintSoon();
  }
  /** Those become the chosen ones that have just come. */
  function chooseNew(first, count) {
    chosen.clear();
    for (const { id } of pdf.pages().slice(first, first + count)) chosen.add(id);
    draw();
    tiles.get(pages[first].id).scrollIntoView({ block: 'center' });
  }

  const carry = createCarry(list, {
    tiles: '.slide', placeOf: (tile) => Number(tile.dataset.page), draw,
    move: (place, before) => pdf.movePages(chosen.has(pages[place].id) ? indexes() : [place], before),
    tap(place) {
      const { id } = pages[place];
      if (!chosen.delete(id)) chosen.add(id);
      draw();
    },
    onLift(tile) {
      for (const [id, one] of tiles) one.classList.toggle('along', Boolean(tile) && one !== tile && chosen.has(id) && chosen.has(pages[Number(tile.dataset.page)].id));
    },
  });

  // ---- what can be done ----

  function step(way) {
    pdf[way]();
    painted.clear(); // it may have been something on a page
    for (const tile of tiles.values()) tile.tries = 0;
    draw();
  }
  function turn(angle) {
    pdf.turnPages(indexes(), angle);
    draw();
  }
  function remove() {
    const gone = indexes();
    if (gone.length === pages.length) return toast(t('pages.keepOne'));
    pdf.removePages(gone);
    draw();
    toast(t('pages.removed', { count: gone.length }));
  }
  function addBlank() {
    const before = behind();
    pdf.addPage(before);
    chooseNew(before, 1);
  }
  const fail = (file, problem) => ask({ title: t('pages.notAdded', { name: file.name }), text: t(`open.${problem}`), buttons: [{ id: 'ok', label: t('button.ok') }] });
  /** Its pages, for which its password may be needed. @returns {Promise<{bytes, hasContents}|null>} null: the person has no password */
  async function pagesOf(file) {
    const bytes = await platform.readFile(file.id);
    for (let password = ''; password !== null; password = await askPassword({ name: file.name, wrong: password !== '' })) {
      const found = pdf.pagesOut(bytes, password, null);
      if (!found.isLocked) return found;
    }
    return null;
  }
  async function addFile() {
    let file, wait = null;
    try {
      file = await platform.pickFile('pdf');
      if (!file) return;
      const text = make('p', { className: 'waiting', role: 'status', textContent: t('pages.adding') });
      wait = openSheet(t('pages.adding'), text);
      await new Promise((resolve) => setTimeout(resolve, 50)); // the engine makes the page stand still: the sheet comes before
      const found = await pagesOf(file), before = behind();
      if (!found || !text.isConnected) return;
      const count = found.bytes ? pdf.addPages(before, found.bytes) : 0;
      wait();
      if (!count) return await fail(file, 'damaged');
      chooseNew(before, count);
      toast(found.hasContents ? t('pages.addedWithout', { count }) : t('pages.added', { count }));
    } catch (error) {
      if (!error.code) console.error(error);
      await fail(file ?? { name: 'PDF' }, WHY.includes(error.code) ? error.code : 'failed');
    } finally {
      wait?.();
      draw();
    }
  }
  /** The chosen pages as a file, looked into before anybody gets it. */
  function apart(hand) {
    const wanted = indexes(), part = inShort(wanted);
    return async () => {
      if (pdf.password() && await ask({ title: t('pages.unlocked'), text: t('pages.unlocked.text', { name: name() }), buttons: ['make', 'cancel'].map((id) => ({ id, label: t(`button.${id}`) })) }) !== 'make') return;
      await hand(async () => {
        const all = await whole();
        if (!all) return null;
        const { bytes } = pdf.pagesOut(all.bytes, pdf.password(), wanted), found = bytes && pdf.look(bytes, '');
        if (found?.pages !== wanted.length) throw new Error(`${found?.pages} pages came out, not ${wanted.length}`);
        return { name: pdfName(`${name()} (${part.length > 30 ? t('pages.count', { count: wanted.length }) : part})`), mime: PDF, bytes };
      });
    };
  }

  const row = createRow(bar, createState(), (tool) => {
    if (isOff(tool, {})) return tool.hint && toast(t(tool.hint));
    tool.run();
    return row.update();
  });
  const forChosen = { isOff: () => !chosen.size, hint: 'pages.none' };
  row.fill([
    [
      { id: 'undo', name: t('undo'), icon: 'arrow-back-up', isOff: () => !pdf.can().undo, run: () => step('undo') },
      { id: 'redo', name: t('redo'), icon: 'arrow-forward-up', isOff: () => !pdf.can().redo, run: () => step('redo') },
    ],
    [{ id: 'all', name: t('pages.all'), icon: 'select-all', isOn: () => pages.length > 0 && chosen.size === pages.length, run() {
      const isAll = chosen.size === pages.length;
      chosen.clear();
      if (!isAll) for (const { id } of pages) chosen.add(id);
      draw();
    } }],
    [
      { id: 'left', name: t('pages.left'), icon: 'rotate-2', ...forChosen, run: () => turn(-90) },
      { id: 'right', name: t('pages.right'), icon: 'rotate-clockwise-2', ...forChosen, run: () => turn(90) },
      { id: 'remove', name: t('pages.remove'), icon: 'trash', ...forChosen, run: remove },
    ],
    [
      { id: 'blank', name: t('pages.blank'), icon: 'file-plus', run: addBlank },
      { id: 'add', name: t('pages.add'), icon: 'file-import', run: addFile },
    ],
    [
      { id: 'apart', name: t('pages.apart'), icon: 'file-type-pdf', ...forChosen, run: () => apart(work.keepPart)() },
      { id: 'sendApart', name: t('pages.send'), icon: 'share', ...forChosen, run: () => apart(work.sendPart)() },
    ],
  ]);

  dialog.addEventListener('close', () => {
    carry.end();
    watch.disconnect();
    clearTimeout(timer);
    onClose();
  });
  const here = pdf.current();
  draw();
  tiles.get(pages[here]?.id)?.scrollIntoView({ block: 'center' });
}
