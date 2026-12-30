// The pages of a PDF as pictures, and their text. draw.js makes both beside the page, one after the other, so that nothing
// stands still for them. This side knows what is needed next, and keeps what may soon be needed again.

const LARGEST = 100e6; // bytes of a file, for the one who draws has a copy of it
const ROOM = 96e6, TEXTS = 64e6; // bytes for all pictures, and for the text that nobody has asked for yet
const REST = 150; // ms. While two fingers change the size, a page is only stretched

const sizeOf = ({ width, height }) => 4 * width * height;
const isSame = (one, other) => one?.width === other.width && one.height === other.height && one.color === other.color;

/**
 * @param {object} options
 * @param {(name: string, style: number) => Promise<string>} options.pickFont  the file in the app that takes the place of a font
 * @param {Worker} [options.worker]
 */
export function createPictures({ pickFont, worker = new Worker(new URL('draw.js', import.meta.url)) }) {
  const kept = new Map(), texts = new Set(); // kept: {width, height, color, picture} by page, what was used last at the end. texts: the pages whose text is known
  let count = 0, isBroken = false, isBusy = false, timer; // count: of pages, as soon as the file is open there
  let seen = [], around = [], changed = 0; // what is wanted now, and when its size has changed
  let asked = [], room = TEXTS; // asked: pages whose text is needed at once
  const listeners = new Set(), tellPicture = (page) => listeners.forEach((fn) => fn(page)); // of pictures
  const opening = []; // who waits for the file to open, in turn
  let tellText = null; // no text is read before somebody listens

  function giveUp() {
    if (isBroken) return;
    isBroken = true;
    worker.terminate();
    for (const tell of opening.splice(0)) tell(null);
    tellPicture(null);
  }
  function send(work) {
    isBusy = true;
    worker.postMessage(work);
  }
  function next() {
    clearTimeout(timer);
    if (isBusy || isBroken || !count) return;
    const picture = [...seen, ...around].find((one) => !isSame(kept.get(one.page), one));
    if (picture) {
      const rest = kept.has(picture.page) ? changed + REST - Date.now() : 0;
      if (rest <= 0) return void send({ draw: picture });
      timer = setTimeout(next, rest);
    }
    if (!tellText) return;
    let page = asked.find((one) => !texts.has(one));
    if (page === undefined && !picture && room > 0) for (page = 0; texts.has(page);) ++page; // nothing else to do
    if (page < count) send({ read: page });
  }

  /** What has not been used for the longest time goes first, but never what is wanted now. */
  function makeRoom() {
    let left = ROOM;
    for (const one of kept.values()) left -= sizeOf(one);
    for (const [page, one] of kept) {
      if (left >= 0) return;
      if ([...seen, ...around].some((wanted) => wanted.page === page)) continue;
      left += sizeOf(one);
      forget(page);
    }
  }
  function forget(page) {
    kept.get(page)?.picture?.close();
    kept.delete(page);
  }

  const answers = {
    opened({ opened }) {
      const tell = opening.shift();
      count = opening.length ? 0 : opened?.length ?? 0;
      tell(opened);
    },
    font: async ({ font: { key, name, style } }) => worker.postMessage({ font: { key, id: await pickFont(name, style) } }),
    drawn({ drawn: { page, ...size }, picture }) {
      isBusy = false;
      const old = kept.get(page);
      kept.set(page, { ...size, picture });
      tellPicture(page); // nobody uses the old one after this
      old?.picture?.close();
      makeRoom();
    },
    read({ read, text }) {
      isBusy = false;
      texts.add(read);
      if (text && !asked.includes(read)) room -= text.length;
      asked = asked.filter((page) => page !== read);
      tellText(read, text);
    },
    fault: ({ fault }) => {
      console.error(fault);
      giveUp();
    },
  };
  worker.onmessage = ({ data }) => {
    for (const [name, answer] of Object.entries(answers)) if (name in data) answer(data);
    next();
  };
  worker.onerror = (event) => {
    event.preventDefault(); // the page goes on without it, so nothing is wrong there
    if (event.message) console.error(event.message);
    giveUp();
  };

  return {
    /**
     * @param {Uint8Array|null} bytes  null: the same file again, with another password
     * @returns {Promise<{width: number, height: number, turn: number}[]|null>} the pages, in inches. null: not without the right password, or not here at all
     */
    open: (bytes, password) => new Promise((resolve) => {
      if (isBroken || bytes?.length > LARGEST) {
        giveUp();
        resolve(null);
        return;
      }
      opening.push(resolve);
      count = 0;
      worker.postMessage({ open: { bytes, password } });
    }),
    /** Somebody else draws from now on. */
    giveUp,
    /** @param {(page: number|null) => void} fn  gets the page that there is a new picture of. null: there will be none any more. @returns {() => void} ends it */
    onPicture(fn) {
      listeners.add(fn);
      return () => listeners.delete(fn);
    },
    /** @param {(page: number, text: Uint8Array|null) => void} fn */
    onText(fn) {
      tellText = fn;
      next();
    },
    /** @returns {ImageBitmap|null|undefined} the picture that there is, perhaps of another size. null: none yet. undefined: there will be none, so somebody else has to draw this page */
    take(page, width, height, color) {
      const one = kept.get(page);
      if (isBroken || (one && !one.picture && isSame(one, { width, height, color }))) return undefined;
      if (!one?.picture) return null;
      kept.delete(page);
      kept.set(page, one);
      return one.picture;
    },
    /**
     * What is needed from now on, the most urgent first. Nothing else is drawn any more.
     * @param {{page: number, width: number, height: number, color: number}[]} seenNow  what is on the screen
     * @param {typeof seenNow} aroundNow  what may be there next. Of large pictures there is only room for some
     */
    want(seenNow, aroundNow) {
      const hasChanged = seenNow.some((one) => seen.concat(around).some((old) => old.page === one.page && !isSame(old, one)));
      if (hasChanged) changed = Date.now();
      seen = seenNow;
      let left = seen.reduce((sum, one) => sum - sizeOf(one), ROOM);
      around = aroundNow.filter((one) => (left -= sizeOf(one)) > 0);
      next();
    },
    /** @returns {boolean} whether everything on the screen is there as sharp as it can be */
    isDone: () => isBroken || (count > 0 && seen.every((one) => isSame(kept.get(one.page), one))),
    /** The text of these pages comes before all others. @returns {boolean} whether it comes at all */
    readFirst(pages) {
      if (isBroken) return false;
      asked = pages.filter((page) => !texts.has(page));
      next();
      return true;
    },
  };
}
