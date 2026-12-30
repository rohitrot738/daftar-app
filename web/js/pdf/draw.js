// Draws the pages of a PDF and reads their text beside the page that shows them, which never stands still for that. It runs as
// a worker, with the part of the engine that knows PDFs and its own copy of the file. pictures.js tells it what to do, or look.js. A
// classic worker, because that part can only be loaded with importScripts.
const ROOT = new URL('../../', self.location.href), ENGINE = new URL('sdkjs/pdf/src/engine/', ROOT);
const HEAD = [0xA0, 0x66, 0xD6, 0x20, 0x14, 0x96, 0x47, 0xFA, 0x95, 0x69, 0xB8, 0x50, 0xB0, 0x41, 0x49, 0x48]; // hides the first 32 bytes of the app's fonts
const read = self.fetch.bind(self);
const fonts = new Map(), streams = [], ranges = []; // fonts: by name and style, as a file asks for them
let file = null, waiting = [], isReady; // waiting: what goes on as soon as a font is there
const ready = new Promise((resolve) => { isReady = resolve; });

/** A font that a file uses without having it. Only the engine in the page knows which of the app's own takes its place. */
class Font {
  constructor(name, style) {
    Object.assign(this, { name, style, status: -1, index: -1 });
  }
  GetID() { return `${this.name}|${this.style}`; }
  GetStatus() { return this.status; }
  GetStreamIndex() { return this.index; }
  LoadFontAsync() {
    this.status = 2; // on its way
    self.postMessage({ font: { key: this.GetID(), name: this.name, style: this.style } });
  }
  async come(id) {
    const data = new Uint8Array(await (await read(new URL(`fonts/${id}`, ROOT))).arrayBuffer());
    for (let i = 0; i < Math.min(32, data.length); i++) data[i] ^= HEAD[i % 16];
    this.index = streams.push({ data, size: data.length }) - 1;
    this.status = 0;
    this.externalCallback?.();
  }
}

// What that part of the engine looks for around it.
self.window = self;
self.AscFonts = {
  getSymbolRanges: () => ranges,
  getFontStream: (index) => streams[index],
  pickFont(name, style) {
    const key = `${name}|${style}`;
    if (!fonts.has(key)) fonts.set(key, new Font(name, style));
    return fonts.get(key);
  },
};
self.AscViewer = { onLoadModule: () => isReady() };
self.fetch = (what, options) => read(new URL(String(what).split('/').pop(), ENGINE), options); // it takes the place of the worker for its own
importScripts(new URL('fonts/AllFonts.js', ROOT).href, new URL('drawingfile.js', ENGINE).href);
for (let i = 0; i < self.__fonts_ranges.length; i += 3) {
  const [from, to, font] = self.__fonts_ranges.slice(i, i + 3);
  ranges.push({ getName: () => self.__fonts_infos[font][0], getStart: () => from, getEnd: () => to });
}

const LOCKED = 4;
/** @param {Uint8Array} [bytes]  only the first time. @returns {Promise<number>} what is wrong with it. 0: nothing */
async function load(bytes, password) {
  await ready;
  if (!file) {
    self.AscViewer.InitializeFonts();
    file = new self.AscViewer.CDrawingFile();
    file.onRepaintPages = goOn;
    file.onUpdateStatistics = () => {};
  }
  const fault = bytes ? file.loadFromData(bytes) : LOCKED;
  return fault === LOCKED && password ? file.loadFromDataWithPassword(password) : fault;
}
/** @param {{bytes?: Uint8Array, password?: string}} what */
async function open({ bytes, password }) {
  const fault = await load(bytes, password);
  if (!fault && file.isNeedCMap()) file.setCMap(new Uint8Array(await (await read(new URL('cmap.bin', ENGINE))).arrayBuffer()));
  self.postMessage({ opened: fault ? null : file.getPages().map(({ W, H, Dpi, Rotate }) => ({ width: W / Dpi, height: H / Dpi, turn: Rotate ?? 0 })), isLocked: fault === LOCKED });
}

/** For look.js: what is in a finished file. */
async function look({ bytes, password }) {
  const fault = await load(bytes, password), pages = fault ? 0 : file.getPages().length;
  self.postMessage({ looked: pages ? { pages, marks: file.getAnnotationsInfo().length, form: file.getInteractiveFormsInfo() } : null });
}

const goOn = () => waiting.splice(0).forEach((work) => work());
/** @returns {boolean} whether it waits for a font. The same work is done again then */
function waits(page, work) {
  if (!file.getPages()[page]?.fonts.length) return false;
  waiting.push(work);
  return true;
}

async function draw(wanted) {
  const { page, width, height, color } = wanted, pixels = file.getPagePixmap(page, width, height, color);
  if (!pixels && waits(page, () => draw(wanted))) return;
  const picture = pixels && await createImageBitmap(new ImageData(new Uint8ClampedArray(file.getUint8ClampedArray(pixels, 4 * width * height)), width, height));
  if (pixels) file.free(pixels);
  self.postMessage({ drawn: wanted, picture }, picture ? [picture] : []);
}

function readText(page) {
  const text = file.getGlyphs(page);
  if (!text && waits(page, () => readText(page))) return;
  file.destroyTextInfo();
  self.postMessage({ read: page, text: text && new Uint8Array(text) });
}

self.onmessage = ({ data }) => {
  if (data.open) open(data.open);
  else if (data.draw) draw(data.draw);
  else if (data.look) look(data.look);
  else if (data.font) fonts.get(data.font.key).come(data.font.id);
  else readText(data.read);
};
self.onunhandledrejection = ({ reason }) => self.postMessage({ fault: String(reason?.stack ?? reason) });
