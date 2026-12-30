// A pretend phone for running the pages in a browser. Files and the private store live in
// IndexedDB, so they are still there after moving between pages. Not part of the APK.
import { PlatformError, checkStorePath } from './platform.js';

let database;

function open() {
  database ??= new Promise((resolve, reject) => {
    const request = indexedDB.open('pretend-phone', 1);
    request.onupgradeneeded = () => {
      request.result.createObjectStore('files', { keyPath: 'id' });
      request.result.createObjectStore('store', { keyPath: 'path' });
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
  return database;
}

async function run(table, mode, action) {
  const transaction = (await open()).transaction(table, mode);
  const request = action(transaction.objectStore(table));
  return new Promise((resolve, reject) => {
    transaction.oncomplete = () => resolve(request.result);
    transaction.onabort = () => reject(transaction.error);
  });
}
const get = (table, key) => run(table, 'readonly', (rows) => rows.get(key));
const put = (table, row) => run(table, 'readwrite', (rows) => rows.put(row));

// A path itself, and everything below it.
async function below(path) {
  const rows = await run('store', 'readonly', (all) => all.getAll(IDBKeyRange.bound(path, `${path}/\uffff`)));
  return rows.filter((row) => row.path === path || row.path.startsWith(`${path}/`));
}

const info = ({ id, name, bytes, writable, passing }) => ({ id, name, size: bytes.length, writable, ...(passing && { passing }) });

async function existing(id) {
  const file = await get('files', id);
  if (!file) throw new PlatformError('gone');
  return file;
}

/** Puts a file on the pretend phone. */
export async function addFile({ name, bytes, writable = true, full = false, passing = false }) {
  const file = { id: `browser:${Date.now()}-${crypto.randomUUID()}`, name, bytes, writable, full, passing };
  await put('files', file);
  return info(file);
}

const ACCEPTED = { image: 'image/*', video: 'video/*', sound: 'audio/*', pdf: 'application/pdf' };
/** @returns {Promise<File[]>} none when the person went back */
function chooseFiles(kind, multiple) {
  return new Promise((resolve) => {
    const input = Object.assign(document.createElement('input'), { type: 'file', accept: ACCEPTED[kind] ?? '', multiple });
    input.onchange = () => resolve([...input.files]);
    input.oncancel = () => resolve([]);
    input.click();
  });
}

export function createPlatform() {
  let pause = () => {}, back = () => false, receive = () => {}, load = () => {};
  window.daftarPause = () => pause();
  window.daftarBack = () => back();
  /** Another app opens a file of the pretend phone with ours. */
  window.daftarPass = (id) => {
    sessionStorage.received = id;
    receive();
  };
  document.addEventListener('visibilitychange', () => document.hidden && pause());

  async function pick(kind, areSeveral) {
    const found = [];
    for (const file of await chooseFiles(kind, areSeveral)) found.push(await addFile({ name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) }));
    return found;
  }
  return {
    pickFile: async (kind) => (await pick(kind, false))[0] ?? null,
    pickFiles: (kind) => pick(kind, true),
    async createFile(name) {
      const names = (await run('files', 'readonly', (rows) => rows.getAll())).map((file) => file.name);
      const [, stem, end = ''] = name.match(/^(.*?)(\.[^.]*)?$/);
      let free = name;
      for (let number = 1; names.includes(free); number++) free = `${stem} (${number})${end}`;
      return addFile({ name: free, bytes: new Uint8Array() });
    },
    async describeFile(id) {
      const file = await get('files', id);
      return file ? info(file) : null;
    },
    readFile: async (id) => (await existing(id)).bytes,
    async writeFile(id, bytes) {
      const file = await existing(id);
      if (!file.writable) throw new PlatformError('readonly');
      if (file.full) throw new PlatformError('full');
      await put('files', { ...file, bytes });
    },

    // Whoever tries the pages finds here what would have gone out.
    async sendFile(name, mime, bytes) { window.daftarSent = { name, mime, bytes }; },
    async printPdf(name, bytes) { window.daftarPrinted = { name, bytes }; },
    async openLink(address) { window.daftarOpened = address; },

    async received() {
      const id = sessionStorage.received;
      delete sessionStorage.received;
      const file = id && await get('files', id);
      return file ? info(file) : null;
    },
    onReceived: (fn) => { receive = fn; },

    async readStore(path) {
      checkStorePath(path);
      return (await get('store', path))?.bytes ?? null;
    },
    async writeStore(path, bytes) {
      checkStorePath(path);
      await put('store', { path, bytes, modified: Date.now() });
    },
    async listStore(folder) {
      checkStorePath(folder);
      return (await below(folder)).map(({ path, bytes, modified }) => ({ path, size: bytes.length, modified }));
    },
    async removeStore(path) {
      checkStorePath(path);
      for (const row of await below(path)) await run('store', 'readwrite', (rows) => rows.delete(row.path));
    },

    async copy(text, html) {
      const part = (type, value) => ({ [type]: new Blob([value], { type }) });
      await navigator.clipboard.write([new ClipboardItem({ ...part('text/plain', text), ...part('text/html', html) })]);
      return false;
    },
    async paste() {
      const [item] = await navigator.clipboard.read();
      const part = async (type) => (item?.types.includes(type) ? (await item.getType(type)).text() : '');
      return { text: await part('text/plain'), html: await part('text/html') };
    },

    // A test says what there is on the internet: window.daftarNews = { found, problem, isTaken }
    async findUpdate() {
      const { found = null, isOffline = false } = window.daftarNews ?? {};
      if (isOffline) throw new PlatformError('offline');
      return found;
    },
    async loadUpdate() {
      window.daftarDropped = false;
      for (let percent = 0; percent <= 100; percent += 10) {
        if (window.daftarDropped) throw new PlatformError('stopped');
        load(percent);
        await new Promise((resolve) => { setTimeout(resolve, 30); });
      }
      if (window.daftarNews.problem) throw new PlatformError(window.daftarNews.problem);
    },
    async dropUpdate() { window.daftarDropped = true; },
    async installUpdate() {
      window.daftarInstalled = true;
      return window.daftarNews.isTaken ? new Promise(() => {}) : false; // the app would end
    },
    onLoaded: (fn) => { load = fn; },

    async fullScreen(way) { window.daftarScreen = way; },

    onPause: (fn) => { pause = fn; },
    onBack: (fn) => { back = fn; },
  };
}
