// A phone in memory. The contract suite keeps it honest: it must do what the real one does.
import { PlatformError, checkStorePath } from '../../web/js/platform.js';

export function createFakePlatform() {
  const files = new Map(), store = new Map();
  let nextId = 1, clipboard = { text: '', html: '' };

  // What a test can do to the phone.
  const control = {
    files,
    log: [],          // every change, as "write <where>" or "remove <where>"
    failWhen: null,   // (path) => true makes that change to the private store fail
    picks: [],        // what the user chooses next: ids of files, or null for going back. For several at once a list of ids
    cancelCreate: false,
    addFile(name, bytes, { writable = true, full = false } = {}) {
      const id = `content://fake/${nextId++}`;
      files.set(id, { name, bytes, writable, full });
      return id;
    },
  };

  const info = (id) => {
    const { name, bytes, writable } = files.get(id);
    return { id, name, size: bytes.length, writable };
  };
  const existing = (id) => {
    if (!files.has(id)) throw new PlatformError('gone');
    return files.get(id);
  };
  const change = (action, path) => {
    checkStorePath(path);
    if (control.failWhen?.(path)) throw new PlatformError('io', `${action} ${path} was made to fail`);
    control.log.push(`${action} ${path}`);
  };
  const below = (path) => [...store.keys()].filter((key) => key === path || key.startsWith(`${path}/`));

  const platform = {
    async pickFile() {
      const id = control.picks.shift() ?? null;
      return id && info(id);
    },
    async pickFiles() {
      return (control.picks.shift() ?? []).map(info);
    },
    async createFile(name) {
      return control.cancelCreate ? null : info(control.addFile(name, new Uint8Array()));
    },
    async describeFile(id) {
      return files.has(id) ? info(id) : null;
    },
    async readFile(id) {
      return existing(id).bytes.slice();
    },
    async writeFile(id, bytes) {
      const file = existing(id);
      if (!file.writable) throw new PlatformError('readonly');
      if (file.full) throw new PlatformError('full');
      control.log.push(`write ${file.name}`);
      file.bytes = bytes.slice();
    },
    async sendFile(name, mime, bytes) {
      control.sent = { name, mime, bytes: bytes.slice() };
    },
    async printPdf(name, bytes) {
      control.printed = { name, bytes: bytes.slice() };
    },
    async received() {
      return null;
    },
    onReceived() {},
    async readStore(path) {
      checkStorePath(path);
      return store.get(path)?.bytes.slice() ?? null;
    },
    async writeStore(path, bytes) {
      change('write', path);
      store.set(path, { bytes: bytes.slice(), modified: Date.now() });
    },
    async listStore(folder) {
      checkStorePath(folder);
      return below(folder).map((path) => ({ path, size: store.get(path).bytes.length, modified: store.get(path).modified }));
    },
    async removeStore(path) {
      change('remove', path);
      for (const key of below(path)) store.delete(key);
    },
    async fullScreen(way) {
      control.fullScreen = way;
    },
    async copy(text, html) {
      clipboard = { text, html };
      return false;
    },
    async paste() {
      return { ...clipboard };
    },
    onPause(fn) {
      control.pause = fn;
    },
    onBack(fn) {
      control.back = fn;
    },
  };

  const given = {
    readonly: async () => control.addFile('सिर्फ़ पढ़ने के लिए.docx', Uint8Array.of(1, 2, 3), { writable: false }),
    gone: async () => 'content://fake/gone',
    full: async () => control.addFile('भरा फ़ोन.docx', Uint8Array.of(1), { full: true }),
  };

  return { platform, given, control };
}
