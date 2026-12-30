// The Android side of platform-android.js inside the page, for tests without a phone. It speaks as Bridge.kt
// and AppServer.kt do. That the real ones do too is shown on the emulator, by the same contract suite.
globalThis.pretendAndroid = () => {
  const documents = new Map(), store = new Map(), uploads = new Map();
  const control = { picks: [], uploadsStopAfter: Infinity, brokenReads: false, pieces: [] };
  let next = 1;

  const fault = (code) => Object.assign(new Error(code), { code });
  const info = (id) => {
    const { name, bytes, writable } = documents.get(id);
    return { id, name, size: bytes.length, writable };
  };
  const existing = (id) => documents.get(id) ?? (() => { throw fault('gone'); })();
  const below = (path) => [...store.keys()].filter((key) => key === path || key.startsWith(`${path}/`));
  function take(id) {
    const { pieces, stopped } = uploads.get(id);
    uploads.delete(id);
    if (stopped) throw fault('full');
    return Uint8Array.from(pieces.flatMap((piece) => [...piece]));
  }
  control.add = (file) => {
    const id = `content://pretend/बिल%20${next++}?a=1&b=+#x`; // an address with everything that has a meaning in a query
    documents.set(id, { writable: true, ...file });
    return id;
  };

  const methods = {
    pickFile: () => (control.picks.length ? info(control.picks.shift()) : null),
    pickFiles: () => (control.picks.shift() ?? []).map(info),
    createFile: ({ name }) => info(control.add({ name, bytes: new Uint8Array() })),
    describeFile: ({ id }) => (documents.has(id) ? info(id) : null),
    writeFile({ id, upload }) {
      const file = existing(id), bytes = take(upload);
      if (!file.writable) throw fault('readonly');
      if (file.full) throw fault('full');
      file.bytes = bytes;
    },
    sendFile: ({ name, mime, upload }) => { control.sent = { name, mime, bytes: [...take(upload)] }; },
    printPdf: ({ name, upload }) => { control.printed = { name, bytes: [...take(upload)] }; },
    received: () => (control.received ? info(control.received) : null),
    writeStore: ({ path, upload }) => { store.set(path, { bytes: take(upload), modified: Date.now() }); },
    listStore: ({ path }) => below(path).map((key) => ({ path: key, size: store.get(key).bytes.length, modified: store.get(key).modified })),
    removeStore: ({ path }) => { for (const key of below(path)) store.delete(key); },
    fullScreen: ({ way }) => { control.screen = way; },
    copy: (clip) => { control.clip = clip; return true; },
    paste: () => control.clip ?? { text: '', html: '' },
  };

  window.DaftarAndroid = {
    call(id, method, args) {
      control.lastCall = id;
      setTimeout(() => {
        let answer;
        try {
          answer = [true, methods[method](JSON.parse(args)) ?? null];
        } catch (error) {
          answer = [false, { code: error.code ?? 'io', message: error.message }];
        }
        window.daftarAnswer(id, ...JSON.parse(JSON.stringify(answer)));
      });
    },
    uploadBegin() {
      uploads.set(String(next), { pieces: [], stopped: false });
      return String(next++);
    },
    uploadChunk(id, base64) {
      const upload = uploads.get(id), piece = Uint8Array.from(atob(base64), (letter) => letter.charCodeAt(0));
      control.pieces.push(piece.length);
      if (upload.pieces.length >= control.uploadsStopAfter) upload.stopped = true;
      else upload.pieces.push(piece);
      return !upload.stopped;
    },
  };

  const fetchPages = window.fetch;
  window.fetch = async (address) => {
    const url = new URL(address, location.href);
    if (!url.pathname.startsWith('/bridge/')) return fetchPages(address);
    if (control.brokenReads) throw new TypeError('network error');
    const isDocument = url.pathname === '/bridge/document';
    const file = isDocument ? documents.get(url.searchParams.get('id')) : store.get(url.searchParams.get('path'));
    if (file) return new Response(file.bytes);
    return isDocument ? new Response('gone', { status: 404 }) : new Response(null, { status: 204 });
  };
  return control;
};
