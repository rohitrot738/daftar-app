// The real phone. Questions go to the Android app through window.DaftarAndroid (Bridge.kt) and are
// answered with window.daftarAnswer. Bytes come with fetch (AppServer.kt) and go over in pieces as
// base64, for a page can hand Android nothing but text.
import { PlatformError, checkStorePath } from './platform.js';

const PIECE = 768 * 1024; // bytes. The page stands still while Android takes one.

function asBase64(bytes) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result.slice(reader.result.indexOf(',') + 1));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(new Blob([bytes]));
  });
}

/** @returns {Promise<Uint8Array|null>} null: there is no such file in the store */
async function read(from, query) {
  let response, content;
  try {
    response = await fetch(`/bridge/${from}?${new URLSearchParams(query)}`);
    content = await response.arrayBuffer();
  } catch (error) { // it broke off
    throw new PlatformError('io', error.message);
  }
  if (response.status === 204) return null;
  if (!response.ok) throw new PlatformError(new TextDecoder().decode(content));
  return new Uint8Array(content);
}

export function createPlatform() {
  const android = window.DaftarAndroid;
  const waiting = new Map();
  let last = Math.floor(Math.random() * 2 ** 30); // an answer for the page before must not find a question here
  let pause = () => {}, back = () => false, receive = () => {}, load = () => {};

  window.daftarPause = () => pause();
  window.daftarBack = () => back();
  window.daftarReceived = () => receive();
  window.daftarLoaded = (percent) => load(percent);
  window.daftarAnswer = (id, ok, value) => {
    const question = waiting.get(id);
    waiting.delete(id);
    if (ok) question?.resolve(value);
    else question?.reject(new PlatformError(value.code, value.message));
  };

  const ask = (method, args = {}) => new Promise((resolve, reject) => {
    waiting.set(++last, { resolve, reject });
    android.call(last, method, JSON.stringify(args));
  });

  /** @returns {Promise<string>} what the app calls the bytes. If it could not take them all, the question with this name says why. */
  async function send(bytes) {
    const upload = android.uploadBegin();
    for (let at = 0; at < bytes.length; at += PIECE)
      if (!android.uploadChunk(upload, await asBase64(bytes.subarray(at, at + PIECE)))) break;
    return upload;
  }

  return {
    pickFile: (kind) => ask('pickFile', { kind }),
    pickFiles: (kind) => ask('pickFiles', { kind }),
    createFile: (name, mime) => ask('createFile', { name, mime }),
    describeFile: (id) => ask('describeFile', { id }),
    readFile: (id) => read('document', { id }),
    writeFile: async (id, bytes) => ask('writeFile', { id, upload: await send(bytes) }),

    sendFile: async (name, mime, bytes) => ask('sendFile', { name, mime, upload: await send(bytes) }),
    printPdf: async (name, bytes) => ask('printPdf', { name, upload: await send(bytes) }),
    openLink: (address) => ask('openLink', { address }),
    received: () => ask('received'),
    onReceived: (fn) => { receive = fn; },

    async readStore(path) {
      checkStorePath(path);
      return read('store', { path });
    },
    async writeStore(path, bytes) {
      checkStorePath(path);
      await ask('writeStore', { path, upload: await send(bytes) });
    },
    async listStore(path) {
      checkStorePath(path);
      return ask('listStore', { path });
    },
    async removeStore(path) {
      checkStorePath(path);
      await ask('removeStore', { path });
    },

    findUpdate: () => ask('findUpdate'),
    loadUpdate: () => ask('loadUpdate'),
    dropUpdate: () => ask('dropUpdate'),
    installUpdate: () => ask('installUpdate'),
    onLoaded: (fn) => { load = fn; },

    fullScreen: (way) => ask('fullScreen', { way }),
    copy: (text, html) => ask('copy', { text, html }),
    paste: () => ask('paste'),

    onPause: (fn) => { pause = fn; },
    onBack: (fn) => { back = fn; },
  };
}
