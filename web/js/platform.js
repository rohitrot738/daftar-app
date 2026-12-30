// The one interface between the app's pages and the phone. platform-android.js talks to
// the Android app. platform-browser.js stands in for it when the pages run in a browser;
// it is left out of the APK, so the app can never mistake a pretend phone for the real one.
//
// FileInfo = {id, name, size, writable, passing}
// passing: true when another app lets us have the file for now only, so that it cannot be opened again later
//
// pickFile(kind)            'document', 'image', 'video', 'sound' or 'pdf' → FileInfo, or null when the user went back
// pickFiles(kind)           several at once → [FileInfo], empty when the user went back
// createFile(name, mime)    asks where to put a new file → FileInfo or null
// describeFile(id)          → FileInfo, or null when the file is gone or out of reach
// readFile(id)              → Uint8Array
// writeFile(id, bytes)      resolves only after the file was read back and is the same
// sendFile(name, mime, bytes)  Android's screen for choosing an app that takes the file is open
// printPdf(name, bytes)     Android's screen for printing is open
// openLink(address)         another app opens it: http, https, mailto or tel. PlatformError 'picker': there is none
// received()                the file that another app has opened with ours → FileInfo, or null. Each comes once
// onReceived(fn)            fn runs when such a file comes while a page is open
// readStore(path)           the app's own folder on the phone → Uint8Array or null
// writeStore(path, bytes)   the whole file or nothing
// listStore(folder)         everything below it → [{path, size, modified}]
// removeStore(path)         a file, or a folder with everything in it
// findUpdate()              asks the internet for a new version of the app → {version, size, notes: {hi, en}}, or null.
//                           Nothing else here goes to the internet
// loadUpdate()              loads it. PlatformError 'stopped' after dropUpdate()
// onLoaded(fn)              fn gets how much of it is there, in percent
// dropUpdate()              what is there of it goes away
// installUpdate()           Android puts it in the place of this version, which ends the app → false when the person said no
// fullScreen(way)           'landscape' or 'portrait': the page has the whole screen, held that way,
//                           and the screen stays on. null: as before
// copy(text, html)          the phone's clipboard. → whether the phone itself tells the person about it
// paste()                   → {text, html}, both empty when there is nothing in it
// onPause(fn)               fn runs when the app leaves the screen
// onBack(fn)                fn runs for the back key and says whether it did something

export class PlatformError extends Error {
  /**
   * @param {'gone'|'readonly'|'full'|'picker'|'io'|'offline'|'damaged'|'refused'|'stopped'} code  picker: the phone has no app
   *   for this. The last four are for a new version of the app. refused: by Android
   */
  constructor(code, message = code) {
    super(message);
    this.name = 'PlatformError';
    this.code = code;
  }
}

let platform;

export function getPlatform() {
  platform ??= import(window.DaftarAndroid ? './platform-android.js' : './platform-browser.js')
    .then((module) => module.createPlatform());
  return platform;
}

/** Refuses a path that could point outside the app's own folder. */
export function checkStorePath(path) {
  if (path.split('/').some((part) => ['', '.', '..'].includes(part))) throw new PlatformError('io', `bad path: ${path}`);
}

export async function readJson(platform, path, otherwise) {
  const bytes = await platform.readStore(path);
  if (!bytes) return otherwise;
  try {
    return JSON.parse(new TextDecoder().decode(bytes));
  } catch {
    return otherwise;
  }
}

export function writeJson(platform, path, value) {
  return platform.writeStore(path, new TextEncoder().encode(JSON.stringify(value)));
}
