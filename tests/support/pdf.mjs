import { page } from './app.mjs';

/** What the app finds in a finished PDF: {pages, marks, texts}, or null when it does not open. */
export const lookInto = (bytes, password = '') => page.evaluate(async ([file, password]) => (await import('/js/pdf/look.js')).lookInto(Uint8Array.fromBase64(file), password),
  [Buffer.from(bytes).toString('base64'), password]);
