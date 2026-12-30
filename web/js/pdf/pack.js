// What a backup of a PDF holds: a line of JSON, and behind it what the engine tells of the changes since the file was opened.
// The file itself lies beside it, as `base` among the media (see drafts.js), for it is large and stays the same.

/**
 * @param {{base: string, password: string, pages: number, marks: number, texts: Object<string, string>, changes: Uint8Array|null}} what  pages, marks: how many the file has with the changes. texts: what was written into the fields of a form, by their names
 * @returns {Uint8Array}
 */
export function pack({ changes, ...what }) {
  const head = new TextEncoder().encode(`${JSON.stringify(what)}\n`), bytes = new Uint8Array(head.length + (changes?.length ?? 0));
  bytes.set(head);
  if (changes) bytes.set(changes, head.length);
  return bytes;
}

/** The way back. */
export function unpack(bytes) {
  const end = bytes.indexOf(10), changes = bytes.slice(end + 1);
  return { ...JSON.parse(new TextDecoder().decode(bytes.subarray(0, end))), changes: changes.length ? changes : null };
}
