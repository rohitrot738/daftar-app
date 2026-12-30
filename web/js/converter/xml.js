// The XML inside Office files, read and changed as text: a worker has no parser, and all that nobody asked about stays as it was.

export const TAG = /<!--[^]*?-->|<\?[^]*?\?>|<(\/?)([\w:.-]+)(?:[^<>"']|"[^"<]*"|'[^'<]*')*?(\/?)>/g;

/** @returns {{start: string, children: {name: string, xml: string}[], end: string} | null} null when it breaks off */
export function takeApart(xml) {
  const children = [];
  let start, depth = 0, from = 0;
  for (const { 0: tag, 1: closes, 2: name, 3: isEmpty, index } of xml.matchAll(TAG)) {
    if (!name) continue; // a comment
    const to = index + tag.length;
    if (closes) depth--;
    else if (depth === 0) start = xml.slice(0, to);
    else if (depth === 1) from = index;
    if (depth === 0 && closes) return { start, children, end: xml.slice(index) };
    if (depth === 0 && isEmpty) return { start: start.replace(/\/>$/, '>'), children, end: `</${name}>${xml.slice(to)}` };
    if (depth === 1 && (closes || isEmpty)) children.push({ name: name.split(':').pop(), xml: xml.slice(from, to) });
    if (!closes && !isEmpty) depth++;
  }
  return null;
}

/** @returns {Record<string, string>} the attributes of a piece's first tag, written so that they fit between "" */
export function attributesOf(xml) {
  const [[start]] = xml.matchAll(TAG);
  return Object.fromEntries([...start.matchAll(/\s([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)]
    .map(([, name, value, other]) => [name, value ?? other.replaceAll('"', '&quot;')]));
}
