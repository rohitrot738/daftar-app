// Which page a file of the phone belongs to: that of an editor, or the one that shows PDFs.
import { ConvertError } from './converter/error.js';
import { formatOf } from './converter/foreign.js';
import { inspect } from './converter/parts.js';
import { typeOfName } from './files.js';
import { PlatformError } from './platform.js';
import { t } from './strings.js';
import { ask } from './ui.js';

/** @param {'word'|'cell'|'slide'|'pdf'} type  @param {{file: string}|{draft: string}|{new: 1}} what */
export const addressOf = (type, what) => `/ui/editor/page/${type === 'pdf' ? 'pdf' : 'main'}/index.html?${new URLSearchParams({ type, ...what })}`;

async function typeOf(platform, { id, name }, isTrusted) {
  const byName = isTrusted ? typeOfName(name) ?? (/\.pdf$/i.test(name) ? 'pdf' : null) : null;
  if (byName) return byName;
  const bytes = await platform.readFile(id), format = formatOf(name, bytes);
  if (!format || typeOfName(`.${format.ext}`)) return inspect(bytes).type; // it says what is wrong
  if (!format.type) throw new ConvertError('password'); // the page of the editor could ask for it, but which one?
  return format.type;
}

/**
 * Finds a file and opens it, or tells the person why that can't be.
 * @param {() => Promise<FileInfo|null>} find
 * @param {(type: 'word'|'cell'|'slide'|'pdf', file: FileInfo) => void} open
 * @param {{isTrusted: boolean}} [options]  false: looks into a file that is called .docx, too, before what is open now is left for it
 */
export async function openFound(platform, find, open, { isTrusted = true } = {}) {
  let file;
  try {
    file = await find();
    if (!file) return;
    open(await typeOf(platform, file, isTrusted), file);
  } catch (error) {
    if (!(error instanceof ConvertError || error instanceof PlatformError)) throw error;
    await ask({ title: file ? t('notOpened', { name: file.name }) : t('fileNotOpened'), text: t(`open.${error.code}`), buttons: [{ id: 'ok', label: t('button.ok') }] });
  }
}
