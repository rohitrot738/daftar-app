// Cut, copy and paste, for the small menu beside what is chosen and for the menu "home".
import { t } from '../strings.js';
import { toast } from '../ui.js';
import { createClip } from './clip.js';
import { isSame } from './selection.js';

const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

export function createCopying(engine, platform) {
  const clip = createClip(platform);

  /** What is cut leaves the file only after the phone has it. */
  async function copy(cut) {
    const chosen = engine.selection();
    let isTold;
    try {
      isTold = await clip.copy(engine.copy(false));
    } catch {
      return toast(t('notCopied'));
    }
    if (cut && isSame(chosen, engine.selection())) engine.copy(true);
    else if (!isTold) toast(t('copied'));
  }

  /** @param {{onlyText?: boolean, way?: object}} [how]  onlyText: it takes on the look of the place where it comes. way: see pasteAs() of the engine */
  async function paste({ onlyText = false, way } = {}) {
    try {
      const { text, html, pictures } = await clip.paste();
      if (!text && (onlyText || !html)) return toast(t('nothingToPaste'));
      let missing = null;
      for (let tries = 0; missing === null; tries++) {
        if (tries === 30) throw new Error('the engine is busy');
        if (tries) await pause(100);
        missing = await (way ? engine.pasteAs(way, text, html, pictures) : onlyText ? engine.paste(text) : engine.paste(text, html, pictures));
      }
      if (missing) toast(t('picturesMissing'));
    } catch {
      toast(t('notPasted'));
    }
  }

  return { cut: () => copy(true), copy: () => copy(false), paste: () => paste(), pasteText: () => paste({ onlyText: true }), pasteAs: (way) => paste({ way }) };
}
