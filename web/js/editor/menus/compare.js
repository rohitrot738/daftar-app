// The group "comparing" of the menu "review".
import { t } from '../../strings.js';

const WHAT = ['formatting', 'caseChanges', 'whiteSpace', 'tables', 'headersAndFooters', 'footNotes', 'textBoxes', 'comments'];

/** @param {(isCombining: boolean, what: object) => void} compare  lets the person choose the other file, and does it */
export function comparingGroup(compare) {
  const what = { letters: false, ...Object.fromEntries(WHAT.map((one) => [one, true])) };

  const settings = {
    id: 'compareWhat', needs: 'nothing',
    page: () => [
      ...WHAT.map((one) => ({ id: `compare-${one}`, name: t(`compare.${one}`), needs: 'nothing', isOn: () => what[one], run() { what[one] = !what[one]; } })),
      { id: 'compareLetters', needs: 'nothing', isOn: () => what.letters, run() { what.letters = !what.letters; } },
    ],
  };
  return {
    id: 'comparing',
    parts: [
      { id: 'compare', needs: 'decisions', page: () => [{ note: t('compare.note') }, { id: 'compareFile', icon: 'file-diff', needs: 'decisions', returns: true, run: () => compare(false, what) }, settings] },
      { id: 'combine', needs: 'decisions', page: () => [{ note: t('combine.note') }, { id: 'combineFile', icon: 'git-merge', needs: 'decisions', returns: true, run: () => compare(true, what) }, settings] },
    ],
  };
}
