// The title and the description of something that is no text, for people who can't see it.
import { t } from '../../strings.js';

/**
 * A page with both.
 * @param {string} id
 * @param {() => {title: string, words: string}} now
 * @param {(texts: {title: string, words: string}) => void} put
 */
export function wordsPage(id, now, put) {
  const texts = { title: '', words: '' };
  const written = (id, key) => ({ id, field: 'text', value: () => texts[key], set: (text) => { texts[key] = text; } });
  return {
    id, value: () => now().title || now().words,
    opens() { ({ title: texts.title, words: texts.words } = now()); },
    page: () => [
      written('wordsTitle', 'title'), written('wordsText', 'words'),
      { id: 'wordsMake', icon: 'check', run: () => put({ title: texts.title.trim(), words: texts.words.trim() }), returns: true },
    ],
  };
}
