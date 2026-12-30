// Where somebody was in a PDF, so that it opens there again. A file from another app has another address each time,
// so its name and size tell which one it is.
import { readJson, writeJson } from '../platform.js';

const PATH = 'pdf-pages.json', LIMIT = 100;

export function createPlaces(platform) {
  const list = () => readJson(platform, PATH, []);
  const keyOf = ({ name, size }) => `${size} ${name}`;

  return {
    /** @returns {Promise<number>} from 0 */
    pageOf: async (file) => (await list()).find(({ key }) => key === keyOf(file))?.page ?? 0,
    async keep(file, page) {
      const key = keyOf(file), others = (await list()).filter((one) => one.key !== key);
      await writeJson(platform, PATH, [{ key, page }, ...others].slice(0, LIMIT));
    },
  };
}
