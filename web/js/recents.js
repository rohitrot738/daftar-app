import { readJson, writeJson } from './platform.js';

const PATH = 'recents.json';
const LIMIT = 20;

export function createRecents(platform) {
  const list = () => readJson(platform, PATH, []);
  const others = async (id) => (await list()).filter((file) => file.id !== id);

  return {
    list,
    async add({ id, name }, type) {
      const files = [{ id, name, type, openedAt: Date.now() }, ...await others(id)];
      await writeJson(platform, PATH, files.slice(0, LIMIT));
    },
    async remove(id) {
      await writeJson(platform, PATH, await others(id));
    },
  };
}
