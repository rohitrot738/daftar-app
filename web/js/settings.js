import { readJson, writeJson } from './platform.js';

const PATH = 'settings.json';

export function createSettings(platform) {
  const all = () => readJson(platform, PATH, {});
  return {
    get: async (key) => (await all())[key],
    set: async (key, value) => writeJson(platform, PATH, { ...await all(), [key]: value }),
  };
}
