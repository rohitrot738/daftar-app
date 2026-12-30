// The app's fonts for the converter. The engine wants the first bytes of each file masked (fonts/make_fonts.py), other programs don't.
const FOLDER = new URL('../../fonts/', import.meta.url);
const MASK = [0xa0, 0x66, 0xd6, 0x20, 0x14, 0x96, 0x47, 0xfa, 0x95, 0x69, 0xb8, 0x50, 0xb0, 0x41, 0x49, 0x48];
const MASKED = 32;

/** @param {string[]} files  their names, as AllFonts.js lists them  @returns {Promise<Record<string, Uint8Array>>} */
export async function readFonts(files) {
  return Object.fromEntries(await Promise.all(files.map(async (name) => {
    const response = await fetch(new URL(name, FOLDER));
    if (!response.ok) throw new Error(`font ${name}: ${response.status}`);
    const bytes = new Uint8Array(await response.arrayBuffer());
    for (let i = 0; i < MASKED; i++) bytes[i] ^= MASK[i % MASK.length];
    return [name, bytes];
  })));
}
