// Shows a name in the letters of its font, which the app's own pages do not have otherwise.

const MASK = [0xa0, 0x66, 0xd6, 0x20, 0x14, 0x96, 0x47, 0xfa, 0x95, 0x69, 0xb8, 0x50, 0xb0, 0x41, 0x49, 0x48]; // fonts/make_fonts.py
const MASKED = 32; // bytes

const faces = new Map(); // address → the name of the face, as soon as it is there

async function load(address) {
  const bytes = new Uint8Array(await (await fetch(address)).arrayBuffer());
  for (let i = 0; i < MASKED; i++) bytes[i] ^= MASK[i % MASK.length];
  const face = new FontFace(address, bytes);
  document.fonts.add(await face.load());
  return face.family;
}

/** @param {string} address  the engine's file with these letters */
export async function showIn(element, address) {
  if (!faces.has(address)) faces.set(address, load(address));
  element.style.fontFamily = `"${await faces.get(address)}"`;
}
