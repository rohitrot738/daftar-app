// What Word makes of a password that protects a file from changes, see ISO/IEC 29500-1, 17.15.1.29. Written apart from the
// engine, to judge what the engine writes and to make files as Word does.
import { createHash } from 'node:crypto';

const FIRST = [0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3];

/** The key of 32 bits that old versions of Word kept. The new ones make the hash from its digits. */
function digitsOf(password) {
  const bytes = [...password.slice(0, 15)].map((letter) => letter.charCodeAt(0) & 0xff || letter.charCodeAt(0) >> 8), { length } = bytes;
  let high = FIRST[length - 1], weight = 0x1021, low = 0;
  const turn = (value) => (value >> 14 & 1) | (value << 1 & 0x7fff);
  for (const byte of bytes.reverse()) {
    for (let bit = 0; bit < 8; bit++) {
      if (bit < 7 && byte >> bit & 1) high ^= weight;
      weight = weight << 1 ^ (weight & 0x8000 ? 0x11021 : 0);
    }
    low = turn(low) ^ byte;
  }
  low = turn(low) ^ length ^ 0xce4b;
  return [low & 0xff, low >> 8, high & 0xff, high >> 8].map((byte) => byte.toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** @param {string} salt  Base64 @returns {string} Base64 */
export function hashOf(password, salt, count) {
  let hash = createHash('sha512').update(Buffer.from(salt, 'base64')).update(Buffer.from(digitsOf(password), 'utf16le')).digest();
  const number = Buffer.alloc(4);
  for (let i = 0; i < count; i++) {
    number.writeUInt32LE(i);
    hash = createHash('sha512').update(hash).update(number).digest();
  }
  return hash.toString('base64');
}
