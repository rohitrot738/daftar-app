/** A compound file, as Windows programs wrote them, with nothing but its directory. entries: [name, kind, left, right, child]. kind: 1 folder, 2 stream, 5 the root */
export function compound(entries) {
  const sectors = Math.ceil(entries.length / 4), bytes = Buffer.alloc(512 * (2 + sectors), 0xff);
  bytes.fill(0, 0, 76);
  Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(bytes);
  bytes.writeUInt16LE(9, 30); // a sector has 2 ** 9 bytes
  bytes.writeUInt32LE(1, 44); // one sector says which sector follows which. It is the first
  bytes.writeUInt32LE(1, 48); // the directory begins in the second
  bytes.writeInt32LE(-2, 68);
  bytes.writeUInt32LE(0, 76);
  bytes.writeInt32LE(-3, 512);
  for (let i = 1; i <= sectors; i++) bytes.writeInt32LE(i < sectors ? i + 1 : -2, 512 + 4 * i);
  entries.forEach(([name, kind, left = -1, right = -1, child = -1], i) => {
    const at = 1024 + 128 * i;
    bytes.fill(0, at, at + 128);
    bytes.write(name, at, 'utf16le');
    bytes.writeUInt16LE(2 * name.length + 2, at + 64);
    bytes[at + 66] = kind;
    [left, right, child].forEach((other, j) => bytes.writeInt32LE(other, at + 68 + 4 * j));
  });
  return new Uint8Array(bytes);
}
