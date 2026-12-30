import assert from 'node:assert/strict';
import { crc32, deflateSync } from 'node:zlib';

/** The colour of the pictures: red, green, blue. */
const COLOUR = [30, 120, 200];

/** A PNG of any size in one colour. */
export function png(width, height) {
  const chunk = (type, data) => {
    const body = Buffer.concat([Buffer.from(type), data]), whole = Buffer.alloc(body.length + 8);
    whole.writeUInt32BE(data.length);
    body.copy(whole, 4);
    whole.writeUInt32BE(crc32(body), body.length + 4);
    return whole;
  };
  const header = Buffer.alloc(13);
  header.writeUInt32BE(width);
  header.writeUInt32BE(height, 4);
  header.set([8, 2], 8); // 8 bits for each of red, green and blue
  const line = Buffer.concat([Buffer.alloc(1), Buffer.alloc(width * 3, Buffer.from(COLOUR))]); // 0: no filter
  return Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), chunk('IHDR', header),
    chunk('IDAT', deflateSync(Buffer.concat(Array(height).fill(line)))), chunk('IEND', Buffer.alloc(0))]);
}

export const dataUrl = (picture) => `data:image/png;base64,${Buffer.from(picture).toString('base64')}`;

/** A JPEG in the same colour, made by the page. → its address: data:… */
export const jpegUrl = (page, width, height) => page.evaluate(([width, height, colour]) => {
  const canvas = Object.assign(document.createElement('canvas'), { width, height }), paper = canvas.getContext('2d');
  paper.fillStyle = `rgb(${colour})`;
  paper.fillRect(0, 0, width, height);
  return canvas.toDataURL('image/jpeg', 1);
}, [width, height, COLOUR]);
export const bytesOf = (dataUrl) => new Uint8Array(Buffer.from(dataUrl.split(',')[1], 'base64'));

/** The same as the camera of a phone makes it that is held upright: on its side, with the note "turn it" and the place on earth. */
export async function photo(page, width, height) {
  const picture = await jpegUrl(page, width, height);
  const number = (value, size) => Array.from({ length: size }, (_, i) => (value >> (8 * i)) & 255);
  const field = (name, type, count, value) => [...number(name, 2), ...number(type, 2), ...number(count, 4), ...number(value, 4)];
  const notes = [...Buffer.from('Exif\0\0II*\0'), ...number(8, 4),
    ...number(2, 2), ...field(0x112, 3, 1, 6), ...field(0x8825, 4, 1, 38), ...number(0, 4), // to the right by 90°, and where the place is
    ...number(1, 2), ...field(1, 2, 2, 'N'.charCodeAt(0)), ...number(0, 4)];
  const [start, rest] = [[0, 2], [2]].map((part) => bytesOf(picture).subarray(...part));
  return Buffer.concat([start, Buffer.from([0xff, 0xe1, (notes.length + 2) >> 8, (notes.length + 2) & 255, ...notes]), rest]);
}

/** How large a picture is on the screen: [width, height] */
export const sizeOf = (page, picture) => page.evaluate(async (bytes) => {
  const { width, height } = await createImageBitmap(new Blob([Uint8Array.fromBase64(bytes)]));
  return [width, height];
}, Buffer.from(picture).toString('base64'));

/** Whether something on the screen, like the answer of findPicture(), has the shape of a picture of this size. */
export function hasShape({ left, top, right, bottom }, width, height) {
  const shape = (right - left) / (bottom - top);
  assert.ok(Math.abs(shape / (width / height) - 1) < 0.1, `${shape} instead of ${width / height}`);
}

/** The colours of the four drawings in drawings.docx, .xlsx and .pptx. */
export const DRAWINGS = [[200, 30, 30], [30, 150, 60], [30, 60, 200], [220, 160, 0]];

/** Where a picture of png() or jpegUrl(), or of another colour, is in the file on the screen: {left, top, right, bottom}, or null when it can't be seen. */
export const findPicture = (page, colour = COLOUR) => page.evaluate(([red, green, blue]) => {
  for (const canvas of document.querySelectorAll('#holder canvas:not(#id_panel_thumbnails *)')) {
    const { width, height } = canvas, place = canvas.getBoundingClientRect(), xs = [], ys = [];
    if (!width || !height || !place.width) continue;
    const { data } = canvas.getContext('2d').getImageData(0, 0, width, height);
    for (let at = 0; at < data.length; at += 4) {
      if (Math.abs(data[at] - red) + Math.abs(data[at + 1] - green) + Math.abs(data[at + 2] - blue) > 6) continue; // a JPEG is not exact
      xs.push(at / 4 % width);
      ys.push(Math.floor(at / 4 / width));
    }
    if (!xs.length) continue;
    const edge = (values, start, scale, end) => start + values.reduce((a, b) => Math[end ? 'max' : 'min'](a, b)) * scale;
    const scaleX = place.width / width, scaleY = place.height / height;
    return { left: edge(xs, place.x, scaleX), top: edge(ys, place.y, scaleY), right: edge(xs, place.x, scaleX, true), bottom: edge(ys, place.y, scaleY, true) };
  }
  return null;
}, colour);
