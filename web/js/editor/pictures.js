// A picture from the phone, made ready for the file: the right way up, not bigger than a page can
// show, and without what a camera writes into it, like the place where it was taken.
const LONGEST_SIDE = 2048;
const PNG = [0x89, 0x50, 0x4e, 0x47];

/** @returns {Promise<Blob|null>} null when the person went back. Fails when it is no picture. */
export async function choosePicture(platform) {
  const file = await platform.pickFile('image');
  return file && ready(await platform.readFile(file.id));
}

/** Several at once. @returns {Promise<{pictures: Blob[], areAll: boolean}>} areAll: none of the files was no picture */
export async function choosePictures(platform) {
  const files = await platform.pickFiles('image'), pictures = [];
  for (const { id } of files) { // one after the other: a camera's pictures are large
    try {
      pictures.push(await ready(await platform.readFile(id)));
    } catch { /* it is told once for all of them */ }
  }
  return { pictures, areAll: pictures.length === files.length };
}

async function ready(bytes) {
  const picture = await createImageBitmap(new Blob([bytes]));
  const scale = Math.min(1, LONGEST_SIDE / Math.max(picture.width, picture.height));
  const canvas = new OffscreenCanvas(Math.round(picture.width * scale), Math.round(picture.height * scale));
  const paper = canvas.getContext('2d');
  const type = PNG.every((byte, i) => bytes[i] === byte) ? 'image/png' : 'image/jpeg';
  if (type === 'image/jpeg') { // it has no transparent places
    paper.fillStyle = '#fff';
    paper.fillRect(0, 0, canvas.width, canvas.height);
  }
  paper.imageSmoothingQuality = 'high';
  paper.drawImage(picture, 0, 0, canvas.width, canvas.height);
  picture.close();
  return canvas.convertToBlob({ type, quality: 0.9 });
}
