// Sound and video from the phone, made ready for a slide: what kind it is, and what is seen of it as long as it does not play.
import { MEDIA_TYPES } from '../converter/media-types.js';

const MOST = 50 * 2 ** 20; // bytes. The whole file has to fit into the memory of a phone several times
const LONGEST_SIDE = 1280, SOUND_SIDE = 76, PATIENCE = 20_000; // px, px on the slide, ms
const FOR_OFFICE = ['mp4', 'mov', 'mp3', 'm4a', 'wav'];

// The first letters tell what a file is, whatever its name says.
const SIGNS = Object.entries({
  mov: /^[^]{4}ftypqt/, mp4: /^[^]{4}ftyp/, webm: /^\x1a\x45\xdf\xa3/, wav: /^RIFF[^]{4}WAVE/, mp3: /^(ID3|\xff[\xe2\xe3\xf2\xf3\xfa\xfb])/, aac: /^\xff[\xf0\xf1\xf8\xf9]/, ogg: /^OggS/, flac: /^fLaC/, amr: /^#!AMR/,
});
function endingOf(bytes, isVideo) {
  const start = String.fromCharCode(...bytes.subarray(0, 16)), [ending] = SIGNS.find(([, sign]) => sign.test(start)) ?? [];
  return isVideo || !['mp4', 'mov'].includes(ending) ? ending : 'm4a'; // the same kind of file without a picture in it
}

export class MediaError extends Error {
  /** @param {'large'|'unknown'} code  unknown: this phone cannot play it */
  constructor(code) {
    super(code);
    this.code = code;
  }
}

/**
 * @param {'video'|'sound'} kind
 * @returns {Promise<{film: Blob, ending: string, isVideo: boolean, picture: Blob, width: number, height: number, isForOffice: boolean}|null>}
 *   null when the person went back. width and height: on the slide, in px. isForOffice: PowerPoint can play it, too
 */
export async function chooseMedia(platform, kind) {
  const file = await platform.pickFile(kind), isVideo = kind === 'video';
  if (!file) return null;
  if (file.size > MOST) throw new MediaError('large');
  const bytes = await platform.readFile(file.id), ending = endingOf(bytes, isVideo);
  if (bytes.length > MOST) throw new MediaError('large');
  if (!ending || (isVideo && !MEDIA_TYPES[ending].startsWith('video/'))) throw new MediaError('unknown');
  const film = new Blob([bytes], { type: MEDIA_TYPES[ending] });
  return { film, ending, isVideo, ...(await lookOf(film, isVideo)), isForOffice: FOR_OFFICE.includes(ending) };
}

/** The first picture of a video. Of a sound a loudspeaker, when it can be played. */
async function lookOf(film, isVideo) {
  const address = URL.createObjectURL(film), element = Object.assign(document.createElement(isVideo ? 'video' : 'audio'), { muted: true, preload: 'auto', playsInline: true });
  const comes = (event) => new Promise((resolve, reject) => {
    element.addEventListener(event, resolve, { once: true });
    element.addEventListener('error', reject, { once: true });
    setTimeout(reject, PATIENCE);
  });
  try {
    const isReady = comes('loadeddata');
    element.src = address;
    await isReady;
    if (!isVideo) return { picture: await loudspeaker(), width: SOUND_SIDE, height: SOUND_SIDE };
    const { videoWidth: width, videoHeight: height } = element;
    if (!width) throw new MediaError('unknown');
    const isThere = comes('seeked');
    element.currentTime = 0.01; // a phone decodes nothing before it has to
    await isThere;
    const scale = Math.min(1, LONGEST_SIDE / Math.max(width, height)), paper = new OffscreenCanvas(Math.round(width * scale), Math.round(height * scale));
    paper.getContext('2d').drawImage(element, 0, 0, paper.width, paper.height);
    return { picture: await paper.convertToBlob({ type: 'image/jpeg', quality: 0.9 }), width, height };
  } catch {
    throw new MediaError('unknown');
  } finally {
    element.removeAttribute('src');
    URL.revokeObjectURL(address);
  }
}

function loudspeaker() {
  const paper = new OffscreenCanvas(240, 240), pen = paper.getContext('2d'); // ten times the measures of our icons
  pen.scale(10, 10);
  Object.assign(pen, { strokeStyle: '#595959', fillStyle: '#595959', lineWidth: 1.6, lineCap: 'round', lineJoin: 'round' });
  const box = new Path2D('M6 15H4a1 1 0 0 1-1-1v-4a1 1 0 0 1 1-1h2l3.5-4.5A.8.8 0 0 1 11 5v14a.8.8 0 0 1-1.5.5z');
  pen.fill(box);
  pen.stroke(box);
  pen.stroke(new Path2D('M15 8a5 5 0 0 1 0 8M17.7 5a9 9 0 0 1 0 14'));
  return paper.convertToBlob({ type: 'image/png' });
}

const LONGEST = 60, RATE = 44_100; // seconds, and how many samples each has

/**
 * A short sound for a transition. PowerPoint takes nothing but wav there, so all others become one.
 * @returns {Promise<{sound: Blob, ending: 'wav', name: string}|null>} null when the person went back
 */
export async function chooseShortSound(platform) {
  const file = await platform.pickFile('sound');
  if (!file) return null;
  if (file.size > MOST) throw new MediaError('large');
  const bytes = await platform.readFile(file.id), ending = endingOf(bytes, false), name = `${file.name.replace(/\.\w+$/, '')}.wav`;
  if (!ending) throw new MediaError('unknown');
  const samples = await new OfflineAudioContext(1, 1, RATE).decodeAudioData(bytes.slice().buffer).catch(() => { throw new MediaError('unknown'); });
  if (samples.duration > LONGEST) throw new MediaError('large');
  return { sound: new Blob([ending === 'wav' ? bytes : wavOf(samples)], { type: MEDIA_TYPES.wav }), ending: 'wav', name };
}

/** @param {AudioBuffer} samples  @returns {Uint8Array} */
function wavOf(samples) {
  const count = Math.min(2, samples.numberOfChannels), size = samples.length * count * 2, bytes = new Uint8Array(44 + size), data = new DataView(bytes.buffer);
  const word = (at, letters) => bytes.set([...letters].map((letter) => letter.charCodeAt(0)), at);
  word(0, 'RIFF');
  data.setUint32(4, 36 + size, true);
  word(8, 'WAVEfmt ');
  data.setUint32(16, 16, true);
  data.setUint16(20, 1, true); // plain numbers
  data.setUint16(22, count, true);
  data.setUint32(24, samples.sampleRate, true);
  data.setUint32(28, samples.sampleRate * count * 2, true);
  data.setUint16(32, count * 2, true);
  data.setUint16(34, 16, true);
  word(36, 'data');
  data.setUint32(40, size, true);
  for (let channel = 0; channel < count; channel++) {
    const its = samples.getChannelData(channel);
    for (let i = 0; i < its.length; i++) data.setInt16(44 + (i * count + channel) * 2, Math.max(-1, Math.min(1, its[i])) * 0x7fff, true);
  }
  return bytes;
}
