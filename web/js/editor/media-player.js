// Plays the sound and video of a presentation. In the show a video lies over its picture and lets every finger through to
// the slides, for a swipe has to turn them. So it has a bar of its own to pause and wind it.
import { t } from '../strings.js';
import { icon, make, openScreen, toast } from '../ui.js';

const sayFault = (error) => { if (error?.name !== 'AbortError') toast(t('mediaFault')); }; // AbortError: it was stopped before it began
const clock = (seconds) => `${Math.floor(seconds / 60)}:${String(Math.floor(seconds % 60)).padStart(2, '0')}`;
const length = ({ duration }) => (Number.isFinite(duration) ? duration : 0);

/** One of them alone, on the whole screen. @param {{film: Blob, isVideo: boolean}} what */
export function playAlone({ film, isVideo }) {
  const address = URL.createObjectURL(film);
  const element = Object.assign(make(isVideo ? 'video' : 'audio', { id: 'alone', src: address, controls: true, playsInline: true }), { disablePictureInPicture: true });
  element.setAttribute('controlsList', 'nodownload nofullscreen noremoteplayback');
  const name = isVideo ? t('media.video') : t('media.sound');
  const close = openScreen(name, make('div', { className: 'alone' }, element, make('button', { id: 'aloneClose', type: 'button', ariaLabel: t('media.close'), onclick: () => close() }, icon('x'))), () => {
    element.pause();
    element.removeAttribute('src');
    URL.revokeObjectURL(address);
  });
  element.play().catch(sayFault);
}

/**
 * @param {(id: string) => object|null} find  what plays, where it is now
 * @returns {{films: HTMLElement, bar: HTMLElement, run: (command: string, what: object) => void, place: () => void, leave: () => void, stop: () => void}}
 *   films: goes over the slides. bar: over the films. run: see playMedia() of the engine. place: the screen has another size. leave: another slide has come.
 *   stop: all of it
 */
export function createMediaPlayer(find) {
  const playing = new Map(), goOn = new Set(); // id → its element, and what does not end with its slide
  const films = make('div', { id: 'films' });
  const toggle = make('button', { id: 'mediaToggle', type: 'button' }), at = make('input', { id: 'mediaAt', type: 'range', min: 0, step: 0.1, ariaLabel: t('media.at') }), time = make('output', {});
  const bar = make('div', { id: 'mediaBar', hidden: true }, toggle, at, time);
  let last = null; // the element that the bar is about

  function show() {
    bar.hidden = !last;
    if (!last) return;
    toggle.replaceChildren(last.paused ? icon('player-play') : icon('player-pause'));
    toggle.ariaLabel = last.paused ? t('media.play') : t('media.pause');
    at.max = length(last);
    at.value = last.currentTime;
    time.textContent = `${clock(last.currentTime)} / ${clock(length(last))}`;
  }
  const go = (element) => element.play().catch(sayFault);
  toggle.onclick = () => {
    if (last.paused) go(last);
    else last.pause();
    toggle.blur(); // the engine takes the keys of a remote control only when nothing has the focus
  };
  at.oninput = () => { last.currentTime = at.value; };
  at.onchange = () => at.blur();

  function put(element, { left, top, width, height, angle, fills }) {
    if (fills) element.className = 'fills';
    else Object.assign(element.style, { left: `${left}px`, top: `${top}px`, width: `${width}px`, height: `${height}px`, transform: `rotate(${angle}deg)` });
  }
  function drop(id) {
    const element = playing.get(id);
    playing.delete(id);
    if (last === element) last = null;
    element.pause();
    URL.revokeObjectURL(element.src);
    element.removeAttribute('src');
    element.remove();
    show();
  }
  function begin(what) {
    const element = make(what.isVideo ? 'video' : 'audio', { src: URL.createObjectURL(what.film), loop: what.repeats, volume: Math.min(1, what.volume / 100), muted: what.isMute, playsInline: true });
    element.ontimeupdate = element.onplay = element.onpause = element.ondurationchange = () => { if (last === element) show(); };
    element.onended = () => { if ((!what.isVideo || what.rewinds) && playing.has(what.id)) drop(what.id); }; // else the last picture of a video stays, as in PowerPoint
    if (what.goesOn && !what.isVideo) goOn.add(what.id);
    if (what.isVideo) put(element, what);
    films.append(element);
    playing.set(what.id, element);
    return element;
  }

  return {
    films, bar,
    run(command, what) {
      const starts = !/^(stop|pause)/.test(command), element = playing.get(what.id) ?? (starts ? begin(what) : null), [, from] = /^playFrom\(([\d.]+)\)/.exec(command) ?? [];
      if (!element) return;
      last = element;
      if (from !== undefined) element.currentTime = Number(from);
      if (command === 'stop') drop(what.id);
      else if (command === 'pause' || (command === 'togglePause' && !element.paused)) element.pause();
      else go(element);
      show();
    },
    place() {
      for (const [id, element] of playing) {
        const what = find(id);
        if (what?.isVideo) put(element, what);
      }
    },
    leave: () => [...playing.keys()].filter((id) => !goOn.has(id)).forEach(drop),
    stop: () => [...playing.keys()].forEach(drop),
  };
}
