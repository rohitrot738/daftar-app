// The slides one after the other on the whole screen. The engine turns them: with a tap, a swipe or the keys of a remote
// control. After the last slide one more tap ends the show. A button in the corner brings the tools: pens, a list of the
// slides, a black or white screen, the notes with the next slide, and the time.
import { t } from '../strings.js';
import { ask, icon, make, neverThrows, openScreen, openSheet, toast } from '../ui.js';
import { createMediaPlayer } from './media-player.js';
import { nameOfSlide } from './menus/slide-slides.js';
import { createShowPen, PENS } from './show-pen.js';
import { createState } from './state.js';
import { createRow } from './tool-row.js';
import { colours } from './tools-text.js';
import { createSounds } from './transition-sounds.js';

const SMALL = 240, SECOND = 1000; // px: the picture of a slide. ms
const clock = (ms) => { const seconds = Math.floor(ms / SECOND), minutes = Math.floor(seconds / 60); return `${minutes}:${String(seconds % 60).padStart(2, '0')}`; };

/**
 * @returns {(options?: {from?: number|null, own?: number|null, rehearses?: boolean}) => void} begins the show.
 *   from: the place of its first slide, or null for the first of all; else it is the open one. own: the id of an own show.
 *   rehearses: takes the time, and asks at the end whether the slides shall go on by themselves after it
 */
export function createSlideShow(engine, platform) {
  const { api } = engine;
  const sounds = createSounds(engine);
  let show = null, isListening = false;
  engine.on('asc_onEndDemonstration', () => show?.close());
  engine.on('asc_onDemonstrationSlideChanged', () => show?.turned());
  engine.onEffectSound(sounds.play);

  function open({ from = api.getCurrentPage(), own = null, rehearses = false } = {}) {
    if (show) return;
    engine.leaveText(); // else the keyboard would come back after the show
    const notes = engine.notes(), slides = make('div', { id: 'show' }), blank = make('div', { id: 'showBlank', hidden: true }), panel = make('div', { id: 'showNotes', hidden: true });
    neverThrows(slides);
    const bar = make('div', { id: 'showBar', hidden: !rehearses }), corner = make('button', { id: 'showMore', type: 'button', ariaLabel: t('show.tools') }, icon('menu-2'));
    const player = createMediaPlayer(engine.mediaInShow), pen = createShowPen(engine.slideInShow, () => refresh());
    const frame = make('div', {}, slides, player.films, pen.layer, player.bar, blank, panel, corner, bar);
    const place = () => setTimeout(() => { if (show) { player.place(); pen.place(); } }, 100); // the engine needs the new size first

    // ---- the time ----

    const spent = new Map(); // slide → ms
    let total = 0, slide = null, since = performance.now(), isPaused = false, hasClock = rehearses;
    function count() {
      const now = performance.now(), passed = isPaused ? 0 : now - since;
      since = now;
      total += passed;
      if (slide !== null) spent.set(slide, (spent.get(slide) ?? 0) + passed);
      times.textContent = t('show.times', { all: clock(total), slide: clock(spent.get(slide) ?? 0), now: new Intl.DateTimeFormat(undefined, { hour: 'numeric', minute: '2-digit' }).format(new Date()) });
    }
    const times = make('output', { id: 'showTimes' }), timer = setInterval(count, SECOND / 4);

    // ---- the tools ----

    const state = createState({}), row = make('div', { className: 'tools' }), more = make('div', { className: 'tools' }), about = make('div', { id: 'showClock' }, times);
    bar.append(row, more, about);
    function use(tool) {
      tool.run();
      document.activeElement.blur(); // the engine takes the keys of a remote control only when nothing has the focus
      refresh();
    }
    const [tools, looks] = [row, more].map((element) => createRow(element, state, use));
    const holds = (id) => ({ id, isOn: () => pen.tool === id, run: () => { cover(null); pen.choose(pen.tool === id ? null : id); } });
    const covers = (id) => ({ id, isOn: () => blank.dataset.as === id, run: () => cover(blank.dataset.as === id ? null : id) });
    function cover(as) {
      blank.hidden = !as;
      blank.dataset.as = as ?? '';
    }
    blank.onclick = () => { cover(null); refresh(); };
    const turn = (run) => () => { cover(null); run(); };
    tools.fill([
      [{ id: 'showBack', icon: 'chevron-left', run: turn(() => api.DemonstrationPrevSlide()) }, { id: 'showNext', icon: 'chevron-right', run: turn(() => api.DemonstrationNextSlide()) }, { id: 'showList', icon: 'layout-grid', run: turn(list) }],
      [{ ...holds('showPen'), icon: 'ballpen' }, { ...holds('showMarker'), icon: 'highlight' }, { ...holds('showLaser'), icon: 'pointer' }, { ...holds('showRubber'), icon: 'eraser' }],
      [{ ...covers('showBlack'), icon: 'moon' }, { ...covers('showWhite'), icon: 'sun' }],
      [
        { id: 'showNotes', icon: 'notes', isOn: () => !panel.hidden, run: toggleNotes },
        { id: 'showClock', icon: 'clock', isOn: () => hasClock, run: () => { hasClock = !hasClock; } },
        { id: 'showPause', icon: 'player-pause', isShown: () => hasClock, isOn: () => isPaused, run: () => { count(); isPaused = !isPaused; } },
        { id: 'showRestart', icon: 'rotate-clockwise-2', isShown: () => hasClock, run: () => { total = 0; spent.clear(); count(); } },
      ],
      [{ id: 'showEnd', icon: 'x', run: () => close() }],
    ]);
    looks.fill([
      colours('showColour', (colour) => { pen.colour = colour; }, () => pen.colour).map((tool) => ({ ...tool, isShown: () => pen.tool in PENS })),
      [{ id: 'showWipe', icon: 'trash', isShown: () => pen.hasLines(), run: () => pen.wipe() }],
    ]);
    corner.onclick = () => {
      bar.hidden = !bar.hidden;
      corner.blur();
      refresh();
    };

    function list() {
      const places = engine.showPlaces(), all = engine.slides(), pictures = make('div', { className: 'tools wraps' });
      const leave = openSheet(t('tool.showList'), make('h2', { textContent: t('tool.showList') }), pictures);
      const shown = createRow(pictures, state, (tool) => { leave(); tool.run(); refresh(); });
      shown.fill([places.map((place, at) => ({
        id: `shown-${at + 1}`, name: nameOfSlide(all[place], place), caption: true, image: () => engine.slidePicture(place, SMALL), isOn: () => engine.slideInShow()?.at === at, run: () => engine.goInShow(at),
      }))]);
      shown.update();
    }

    // ---- the notes ----

    function toggleNotes() {
      panel.hidden = !panel.hidden;
      frame.classList.toggle('withNotes', !panel.hidden);
      engine.fitShow();
      place();
      if (!panel.hidden) showNotes();
    }
    function showNotes() {
      const now = engine.slideInShow(), next = now && engine.showPlaces()[now.at + 1];
      const coming = next === undefined ? make('p', { textContent: now ? t('show.last') : t('show.over') })
        : make('figure', {}, make('img', { alt: '', src: engine.slidePicture(next, SMALL) }), make('figcaption', { textContent: t('show.next', { name: nameOfSlide(engine.slides()[next], next) }) }));
      panel.replaceChildren(coming, make('div', { id: 'showWords', textContent: (now && notes[now.place]) || t('show.noNotes') }));
      panel.scrollTop = 0;
    }

    function refresh() {
      if (!show) return;
      about.hidden = !hasClock;
      more.hidden = !(pen.tool in PENS || pen.hasLines());
      tools.update();
      looks.update();
    }

    // ---- the beginning and the end ----

    const close = openScreen(t('tool.show'), frame, () => {
      count();
      clearInterval(timer);
      window.removeEventListener('resize', place);
      player.stop();
      sounds.stop();
      show = null;
      api.EndDemonstration();
      platform.fullScreen(null);
      finish(pen.all(), rehearses ? spent : new Map());
    });
    show = {
      close,
      turned() {
        count();
        slide = engine.slideInShow()?.place ?? null;
        player.leave();
        pen.draw();
        if (!panel.hidden) showNotes();
        refresh();
      },
    };
    window.addEventListener('resize', place);
    document.activeElement.blur(); // the engine takes the keys only when nothing has the focus
    platform.fullScreen(api.get_PresentationHeight() > api.get_PresentationWidth() ? 'portrait' : 'landscape');
    engine.playMedia((command, what) => player.run(command, what));
    if (!isListening) engine.onTransitionSound(sounds.play);
    isListening = true;
    if (!engine.startShow(slides.id, from, own)) {
      close();
      toast(t('show.nothing'));
      return;
    }
    slide = engine.slideInShow()?.place ?? null;
    pen.place();
    refresh();
    toast(t('showHelp'));
  }

  /** What the show has brought: lines on the slides, and the time for each. */
  async function finish(lines, spent) {
    if (lines.length) {
      const answer = await ask({ title: t('keepLines.title'), text: t('keepLines.text'), buttons: [{ id: 'drop', label: t('keepLines.drop') }, { id: 'keep', label: t('keepLines.keep') }] });
      if (answer === 'keep') engine.keepLines(lines);
    }
    if (!spent.size) return;
    const all = [...spent.values()].reduce((sum, ms) => sum + ms, 0);
    const answer = await ask({ title: t('keepTimes.title', { time: clock(all) }), text: t('keepTimes.text'), buttons: [{ id: 'keep', label: t('keepTimes.keep') }, { id: 'drop', label: t('keepTimes.drop') }] });
    if (answer !== 'keep') return;
    const times = [];
    for (const [place, ms] of spent) times[place] = Math.max(SECOND, Math.round(ms));
    engine.setSlideTimes(times);
  }

  return open;
}
