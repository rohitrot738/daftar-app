// The menu "slide show" of a presentation: from where it begins, which slides it shows and how, own shows, and the times of the slides.
import { t } from '../../strings.js';
import { passOn } from '../lock.js';
import { nameOfSlide, WITH_SLIDE } from './slide-slides.js';

const SMALL = 240, SECOND = 1000; // px, ms

/** @param {(options?: object) => void} startShow  see createSlideShow() */
export function slideShowMenu(engine, { startShow }) {
  const settings = () => engine.showSettings(), shows = () => engine.ownShows(), slides = () => engine.slides();
  const countOf = (count) => t('show.count', { count });
  const begin = { closes: true, writes: false };

  // ---- own shows ----

  const find = (id) => shows().find((show) => show.id === id);
  const change = (id, values) => engine.setOwnShows(shows().map((show) => (show.id === id ? { ...show, ...values } : show)));
  function ownShow(id) {
    let place = -1; // of the slide in the show that is touched
    const its = () => find(id)?.slides ?? [];
    const needsOne = { isOff: () => place < 0, hint: 'hint.chooseInList' };
    function move(step) {
      const order = [...its()], [slide] = order.splice(place, 1);
      order.splice(place += step, 0, slide);
      change(id, { slides: order });
    }
    return {
      id: `ownShow-${id}`, name: find(id)?.name, value: () => countOf(its().length), follows: () => its().join(' '),
      page: () => [
        { id: 'ownShowName', field: 'text', max: 100, late: true, value: () => find(id)?.name ?? '', set: (name) => name.trim() && change(id, { name: name.trim() }) },
        { id: 'ownShowPlay', icon: 'player-play', ...begin, isOff: () => !its().length, hint: 'hint.emptyShow', run: () => startShow({ from: null, own: id }) },
        {
          id: 'ownShowAdd', icon: 'plus',
          page: () => [{ wraps: true, row: slides().map((slide, i) => ({ id: `addToShow-${i + 1}`, name: nameOfSlide(slide, i), caption: true, image: () => engine.slidePicture(i, SMALL), isOn: () => its().includes(i), run: () => change(id, { slides: [...its(), i] }) })) }],
        },
        {
          id: 'ownShowOrder', row: [
            { id: 'inShowEarlier', icon: 'arrow-up', isOff: () => place < 1, hint: 'hint.chooseInList', run: () => move(-1) },
            { id: 'inShowLater', icon: 'arrow-down', isOff: () => place < 0 || place >= its().length - 1, hint: 'hint.chooseInList', run: () => move(1) },
            { id: 'inShowRemove', icon: 'trash', ...needsOne, run: () => { const order = its().filter((_, i) => i !== place); place = -1; change(id, { slides: order }); } },
          ],
        },
        ...its().map((slide, i) => ({ choice: true, id: `inShow-${i + 1}`, name: nameOfSlide(slides()[slide], slide), isOn: () => place === i, run: () => { place = place === i ? -1 : i; } })),
        { id: 'ownShowRemove', icon: 'trash', returns: true, run: () => engine.setOwnShows(shows().filter((show) => show.id !== id)) },
      ],
    };
  }
  const own = {
    id: 'ownShows', value: () => String(shows().length || ''), follows: () => shows().map(({ id, name, slides: { length } }) => `${id} ${name} ${length}`).join('\n'),
    page: () => [
      ...shows().map(({ id }) => ownShow(id)),
      {
        id: 'ownShowNew', icon: 'plus',
        leadsTo(now) {
          const id = Math.max(-1, ...shows().map((show) => show.id)) + 1;
          engine.setOwnShows([...shows(), { id, name: t('ownShow.name', { number: id + 1 }), slides: now.chosen?.places ?? [] }]);
          return ownShow(id);
        },
      },
      { note: t('ownShows.note') },
    ],
  };

  // ---- how it goes ----

  const nameOfScope = () => { const { scope, own: id, first, last } = settings(); return scope === 'own' ? find(id).name : scope === 'range' ? t('showScope.fromTo', { first, last }) : t('showScope.all'); };
  const scope = {
    id: 'showScope', value: nameOfScope,
    list: () => [
      { id: 'showScope-all', name: t('showScope.all'), isOn: () => settings().scope === 'all', run: () => engine.setShow('all') },
      { id: 'showScope-range', name: t('showScope.range'), isOn: () => settings().scope === 'range', run: () => engine.setShow('range', [1, slides().length]) },
      ...shows().map(({ id, name }) => ({ id: `showScope-${id}`, name, isOn: () => settings().own === id, run: () => engine.setShow('own', id) })),
    ],
  };
  const range = {
    follows: () => `${settings().scope} ${slides().length}`,
    piece() {
      const limits = { step: 1, min: 1, max: slides().length };
      return settings().scope !== 'range' ? [] : [
        { id: 'showFrom', ...limits, value: () => settings().first, set: (first) => engine.setShow('range', [first, Math.max(first, settings().last)]) },
        { id: 'showTo', ...limits, value: () => settings().last, set: (last) => engine.setShow('range', [Math.min(last, settings().first), last]) },
      ];
    },
  };
  const kind = {
    id: 'showKind', value: () => t(`showKind.${settings().kind}`),
    list: () => ['present', 'browse', 'kiosk'].map((id) => ({ id: `showKind-${id}`, name: t(`showKind.${id}`), isOn: () => settings().kind === id, run: () => engine.setShow('kind', id) })),
  };
  const toggle = (id, what, more) => ({ id, isOn: () => settings()[what], run: () => engine.setShow(what, !settings()[what]), ...more });

  // ---- the times ----

  const clock = (ms) => t('show.seconds', { seconds: Math.round(ms / SECOND) });
  const hasTimes = () => engine.slideTimes().some((ms) => ms !== null);
  const times = {
    follows: () => engine.slideTimes().join(' '),
    piece: () => (hasTimes() ? [{ facts: [['', t('show.stays')], ...engine.slideTimes().map((ms, i) => [t('slide.noTitle', { number: i + 1 }), ms === null ? t('nextAfter.never') : clock(ms)])] }] : []),
  };

  const onSlides = (id, parts) => ({ id, parts: passOn({ within: [WITH_SLIDE] }, parts) });
  return {
    id: 'slideShow',
    groups: [
      onSlides('showBegin', [
        { id: 'showFirst', icon: 'player-play', ...begin, run: () => startShow({ from: null }) },
        { id: 'showHere', icon: 'presentation', ...begin, run: () => startShow() },
        own,
      ]),
      onSlides('showSetUp', [
        scope, range, kind, toggle('showRepeats', 'repeats', { isOff: () => settings().kind === 'kiosk', hint: 'hint.kiosk' }), toggle('showEffects', 'hasEffects'), toggle('showByTime', 'hasTimes'),
        { id: 'hideInShow', isOn: ({ chosen }) => chosen?.areHidden, run: ({ chosen }) => engine.api.asc_HideSlides(!chosen.areHidden) },
      ]),
      onSlides('showTimes', [
        { id: 'showRehearse', icon: 'clock', ...begin, run: () => startShow({ from: null, rehearses: true }) },
        { id: 'showTimesRemove', icon: 'trash', isOff: () => !hasTimes(), hint: 'hint.noTimes', run: engine.removeSlideTimes },
        times,
      ]),
    ],
  };
}
