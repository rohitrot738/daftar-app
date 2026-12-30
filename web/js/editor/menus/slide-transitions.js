// The menu "transitions" of a presentation: how a slide comes, with which sound, and when the next one does.
import { t } from '../../strings.js';
import { passOn } from '../lock.js';
import { createSounds } from '../transition-sounds.js';
import { findTransition, TRANSITIONS } from '../transitions.js';
import { WITH_SLIDE } from './slide-slides.js';

const SECOND = 1000, SHOWN_FIRST = 300; // ms. The second: until the menu is gone and the slide has its place

const nameOf = (id) => (id ? t(`transition.${id}`) : t('transition.other'));
/** @param {() => Promise<{sound: Blob, ending: string, name: string}|null>} chooseSound */
export function slideTransitionsMenu(engine, { chooseSound }) {
  const { api } = engine, sounds = createSounds(engine);
  const now = () => engine.transition(), found = () => findTransition(now());
  const put = (id, way) => { const { ways, lasts } = TRANSITIONS[id], [type, params] = ways[way]; engine.setTransition({ type, params, duration: found().id === id ? now().duration : lasts }); };
  const needsOne = { isOff: () => !now().type, hint: 'hint.noTransition' };

  const choice = (id) => ({ choice: true, id: `transition-${id}`, name: nameOf(id), isOn: () => found().id === id, returns: true, run: () => put(id, Object.keys(TRANSITIONS[id].ways)[0]) });
  const those = (isShown) => Object.keys(TRANSITIONS).filter((id) => TRANSITIONS[id].isShown === isShown).map(choice);
  const transition = {
    id: 'transition', value: () => nameOf(found().id),
    page: () => [
      { choice: true, id: 'transition-none', name: nameOf('none'), isOn: () => found().id === 'none', returns: true, run: () => engine.setTransition({ type: null, params: {}, duration: 500 }) },
      ...those(true), { heading: t('transition.inOffice') }, { note: t('transition.inOffice.note') }, ...those(false),
    ],
  };
  const waysOf = () => Object.keys(TRANSITIONS[found().id]?.ways ?? {});
  const way = {
    id: 'transitionWay', value: () => { const { way } = found(); return way && way !== 'only' ? t(`way.${way}`) : ''; }, isOff: () => waysOf().length < 2, hint: 'hint.oneWay',
    list: () => { const { id } = found(); return waysOf().map((way) => ({ id: `way-${way}`, name: t(`way.${way}`), isOn: () => found().way === way, run: () => put(id, way) })); },
  };
  const time = {
    id: 'transitionTime', step: 0.25, min: 0, max: 59, unit: t('unit.seconds'), value: () => now().duration / SECOND, set: (seconds) => engine.setTransitionTime(Math.round(seconds * SECOND)),
    isOff: () => !now().type || found().id === 'cut', hint: 'hint.noTransition',
  };

  const soundNow = () => { const [how, name, file] = now().sound?.split('/') ?? []; return { how, name: name && decodeURIComponent(name), file }; };
  const putSound = (how, name, file) => engine.setTransitionSound(`${how}/${encodeURIComponent(name)}/${file}`);
  const sound = {
    id: 'transitionSound', value: () => { const { how, name } = soundNow(); return how === 'end' ? t('transitionSound.end') : name || t('part.none'); },
    list: () => {
      const { how, name } = soundNow();
      return [
        { id: 'transitionSound-none', name: t('part.none'), isOn: () => !soundNow().how, run: () => engine.setTransitionSound(null) },
        ...(name ? [{ id: 'transitionSound-now', name, isOn: () => soundNow().name === name, run() {} }] : []),
        {
          id: 'transitionSound-phone', name: t('transitionSound.phone'), isOn: () => false,
          async run() {
            const chosen = await chooseSound();
            if (chosen) putSound(how === 'loop' ? 'loop' : 'once', chosen.name, engine.addTransitionSound(chosen.sound, chosen.ending));
          },
        },
        { id: 'transitionSound-end', name: t('transitionSound.end'), isOn: () => soundNow().how === 'end', run: () => engine.setTransitionSound('end') },
      ];
    },
  };
  const again = {
    id: 'transitionSoundAgain', isOn: () => soundNow().how === 'loop', isOff: () => !soundNow().file, hint: 'hint.noTransitionSound',
    run: () => { const { how, name, file } = soundNow(); putSound(how === 'loop' ? 'once' : 'loop', name, file); },
  };
  const look = {
    id: 'transitionPlay', icon: 'player-play', closes: true, writes: false, ...needsOne,
    run: () => setTimeout(() => {
      const { sound } = now();
      if (sound) sounds.play(sound);
      api.SlideTransitionPlay(() => { if (sound?.startsWith('loop')) sounds.stop(); });
    }, SHOWN_FIRST),
  };

  const end = (change) => { const { onTap, after } = now(); engine.setTransitionEnd({ onTap, after, ...change }); };
  const onSlide = (id, parts) => ({ id, parts: passOn({ within: [WITH_SLIDE] }, parts) });
  return {
    id: 'transitions',
    groups: [
      onSlide('transition', [transition, way, time, look]),
      onSlide('transitionSound', [sound, again]),
      onSlide('nextSlide', [
        { id: 'nextOnTap', isOn: () => now().onTap, run: () => end({ onTap: !now().onTap }) },
        { id: 'nextAfter', step: 1, min: 0, max: 86399, start: 5, unit: t('unit.seconds'), empty: t('nextAfter.never'), value: () => { const { after } = now(); return after === null ? undefined : after / SECOND; }, set: (seconds) => end({ after: seconds === null ? null : Math.round(seconds * SECOND) }) },
      ]),
      onSlide('transitionAll', [{ id: 'transitionForAll', icon: 'copy', run: () => api.SlideTransitionApplyToAll() }]),
    ],
  };
}
