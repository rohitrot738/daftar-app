// The menu "animations" of a presentation: how things come onto a slide, are stressed, move and go, and in which order.
import { t } from '../../strings.js';
import { EFFECTS, findEffect, KINDS } from '../effects.js';
import { passOn } from '../lock.js';
import { drawPath } from '../path-drawing.js';
import { colours, toColour } from '../tools-text.js';
import { chosenOf, drawingsList, nameOf } from './drawings-list.js';
import { moreColours } from './more-colours.js';
import { WITH_SLIDE } from './slide-slides.js';

const SECOND = 1000, SHOWN_FIRST = 300; // ms. The second: until the menu is gone and the slide has its place
const TIMES = [1, 2, 3, 4, 5, 10], UNTIL_TAP = -1, UNTIL_END = -2;

const nameIn = (kind, id) => (kind === 'path' && id !== 'own' ? t(`path.${id}`) : t(`effect.${id}`));
const nameOfEffect = (effect) => { const { kind, id } = findEffect(effect); return nameIn(kind, id); };
const toHex = (rgb) => rgb.map((part) => part.toString(16).padStart(2, '0')).join('').toUpperCase();

/** @param {{holder: HTMLElement, chooseSound: () => Promise<{sound: Blob, ending: string, name: string}|null>}} options */
export function slideAnimationsMenu(engine, { holder, chooseSound }) {
  const { api } = engine;
  // Many lines of the menu ask for them at once, and it is much work for the engine.
  let known = null;
  const all = () => {
    if (!known) setTimeout(() => { known = null; });
    return known ??= engine.effects();
  };
  const act = (run) => { run(); known = null; };
  const change = (what, value) => act(() => engine.changeEffects(what, value));
  const chosen = () => all().filter(({ isChosen }) => isChosen), first = () => chosen()[0];
  const things = () => chosenOf(engine);
  const needsOne = { isOff: () => !chosen().length, hint: 'hint.noEffect' };
  const needsThing = { isOff: () => !things().length, hint: 'hint.chooseForEffect' };
  const play = (isAll) => setTimeout(() => api.asc_StartAnimationPreview(isAll), SHOWN_FIRST);

  // ---- what happens ----

  /** @param {'effect'|'more'} start  of its ids. put: with the numbers of an effect */
  function choices(start, put, isOn) {
    const kind = (name) => ({
      id: `${start}-${name}`, name: t(`effectKind.${name}`), value: () => (isOn && first() && findEffect(first()).kind === name ? nameOfEffect(first()) : ''),
      page: () => Object.entries(EFFECTS[name]).map(([id, [preset, ways]]) => ({
        choice: true, id: `${start}-${name}-${id}`, name: nameIn(name, id), returns: true,
        isOn: () => { const found = isOn && first() && findEffect(first()); return Boolean(found) && found.kind === name && found.id === id; },
        run: () => put(() => engine.putEffect(KINDS[name], preset, Object.values(ways)[0])),
      })),
    });
    const own = {
      id: `${start}-own`, name: t('effect.draw'), icon: 'scribble', closes: true, writes: false,
      run: async () => { const points = await drawPath(holder, engine.onSlideAt); if (points) { put(() => engine.putPath(points)); engine.refresh(); } },
    };
    return [...['come', 'stress', 'go', 'path'].map(kind), own];
  }
  const effect = {
    id: 'effect', ...needsThing,
    value: () => (chosen().length ? new Set(chosen().map(nameOfEffect)).size > 1 ? t('effect.several') : nameOfEffect(first()) : t('part.none')),
    page: () => [{ choice: true, id: 'effect-none', name: t('part.none'), isOn: () => !chosen().length, returns: true, run: () => { if (chosen().length) act(engine.removeEffects); } }, ...choices('effect', act, true)],
  };
  const another = {
    id: 'effectMore', isOff: () => !things().length || !all().some(({ thing }) => things().some(({ id }) => id === thing)), hint: 'hint.noEffect',
    page: () => choices('more', (put) => act(() => { engine.chooseEffects([]); put(); }), false),
  };

  const ways = () => { const one = first() && findEffect(first()); return one ? Object.entries(EFFECTS[one.kind]?.[one.id]?.[1] ?? {}) : []; };
  const areAlike = () => new Set(chosen().map(({ kind, preset }) => `${kind} ${preset}`)).size === 1;
  const way = {
    id: 'effectWay', value: () => { const { way } = first() ? findEffect(first()) : {}; return way && way !== 'only' ? t(`way.${way}`) : ''; },
    isOff: () => ways().length < 2 || !areAlike(), hint: 'hint.noWay',
    list: () => ways().map(([id, number]) => ({ id: `way-${id}`, name: t(`way.${id}`), isOn: () => first()?.way === number, run: () => change('way', number) })),
  };
  const colour = () => (first()?.colour ? toHex(first().colour) : ''), putColour = (hex) => change('colour', toColour(engine, hex));
  const colourPart = {
    id: 'effectColour', value: () => colour() && `#${colour()}`, isOff: () => !colour(), hint: 'hint.noEffectColour',
    page: () => [{ id: 'effectColour', row: colours('effectColour', putColour, colour) }, moreColours('effectColour', colour, putColour)],
  };
  const isTurn = () => first() && findEffect(first()).id === 'spin';
  const amount = {
    id: 'effectAmount', value: () => first()?.amount ?? undefined, set: (value) => change('amount', value), step: 10, min: -3600, max: 3600, digits: 0,
    unit: () => (isTurn() ? '\u00b0' : '%'), isOff: () => typeof first()?.amount !== 'number', hint: 'hint.noAmount',
  };

  // ---- when it begins, and how long it takes ----

  const start = {
    id: 'effectStart', ...needsOne, value: () => (first() ? t(`effectStart.${first().start}`) : ''),
    list: () => ['tap', 'with', 'after'].map((id) => ({ id: `effectStart-${id}`, name: t(`effectStart.${id}`), isOn: () => first()?.start === id, run: () => act(() => engine.setEffectStart(id)) })),
  };
  const nameOfThing = (id) => { const drawings = engine.drawings(), at = drawings.findIndex((one) => one.id === id); return at < 0 ? '' : nameOf(drawings[at], at + 1); };
  const trigger = {
    id: 'effectTrigger', ...needsOne, value: () => (first()?.trigger ? nameOfThing(first().trigger) : t('effectTrigger.turn')),
    list: () => [
      { id: 'effectTrigger-turn', name: t('effectTrigger.turn'), isOn: () => first() && !first().trigger, run: () => act(() => engine.setEffectTrigger(null)) },
      ...engine.drawings().map((one, i) => ({ id: `effectTrigger-${i + 1}`, name: t('effectTrigger.thing', { name: nameOf(one, i + 1) }), isOn: () => first()?.trigger === one.id, run: () => act(() => engine.setEffectTrigger(one.id)) })),
    ],
  };
  const time = (id, key, more) => ({ id, unit: t('unit.seconds'), step: 0.25, max: 3600, value: () => (first() && first()[key] >= 0 ? first()[key] / SECOND : undefined), set: (seconds) => change(key, Math.round(seconds * SECOND)), ...needsOne, ...more });
  const timesName = (times) => (times === UNTIL_TAP ? t('effectRepeat.tap') : times === UNTIL_END ? t('effectRepeat.end') : t('effectRepeat.times', { count: times }));
  const repeat = {
    id: 'effectRepeat', ...needsOne, value: () => (first() ? timesName(first().repeat) : ''),
    list: () => [...TIMES, UNTIL_TAP, UNTIL_END].map((times) => ({ id: `effectRepeat-${times < 0 ? { [UNTIL_TAP]: 'tap', [UNTIL_END]: 'end' }[times] : times}`, name: timesName(times), isOn: () => first()?.repeat === times, run: () => change('repeat', times) })),
  };
  const toggle = (id, key) => ({ id, ...needsOne, isOn: () => Boolean(first()?.[key]), run: () => change(key, !first()[key]) });

  // ---- text and sound ----

  const paragraphs = () => (first() ? engine.countParagraphs(first().thing) : 0);
  const byParagraph = {
    id: 'effectParagraphs', isOff: () => paragraphs() < 2, hint: 'hint.noParagraphs', isOn: () => typeof first()?.paragraph === 'number',
    run: () => act(() => engine.setByParagraph(typeof first().paragraph !== 'number')),
  };
  const letters = {
    id: 'effectLetters', isOff: () => paragraphs() < 1, hint: 'hint.noTextInIt', value: () => (first() ? t(`effectLetters.${first().letters ?? 'all'}`) : ''),
    list: () => [null, 'word', 'letter'].map((one) => ({ id: `effectLetters-${one ?? 'all'}`, name: t(`effectLetters.${one ?? 'all'}`), isOn: () => first()?.letters === one, run: () => change('letters', one) })),
  };
  const soundName = () => { const [name] = first()?.sound?.split('/') ?? []; return name && decodeURIComponent(name); };
  const sound = {
    id: 'effectSound', ...needsOne, value: () => soundName() || t('part.none'),
    list: () => [
      { id: 'effectSound-none', name: t('part.none'), isOn: () => !soundName(), run: () => change('sound', null) },
      ...(soundName() ? [{ id: 'effectSound-now', name: soundName(), isOn: () => true, run() {} }] : []),
      {
        id: 'effectSound-phone', name: t('transitionSound.phone'), isOn: () => false,
        async run() {
          const one = await chooseSound();
          if (one) change('sound', `${encodeURIComponent(one.name)}/${engine.addTransitionSound(one.sound, one.ending)}`);
        },
      },
    ],
  };

  // ---- all of them ----

  const inShort = (id) => nameOfThing(id).replace(/^\d+\. /, '');
  function nameInList(one, number) {
    const words = { number, effect: nameOfEffect(one), thing: inShort(one.thing), start: one.trigger ? t('effectTrigger.thing', { name: inShort(one.trigger) }) : t(`effectStart.${one.start}`) };
    return one.paragraph === null ? t('effects.line', words) : t('effects.paragraph', { ...words, paragraph: one.paragraph + 1 });
  }
  const list = {
    id: 'effectList', travels: true, value: () => String(all().length), isOff: () => !all().length, hint: 'hint.noEffects',
    follows: () => all().map((one) => `${one.thing} ${nameOfEffect(one)} ${one.start} ${one.trigger} ${one.paragraph}`).join('\n'),
    page: () => [
      {
        row: [
          { id: 'effectEarlier', icon: 'arrow-up', isOff: () => !engine.canMoveEffects(true), hint: 'hint.chooseInList', run: () => act(() => engine.moveEffects(true)) },
          { id: 'effectLater', icon: 'arrow-down', isOff: () => !engine.canMoveEffects(false), hint: 'hint.chooseInList', run: () => act(() => engine.moveEffects(false)) },
          { id: 'effectRemove', icon: 'trash', isOff: () => !chosen().length, hint: 'hint.chooseInList', run: () => act(engine.removeEffects) },
        ],
      },
      ...all().map((one, i) => ({
        choice: true, id: `effects-${i + 1}`, name: nameInList(one, i + 1), isOn: () => Boolean(all()[i]?.isChosen), run: () => act(() => engine.chooseEffects([i])),
      })),
    ],
  };

  const onSlide = (id, parts) => ({ id, parts: passOn({ within: [WITH_SLIDE] }, parts) });
  return {
    id: 'animations',
    whileOpen: (isOpen) => engine.showEffectNumbers(isOpen),
    groups: [
      onSlide('effect', [
        drawingsList(engine, { value: () => (things().length ? things().length === 1 ? nameOfThing(things()[0].id) : String(things().length) : t('part.none')) }),
        effect, another, way, colourPart, amount, { id: 'effectPlay', icon: 'player-play', closes: true, writes: false, ...needsOne, run: () => play(false) },
      ]),
      onSlide('effectTime', [
        start, trigger, time('effectDelay', 'delay', { min: 0 }), time('effectDuration', 'duration', { min: 0.01 }), repeat, toggle('effectTurnsBack', 'turnsBack'), toggle('effectBackAtEnd', 'isBackAtEnd'),
      ]),
      onSlide('effectText', [byParagraph, letters]),
      onSlide('effectSound', [sound]),
      onSlide('effectAll', [list, { id: 'effectsPlay', icon: 'player-play', closes: true, writes: false, isOff: () => !all().length, hint: 'hint.noEffects', run: () => play(true) }]),
    ],
  };
}
