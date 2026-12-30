// The menu "insert" of a presentation: slides, tables, pictures, links, text in boxes, and what stands at the foot of the slides.
import { getLanguage, t } from '../../strings.js';
import { toast } from '../../ui.js';
import { passOn } from '../lock.js';
import { playAlone } from '../media-player.js';
import { picturesGroup, tablesGroup, wordArtPart } from './insert.js';
import { addressOf, linkPart, putLink, wordsOfLink } from './links.js';
import { signsGroup } from './signs.js';
import { WITH_SLIDE, nameOfSlide, newSlidePart } from './slide-slides.js';

const WITH_CARET = { isOff: (now) => !now.isWriting, hint: 'hint.caretInText' };

// ---- links ----

const JUMPS = { next: 'nextslide', previous: 'previousslide', first: 'firstslide', last: 'lastslide', seen: 'lastslideviewed', end: 'endshow' };
const JUMP = 'ppaction://hlinkshowjump?jump=';

function linksGroup(engine) {
  const { api } = engine;
  const jumps = () => [
    ...Object.entries(JUMPS).map(([id, jump]) => ({ id, name: t(`link.${id}`), value: JUMP + jump })),
    ...engine.ownShows().map(({ id, name }) => ({ id: `show-${id}`, name: t('link.own', { name }), value: `ppaction://customshow?id=${id}&return=true` })),
  ];
  const toSlide = (i) => ({ id: `slide-${i + 1}`, name: nameOfSlide(engine.slides()[i], i), value: engine.linkToSlide(i) });
  /** Where a link leads that is no address. What this app cannot do stays as it is, unless another place is chosen. */
  function placeOf(value) {
    if (!value.startsWith('ppaction:')) return null;
    const i = engine.slideOfLink(value);
    if (i >= 0) return toSlide(i);
    return jumps().find((jump) => jump.value === value) ?? { name: i === -1 ? t('link.gone') : t('link.foreign'), value };
  }
  return {
    id: 'links',
    parts: [linkPart({
      isOff: (now) => !now.link && api.can_AddHyperlink() === false, hint: 'hint.linkOnSlide',
      find({ link }) {
        const value = link?.get_Value() ?? '', place = placeOf(value);
        return { address: place ? '' : value, ...wordsOfLink(engine, link), place };
      },
      places: () => [...jumps(), ...engine.slides().map((_, i) => toSlide(i))],
      put: (now, wanted) => putLink(engine, now, wanted, wanted.place?.value ?? addressOf(wanted.address)),
      remove: () => api.remove_Hyperlink(),
    })],
  };
}

// ---- number, date and footer ----

const LANGUAGES = [1081, 16393]; // Hindi, and English as in India
const DATES = [3, 2, 1, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13].map((number) => `datetime${number}`); // the names of the file for them

/** All ways to write today's date, as lines of a list. @param {(kind: string, language: number) => object} more  what else a line has */
const dateChoices = (engine, more) => LANGUAGES.flatMap((language) => {
  const examples = engine.dateExamples(language);
  return DATES.filter((kind, i) => DATES.findIndex((other) => examples[other] === examples[kind]) === i).map((kind) => ({ id: `date-${language}-${kind}`, name: examples[kind], ...more(kind, language) }));
});

/** The page for what stands at the foot of the slides. */
function wordsPart(engine) {
  let words;
  const change = (values) => { Object.assign(words, values); };
  const toggle = (id, key, isOpposite = false) => ({ id, isOn: () => words[key] !== isOpposite, run: () => change({ [key]: !words[key] }) });
  async function put(isAll) {
    const missing = await engine.setSlideWords(words, isAll);
    if (missing) toast(missing === 1 ? t('wordsMissingOne') : t('wordsMissing', { count: missing }));
  }
  return {
    id: 'slideWords',
    opens() {
      words = engine.slideWords();
      if (!words.hasDate && !LANGUAGES.includes(words.language)) change({ kind: DATES[0], language: LANGUAGES[getLanguage() === 'hi' ? 0 : 1] });
    },
    follows: () => words.kind,
    page: () => [
      toggle('numberShown', 'hasNumber'),
      toggle('dateShown', 'hasDate'),
      {
        id: 'dateKind', value: () => (words.kind ? engine.dateExamples(words.language)[words.kind] ?? words.fixed : t('date.fixed')),
        list: () => [
          { id: 'date-fixed', name: t('date.fixed'), isOn: () => !words.kind, run: () => change({ kind: '', hasDate: true }) },
          ...dateChoices(engine, (kind, language) => ({ isOn: () => words.kind === kind && words.language === language, run: () => change({ kind, language, hasDate: true }) })),
        ],
      },
      ...(words.kind ? [] : [{ id: 'dateWords', field: 'text', value: () => words.fixed, set: (fixed) => change({ fixed, hasDate: Boolean(fixed) }) }]),
      toggle('footerShown', 'hasFooter'),
      { id: 'footerWords', field: 'text', value: () => words.footer, set: (footer) => change({ footer, hasFooter: Boolean(footer) }) },
      toggle('notOnTitle', 'isOnTitle', true),
      { id: 'slideWordsHere', icon: 'check', closes: true, value: ({ chosen }) => String(chosen?.places.length ?? 0), run: () => put(false) },
      { id: 'slideWordsAll', icon: 'checks', closes: true, value: () => String(engine.slides().length), run: () => put(true) },
    ],
  };
}

function boxesGroup(engine) {
  const { api } = engine;
  let isFixed = true;
  return {
    id: 'boxes',
    parts: [
      { id: 'textBox', icon: 'text-resize', closes: true, writes: true, run: () => engine.addShape('textRect') },
      wordArtPart(engine),
      wordsPart(engine),
      ...passOn({ within: [WITH_CARET] }, [
        { id: 'numberHere', icon: 'number-123', closes: true, writes: true, run: () => api.asc_addSlideNumber() },
        {
          id: 'date',
          page: () => [
            { id: 'dateFollows', isOn: () => !isFixed, run: () => { isFixed = !isFixed; } },
            ...dateChoices(engine, (kind, language) => ({ icon: 'calendar', closes: true, writes: true, run: () => engine.addDate(kind, language, isFixed) })),
          ],
        },
      ]),
    ],
  };
}

// ---- all of it ----

const mediaSwitch = (engine, what) => ({ id: `media-${what}`, isOn: () => Boolean(engine.mediaSettings()?.[what]), run: () => engine.setMedia(what, !engine.mediaSettings()[what]) });
/** About the sound or video that is chosen, and how it plays in the show. */
export const mediaGroup = (engine, keepMedia) => ({
  id: 'mediaItself',
  parts: [
    { id: 'mediaPlay', icon: 'player-play', writes: false, run: () => playAlone(engine.chosenMedia()) },
    {
      id: 'mediaStart', value: () => t(`mediaStart.${engine.mediaSettings()?.start ?? 'tap'}`),
      list: () => ['tap', 'slide', 'turn'].map((start) => ({ id: `mediaStart-${start}`, name: t(`mediaStart.${start}`), isOn: () => engine.mediaSettings()?.start === start, run: () => engine.setMedia('start', start) })),
    },
    { id: 'mediaVolume', step: 10, min: 0, max: 100, digits: 0, unit: '%', value: () => engine.mediaSettings()?.volume, set: (percent) => engine.setMedia('volume', percent) },
    ...['isMute', 'repeats', 'rewinds', 'hides'].map((what) => mediaSwitch(engine, what)),
    { ...mediaSwitch(engine, 'fills'), isOff: () => !engine.chosenMedia()?.isVideo, hint: 'hint.onlyVideo' },
    { ...mediaSwitch(engine, 'goesOn'), isOff: () => engine.chosenMedia()?.isVideo !== false, hint: 'hint.onlySound' },
    { id: 'mediaSave', icon: 'download', closes: true, writes: false, run: () => keepMedia(engine.chosenMedia()) },
  ],
});

/** @param {{addPicture: () => void, addPictureSlides: () => void, addMedia: (kind: 'video'|'sound') => void}} options */
export function slideInsertMenu(engine, { addPicture, addPictureSlides, addMedia }) {
  const onSlide = ({ id, parts }) => ({ id, parts: passOn({ within: [WITH_SLIDE] }, parts) });
  const tables = tablesGroup(engine), [equation, sign] = signsGroup(engine).parts;
  return {
    id: 'insert',
    groups: [
      { id: 'slides', parts: [newSlidePart(engine), { id: 'pictureSlides', icon: 'photo-plus', closes: true, writes: false, run: addPictureSlides }] },
      onSlide({ id: 'tables', parts: [tables.parts[0]] }), // the engine makes no table of the text in a box
      onSlide(picturesGroup(engine, addPicture)),
      onSlide({
        id: 'media',
        parts: [
          { id: 'addVideo', icon: 'movie', closes: true, writes: false, run: () => addMedia('video') },
          { id: 'addSound', icon: 'volume', closes: true, writes: false, run: () => addMedia('sound') },
        ],
      }),
      onSlide(linksGroup(engine)),
      onSlide(boxesGroup(engine)),
      onSlide({ id: 'signs', parts: [equation, ...passOn({ within: [WITH_CARET] }, [sign])] }),
    ],
  };
}
