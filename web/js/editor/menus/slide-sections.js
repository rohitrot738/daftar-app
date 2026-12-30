// The part "sections" of the menu "home" of a presentation: groups of slides that have a name.
import { sectionsNow } from '../../converter/keep.js';
import { t } from '../../strings.js';

/** All slides, in their sections. Without any there is one that has no name. */
export function sectionsOfSlides(engine) {
  const count = engine.slides().length, sections = engine.sections();
  return sections.length ? sectionsNow(sections, count) : [{ id: null, name: '', slides: Array.from({ length: count }, (_, i) => i) }];
}

export function sectionsPart(engine) {
  let name = ''; // of a new one, while it is written
  const all = () => sectionsOfSlides(engine).filter(({ id }) => id !== null);
  const openSlide = () => Math.max(0, engine.slides().findIndex(({ isChosen }) => isChosen));

  /** From the open slide on to the next section. Slides before the first one get a section, too: none can be without. */
  function make() {
    const at = openSlide(), sections = sectionsOfSlides(engine), from = sections.findIndex(({ slides }) => slides.includes(at)), whole = sections[from];
    const before = whole.slides.filter((slide) => slide < at), made = { id: engine.newSectionId(), name: name.trim(), slides: whole.slides.filter((slide) => slide >= at) };
    const rest = whole.id === null ? { ...whole, id: engine.newSectionId(), name: t('section.first') } : whole;
    // A section that begins at this slide already stays, without a slide, unless it was the one without a name.
    const kept = before.length || whole.id !== null ? [{ ...rest, slides: before }] : [];
    sections.splice(from, 1, ...kept, made);
    engine.setSections(sections);
    name = '';
  }
  const change = (id, act) => engine.setSections(all().map((one) => (one.id === id ? act(one) : one)));

  /** by: 1 or -1. Its slides go with it. */
  function move(id, by) {
    const sections = all(), at = sections.findIndex((one) => one.id === id), its = sections[at], other = sections[at + by];
    sections.splice(at, 1);
    sections.splice(at + by, 0, its);
    if (!its.slides.length || !other.slides.length) return engine.setSections(sections);
    return engine.moveSlides(its.slides, by > 0 ? other.slides.at(-1) + 1 : other.slides[0], sections);
  }
  /** Its slides go to the section before it, or to the next one. */
  function dissolve(id) {
    const sections = all(), at = sections.findIndex((one) => one.id === id), [{ slides }] = sections.splice(at, 1), heir = sections[Math.max(0, at - 1)];
    if (heir) heir.slides = [...heir.slides, ...slides].sort((a, b) => a - b);
    engine.setSections(sections);
  }

  const page = (id) => () => {
    const sections = all(), at = sections.findIndex((one) => one.id === id), its = sections[at];
    if (!its) return [{ note: t('section.gone') }];
    const further = { hint: 'hint.noFurtherSection' };
    return [
      { id: 'sectionName', field: 'text', late: true, max: 100, value: () => all().find((one) => one.id === id)?.name ?? '', set: (written) => written.trim() && change(id, (one) => ({ ...one, name: written.trim() })) },
      { id: 'sectionGo', icon: 'eye', isOff: () => !its.slides.length, hint: 'hint.emptySection', run: () => engine.chooseSlides([its.slides[0]]) },
      { id: 'sectionChoose', icon: 'select-all', isOff: () => !its.slides.length, hint: 'hint.emptySection', run: () => engine.chooseSlides(its.slides) },
      { id: 'sectionEarlier', icon: 'arrow-up', isOff: () => at === 0, ...further, run: () => move(id, -1) },
      { id: 'sectionLater', icon: 'arrow-down', isOff: () => at === sections.length - 1, ...further, run: () => move(id, 1) },
      { id: 'sectionRemove', icon: 'x', returns: true, run: () => dissolve(id) },
      { id: 'sectionRemoveSlides', icon: 'trash', returns: true, isOff: () => sections.length < 2, hint: 'hint.onlySection', run: () => engine.removeSlides(its.slides, sections.filter((one) => one.id !== id)) },
    ];
  };

  return {
    id: 'sections', value: () => String(all().length || ''), follows: () => JSON.stringify(all()),
    page: () => [
      ...all().map(({ id, name: its, slides }, i) => ({
        id: `section-${i + 1}`, name: its || t('section.noName'), travels: true, value: () => String(slides.length), follows: () => JSON.stringify(all()), page: page(id),
      })),
      {
        id: 'sectionNew', opens() { name = ''; },
        page: () => [
          { note: t('section.note') },
          { id: 'sectionNewName', field: 'text', max: 100, value: () => name, set: (written) => { name = written; } },
          { id: 'sectionMake', icon: 'plus', returns: true, isOff: () => !name.trim(), hint: 'hint.sectionName', run: make },
        ],
      },
      { id: 'sectionsRemove', icon: 'trash', isOff: () => !all().length, hint: 'hint.noSections', run: () => engine.setSections([]) },
    ],
  };
}
