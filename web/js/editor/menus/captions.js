// The groups "captions" and "crossReferences" of the menu "references".
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { createTableLook, outsideText } from './contents.js';
import { CAPTIONS, numberFormat } from './number-formats.js';

const LOOKS = { classic: 1, distinctive: 2, centered: 3, formal: 4, simple: 5, web: 6 }; // the engine's numbers
const SEPARATORS = { hyphen: '-', dot: '.', colon: ':', longDash: '\u2014', dash: '\u2013' };

/** The labels that Word knows. A file from another language has its own. */
function createLabels(engine) {
  const there = () => engine.captionLabels().map(({ label }) => label);
  const usual = { picture: [t('caption.picture'), 'Figure'], table: [t('caption.table'), 'Table'], formula: [t('caption.formula'), 'Equation'] };
  /** The label for a kind of thing: the one that the file has already, or that of the app's language. */
  const of = (kind) => { const labels = there(); return usual[kind].find((label) => labels.includes(label)) ?? usual[kind][0]; };
  return {
    there, of,
    /** The kind of numbers that all captions with the label have. */
    formatOf: (wanted) => engine.captionLabels().find(({ label }) => label === wanted)?.format ?? engine.Asc.c_oAscNumberingFormat.Decimal,
    /** Lines of a menu to choose one. */
    list(value, set) {
      const kinds = Object.keys(usual), known = kinds.map(of);
      return [
        ...kinds.map((kind, i) => ({ id: `label-${kind}`, name: known[i] })),
        ...[...new Set([...there(), value()])].filter((label) => label && !known.includes(label)).map((label) => ({ id: `label-${label}`, name: label })),
      ].map((line) => ({ ...line, isOn: () => value() === line.name, run: () => set(line.name) }));
    },
  };
}

export function captionsGroup(engine) {
  const labels = createLabels(engine);
  const usualLabel = () => labels.of(engine.captionPlace() === 'table' ? 'table' : 'picture');
  let caption;
  const set = (change) => { caption = { ...caption, ...change }; };
  const setLabel = (label, own = '') => set({ label, own, format: labels.formatOf(label) });
  const toggle = (id, name) => ({ id, isOn: () => caption[name], run: () => set({ [name]: !caption[name] }) });

  /** How the label and the number will look. The number of the chapter comes only when it is there. */
  const preview = () => `${caption.isBare ? '' : `${caption.label} `}${caption.hasChapter ? `1${caption.separator}` : ''}${engine.numberText(engine.captionNumber(caption.label), caption.format)}`;

  const add = {
    id: 'caption', isOff: ({ story }) => story !== 'text' && story !== 'drawing', hint: 'hint.mainText',
    opens() {
      caption = { own: '', isBare: false, isAbove: engine.captionPlace() === 'table', text: '', hasChapter: false, level: 1, separator: SEPARATORS.hyphen };
      setLabel(usualLabel());
    },
    page: () => [
      { id: 'captionText', field: 'text', value: () => caption.text, set: (text) => set({ text: text.trim() }) },
      { id: 'captionMake', icon: 'text-caption', closes: true, value: preview, run: () => engine.addCaption({ ...caption, level: caption.hasChapter ? caption.level : 0 }) },
      { id: 'captionLabel', value: () => caption.label, list: () => labels.list(() => caption.label, setLabel) },
      { id: 'captionOwn', field: 'text', max: 40, value: () => caption.own, set: (text) => setLabel(text.trim() || usualLabel(), text.trim()) },
      toggle('captionAbove', 'isAbove'),
      toggle('captionBare', 'isBare'),
      numberFormat(engine, { id: 'captionFormat', of: CAPTIONS, value: () => caption.format, set: (format) => set({ format }) }),
      toggle('captionChapter', 'hasChapter'),
      { id: 'captionLevel', step: 1, min: 1, max: 9, digits: 0, isOff: () => !caption.hasChapter, hint: 'hint.captionChapter', value: () => caption.level, set: (level) => set({ level }) },
      {
        id: 'captionSeparator', isOff: () => !caption.hasChapter, hint: 'hint.captionChapter', value: () => caption.separator,
        list: () => Object.entries(SEPARATORS).map(([name, separator]) => ({ id: `separator-${name}`, name: separator, isOn: () => caption.separator === separator, run: () => set({ separator }) })),
      },
    ],
  };

  let kind = null;
  const table = createTableLook(engine, LOOKS, () => kind);
  const figures = {
    id: 'figures', ...outsideText,
    opens() { kind ??= labels.of('picture'); },
    follows: () => { kind ??= labels.of('picture'); return table.lookAgain(); },
    page: () => [
      { id: 'figuresLabel', value: () => kind, list: () => labels.list(() => kind, (label) => { kind = label; table.lookAgain(); }) },
      ...(table.isThere() ? table.actions() : [{
        id: 'contentsMake', icon: 'list-details', closes: true, isOff: () => !labels.there().includes(kind), hint: 'hint.noCaptions', run: () => table.make(''),
      }]),
      table.toggle('figuresName', 'hasLabel'),
      ...table.parts(),
    ],
  };
  return { id: 'captions', parts: [add, figures] };
}

export function crossReferencesGroup(engine) {
  const labels = createLabels(engine);
  const { Asc: { c_oAscDocumentRefenceToType: Type } } = engine;
  // What can be told of a place, for each kind of it.
  const paragraph = { text: Type.Text, page: Type.PageNum, number: Type.ParaNum, numberShort: Type.ParaNumNoContext, numberFull: Type.ParaNumFullContex, place: Type.AboveBelow };
  const numbered = { number: Type.ParaNum, numberShort: Type.ParaNumNoContext, numberFull: Type.ParaNumFullContex, text: Type.Text, page: Type.PageNum, place: Type.AboveBelow };
  const note = { note: Type.NoteNumber, noteRaised: Type.NoteNumberFormatted, page: Type.PageNum, place: Type.AboveBelow };
  const OF_KIND = { number: numbered, heading: paragraph, bookmark: paragraph, footnote: note, endnote: note };
  const CAPTION = { text: Type.Text, label: Type.OnlyLabelAndNumber, caption: Type.OnlyCaptionText, page: Type.PageNum, place: Type.AboveBelow };

  let kind = 'heading', target = 0, what = 'text', isLinked = true, hasDirection = false;
  const places = () => engine.referencePlaces(kind);
  const whats = () => OF_KIND[kind] ?? CAPTION;
  const nameOf = (one) => (OF_KIND[one] ? t(`referenceKind.${one}`) : t('referenceKind.caption', { label: one }));
  const choose = (one) => {
    if (one !== kind) target = 0;
    kind = one;
    if (!(what in whats())) [what] = Object.keys(whats());
  };
  const nothing = { isOff: () => !places().length, hint: 'hint.noPlaces' };
  return {
    id: 'crossReferences',
    parts: [
      {
        id: 'crossReference',
        opens() { target = 0; if (!OF_KIND[kind] && !labels.there().includes(kind)) choose('heading'); },
        page: () => [
          { id: 'refKind', value: () => nameOf(kind), list: () => [...Object.keys(OF_KIND), ...labels.there()].map((one) => ({ id: `kind-${one}`, name: nameOf(one), isOn: () => kind === one, run: () => choose(one) })) },
          { id: 'refTarget', ...nothing, value: () => places()[target]?.name ?? '', list: () => places().map(({ name }, i) => ({ id: `target-${i}`, name: name || t('reference.empty'), isOn: () => target === i, run: () => { target = i; } })) },
          {
            id: 'refWhat', ...nothing, value: () => t(`reference.${what}`),
            list: () => Object.keys(whats()).map((one) => ({
              id: `what-${one}`, name: t(`reference.${one}`), isOn: () => what === one, run: () => { what = one; },
              isOff: () => one === 'caption' && !places()[target]?.hasText, hint: 'hint.noCaptionText',
            })),
          },
          { id: 'refLink', isOn: () => isLinked, run: () => { isLinked = !isLinked; } },
          { id: 'refPlace', isOff: () => what === 'place', hint: 'hint.refPlace', isOn: () => hasDirection && what !== 'place', run: () => { hasDirection = !hasDirection; } },
          { id: 'refMake', icon: 'link', closes: true, writes: true, ...nothing, run: () => engine.addReference(kind, target, whats()[what], isLinked, hasDirection && what !== 'place') },
        ],
      },
      { id: 'fieldsUpdate', icon: 'refresh', run() { engine.updateFields(); toast(t('fieldsUpdated')); } },
    ],
  };
}
