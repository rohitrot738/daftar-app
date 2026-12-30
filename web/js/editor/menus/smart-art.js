// SmartArt: the part of the menu "insert" that makes one, and the menu of the chosen one with its list, its form and its colours.
import { t } from '../../strings.js';
import { KINDS } from '../smart-kinds.js';

/** The groups of the forms as lines that lead to small pictures of them. @param {{use: (type: number) => Promise<void>, mayBe?: (type: number) => boolean, isOn?: (type: number) => boolean}} options */
function formParts(engine, { use, mayBe = () => true, isOn, ...more }) {
  const types = engine.Asc.c_oAscSmartArtTypes;
  return Object.keys(KINDS).map((group) => ({
    id: `smart.${group}`, name: t(`smartGroup.${group}`),
    page: () => [{
      wraps: true,
      row: KINDS[group].filter((kind) => mayBe(types[kind])).map((kind) => ({
        id: `smart-${kind}`, name: t(`smart.${kind}`), caption: true, image: () => engine.smartPicture(types[kind]), ...(isOn && { isOn: () => isOn(types[kind]) }), ...more, run: () => use(types[kind]),
      })),
    }],
  }));
}

/** @param {object} [box]  the empty box on a slide that it is for */
export const smartArtPart = (engine, box) => ({ id: 'smartArt', page: () => formParts(engine, { use: (type) => engine.addSmartArt(type, box), closes: true, writes: false }) });

const formName = ({ c_oAscSmartArtTypes: types }, type) => {
  const kind = Object.values(KINDS).flat().find((name) => types[name] === type);
  return kind ? t(`smart.${kind}`) : t('part.own');
};
const BRANCHES = ['both', 'left', 'right', 'standard', 'hanging'];

/** The groups about a SmartArt. @param {object} save  the part that keeps it as a picture */
export function smartArtGroups(engine, save) {
  let known, touched = null, wanted = null; // touched: the line that the buttons are about. wanted: the one to be written next
  const now = () => (known === undefined ? known = engine.smartArt() : known);
  engine.onChosen(() => { known = undefined; });
  const entries = () => now()?.entries ?? [];
  const here = () => entries().find(({ id }) => id === touched) ?? entries().find(({ isChosen }) => isChosen) ?? null;

  // One change after the other: letters that are written for the first time have to be loaded.
  let last = Promise.resolve();
  const inTurn = (action) => {
    const done = last.then(async () => { try { return await action(); } finally { known = undefined; } });
    last = done.catch(() => {});
    return done.then(() => {});
  };
  const step = (name, id) => inTurn(async () => { touched = wanted = await engine.changeSmartList(name, id) ?? null; });
  const button = (name, look, goesOn) => ({
    ...look, isOff: () => !engine.canChangeSmartList(name, here()?.id), run: () => step(name, here()?.id).then(() => { if (!goesOn) wanted = null; }),
  });

  const list = {
    entries, areFixed: () => !now()?.canChange,
    touched(id) { touched = id; },
    put: (id, text) => inTurn(() => engine.setSmartText(id, text)),
    next: (id) => step('add', id),
    drop: (id) => inTurn(() => engine.changeSmartList('remove', id)),
    goesTo() { const id = wanted; wanted = null; return id; },
  };
  const colourName = (name) => {
    const [, kind, number, way] = /^([a-z]+)(\d)(?:_(\d))?$/.exec(name) ?? [];
    if (!kind) return '';
    const own = kind === 'accent' ? t('smartColour.accent', { number }) : kind === 'dark' ? t('smartColour.dark') : t('smartColour.colorful');
    return way === '1' ? t('smartColour.lines', { name: own }) : own;
  };
  return [
    {
      id: 'smartList',
      parts: [{
        id: 'smartText', opens() { touched = null; }, value: () => entries().map(({ text }) => text).filter(Boolean).join(', '),
        follows: () => `${now()?.canChange} ${now()?.hasHelpers}`,
        page: () => [
          ...(now()?.canChange ? [{
            stays: true,
            row: [
              button('add', { id: 'smartAdd', icon: 'plus' }, true), button('addBelow', { id: 'smartAddBelow', icon: 'corner-down-right' }, true),
              ...(now().hasHelpers ? [button('addHelper', { id: 'smartAddHelper', icon: 'user-plus' }, true)] : []),
              button('promote', { id: 'smartPromote', icon: 'indent-decrease' }), button('demote', { id: 'smartDemote', icon: 'indent-increase' }),
              button('up', { id: 'smartUp', icon: 'arrow-up' }), button('down', { id: 'smartDown', icon: 'arrow-down' }), button('remove', { id: 'smartRemove', icon: 'trash' }),
            ],
          }] : [{ note: t('hint.smartFixed') }]),
          { id: 'smartEntries', written: list },
          ...(now()?.canChange && now().hasHelpers ? [{
            id: 'smartBranches', isOff: () => !here()?.branches, hint: 'hint.touchLine', value: () => (here()?.branches ? t(`branches.${here().branches}`) : ''),
            list: () => BRANCHES.map((way) => ({ id: `branches-${way}`, name: t(`branches.${way}`), isOn: () => here()?.branches === way, run: () => inTurn(() => engine.setSmartBranches(here().id, way)) })),
          }] : []),
        ],
      }],
    },
    {
      id: 'smartLook',
      parts: [
        {
          id: 'smartForm', value: () => formName(engine.Asc, now()?.type),
          page: () => formParts(engine, { mayBe: engine.canChangeForm, isOn: (type) => now()?.type === type, use: (type) => inTurn(() => engine.changeSmartForm(type)) }),
        },
        {
          id: 'smartColours', isOff: () => !now()?.canChange, hint: 'hint.smartFixed', value: () => colourName(now()?.colours ?? ''),
          list: () => engine.smartColourChoices().map(({ name, dots }) => ({ id: `colours-${name}`, name: colourName(name), dots, isOn: () => now()?.colours === name, run: () => inTurn(() => engine.setSmartColours(name)) })),
        },
        { id: 'smartReversed', isOff: () => !now()?.canChange || now().isReversed === undefined, hint: 'hint.noSides', isOn: () => now()?.isReversed, run: () => inTurn(() => engine.setSmartReversed(!now().isReversed)) },
        { id: 'smartToShapes', icon: 'layers-off', isOff: () => !engine.canUngroup(), hint: 'hint.wholeSmart', run: () => engine.onPage(() => engine.group(false)) },
        save,
      ],
    },
  ];
}
