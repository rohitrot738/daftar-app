// The group "contents" of the menu "references": the table of contents. A table of figures looks alike, see captions.js.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { styleName } from './styles.js';

const LEADERS = ['none', 'dots', 'dashes', 'line'];
const LOOKS = { simple: 1, standard: 2, modern: 3, classic: 4, web: 5 }; // the engine's numbers
const NEW = { from: 1, to: 3, styles: [], hasNumbers: true, isRight: true, leader: 'dots', isLinked: true, look: 0, hasLabel: true };

/** Whether something can stand in the text of the pages here. In notes and headers there is no room for it. */
export const outsideText = { isOff: ({ story }) => story !== 'text' && story !== 'drawing', hint: 'hint.mainText' };

/** Tells the state in which part of the file the caret stands. */
export function followStory({ on, storyHere }, state) {
  on('asc_onFocusObject', () => state.set({ story: storyHere() }));
}

/**
 * Keeps how a table looks: the one in the file, or the one that is to be made.
 * @param {() => string} [labelNow]  of its captions. Without it: the table of contents
 */
export function createTableLook(engine, looks, labelNow = () => undefined) {
  let wish = NEW, there = null, label;
  const look = () => there ?? wish;
  const set = (change) => {
    if (there) engine.changeContents(change, label);
    else wish = { ...wish, ...change };
  };
  /** A line that turns something of it on and off. */
  const toggle = (id, name, more) => ({ id, isOn: () => look()[name], run: () => set({ [name]: !look()[name] }), ...more });
  return {
    set, look, toggle,
    isThere: () => Boolean(there),
    /** For `follows` of its page. */
    lookAgain() {
      label = labelNow();
      there = engine.contents(label);
      return Boolean(there);
    },
    parts: () => [
      {
        id: 'contentsLook', value: () => t(`contentsLook.${Object.keys(looks).find((name) => looks[name] === look().look) ?? 'own'}`),
        list: () => Object.entries(looks).map(([name, number]) => ({ id: `look-${name}`, name: t(`contentsLook.${name}`), isOn: () => look().look === number, run: () => set({ look: number }) })),
      },
      toggle('contentsNumbers', 'hasNumbers'),
      toggle('contentsRight', 'isRight', { isOff: () => !look().hasNumbers, hint: 'hint.contentsNumbers' }),
      {
        id: 'contentsLeader', value: () => t(`leader.${look().leader}`), isOff: () => !look().hasNumbers || !look().isRight, hint: 'hint.contentsRight',
        list: () => LEADERS.map((leader) => ({ id: `leader-${leader}`, name: t(`leader.${leader}`), isOn: () => look().leader === leader, run: () => set({ leader }) })),
      },
      toggle('contentsLinks', 'isLinked'),
    ],
    /** What can be done with the one that is there. */
    actions: () => [
      { id: 'contentsUpdate', icon: 'refresh', run: () => update(engine, false, label) },
      { id: 'contentsPages', icon: 'number-123', run: () => update(engine, true, label) },
      { id: 'contentsGo', icon: 'corner-down-right', closes: true, writes: true, run: () => engine.goToContents(label) },
      { id: 'contentsRemove', icon: 'trash', returns: true, run: () => engine.removeContents(label) },
    ],
    make: (title) => engine.addContents(title, wish, label),
  };
}

function update(engine, hasOnlyNumbers, label) {
  engine.updateContents(hasOnlyNumbers, label);
  toast(t('contentsUpdated'));
}

export function contentsGroup(engine) {
  const { api } = engine;
  const table = createTableLook(engine, LOOKS);
  const { look, set } = table;
  let title = t('contents.title');

  const levelOf = (name) => look().styles.find((style) => style.name === name)?.level;
  const others = {
    id: 'contentsStyles',
    value: () => look().styles.map(({ name }) => styleName(name)).join(', '),
    page() {
      const names = [...new Set([...engine.contentsStyles(), ...look().styles.map(({ name }) => name)])];
      return names.length ? names.map((name) => ({
        id: `contentsStyle-${name}`, name: styleName(name), step: 1, min: 0, max: 9, digits: 0, start: 1, value: () => levelOf(name),
        set: (level) => set({ styles: [...look().styles.filter((style) => style.name !== name), ...(level ? [{ name, level }] : [])] }),
      })) : [{ note: t('contentsStyles.none') }];
    },
  };
  const level = () => api.asc_GetCurrentLevelTOC() + 1;
  return {
    id: 'contents',
    parts: [
      {
        id: 'contents', ...outsideText,
        follows: table.lookAgain,
        page: () => [
          ...(table.isThere() ? [] : [{ id: 'contentsTitle', field: 'text', value: () => title, set: (text) => { title = text.trim(); } }]),
          ...(table.isThere() ? table.actions() : [{
            id: 'contentsMake', icon: 'list-details', closes: true,
            run() { if (!table.make(title)) toast(t('hint.noHeadings')); },
          }]),
          { id: 'contentsLevels', step: 1, min: 1, max: 9, digits: 0, start: 3, value: () => (look().to > 0 ? look().to : undefined), set: (to) => set({ to, from: Math.max(1, look().from) }) },
          others,
          ...table.parts(),
        ],
      },
      { id: 'contentsUpdate', icon: 'refresh', isOff: () => !engine.contents(), hint: 'hint.noContents', run: () => update(engine, false) },
      {
        id: 'contentsLevel', ...outsideText, value: () => (level() ? t('part.level', { level: level() }) : t('contentsLevel.none')),
        list: () => Array.from({ length: 10 }, (_, i) => ({
          id: `level-${i}`, name: i ? t('part.level', { level: i }) : t('contentsLevel.none'), isOn: () => level() === i, run: () => api.asc_AddParagraphToTOC(i - 1),
        })),
      },
    ],
  };
}
