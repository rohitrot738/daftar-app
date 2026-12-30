// The group "notes" of the menu "references": footnotes and endnotes.
import { t } from '../../strings.js';
import { NOTES, numberFormat } from './number-formats.js';

/** Footnotes and endnotes can stand in places of their own. The engine's names. */
const PLACES = { foot: { page: 'PageBottom', text: 'BeneathText' }, end: { file: 'DocEnd', section: 'SectEnd' } };
const RESTARTS = { foot: { never: 'Continuous', section: 'EachSect', page: 'EachPage' }, end: { never: 'Continuous', section: 'EachSect' } };

export function notesGroup(engine) {
  const { api, Asc } = engine;
  const count = () => engine.countNotes();
  const none = (kind) => ({ isOff: () => !count()[kind === 'end' ? 1 : 0], hint: 'hint.noNotes' });
  const outside = { isOff: ({ story }) => story !== 'text', hint: 'hint.mainText' };
  const written = { closes: true, writes: true };
  const nowhere = { isOff: () => !engine.hasNote(), hint: 'hint.noteHere' };

  let sign = '';
  const own = {
    id: 'noteOwn', ...outside,
    opens() { sign = ''; },
    page: () => [
      { id: 'noteSign', field: 'text', max: 10, value: () => sign, set: (text) => { sign = text.trim(); } },
      { id: 'noteOwnFoot', icon: 'superscript', ...written, isOff: () => !sign, hint: 'hint.noteSign', run: () => api.asc_AddFootnote(sign) },
      { id: 'noteOwnEnd', icon: 'notes', ...written, isOff: () => !sign, hint: 'hint.noteSign', run: () => api.asc_AddEndnote(sign) },
    ],
  };

  /** @param {'foot'|'end'} kind */
  function look(kind) {
    const isEnd = kind === 'end';
    let isAll = true;
    const now = () => (isEnd ? api.asc_GetEndnoteProps() : api.asc_GetFootnoteProps());
    const set = (name, value) => {
      const props = new Asc.CAscFootnotePr(); // what it does not say stays as it is
      props[`put_${name}`](value);
      if (isEnd) api.asc_SetEndnoteProps(props, isAll);
      else api.asc_SetFootnoteProps(props, isAll);
    };
    const choice = (id, names, numbers, name, text) => ({
      id, value: () => text(Object.keys(names).find((key) => numbers[names[key]] === now()[`get_${name}`]()) ?? Object.keys(names)[0]),
      list: () => Object.keys(names).map((key) => ({ id: `${id === 'notePlace' ? 'place' : 'restart'}-${key}`, name: text(key), isOn: () => numbers[names[key]] === now()[`get_${name}`](), run: () => set(name, numbers[names[key]]) })),
    });
    return {
      id: `${kind}noteLook`,
      page: () => [
        numberFormat(engine, { id: 'noteFormat', of: NOTES, value: () => now().get_NumFormat(), set: (format) => set('NumFormat', format) }),
        { id: 'noteStart', step: 1, min: 1, max: 9999, digits: 0, value: () => now().get_NumStart(), set: (start) => set('NumStart', start) },
        choice('noteRestart', RESTARTS[kind], Asc.c_oAscFootnoteRestart, 'NumRestart', (key) => t(`noteRestart.${key}`)),
        choice('notePlace', PLACES[kind], isEnd ? Asc.c_oAscEndnotePos : Asc.c_oAscFootnotePos, 'Pos', (key) => t(`notePlace.${key}`)),
        { id: 'noteWholeFile', needs: 'nothing', isOn: () => isAll, run: () => { isAll = !isAll; } },
      ],
    };
  }

  const all = {
    id: 'notesAll', isOff: () => !count().some(Boolean), hint: 'hint.noNotes',
    page: () => [
      { id: 'notesToEnd', icon: 'notes', ...none('foot'), run: () => api.asc_ConvertFootnoteType(false, true, false) },
      { id: 'notesToFoot', icon: 'superscript', ...none('end'), run: () => api.asc_ConvertFootnoteType(false, false, true) },
      { id: 'notesSwap', icon: 'arrows-exchange', run: () => api.asc_ConvertFootnoteType(false, true, true) },
      { id: 'notesRemove', icon: 'trash', returns: true, run: () => api.asc_RemoveAllFootnotes(true, true) },
    ],
  };

  const looks = { needs: 'nothing' };
  return {
    id: 'notes',
    parts: [
      { id: 'footnote', icon: 'superscript', ...written, ...outside, run: () => api.asc_AddFootnote() },
      { id: 'endnote', icon: 'notes', ...written, ...outside, run: () => api.asc_AddEndnote() },
      own,
      { id: 'footnotesMove', row: [
        { id: 'footnotePrevious', icon: 'arrow-up', ...looks, ...none('foot'), run: () => engine.goToNote('footnote', false) },
        { id: 'footnoteNext', icon: 'arrow-down', ...looks, ...none('foot'), run: () => engine.goToNote('footnote', true) },
      ] },
      { id: 'endnotesMove', row: [
        { id: 'endnotePrevious', icon: 'arrow-up', ...looks, ...none('end'), run: () => engine.goToNote('endnote', false) },
        { id: 'endnoteNext', icon: 'arrow-down', ...looks, ...none('end'), run: () => engine.goToNote('endnote', true) },
      ] },
      { id: 'noteBack', icon: 'corner-up-left', ...written, isOff: ({ story }) => story !== 'footnote' && story !== 'endnote', hint: 'hint.noteInside', run: () => engine.leaveNote() },
      { id: 'noteRemove', icon: 'trash', ...nowhere, run: () => engine.removeNote() },
      look('foot'),
      look('end'),
      all,
    ],
  };
}
