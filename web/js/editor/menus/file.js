// The menu "file": saving, what goes out, other files, and what the file says of itself.
import { getLanguage, t } from '../../strings.js';

const FORMATS = {
  word: [{ ext: 'odt', icon: 'file' }, { ext: 'rtf', icon: 'file-text' }, { ext: 'txt', icon: 'text-caption' }, { ext: 'dotx', icon: 'files' }],
  cell: [{ ext: 'ods', icon: 'file' }, { ext: 'csv', icon: 'text-caption' }, { ext: 'xltx', icon: 'files' }],
  slide: [{ ext: 'odp', icon: 'file' }, { ext: 'ppsx', icon: 'presentation' }, { ext: 'potx', icon: 'files' }],
};
const TEXTS = [['aboutTitle', 'title'], ['aboutSubject', 'subject'], ['aboutAuthor', 'author'], ['aboutKeywords', 'keywords'], ['aboutCategory', 'category'], ['aboutStatus', 'status'], ['aboutWords', 'words']];

/**
 * @param {'word'|'cell'|'slide'} type
 * @param {object} file  what the page can do with files: all of file-work.js, and
 *   {state, save(), saveCopy(), recent(): {id, name, type}[], openRecent(one), openNew(type), openAnother(), close()}
 */
export function fileMenu(engine, type, file) {
  const always = { needs: 'nothing', closes: true, writes: false };
  const passwordNote = () => (file.state.hasPassword ? [{ note: t('fileAs.password') }] : []);

  const formats = {
    id: 'fileAs', needs: 'nothing',
    page: () => [
      ...passwordNote(),
      { id: 'as-pdf', icon: 'file-type-pdf', ...always, run: file.pdf },
      ...FORMATS[type].map(({ ext, icon }) => ({ id: `as-${ext}`, icon, name: t(`as.${ext}`), ...always, run: () => file.as(ext) })),
      { note: { word: () => t('fileAs.note'), cell: () => t('fileAs.noteCell'), slide: () => t('fileAs.noteSlide') }[type]() },
    ],
  };

  function facts() {
    const { created, changed, by, saves } = engine.about();
    const when = (time) => new Date(time).toLocaleString(`${getLanguage()}-IN`, { dateStyle: 'long', timeStyle: 'short' });
    return [
      ...(created ? [[t('about.created'), when(created)]] : []), ...(changed ? [[t('about.changed'), when(changed)]] : []),
      ...(by ? [[t('about.by'), by]] : []), ...(Number(saves) ? [[t('about.saves'), Number(saves).toLocaleString('en-IN')]] : []),
    ];
  }
  const about = {
    id: 'fileAbout', needs: 'nothing', needsAll: 'about',
    page: () => [
      ...TEXTS.map(([id, name]) => ({ id, field: id === 'aboutWords' ? 'lines' : 'text', late: true, value: () => engine.about()[name], set: (text) => engine.setAbout({ [name]: text.trim() }) })),
      ...(facts().length ? [{ facts: facts() }] : []),
    ],
  };

  const inspect = {
    id: 'fileInspect', needs: 'nothing', needsAll: 'about',
    page() {
      const names = () => { const { author, by } = engine.about(); return [author, by].filter(Boolean); };
      const some = (count, part) => ({ ...part, value: () => String(count()), isOff: () => !count(), hint: 'hint.inspected' });
      return [
        { note: t('fileInspect.note') },
        some(() => engine.comments().length, { id: 'inspectComments', icon: 'message-off', needs: 'comments', run: () => engine.removeComments(engine.comments().map(({ id }) => id)) }),
        ...(type === 'word' ? [some(() => engine.changes().length, { id: 'inspectChanges', icon: 'checks', needs: 'decisions', run: () => engine.decideAllChanges(true) })] : []),
        ...(type === 'slide' ? [some(() => engine.notes().filter(Boolean).length, { id: 'inspectNotes', icon: 'note-off', run: () => engine.removeNotes() })] : []),
        { id: 'inspectNames', icon: 'user-off', value: () => names().join(', '), isOff: () => !names().length, hint: 'hint.inspected', run: () => engine.setAbout({ author: '', by: '' }) },
      ];
    },
  };

  return {
    id: 'file',
    groups: [
      { id: 'fileSaving', parts: [
        { id: 'fileSave', icon: 'device-floppy', ...always, run: file.save },
        { id: 'fileCopy', icon: 'copy-plus', ...always, run: file.saveCopy },
        formats,
      ] },
      { id: 'fileSending', parts: [
        inspect,
        { id: 'fileSend', icon: 'share', ...always, run: file.send },
        { id: 'fileSendPdf', icon: 'share', ...always, run: file.sendPdf },
        { id: 'filePrint', icon: 'printer', ...always, run: file.print },
      ] },
      { id: 'fileOther', parts: [
        { id: 'fileNew', needs: 'nothing', value: () => '', list: () => ['word', 'cell', 'slide'].map((type) => ({ id: `new-${type}`, name: t(`new.${type}`), ...always, run: () => file.openNew(type) })) },
        { id: 'fileOpen', icon: 'folder-open', ...always, run: file.openAnother },
        {
          id: 'fileRecent', needs: 'nothing', value: () => '', isOff: () => !file.recent().length, hint: 'noRecents',
          list: () => file.recent().map((one, i) => ({ id: `recent-${i}`, name: one.name, ...always, run: () => file.openRecent(one) })),
        },
        { id: 'fileClose', icon: 'x', ...always, run: file.close },
      ] },
      { id: 'fileInfo', parts: [
        about,
        { id: 'filePassword', icon: 'lock', ...always, value: () => (file.state.hasPassword ? t('password.isSet') : ''), run: file.changePassword },
      ] },
    ],
  };
}
