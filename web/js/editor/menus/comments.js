// The groups "comments" and "writer" of the menu "review".
import { getLanguage, t } from '../../strings.js';

/** Who has said or done something, and when. time: in milliseconds, or null */
export const saidBy = ({ by, time }) => [by, when(time)].filter(Boolean).join(', ');
const when = (time) => (time === null ? '' : new Date(time).toLocaleString(`${getLanguage()}-IN`, { dateStyle: 'medium', timeStyle: 'short' }));

/**
 * @param {{name: string, rename(name: string)}} writer  whose comments the new ones are
 * @param {boolean} [areSingle]  a place has no more than one, like the cell of a sheet
 */
export function createComments(engine, writer, areSingle = false) {
  let open = null; // the id of the comment whose page is shown
  let text = '', name = ''; // what is being written

  const all = () => engine.comments();
  const ids = () => all().map(({ id }) => id);
  const none = { isOff: () => all().length === 0, hint: 'hint.noComments' };
  const theOpen = () => all().find(({ id }) => id === open);

  function goTo(id) {
    open = id;
    text = '';
    engine.goToComment(id);
  }
  /** by: 1 for the next one, -1 for the one before. After the last one comes the first. */
  function goOn(by, from = areSingle ? engine.commentHere() ?? undefined : undefined) {
    const every = ids(), at = from === undefined ? engine.commentsBefore() + (by > 0 ? -1 : 0) : every.indexOf(from);
    goTo(every.at((at + by) % every.length));
  }

  const words = (id, more) => ({ id, field: 'lines', needs: 'comments', max: 4000, value: () => text, set: (written) => { text = written; }, ...more });

  // One thing that was said, to change its words.
  const saying = (one, i) => ({
    id: `said-${i}`, needs: 'comments', name: one.text, over: saidBy(one), title: i ? t('tool.answer') : t('tool.comment'),
    opens() { text = one.text; },
    page: () => [
      words('saidText'),
      { id: 'saidChange', icon: 'check', needs: 'comments', returns: true, isOff: () => !text.trim(), hint: 'hint.commentText', run() { engine.changeComment(open, { said: i, text: text.trim() }); text = ''; } },
      ...(i ? [{ id: 'saidRemove', icon: 'trash', needs: 'comments', returns: true, run() { engine.changeComment(open, { said: i, text: null }); text = ''; } }] : []),
    ],
  });

  const comment = {
    id: 'comment',
    needs: 'nothing',
    travels: true,
    follows: () => JSON.stringify(theOpen()),
    page() {
      const one = theOpen();
      if (!one) return [{ note: t('comment.gone') }];
      return [
        ...(one.about ? [{ note: t('comment.about', { text: one.about }) }] : []),
        ...one.said.map(saying),
        words('answerText'),
        { id: 'answerMake', icon: 'message-reply', needs: 'comments', isOff: () => !text.trim(), hint: 'hint.answer', run() { const written = text.trim(); text = ''; engine.answerComment(open, written); } },
        { id: 'commentDone', needs: 'comments', isOn: () => theOpen()?.isDone, run: () => engine.changeComment(open, { isDone: !one.isDone }) },
        { id: 'commentPrevious', icon: 'chevron-up', needs: 'nothing', run: () => goOn(-1, open) },
        { id: 'commentNext', icon: 'chevron-down', needs: 'nothing', run: () => goOn(1, open) },
        { id: 'commentRemove', icon: 'trash', needs: 'comments', returns: true, run: () => engine.removeComments([open]) },
      ];
    },
  };

  const make = {
    id: 'commentNew',
    needs: 'comments',
    opens() { text = ''; name = ''; },
    page: () => [
      words('commentText'),
      ...(writer.name ? [] : [{ id: 'writerName', field: 'text', needs: 'nothing', max: 100, note: t('writer.note'), value: () => name, set: (written) => { name = written; } }]),
      {
        id: 'commentMake', icon: 'message-plus', needs: 'comments', returns: true, isOff: () => !text.trim(), hint: 'hint.commentText',
        run() {
          if (name.trim()) writer.rename(name.trim());
          engine.addComment(text.trim());
          text = '';
        },
      },
    ],
  };

  const list = {
    id: 'comments', ...none, needs: 'nothing', value: () => String(all().length),
    follows: () => JSON.stringify(all()),
    page: () => all().map(({ id, said, isDone }, i) => ({
      ...comment, id: `comment-${i}`, name: said[0].text, over: saidBy(said[0]), title: t('tool.comment'), value: () => (isDone ? t('comment.done') : ''), opens: () => goTo(id),
    })),
  };

  /** @returns {object} a part with the page of the comment at the caret, or for a new one on what is chosen */
  function pageHere() {
    const here = engine.selection()?.kind === 'text' ? null : engine.commentHere();
    if (here === null) return make;
    goTo(here);
    return comment;
  }
  return {
    groups: [
      {
        id: 'comments',
        parts: [
          areSingle ? { id: 'commentNew', icon: 'message-plus', needs: () => (engine.commentHere() === null ? 'comments' : 'nothing'), value: () => (engine.commentHere() === null ? '' : t('comment.there')), leadsTo: pageHere } : make, list,
          { id: 'commentPrevious', icon: 'chevron-up', ...none, needs: 'nothing', leadsTo() { goOn(-1); return comment; } },
          { id: 'commentNext', icon: 'chevron-down', ...none, needs: 'nothing', leadsTo() { goOn(1); return comment; } },
          { id: 'commentsDone', icon: 'checks', ...none, needs: 'comments', run: () => engine.finishComments(ids()) },
          { id: 'commentsRemove', icon: 'message-off', ...none, needs: 'comments', run: () => engine.removeComments(ids()) },
        ],
      },
      {
        id: 'writer',
        parts: [{ id: 'writerName', field: 'text', needs: 'nothing', max: 100, late: true, note: t('writer.note'), value: () => writer.name, set: (written) => writer.rename(written.trim()) }],
      },
    ],
    pageHere,
    /** The page of this one. */
    pageOf(id) {
      goTo(id);
      return comment;
    },
  };
}
