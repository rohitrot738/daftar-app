// What a page says and asks while a file opens, is saved, and is left: the same for documents, sheets, slides and PDFs.
// The rules behind it are in session.js.
import { TYPES } from '../files.js';
import { t } from '../strings.js';
import { ask, askPassword, toast } from '../ui.js';

export const button = (id) => ({ id, label: t(`button.${id}`) });

const COPY = ['copy', 'cancel'];
const ANSWERS = { heavy: ['open', 'cancel'], unsaved: ['save', 'discard', 'stay'], readonly: COPY, changed: COPY, signed: COPY, converted: COPY, loss: COPY, send: ['send', 'cancel'] };

/** The questions of a session. */
export const createQuestions = (type) => ({
  ask(kind, { name, features = [] }) {
    const values = { name, format: TYPES[type].ext, features: features.map((feature) => t(`feature.${feature}`)).join(', ') };
    const more = kind === 'converted' && features.length ? ` ${t('ask.converted.without', values)}` : '';
    return ask({ title: t(`ask.${kind}`), text: t(`ask.${kind}.text`, values) + more, buttons: ANSWERS[kind].map(button) });
  },
  async askPassword({ name, wrong }) {
    const { answer, password } = await askPassword({ title: t('password.needed'), text: wrong ? t('password.wrong', { name }) : t('password.needed.text', { name }), buttons: ['open', 'cancel'].map(button) });
    return answer === 'open' ? password : null;
  },
});

/** The end of a key `status.…` for the state of a session. */
export function statusOf({ file, modified, saving, backupFailed }) {
  if (saving) return 'saving';
  if (backupFailed) return 'noBackup';
  if (modified) return 'unsaved';
  return file ? 'saved' : 'new';
}

/** @param {() => Promise<void>} options.onSaved */
export function createSaving({ type, session, platform, goHome, onSaved }) {
  let running = null; // a save and the message about it
  let leaving = false;

  function save(action) {
    return running = attempt(action).finally(() => { running = null; });
  }

  async function attempt(action) {
    const result = await action();
    if (result === 'saved') {
      toast(t('saved'));
      await onSaved();
    }
    if (result === 'failed') await explain();
  }

  async function explain() {
    const { problem, name } = session.state;
    const elsewhere = problem === 'gone' || problem === 'readonly';
    const answer = await ask({ title: t('notSaved', { name }), text: t(`save.${problem}`), buttons: (elsewhere ? ['copy', 'cancel'] : ['ok']).map(button) });
    if (answer === 'copy') await attempt(session.saveCopy);
  }

  return {
    save: () => running ?? save(session.save),
    async saveCopy() {
      await running;
      await save(session.saveCopy);
    },
    /** When nothing is being saved any more. */
    async settled() { await running; },
    /** @param {() => void} go  where to */
    async leave(go) {
      if (leaving) return;
      leaving = true;
      await running;
      if (await session.leave()) return go();
      leaving = false;
      await platform.received(); // a file from another app has to come again: this one stays
      if (session.state.problem) await explain();
    },
    /** The engine has met a fault of its own and takes no more changes. */
    async openAgain() {
      const { query, complete } = await session.recover();
      const answer = await ask({
        title: t('ask.fault'), text: complete ? t('ask.fault.text') : t('ask.fault.lost'), buttons: [button('again'), button('home')],
      });
      if (answer === 'again') location.replace(`?${new URLSearchParams({ type, ...query })}`);
      else goHome();
    },
  };
}
