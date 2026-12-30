// The files that belong to a letter to many people: the list, a new one, and the letters that come of it.
import { t } from '../strings.js';
import { ask, make, openSheet, toast } from '../ui.js';

/** Runs something that takes its time, while a sheet says so. begin(): the sheet comes. Closing it calls it off. */
async function whileWaiting(text, action) {
  const line = make('p', { className: 'waiting', role: 'status', textContent: text });
  let close = null;
  const isWanted = () => !close || line.isConnected;
  const begin = () => { close = openSheet(text, line); };
  try {
    const made = await action(begin);
    return isWanted() ? made : null;
  } catch (error) {
    if (isWanted()) throw error;
    return null;
  } finally {
    if (line.isConnected) close();
  }
}

const button = (id) => ({ id, label: t(`button.${id}`) });

/**
 * Reads a list that the person chooses, or the one with this id.
 * @param {(problem: string) => void} [failed]
 * @returns {Promise<{id, name, sheets}|null>} null: there is none, and they know why
 */
export async function readList(session, id, failed) {
  try {
    return await whileWaiting(t('mail.waiting'), (begin) => session.readList(begin, id));
  } catch (error) {
    if (!error.problem) throw error;
    failed?.(error.problem);
    await ask({ title: error.file ? t('notOpened', { name: error.file }) : t('fileNotOpened'), text: t(`open.${error.problem}`), buttons: [button('ok')] });
    return null;
  }
}

/**
 * @param {object} session
 * @param {object} settings
 * @param {{id: string, name: string}|undefined} last  the list that was used last, for any letter
 * @param {string|undefined} sender  the address that stands on envelopes as that of the sender
 * @param {(type: string, id: string) => void} openOther  leaves this file for another one
 */
export function createPost({ session, settings, last, sender = '', openOther }) {
  const post = {
    last,
    sender,
    keepSender(address) {
      post.sender = address;
      settings.set('sender', address).catch(() => {}); // it can be written again
    },
    /** See readList(). It is the list for the next letters, too. */
    async read(id) {
      const list = await readList(session, id, (problem) => { if (id && problem === 'gone') keep(); });
      if (list) keep(list);
      return list;
    },
    /** @param {string[]} columns */
    async makeList(columns) {
      const made = await session.newList(t('mail.listName'), columns);
      if (!made) return explain();
      keep(made);
      const answer = await ask({ title: t('mail.listMade'), text: t('mail.listMade.text', { name: made.name }), buttons: ['open', 'cancel'].map(button) });
      if (answer === 'open') openOther('cell', made.id);
    },
    /** @param {import('../converter/letter-fields.js').Receiver[]} people  @param {{isOneEach: boolean}} options */
    async makeLetters(people, options) {
      const made = await whileWaiting(t('letters.waiting'), async (begin) => {
        begin();
        await new Promise((resolve) => setTimeout(resolve, 50)); // the engine makes the page stand still: the sheet comes before
        return session.letters(t('letters.name', { name: session.state.name }), people.map(({ person, record }) => ({ person, record })), options);
      });
      if (!made) return explain();
      const title = made.count === 1 ? t('letters.madeOne') : t('letters.made', { count: made.count });
      const answer = await ask({ title, text: t('letters.made.text', { name: made.name }), buttons: ['open', 'cancel'].map(button) });
      if (answer === 'open') openOther('word', made.id);
    },
  };

  function keep(list) {
    post.last = list && { id: list.id, name: list.name };
    settings.set('list', post.last).catch(() => {}); // it can be chosen again
  }

  async function explain() {
    const { problem } = session.state;
    if (problem === 'nobody') toast(t('mail.nobody'));
    else if (problem) await ask({ title: t('mail.failed'), text: t(`save.${problem}`), buttons: [button('ok')] });
  }
  return post;
}
