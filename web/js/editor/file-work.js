// What can be made of the file, and where it can go. The sheet behind its name and the menu "file" have it.
import { t } from '../strings.js';
import { ask, askPassword, make, openSheet, toast } from '../ui.js';

const WAY_OUT = ['full', 'io', 'memory', 'picker', 'tooLong', 'empty']; // problems that the person can do something about

/**
 * @param {object} options
 * @param {() => Promise<void>} options.settled  when nothing is being saved any more
 * @param {() => Promise<boolean>} [options.mayGo]  whether the person still wants to send the file, now that it is made
 */
export function createFileWork({ session, platform, settled, mayGo = async () => true }) {
  /**
   * Makes something of the document and hands it on, while the sheet says so. Closing the sheet calls it off.
   * @param {{waiting: string, failed: string}} texts
   * @param {() => Promise<{name, mime, bytes}|null>} prepare
   * @param {(made: {name, mime, bytes}) => Promise<string|void>} handOn  → what the person should hear of it
   */
  async function work({ waiting, failed }, prepare, handOn) {
    const text = make('p', { className: 'waiting', role: 'status', textContent: waiting });
    const close = openSheet(waiting, text);
    let told, problem = null;
    try {
      await new Promise((resolve) => setTimeout(resolve, 50)); // the engine makes the page stand still: the sheet comes before
      await settled();
      const made = text.isConnected ? await prepare() : null;
      if (made && text.isConnected) told = await handOn(made);
      else problem = text.isConnected ? session.state.problem : null;
    } catch (error) {
      if (!error.code) console.error(error);
      problem = error.code ?? 'failed';
    }
    if (text.isConnected) close();
    if (told) toast(told);
    if (problem) await ask({ title: failed, text: t(`send.${WAY_OUT.includes(problem) ? problem : 'failed'}`), buttons: [{ id: 'ok', label: t('button.ok') }] });
  }

  /** Puts it where the person wants it. */
  const keep = (says) => async ({ name, mime, bytes }) => {
    const file = await platform.createFile(name, mime);
    if (!file) return undefined;
    await platform.writeFile(file.id, bytes);
    return says(file);
  };
  const send = ({ name, mime, bytes }) => platform.sendFile(name, mime, bytes);
  const pdf = () => ({ waiting: t('pdf.waiting'), failed: t('pdf.failed', session.state) });
  const part = () => ({ waiting: t('as.waiting'), failed: t('pages.notMade') });
  const saved = keep(({ name }) => t('as.saved', { name }));

  return {
    pdf: () => work(pdf(), session.pdf, keep(() => t('pdfSaved'))),
    /** @param {'odt'|'rtf'|'txt'|'dotx'|'ods'|'csv'|'xltx'|'odp'|'ppsx'|'potx'} ext */
    as: (ext) => work({ waiting: t('as.waiting'), failed: t('as.failed', session.state) }, () => session.as(ext), saved),
    send: () => work({ waiting: t('send.waiting'), failed: t('send.none', session.state) }, session.forSending, async (made) => (await mayGo() ? send(made) : undefined)),
    sendPdf: () => work(pdf(), session.pdf, send),
    print: () => work({ waiting: t('print.waiting'), failed: t('print.failed', session.state) }, session.pdf, ({ bytes }) => platform.printPdf(session.state.name, bytes)),
    /** A part of the file as a file of its own. @param {() => Promise<{name, mime, bytes}|null>} prepare */
    keepPart: (prepare) => work(part(), prepare, saved),
    sendPart: (prepare) => work(part(), prepare, send),
    async changePassword() {
      const { name, hasPassword } = session.state;
      const { answer, password } = await askPassword({
        title: hasPassword ? t('password.change') : t('password.set'), text: t('password.new', { name }), isShown: true, // a slip of the finger would lock the file for good
        buttons: ['setPassword', ...(hasPassword ? ['removePassword'] : []), 'cancel'].map((id) => ({ id, label: t(`button.${id}`) })),
      });
      if (answer === 'cancel') return;
      session.setPassword(answer === 'setPassword' ? password : null);
      toast(answer === 'setPassword' ? t('password.willBeSet') : t('password.willBeRemoved'));
    },
  };
}
