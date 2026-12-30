// The questions about the password of a protection: of a document, a sheet, its cells, or the order of the sheets.
import { t } from '../strings.js';
import { askPassword } from '../ui.js';

const button = (id) => ({ id, label: t(`button.${id}`) });

/** @returns {Promise<string|undefined|null>} the password of a new protection. undefined: it shall have none. null: the person wants no protection */
export async function askNewPassword() {
  const { answer, password } = await askPassword({
    title: t('protect.new'), text: t('protect.new.text'), isShown: true, buttons: [button('protect'), button('protectPlain'), button('cancel')],
  });
  if (answer === 'cancel') return null;
  return answer === 'protect' ? password : undefined;
}

/**
 * Asks until the password is right or the person does not want to go on.
 * @param {{title: string, text: string, yes: string}} question  yes: the button's name in the texts
 * @param {(password: string) => Promise<boolean>} attempt  whether it was the right one
 * @returns {Promise<boolean>}
 */
export async function askUntilRight({ title, text, yes }, attempt) {
  for (let isWrong = false; ; isWrong = true) {
    const { answer, password } = await askPassword({ title, text: isWrong ? t('protect.wrong') : text, buttons: [button(yes), button('cancel')] });
    if (answer === 'cancel') return false;
    if (await attempt(password)) return true;
  }
}

/** Ends a protection, after the question for its password if it has one. @param {(password?: string) => Promise<boolean>} attempt */
export const endProtection = (hasPassword, attempt) => (hasPassword ? askUntilRight({ title: t('protect.old'), text: t('protect.old.text'), yes: 'protectEnd' }, attempt) : attempt());
