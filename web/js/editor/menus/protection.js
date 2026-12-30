// The group "protection" of the menu "review".
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { askNewPassword, endProtection } from '../protect-dialogs.js';

const KINDS = ['readOnly', 'comments', 'tracking', 'forms'];

export function protectionGroup(engine) {
  let kind = KINDS[0]; // what is chosen for the next time

  async function protect() {
    const password = await askNewPassword();
    if (password === null) return;
    await engine.protect(kind, password);
    toast(t('protect.done'));
  }

  async function end() {
    if (await endProtection(engine.protection().hasPassword, (password) => engine.protect(null, password))) toast(t('protect.gone'));
  }

  const page = () => {
    const now = engine.protection().kind;
    if (now) {
      return [
        { note: t('protect.on', { kind: t(`protect.${now}`) }) },
        ...(engine.countOpenParts() ? [{ id: 'protectNext', icon: 'chevron-down', needs: 'nothing', run: () => engine.goToOpenPart() }] : []),
        { id: 'protectEnd', icon: 'lock-open', needs: 'protection', run: end },
      ];
    }
    return [
      { note: t('protect.note') },
      ...KINDS.map((one) => ({ id: `protect-${one}`, name: t(`protect.${one}`), needs: 'protection', isOn: () => kind === one, run() { kind = one; } })),
      {
        id: 'protectOpen', needs: 'protection', isOff: () => engine.selection()?.kind !== 'text', hint: 'hint.protectOpen',
        isOn: () => engine.isOpenPart(), run: () => engine.openPart(!engine.isOpenPart()),
      },
      { id: 'protectMake', icon: 'lock', needs: 'protection', run: protect },
    ];
  };
  return {
    id: 'protection',
    parts: [{ id: 'protect', needs: 'nothing', travels: true, value: () => t(`protect.${engine.protection().kind ?? 'none'}`), follows: () => engine.protection().kind, page }],
  };
}
