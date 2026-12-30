// The group "protection" of the menu "review" of sheets: who may change the sheet, its cells, and the order of the sheets.
import { t } from '../../strings.js';
import { askPassword, toast } from '../../ui.js';
import { plainCells } from '../cell-names.js';
import { askNewPassword, endProtection } from '../protect-dialogs.js';
import { openSheet } from './sheet-page.js';

/** Letters first, and nothing that Excel doesn't take. */
const isName = (name) => /^[\p{L}_][\p{L}\p{M}\p{N}_ ]*$/u.test(name);

/** @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells */
export function sheetProtectionGroup(engine, cells) {
  const { api } = engine, sheet = () => engine.sheetProtection(), book = () => engine.bookProtection();
  const isOnName = ({ isOn }) => (isOn ? t('protect.isOn') : '');

  async function protect(run) {
    if (!engine.finishTyping()) return;
    const password = await askNewPassword();
    if (password === null) return;
    await run(password);
    toast(t('protect.done'));
  }
  async function end(hasPassword, run) {
    if (await endProtection(hasPassword, run)) toast(t('protect.gone'));
  }

  let allowed = null; // what the person has chosen for the next time
  /** As in Excel, nobody can choose the locked cells but not the open ones. */
  function flip(name) {
    const isOn = !allowed.includes(name), names = name === (isOn ? 'selectLockedCells' : 'selectUnlockedCells') ? ['selectLockedCells', 'selectUnlockedCells'] : [name];
    allowed = [...allowed.filter((one) => !names.includes(one)), ...(isOn ? names : [])];
  }
  const sheetPage = () => {
    const now = sheet();
    if (now.isOn) {
      const left = now.every.filter((name) => now.allowed.includes(name)).map((name) => t(`allow.${name}`)).join(', ');
      return [
        { note: left ? t('protectSheet.on', { left }) : t('protectSheet.onAll') },
        { id: 'protectSheetEnd', name: t('tool.protectEnd'), icon: 'lock-open', run: () => end(now.hasPassword, (password) => engine.protectSheet(null, password)) },
      ];
    }
    allowed ??= now.allowed;
    return [
      { note: t('protectSheet.note') },
      { heading: t('protectSheet.allowed') },
      ...now.every.map((name) => ({ id: `allow-${name}`, name: t(`allow.${name}`), isOn: () => allowed.includes(name), run: () => flip(name) })),
      { id: 'protectSheetMake', name: t('tool.protectMake'), icon: 'lock', run: () => protect((password) => engine.protectSheet(allowed, password)) },
    ];
  };
  const bookPage = () => {
    const { isOn, hasPassword } = book();
    if (isOn) {
      return [
        { note: t('protectBook.on') },
        { id: 'protectBookEnd', name: t('tool.protectEnd'), icon: 'lock-open', run: () => end(hasPassword, (password) => engine.protectBook(false, password)) },
      ];
    }
    return [
      { note: t('protectBook.note') },
      { id: 'protectBookMake', name: t('tool.protectMake'), icon: 'lock', run: () => protect((password) => engine.protectBook(true, password)) },
    ];
  };

  // ---- cells that can be changed all the same ----

  /** @param {boolean} hasOne @returns {Promise<string|undefined|null>} a new password, null for none, or undefined when nothing shall change */
  async function askForCells(hasOne) {
    const buttons = ['setPassword', ...(hasOne ? ['removePassword'] : []), 'cancel'].map((id) => ({ id, label: t(`button.${id}`) }));
    const { answer, password } = await askPassword({ title: t('openPassword.ask'), text: t('openPassword.text'), isShown: true, buttons });
    if (answer === 'cancel') return undefined;
    return answer === 'setPassword' ? password : null;
  }
  /** @returns {Promise<boolean>} */
  async function put(id, change) {
    const wrong = change.name !== undefined && !isName(change.name) ? 'name' : await engine.putOpenRange(id, change);
    if (wrong) toast(t(`openCells.${wrong}`));
    return !wrong;
  }
  const rangeParts = ({ name, range, hasPassword }, set) => [
    { id: 'openName', field: 'text', ...name, set: (text) => set({ name: text.trim() }) },
    { id: 'openRange', field: 'text', late: true, picks: true, max: 8000, ...range, set: (text) => set({ cells: plainCells(engine, text, openSheet(engine)) }) },
    {
      id: 'openPassword', icon: 'lock', value: () => (hasPassword() ? t('password.isSet') : ''),
      async run() {
        const password = await askForCells(hasPassword());
        if (password !== undefined) await set({ password });
      },
    },
  ];
  function rangePart({ id }, i) {
    const now = () => engine.openRanges().find((one) => one.id === id);
    const set = (change) => {
      if (change.name === now().name || change.cells === now().cells) return undefined;
      return put(id, change);
    };
    return {
      id: `open-${i}`, name: now().name, value: () => now()?.cells ?? '', title: () => now()?.name ?? '', travels: true, follows: () => now()?.name,
      page: () => (now() ? [
        ...rangeParts({ name: { late: true, value: () => now()?.name }, range: { value: () => now()?.cells }, hasPassword: () => now()?.hasPassword }, set),
        { id: 'openRemove', icon: 'trash', returns: true, run: () => engine.removeOpenRange(id) },
      ] : []),
    };
  }
  let made = {}, isMade = false;
  const makeRange = {
    id: 'openNew', icon: 'plus',
    opens() { made = { name: '', cells: engine.chosenCells(), password: null }; },
    page: () => [
      ...rangeParts({ name: { value: () => made.name }, range: { value: () => made.cells }, hasPassword: () => Boolean(made.password) }, (change) => { made = { ...made, ...change }; }),
      { id: 'openMake', icon: 'check', isOff: () => !made.name, hint: 'hint.noName', returns: () => isMade, async run() { isMade = await put(null, made); } },
    ],
  };

  const set = (id, isOn, run) => ({ id, needs: 'sheet', isOn, run: (now) => cells(run)(!isOn(now)) });
  return {
    id: 'protection', needsAll: 'protection',
    parts: [
      { id: 'protectSheet', travels: true, opens: () => { allowed = null; }, value: () => isOnName(sheet()), follows: () => sheet().isOn, page: sheetPage },
      set('cellLocked', (now) => now.isCellLocked, (is) => api.asc_setCellLocked(is)),
      set('formulasHidden', (now) => now.isFormulaHidden, (is) => api.asc_setCellHiddenFormulas(is)),
      {
        id: 'openCells', needs: 'sheet', value: () => String(engine.openRanges().length || ''), follows: () => JSON.stringify(engine.openRanges()),
        page: () => [{ note: t('openCells.note') }, ...engine.openRanges().map(rangePart), makeRange],
      },
      { id: 'protectBook', travels: true, value: () => isOnName(book()), follows: () => book().isOn, page: bookPage },
    ],
  };
}
