// The groups "tracking" and "changes" of the menu "review".
import { t } from '../../strings.js';
import { saidBy } from './comments.js';

const WAYS = ['all', 'final', 'original'];
const LONG = 200; // letters

/** What has been changed, in words. */
function wordsOf({ kind, pieces, look }) {
  const text = pieces.map((one) => (typeof one === 'string' ? one : `[${t(`object.${one.object}`)}]`)).join('').trim();
  const looks = look.map((name) => (name.startsWith('-') ? t('look.off', { look: t(`look.${name.slice(1)}`) }) : t(`look.${name}`))).join(', ');
  const words = text.length > LONG ? `${text.slice(0, LONG)}…` : text || looks;
  return t(`change.${kind}`, { text: words || '…' });
}

/** Tells the state whether changes are recorded, and what can be done with the file. */
export function followChanges({ api, on, changesShown, isMailShown, isReading, obeyProtection, protection }, state) {
  const lockNow = () => {
    if (isMailShown()) return 'letter';
    if (changesShown() !== 'all') return 'viewing';
    return isReading() ? 'reading' : protection().kind;
  };
  const look = () => {
    obeyProtection();
    state.set({ tracking: api.asc_IsTrackRevisions(), lock: lockNow() });
  };
  on('asc_onOnTrackRevisionsChange', look);
  on('asc_onChangeDocumentProtection', look);
  on('asc_onDocumentContentReady', look);
  return look;
}

/** @param {() => void} look  from followChanges() */
export function createChanges(engine, look) {
  let open = 0; // the number of the change whose page is shown

  const all = () => engine.changes();
  const none = { isOff: () => all().length === 0, hint: 'hint.noChanges' };

  function goTo(number) {
    open = number;
    if (all().length) engine.goToChange(number);
  }
  /** by: 1 for the next one, -1 for the one before. After the last one comes the first. */
  function goOn(by, from) {
    const at = from ?? (by > 0 ? engine.changesBefore() - 1 : engine.changesBefore(true)), { length } = all();
    goTo((at + by + length) % length);
  }
  /** The next one takes its number. */
  function decide(isAccepted) {
    engine.decideChange(open, isAccepted);
    goTo(open < all().length ? open : 0);
  }

  const change = {
    id: 'change',
    needs: 'nothing',
    travels: true,
    follows: () => JSON.stringify([open, all()[open]]),
    page() {
      const one = all()[open];
      if (!one) return [{ note: t('change.none') }];
      return [
        { note: wordsOf(one) },
        ...(saidBy(one) ? [{ note: saidBy(one) }] : []),
        { id: 'changeAccept', icon: 'check', needs: 'decisions', run: () => decide(true) },
        { id: 'changeReject', icon: 'x', needs: 'decisions', run: () => decide(false) },
        { id: 'changePrevious', icon: 'chevron-up', needs: 'nothing', run: () => goOn(-1, open) },
        { id: 'changeNext', icon: 'chevron-down', needs: 'nothing', run: () => goOn(1, open) },
      ];
    },
  };

  const list = {
    id: 'changes', ...none, needs: 'nothing', value: () => String(all().length),
    follows: () => JSON.stringify(all()),
    page: () => all().map((one, i) => ({ ...change, id: `change-${i}`, name: wordsOf(one), over: saidBy(one), title: t('tool.change'), opens: () => goTo(i) })),
  };

  const shown = {
    id: 'changesShown', needs: 'look', isOff: ({ lock }) => !lock && none.isOff(), hint: none.hint,
    value: () => t(`shown.${engine.changesShown()}`),
    list: () => WAYS.map((way) => ({
      id: `shown-${way}`, name: t(`shown.${way}`), needs: 'look', isOn: () => engine.changesShown() === way,
      run() {
        engine.showChanges(way);
        look();
      },
    })),
  };

  const chosen = { isOff: () => engine.selection()?.kind !== 'text' || none.isOff(), hint: 'hint.chooseChanges', needs: 'decisions' };

  return {
    groups: [
      { id: 'tracking', parts: [{ id: 'tracking', needs: 'decisions', isOn: (now) => now.tracking, run: (now) => engine.trackChanges(!now.tracking) }, shown] },
      {
        id: 'changes',
        parts: [
          list,
          { id: 'changePrevious', icon: 'chevron-up', ...none, needs: 'nothing', leadsTo() { goOn(-1); return change; } },
          { id: 'changeNext', icon: 'chevron-down', ...none, needs: 'nothing', leadsTo() { goOn(1); return change; } },
          { id: 'chosenAccept', icon: 'check', ...chosen, run: () => engine.decideChosenChanges(true) },
          { id: 'chosenReject', icon: 'x', ...chosen, run: () => engine.decideChosenChanges(false) },
          { id: 'changesAccept', icon: 'checks', ...none, needs: 'decisions', run: () => engine.decideAllChanges(true) },
          { id: 'changesReject', icon: 'arrow-back-up', ...none, needs: 'decisions', run: () => engine.decideAllChanges(false) },
        ],
      },
    ],
    /** @returns {object} a part with the page of the change at the caret */
    pageHere() {
      goTo(engine.changeHere());
      return change;
    },
  };
}
