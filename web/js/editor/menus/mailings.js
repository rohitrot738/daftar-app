// The menu "mailings": a letter to many people.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { COMPARISONS, needsValue, ruleCode } from '../mail.js';
import { NAME, createAddress, fieldOf, marked } from '../mail-address.js';
import { envelopePage, labelsPage } from './envelopes.js';
import { sortPage } from './sort.js';

const MOST = 100; // lines of people on one page
const NEW_COLUMNS = ['name', 'address', 'city', 'pin', 'mobile', 'email', 'amount', 'date'], USUAL = 5; // how many of them are on
const WORDS = ['dear', 'respected', 'mister', 'hello', 'none'], ENDS = { comma: ',', colon: ':', mark: '!', none: '' };
const RULES = { if: 'IF', skip: 'SKIPIF', next: 'NEXTIF' };
const WAYS = ['new', 'among', 'more'];

const countOf = (count, one, more) => toast(count === 1 ? one : more);

/**
 * @param {object} engine
 * @param {ReturnType<import('../mail.js').createMail>} mail
 * @param {object} post  what has to do with other files, see mail-files.js
 */
export function mailingGroups(engine, mail, post) {
  const address = createAddress(mail);
  const hasList = () => mail.columns().length > 0;
  const withList = { isOff: () => !hasList(), hint: 'hint.noList' }, withPeople = { isOff: () => !mail.count(), hint: 'hint.nobody' };
  const nameOf = (line) => {
    const columns = mail.columns().map((_, column) => mail.text(line, column).trim()).filter(Boolean);
    return columns.slice(0, 2).join(', ') || t('people.empty');
  };
  const columnList = (id, now, set) => ({ id, value: () => mail.columns()[now()] ?? t('part.none'), list: () => mail.columns().map((name, column) => ({ id: `${id}-${column + 1}`, name, isOn: () => now() === column, run: () => set(column) })) });

  // ---- the list ----

  async function read(id) {
    const file = await post.read(id);
    if (!file) return;
    if (!mail.take(file)) return toast(t('mail.empty'));
    if (mail.isShown()) await mail.show();
    engine.refresh();
    tellCount();
  }
  const tellCount = () => countOf(mail.count(), t('mail.foundOne'), t('mail.found', { count: mail.count() }));

  const list = [
    { id: 'mailChoose', icon: 'address-book', needs: 'nothing', value: () => mail.fileName() ?? '', run: () => read() },
    { id: 'mailAgain', icon: 'refresh', needs: 'nothing', isOff: () => !post.last, hint: 'hint.noLastList', value: () => post.last?.name ?? '', run: () => read(post.last.id) },
    {
      id: 'mailSheet', needs: 'nothing', isOff: () => mail.sheets().length < 2, hint: 'hint.oneSheet', value: () => mail.sheets()[mail.sheet()] ?? '',
      list: () => mail.sheets().map((name, number) => ({ id: `sheet-${number + 1}`, name, needs: 'nothing', isOn: () => mail.sheet() === number, run() { mail.chooseSheet(number); tellCount(); } })),
    },
    newList(post),
    peoplePage(engine, mail, { withList, nameOf, columnList }),
    matching(mail, { withList }),
  ];

  // ---- fields ----

  const write = (id, icon, shown, code) => ({ id, icon, closes: true, run: () => engine.addMailFields([{ code: [` ${code} `], shown: marked(shown()) }]) });
  let own = '';
  const fields = [
    {
      id: 'mailField',
      opens() { own = ''; },
      page: () => [
        ...(hasList() ? mail.columns().map((name, column) => ({ choice: true, id: `column-${column + 1}`, name, closes: true, run: () => engine.addMailFields([fieldOf(name)]) })) : [{ note: t('mail.noList') }]),
        { id: 'columnOwn', field: 'text', max: 60, note: t('columnOwn.note'), value: () => own, set: (text) => { own = text; } },
        { id: 'columnOwnMake', icon: 'plus', closes: true, isOff: () => !own.trim(), hint: 'hint.columnOwn', run: () => engine.addMailFields([fieldOf(own.trim())]) },
      ],
    },
    addressPage(engine, address, withList),
    greetingPage(engine, mail, { withList, columnList }),
    rulePage(engine, mail, { withList, columnList }),
    write('mailNext', 'corner-down-right', () => t('tool.mailNext'), 'NEXT'),
    write('mailNumber', 'number-123', () => t('tool.mailNumber'), 'MERGEREC'),
    write('mailLetterNumber', 'number-123', () => t('tool.mailLetterNumber'), 'MERGESEQ'),
    { id: 'mailShade', needs: 'nothing', isOn: () => engine.areMailFieldsShaded(), run: () => engine.shadeMailFields(!engine.areMailFieldsShaded()) },
  ];

  // ---- letters ----

  async function show() {
    if (mail.isShown()) await mail.end();
    else if (!await mail.show()) toast(mail.names().length ? t('mail.nobody') : t('mail.noFields'));
  }

  return [
    { id: 'mailList', parts: list },
    { id: 'mailFields', parts: fields },
    { id: 'mailLetters', parts: [{ id: 'mailShow', needs: 'result', closes: true, writes: false, ...withPeople, isOn: () => mail.isShown(), run: show }, finishPage(mail, post, withPeople)] },
    { id: 'mailPaper', parts: [envelopePage(engine, address, post), labelsPage(engine, address), { id: 'labelSpread', icon: 'copy-plus', isOff: () => !engine.hasLabels(), hint: 'hint.labelSpread', run: () => engine.spreadLabel(marked(t('tool.mailNext'))) }] },
  ];
}

/** The buttons under the letter of one person. */
export function letterTools(mail) {
  const nameOf = (line) => mail.columns().map((_, column) => mail.text(line, column).trim()).filter(Boolean).slice(0, 2).join(', ') || t('people.empty');
  const isShown = ({ lock }) => lock === 'letter', wanted = createSearch(mail);
  const which = {
    id: 'letterWhich', text: () => `${mail.place().number} / ${mail.place().count}`,
    leadsTo: {
      id: 'letterWhich', needs: 'nothing', opens: wanted.begin, follows: wanted.text,
      page() {
        const found = wanted.among(mail.starts());
        return [
          wanted.part('letterFind'),
          ...found.slice(0, MOST).map((line) => ({ choice: true, id: `person-${line + 1}`, name: nameOf(line), needs: 'nothing', closes: true, isOn: () => mail.place().line === line, run: () => mail.show(line) })),
          ...wanted.note(found),
        ];
      },
    },
  };
  return [
    [{ id: 'letterEnd', icon: 'x', wide: true, needs: 'nothing', isShown, run: () => mail.end() }],
    [
      { id: 'letterBefore', icon: 'chevron-left', needs: 'nothing', isShown, isOff: () => mail.place().number <= 1, run: () => mail.go(-1) },
      { ...which, needs: 'nothing', isShown },
      { id: 'letterAfter', icon: 'chevron-right', needs: 'nothing', isShown, isOff: () => mail.place().number >= mail.place().count, run: () => mail.go(1) },
    ],
  ];
}

/** Finds people by anything that the list says about them. */
function createSearch(mail) {
  let wanted = '';
  const plain = (text) => text.normalize('NFC').toLowerCase().trim();
  return {
    begin() { wanted = ''; },
    text: () => wanted,
    among: (lines) => (wanted ? lines.filter((line) => mail.columns().some((_, column) => plain(mail.text(line, column)).includes(plain(wanted)))) : lines),
    part: (id) => ({ id, field: 'text', needs: 'nothing', late: true, max: 60, value: () => wanted, set: (text) => { wanted = text.trim(); } }),
    note(found) {
      if (!found.length) return [{ note: t('people.none') }];
      return found.length > MOST ? [{ note: t('people.more', { count: found.length - MOST }) }] : [];
    },
  };
}

function newList(post) {
  let chosen, own;
  const columns = () => [...NEW_COLUMNS.filter((id) => chosen.has(id)).map((id) => t(`newColumn.${id}`)), ...own.split(',').map((name) => name.trim()).filter(Boolean)];
  const toggle = (id) => ({ id: `newColumn-${id}`, name: t(`newColumn.${id}`), needs: 'nothing', isOn: () => chosen.has(id), run: () => { chosen[chosen.has(id) ? 'delete' : 'add'](id); } });
  return {
    id: 'mailNew', needs: 'nothing',
    opens() {
      chosen = new Set(NEW_COLUMNS.slice(0, USUAL));
      own = '';
    },
    page: () => [
      { note: t('mailNew.note') },
      ...NEW_COLUMNS.map(toggle),
      { id: 'newColumnOwn', field: 'text', needs: 'nothing', note: t('newColumnOwn.note'), value: () => own, set: (text) => { own = text; } },
      { id: 'mailNewMake', icon: 'table-plus', needs: 'nothing', closes: true, writes: false, isOff: () => !columns().length, hint: 'hint.noColumns', run: () => post.makeList(columns()) },
    ],
  };
}

/** Who gets a letter, and in which order. */
function peoplePage(engine, mail, { withList, nameOf, columnList }) {
  const search = createSearch(mail), lines = () => search.among(mail.lines());
  const tell = () => countOf(mail.count(), t('people.chosenOne'), t('people.chosen', { count: mail.count() }));
  const all = (isChosen) => () => {
    const found = new Set(lines());
    mail.choose(mail.lines().filter((line) => (found.has(line) ? isChosen : mail.isChosen(line))));
  };

  let where;
  const set = (change) => { Object.assign(where, change); };
  const condition = {
    id: 'peopleWhere', needs: 'nothing',
    opens() { where = { column: 0, sign: 'equal', value: '', way: 'new' }; },
    page: () => [
      columnList('whereColumn', () => where.column, (column) => set({ column })),
      signList('whereSign', where, set),
      { id: 'whereValue', field: 'text', needs: 'nothing', isOff: () => !needsValue(where.sign), value: () => where.value, set: (value) => set({ value }) },
      { id: 'whereWay', value: () => t(`where.${where.way}`), list: () => WAYS.map((way) => ({ id: `where-${way}`, name: t(`where.${way}`), isOn: () => where.way === way, run: () => set({ way }) })) },
      {
        id: 'whereMake', icon: 'check', returns: true,
        run() {
          const fits = (line) => mail.fits(line, { ...where, value: where.value.trim(), column: mail.columns()[where.column] }), { way } = where;
          mail.choose(mail.lines().filter((line) => (way === 'more' && mail.isChosen(line)) || ((way !== 'among' || mail.isChosen(line)) && fits(line))));
          tell();
        },
      },
    ].map((part) => ({ needs: 'nothing', ...part })),
  };

  /** Of those who are chosen, whoever has the same there as somebody before gets no second letter. */
  function once(columns) {
    const known = new Set(), before = mail.count();
    mail.choose(mail.lines().filter((line) => {
      const text = columns.map((column) => mail.text(line, column).trim().toLowerCase().replace(/\s+/g, ' ')).join('\n');
      if (!mail.isChosen(line) || (text.trim() && known.has(text))) return false;
      known.add(text);
      return true;
    }));
    const count = before - mail.count();
    if (count) countOf(count, t('people.onceOne'), t('people.once', { count }));
    else toast(t('people.noneTwice'));
  }

  return {
    id: 'mailPeople', needs: 'nothing', ...withList, value: () => (mail.columns().length ? `${mail.count()} / ${mail.lines().length}` : ''),
    opens: search.begin,
    follows: () => [search.text(), ...mail.lines()].join(),
    page() {
      const found = lines();
      return [
        search.part('peopleFind'),
        { id: 'peopleAll', icon: 'checks', needs: 'nothing', run: all(true) },
        { id: 'peopleNone', icon: 'square', needs: 'nothing', run: all(false) },
        condition,
        { id: 'peopleOnce', needs: 'nothing', value: () => '', list: () => [{ id: 'once-all', name: t('people.wholeLine'), needs: 'nothing', run: () => once(mail.columns().map((_, column) => column)) },
          ...mail.columns().map((name, column) => ({ id: `once-${column + 1}`, name, needs: 'nothing', run: () => once([column]) }))] },
        {
          ...sortPage('peopleSort', {
            hasNames: true, isOff: () => false, texts: () => [mail.columns(), ...mail.lines().map((line) => mail.columns().map((_, column) => mail.text(line, column)))],
            order: ([, ...places]) => { const before = mail.lines(); mail.arrange(places.map((place) => before[place - 1])); },
          }), needs: 'nothing',
        },
        ...found.slice(0, MOST).map((line) => ({
          id: `person-${line + 1}`, name: nameOf(line), needs: 'nothing', isOn: () => mail.isChosen(line),
          run: () => mail.choose(mail.lines().filter((one) => (one === line) !== mail.isChosen(one))),
        })),
        ...search.note(found),
      ];
    },
  };
}

const signList = (id, now, set) => ({
  id, value: () => t(`sign.${now.sign}`), list: () => COMPARISONS.map((sign) => ({ id: `${id}-${sign}`, name: t(`sign.${sign}`), needs: 'nothing', isOn: () => now.sign === sign, run: () => set({ sign }) })),
});

/** Which column fills which field: a letter can come from somebody whose list had other names. */
function matching(mail, { withList }) {
  const left = () => mail.names().filter((name) => mail.columnFor(name) < 0).length;
  const empty = (column) => mail.receivers().filter(({ line }) => !mail.text(line, column).trim()).length;
  return {
    id: 'mailMatch', needs: 'nothing', ...withList, value: () => (mail.columns().length && left() ? t('match.left', { count: left() }) : ''),
    follows: () => mail.names().map((name) => mail.columnFor(name)).join(),
    page() {
      const names = mail.names(), known = names.map(mail.columnFor).filter((column) => column >= 0);
      if (!names.length) return [{ note: t('mail.noFields') }];
      return [
        { note: t('match.note') },
        ...names.map((name, i) => ({
          id: `match-${i + 1}`, name, needs: 'nothing', value: () => mail.columns()[mail.columnFor(name)] ?? t('match.none'),
          list: () => mail.columns().map((column, number) => ({ id: `match-${i + 1}-${number + 1}`, name: column, needs: 'nothing', isOn: () => mail.columnFor(name) === number, run: () => mail.match(name, number) })),
        })),
        ...(known.length ? [{ facts: [['', t('match.empty')], ...[...new Set(known)].map((column) => [mail.columns()[column], String(empty(column))])] }] : []),
      ];
    },
  };
}

const addressPage = (engine, address, withList) => ({
  id: 'mailAddress', ...withList,
  page: () => [
    { note: address.example },
    { id: 'addressMake', icon: 'address-book', closes: true, isOff: () => !address.pieces().length, hint: 'hint.noColumns', run: () => engine.addMailFields(address.pieces()) },
    ...address.toggles(),
  ],
});

function greetingPage(engine, mail, { withList, columnList }) {
  let greeting;
  const set = (change) => { Object.assign(greeting, change); };
  const word = () => (greeting.word === 'none' ? '' : `${t(`greeting.${greeting.word}`)} `);
  function pieces() {
    const name = mail.columns()[greeting.column], field = fieldOf(name), whole = [word(), field, ENDS[greeting.end]].filter(Boolean), other = greeting.other.trim();
    if (!other) return whole;
    return [{ code: ruleCode('IF', { column: name, sign: 'full', value: '' }, whole, other), shown: whole.map((piece) => piece.shown ?? piece).join('') }];
  }
  return {
    id: 'mailGreeting', ...withList,
    opens() { greeting = { word: 'dear', column: Math.max(0, mail.columns().findIndex((name) => NAME.test(name))), end: 'comma', other: t('greeting.other') }; },
    page: () => [
      { note: () => mail.example(pieces()) ?? '' },
      { id: 'greetingMake', icon: 'message-plus', closes: true, run: () => engine.addMailFields(pieces()) },
      { id: 'greetingWord', value: () => t(`greeting.${greeting.word}`), list: () => WORDS.map((id) => ({ id: `greeting-${id}`, name: t(`greeting.${id}`), isOn: () => greeting.word === id, run: () => set({ word: id }) })) },
      columnList('greetingName', () => greeting.column, (column) => set({ column })),
      { id: 'greetingEnd', value: () => ENDS[greeting.end] || t('part.none'), list: () => Object.keys(ENDS).map((id) => ({ id: `end-${id}`, name: ENDS[id] || t('part.none'), isOn: () => greeting.end === id, run: () => set({ end: id }) })) },
      { id: 'greetingElse', field: 'text', note: t('greetingElse.note'), value: () => greeting.other, set: (other) => set({ other }) },
    ],
  };
}

/** What Word calls rules: another text, no letter or the next person when something is so. */
function rulePage(engine, mail, { withList, columnList }) {
  let rule;
  const set = (change) => { Object.assign(rule, change); };
  const text = (id, name, more) => ({ id, field: 'text', value: () => rule[name], set: (value) => set({ [name]: value }), ...more });
  function make() {
    const condition = { column: mail.columns()[rule.column], sign: rule.sign, value: rule.value.trim() }, isChoice = rule.what === 'if';
    const code = ruleCode(RULES[rule.what], condition, ...(isChoice ? [rule.then, rule.other] : []));
    const about = `${condition.column} ${t(`sign.${rule.sign}`)}${needsValue(rule.sign) ? ` ${condition.value}` : ''}`;
    engine.addMailFields([{ code, shown: marked(isChoice ? `${rule.then} / ${rule.other}` : `${t(`rule.${rule.what}`)}: ${about}`) }]);
  }
  return {
    id: 'mailRule', ...withList,
    opens() { rule = { what: 'if', column: 0, sign: 'equal', value: '', then: '', other: '' }; },
    follows: () => rule.what,
    page: () => [
      { id: 'ruleWhat', value: () => t(`rule.${rule.what}`), list: () => Object.keys(RULES).map((what) => ({ id: `rule-${what}`, name: t(`rule.${what}`), isOn: () => rule.what === what, run: () => set({ what }) })) },
      columnList('ruleColumn', () => rule.column, (column) => set({ column })),
      signList('ruleSign', rule, set),
      text('ruleValue', 'value', { isOff: () => !needsValue(rule.sign) }),
      ...(rule.what === 'if' ? [text('ruleThen', 'then'), text('ruleElse', 'other')] : []),
      { id: 'ruleMake', icon: 'check', closes: true, isOff: () => rule.what === 'if' && !rule.then.trim() && !rule.other.trim(), hint: 'hint.ruleTexts', run: make },
    ],
  };
}

/** Makes the file with the letters. */
function finishPage(mail, post, withPeople) {
  let which, from, to, isOneEach;
  const whose = { all: mail.receivers, shown: mail.shownReceivers, range: () => mail.receivers().slice(from - 1, to) };
  const whichOnes = () => ['all', ...(mail.isShown() ? ['shown'] : []), 'range'];
  const range = (id, now, set) => ({ id, needs: 'nothing', step: 1, min: 1, max: mail.count(), digits: 0, value: now, set });
  return {
    id: 'mailFinish', needs: 'nothing', ...withPeople,
    opens() { [which, from, to, isOneEach] = ['all', 1, mail.count(), true]; },
    follows: () => which,
    page: () => [
      { id: 'finishWhich', needs: 'nothing', value: () => t(`finish.${which}`), list: () => whichOnes().map((id) => ({ id: `finish-${id}`, name: t(`finish.${id}`), needs: 'nothing', isOn: () => which === id, run: () => { which = id; } })) },
      ...(which === 'range' ? [
        range('finishFrom', () => from, (number) => { from = number; to = Math.max(to, from); }),
        range('finishTo', () => to, (number) => { to = number; from = Math.min(from, to); }),
      ] : []),
      { id: 'finishPages', needs: 'nothing', isOn: () => isOneEach, run: () => { isOneEach = !isOneEach; } },
      { id: 'finishMake', icon: 'files', needs: 'nothing', closes: true, writes: false, value: () => String(whose[which]().length), run: () => post.makeLetters(whose[which](), { isOneEach }) },
      { note: t('finish.note') },
    ],
  };
}
