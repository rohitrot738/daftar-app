// The groups "links" of the menu "insert": addresses, places in the file, and bookmarks.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';

const START = '_top'; // the engine's name for the start of the document

/** What a person writes, as an address: "example.com" is a page, "a@example.com" is for mail, digits are for calls. */
export function addressOf(text) {
  const written = text.trim();
  if (!written || /^[a-z][a-z\d+.-]*:/i.test(written)) return written;
  if (/^[^\s@/]+@[^\s@/]+$/.test(written)) return `mailto:${written}`;
  if (/^\+?[\d\s()-]{6,}$/.test(written)) return `tel:${written.replace(/[^\d+]/g, '')}`;
  return `https://${written}`;
}

/** As in Word: a letter, then letters, digits and _, 40 at most. The engine's own rule knows no vowel signs. */
export const canBeBookmark = (name) => /^\p{L}[\p{L}\p{M}\p{N}_]{0,39}$/u.test(name);

/** Keeps the link at the caret in `state`, as the engine's own object or null. */
export function followLinks({ on, Asc }, state) {
  on('asc_onFocusObject', (objects) => state.set({
    link: objects.find((object) => object.get_ObjectType() === Asc.c_oAscTypeSelectElement.Hyperlink)?.get_ObjectValue() ?? null,
  }));
}

/**
 * The page for a link: its address or its place in the file, its words, and what is shown for it.
 * find: (now) => {address: string, text: string|null, tip: string, place: object|null}, the link at the caret, or what a new one begins with. text: null for a thing without words
 * places: () => {id: string, name: string, icon?: string}[], where a link in this file can lead
 * put: (now, wanted) => void, wanted is as find() gives it
 */
export function linkPart({ isOff, hint, find, places, put, remove }) {
  let wanted;
  const choose = (place) => { wanted.place = place; };
  return {
    id: 'link', isOff, hint,
    opens(now) { wanted = find(now); },
    page: (now) => [
      { id: 'linkAddress', field: 'url', value: () => wanted.address, set: (address) => { Object.assign(wanted, { address, place: null }); }, isOff: () => Boolean(wanted.place) },
      ...(wanted.text === null ? [] : [{ id: 'linkText', field: 'text', value: () => wanted.text, set: (text) => { wanted.text = text; } }]),
      {
        id: 'linkPlace', value: () => wanted.place?.name ?? '',
        list: () => [
          { id: 'place-none', name: t('link.address'), isOn: () => !wanted.place, run: () => choose(null) },
          ...places().map((place) => ({ id: `place-${place.id}`, name: place.name, icon: place.icon, isOn: () => wanted.place?.name === place.name, run: () => choose(place) })),
        ],
      },
      { id: 'linkTip', field: 'text', max: 255, value: () => wanted.tip, set: (tip) => { wanted.tip = tip.trim(); } },
      { id: 'linkMake', icon: 'link', closes: true, isOff: () => !wanted.place && !wanted.address.trim(), hint: 'hint.address', run: (now) => put(now, wanted) },
      ...(now.link ? [{ id: 'linkRemove', icon: 'unlink', closes: true, run: () => remove(now) }] : []),
    ],
  };
}

/** What a link begins with. @returns {{text: string|null, tip: string}} */
export function wordsOfLink({ api }, link) {
  const chosen = link ? link.get_Text() : api.can_AddHyperlink();
  return { text: typeof chosen === 'string' ? chosen.replace(/[\r\n]+$/, '') : null, tip: link?.get_ToolTip() ?? '' }; // a picture has no text
}

/** Makes the link, or changes the one that is there. @param {string} [value]  where it leads, for slides: there a place is an address, too */
export function putLink({ api, Asc }, now, { address, text, tip, place }, value) {
  const link = now.link ?? new Asc.CHyperlinkProperty();
  link.put_Heading(place?.heading ?? null);
  link.put_Bookmark(place?.bookmark ?? null);
  link.put_Value(value ?? (place ? '' : addressOf(address)));
  link.put_ToolTip(tip);
  if (text !== null) link.put_Text(text || place?.name || address);
  if (now.link) api.change_Hyperlink(link);
  else api.add_Hyperlink(link);
}

export function linksGroup(engine) {
  const { api, Asc, placeOf } = engine;
  const link = linkPart({
    isOff: (now) => !now.link && api.can_AddHyperlink() === false, hint: 'hint.link',
    find({ link }) {
      const to = link && placeOf(link);
      // The names that begin with _ are not made by people: there the heading says more.
      const place = to && { bookmark: to.bookmark, name: to.bookmark === START ? t('link.start') : (to.bookmark.startsWith('_') && to.text) || to.bookmark };
      return { address: link?.get_Value() ?? '', ...wordsOfLink(engine, link), place };
    },
    places: () => [
      { id: 'start', name: t('link.start'), bookmark: START },
      ...api.asc_GetHyperlinkAnchors().map((anchor, i) => (anchor.asc_GetType() === Asc.c_oAscHyperlinkAnchor.Heading
        ? { id: `${i}`, name: anchor.asc_GetHeadingText().trim(), heading: anchor.asc_GetHeadingParagraph() } : { id: `${i}`, name: anchor.asc_GetBookmarkName(), icon: 'bookmark', bookmark: anchor.asc_GetBookmarkName() })),
    ],
    put: (now, wanted) => putLink(engine, now, wanted),
    remove: (now) => api.remove_Hyperlink(now.link),
  });

  let name = '';
  const bookmarks = () => api.asc_GetBookmarksManager();
  const names = () => {
    const all = bookmarks();
    return Array.from({ length: all.asc_GetCount() }, (_, i) => all.asc_GetName(i)).filter((one) => !all.asc_IsHiddenBookmark(one) && !all.asc_IsInternalUseBookmark(one));
  };
  const bookmark = {
    id: 'bookmark', follows: () => names().join(' '),
    opens() { name = ''; },
    page: () => [
      { id: 'bookmarkName', field: 'text', max: 40, value: () => name, set: (written) => { name = written.trim().replace(/\s+/g, '_').replace(/[\u200c\u200d]/g, ''); } },
      {
        id: 'bookmarkMake', icon: 'plus', isOff: () => !canBeBookmark(name) || bookmarks().asc_HaveBookmark(name), hint: 'hint.bookmark',
        run() {
          bookmarks().asc_AddBookmark(name);
          toast(t('bookmarkMade', { name }));
          name = '';
        },
      },
      ...names().flatMap((one, i) => [
        { id: `bookmarkGo-${i}`, name: one, icon: 'bookmark', closes: true, run: () => bookmarks().asc_GoToBookmark(one) },
        { id: `bookmarkRemove-${i}`, name: t('bookmark.remove', { name: one }), icon: 'trash', run: () => bookmarks().asc_RemoveBookmark(one) },
      ]),
    ],
  };
  return { id: 'links', parts: [link, bookmark] };
}
