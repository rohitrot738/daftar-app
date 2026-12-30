// Opens the address of a link with another app of the phone: this one has no way to the internet.
import { t } from '../strings.js';
import { ask, toast } from '../ui.js';

/**
 * What another app gets, and what a person reads as its place: the host, the number, or whom a letter goes to.
 * @returns {{address: string, place: string}|null} null: it is no address of the web, but a file of some computer, say
 */
export function addressToOpen(written) {
  const text = written.trim(), address = /^www\./i.test(text) ? `https://${text}` : /^[^\s@/:]+@[^\s@/:]+$/.test(text) ? `mailto:${text}` : text;
  const [, kind, rest] = address.match(/^(https?|mailto|tel):(.+)$/i) ?? [];
  if (!kind) return null;
  if (!/^http/i.test(kind)) return { address, place: rest.split('?')[0] };
  try {
    const { host } = new URL(address);
    return host ? { address, place: host } : null;
  } catch {
    return null;
  }
}

/** Asks first, for nothing else tells where a link leads. */
export async function openLink(platform, written) {
  const link = addressToOpen(written);
  if (!link) return toast(t('link.cannot', { address: written }));
  const answer = await ask({ title: t('ask.link', link), text: t('ask.link.text', link), buttons: ['openLink', 'keep'].map((id) => ({ id, label: t(`button.${id}`) })) });
  if (answer !== 'openLink') return;
  try {
    await platform.openLink(link.address);
  } catch (error) {
    if (error.code !== 'picker') throw error;
    toast(t('link.noApp'));
  }
}
