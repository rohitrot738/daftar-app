// How one slide gives way to the next. The converter knows nothing of the sound of a transition, and it writes some kinds so
// that PowerPoint shows only a "fade", or does not open the file at all. So a sound goes through it as an attribute of the
// transition, daftar="…", see engine/addon/slide-transitions.js, and in a saved file all is as PowerPoint wants it.
// The same for the sound of an effect: there it is the evtFilter of its times, see engine/addon/slide-animations.js.
import { escape } from './office.js';
import { attributesOf } from './xml.js';
import { changeEntries, readDirectory, unpack } from './zip.js';

const SLIDE = /^ppt\/slides\/[^/]*\.xml$/, TRANSITION = /<p:transition\b[^>]*>(?:(?!<\/p:transition>)[^])*<\/p:transition>/g, SOUND = /<p:sndAc\s*>(?:(?!<\/p:sndAc>)[^])*<\/p:sndAc>/;
const AS_ATTRIBUTE = /(<([\w]+:\w+)\b[^>]*?) daftar="([^"]*)"([^>]*?)(?:\/>|>\s*<\/\2>)/g;
const EFFECT_SOUND = /<p:audio\b[^>]*>(?:(?!<\/p:audio>)[^])*<\/p:audio>/g, TARGET = /<p:tgtEl>\s*<p:sndTgt\b[^>]*\/>\s*<\/p:tgtEl>/, IN_EFFECT = 'daftar/';
const MARKED = /<p:audio\b[^>]*>\s*<p:cMediaNode\b[^>]*>\s*<p:cTn\b[^>]*? evtFilter="daftar\/([^"]*)"[^]*?<\/p:audio>/g;
const hasSounds = (xml) => /<p:sndAc|<p:sndTgt/.test(xml);
// One that shows nothing, and the next slide comes with a tap, as always. The engine gives it to every slide that has none.
const NOTHING = /<p:transition\b(?![^>]*\sadv(?:Tm=|Click="(?:0|false)"))[^>]*?(?:\/>|>\s*<\/p:transition>)/g;
const NAME = 'transition-'; // of its sounds among the media
const AUDIO = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio';
const relationsOf = (name) => name.replace(/[^/]*$/, '_rels/$&.rels');
const fileOf = (target) => NAME + target.split('/').pop();
const OFFICE = 'http://schemas.microsoft.com/office/powerpoint/', SPACES = { p14: `${OFFICE}2010/main`, p15: `${OFFICE}2012/main`, p159: `${OFFICE}2015/09/main` };

const targetsOf = (xml) => new Map([...xml.matchAll(/<(?:\w+:)?Relationship\s[^>]*>/g)].map(([tag]) => { const { Id, Target } = attributesOf(tag); return [Id, Target]; }));

/** The sounds of a slide become attributes. @param {string} relations  the text of its .rels */
export function withoutSounds(xml, relations) {
  if (!hasSounds(xml)) return xml;
  const targets = targetsOf(relations);
  return xml.replace(EFFECT_SOUND, (all) => {
    const file = attributesOf(all.match(/<p:sndTgt\b[^>]*>/)?.[0] ?? '<none/>'), target = targets.get(file['r:embed']);
    if (!target) return all;
    return all.replace(TARGET, '<p:tgtEl><p:sldTgt/></p:tgtEl>').replace(/<p:cTn\b/, `$& evtFilter="${IN_EFFECT}${encodeURIComponent(plain(file.name ?? ''))}/${fileOf(target)}"`);
  }).replace(TRANSITION, (all) => {
    const [sound] = all.match(SOUND) ?? [];
    if (!sound) return all;
    const [start] = sound.match(/<p:stSnd\b[^>]*>/) ?? [], file = attributesOf(sound.match(/<p:snd\s[^>]*>/)?.[0] ?? '<none/>'), target = targets.get(file['r:embed']);
    const mark = !start ? 'end' : target ? `${/\sloop="(1|true)"/.test(start) ? 'loop' : 'once'}/${encodeURIComponent(plain(file.name ?? ''))}/${fileOf(target)}` : null;
    const rest = all.replace(sound, '');
    if (!mark) return rest;
    return /^<p:transition\b[^>]*>\s*<(?!p:extLst|\/)/.test(rest) ? rest.replace(/^(<p:transition\b[^>]*>\s*<[\w:]+)/, `$1 daftar="${mark}"`) : rest.replace(/^<p:transition\b[^>]*>/, `$&<p:cut daftar="${mark}"/>`);
  });
}
const SIGNS = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const plain = (text) => text.replace(/&(amp|lt|gt|quot|apos);/g, (_, name) => SIGNS[name]);

/** These sounds, for the media of the file. @returns {Record<string, Uint8Array>} */
export function soundsOf(bytes) {
  const entries = readDirectory(bytes), sounds = {}, text = (entry) => new TextDecoder().decode(unpack(bytes, entry));
  for (const slide of entries.filter(({ name }) => SLIDE.test(name))) {
    const xml = text(slide);
    if (!hasSounds(xml)) continue;
    const relations = entries.find(({ name }) => name === relationsOf(slide.name)), targets = targetsOf(relations ? text(relations) : '');
    for (const [, id] of xml.matchAll(/<p:snd(?:Tgt)?\s[^>]*?r:embed="([^"]*)"/g)) {
      const target = targets.get(id), file = target && entries.find(({ name }) => name === `ppt/media/${target.split('/').pop()}`);
      if (file) sounds[fileOf(target)] ??= unpack(bytes, file);
    }
  }
  return sounds;
}

/** @returns {[Record<string, Uint8Array>, Record<string, Uint8Array>]} the media for the converter, and the sounds */
export function apart(media) {
  const split = (isSound) => Object.fromEntries(Object.entries(media).filter(([name]) => name.startsWith(NAME) === isSound));
  return [split(false), split(true)];
}

/** Attributes become sounds again, and each transition says rightly which programs know it. */
export function tidyTransitions(bytes, sounds) {
  const entries = readDirectory(bytes), changed = {}, text = (name) => { const entry = entries.find((one) => one.name === name); return entry ? new TextDecoder().decode(unpack(bytes, entry)) : ''; };
  for (const { name } of entries) {
    if (!SLIDE.test(name)) continue;
    const used = new Map(); // file → id of the relationship
    const linkOf = (file) => { if (!used.has(file)) used.set(file, `rIdSound${used.size + 1}`); return used.get(file); };
    const before = text(name), after = before.replace(/<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*(<p:transition\b[^]*?)<\/mc:Choice>\s*<mc:Fallback>\s*(<p:transition\b[^]*?)<\/mc:Fallback>\s*<\/mc:AlternateContent>/, wrap)
      .replace(NOTHING, '')
      .replace(TRANSITION, (all) => all.replace(AS_ATTRIBUTE, (tag, start, kind, mark, end) => {
        const [how, title, file] = mark.split('/'), base = `${start}${end}/>`;
        if (how === 'end') return `${base}<p:sndAc><p:endSnd/></p:sndAc>`;
        if (!sounds[file]) return base;
        return `${base}<p:sndAc><p:stSnd${how === 'loop' ? ' loop="1"' : ''}><p:snd r:embed="${linkOf(file)}" name="${escape(decodeURIComponent(title))}"/></p:stSnd></p:sndAc>`;
      }))
      .replace(MARKED, (all, mark) => {
        const [title, file] = mark.split('/');
        if (!sounds[file]) return '';
        const at = all.lastIndexOf('<p:tgtEl>'), end = all.indexOf('</p:tgtEl>', at);
        return `${all.slice(0, at).replace(` evtFilter="${IN_EFFECT}${mark}"`, '')}<p:tgtEl><p:sndTgt r:embed="${linkOf(file)}" name="${escape(decodeURIComponent(title))}"/>${all.slice(end)}`;
      }).replace(/<p:subTnLst>\s*<\/p:subTnLst>/g, '');
    if (after === before) continue;
    changed[name] = new TextEncoder().encode(after);
    if (!used.size) continue;
    const links = [...used].map(([file, id]) => `<Relationship Id="${id}" Type="${AUDIO}" Target="../media/${file}"/>`).join('');
    changed[relationsOf(name)] = new TextEncoder().encode((text(relationsOf(name)) || '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>').replace(/<\/Relationships>/, `${links}$&`));
    for (const file of used.keys()) changed[`ppt/media/${file}`] = sounds[file];
  }
  return Object.keys(changed).length ? changeEntries(bytes, changed) : bytes;
}

/** The converter says of each transition that only the newest PowerPoint knows it, and does not explain all names. */
function wrap(all, choice, fallback) {
  if (!choice.replace(NOTHING, '').trim()) return '';
  const [, prefix] = choice.match(/^<p:transition\b[^>]*>\s*<(\w+):/) ?? [], needed = prefix in SPACES ? prefix : / p14:dur=/.test(choice) ? 'p14' : null;
  if (!needed) return fallback;
  const spaces = [...new Set(['p14', needed])].map((name) => ` xmlns:${name}="${SPACES[name]}"`).join('');
  return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice${spaces} Requires="${needed}">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
}
