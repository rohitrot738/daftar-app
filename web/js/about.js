import { getPlatform } from './platform.js';
import { createSettings } from './settings.js';
import { setLanguage, t } from './strings.js';
import { ask, closeTopmost, make, openSheet, showTexts, toast } from './ui.js';
import { install, newVersion, notesOf, sizeOf, tellProblem } from './updates.js';
import { version } from './version.js';

const platform = await getPlatform();
const settings = createSettings(platform);
setLanguage(await settings.get('language'));
showTexts();
document.getElementById('version').textContent = t('version', { version });

const look = document.getElementById('look');
look.onclick = async () => {
  look.disabled = true;
  toast(t('update.looking'));
  let found = null, problem = null;
  try {
    found = await newVersion(platform, settings, true);
  } catch (error) {
    problem = error;
  }
  look.disabled = false;
  if (problem) return tellProblem(problem);
  if (!found) return toast(t('update.none'));
  const answer = await ask({
    title: `${t('update.is', { version: found.version })} (${sizeOf(found)})`, text: notesOf(found),
    buttons: [{ id: 'update', label: t('button.update') }, { id: 'later', label: t('button.later') }],
  });
  if (answer === 'update') await install(platform, found);
};

for (const button of document.querySelectorAll('[data-file]')) {
  button.onclick = async () => {
    const response = await fetch(`/licenses/${button.dataset.file}.txt`);
    openSheet(button.textContent, make('pre', { textContent: await response.text() }));
  };
}

platform.onBack(() => {
  if (!closeTopmost()) location.replace('/index.html');
  return true;
});
