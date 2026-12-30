import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createSettings } from '../../web/js/settings.js';
import { getLanguage, setLanguage, t, texts } from '../../web/js/strings.js';
import { createFakePlatform } from '../support/fake-platform.mjs';

const placeholders = (text) => (text.match(/\{\w+\}/g) ?? []).sort();

test('Hindi and English have the same texts, none empty, with the same blanks to fill', () => {
  assert.deepEqual(Object.keys(texts.en).sort(), Object.keys(texts.hi).sort());
  for (const key in texts.hi) {
    assert.ok(texts.hi[key].trim() && texts.en[key].trim(), key);
    assert.deepEqual(placeholders(texts.en[key]), placeholders(texts.hi[key]), key);
  }
});

test('the app starts in Hindi and switches to English', () => {
  assert.equal(getLanguage(), 'hi');
  assert.equal(t('copyName', { name: 'बिल $& 1' }), 'बिल $& 1 (कॉपी)');
  setLanguage('en');
  assert.equal(t('copyName', { name: 'बिल $& 1' }), 'बिल $& 1 (copy)');
  setLanguage('hi');
});

test('a text that does not exist is a mistake, not a blank button', () => assert.throws(() => t('nothing')));

test('a setting is there again at the next start', async () => {
  const { platform } = createFakePlatform();
  await createSettings(platform).set('language', 'en');
  assert.equal(await createSettings(platform).get('language'), 'en');
  assert.equal(await createSettings(platform).get('something else'), undefined);
});
