import { test } from 'node:test';
import assert from 'node:assert/strict';
import { pickLanguage, setLanguage, t, languages, textsOf } from '../src/texts.js';

test('every language has every text, and none has an em dash', () => {
  const keys = Object.keys(textsOf('en')).sort();
  for (const code of languages()) {
    assert.deepEqual(Object.keys(textsOf(code)).sort(), keys, code);
    for (const text of Object.values(textsOf(code))) assert.ok(!text.includes('\u2014'), `${code}: ${text}`);
  }
});

test('the language follows Outlook when the install has it on', () => {
  assert.equal(pickLanguage('fa-IR', null), 'fa');
  assert.equal(pickLanguage('ms-MY', ['fa']), 'en');
  assert.equal(pickLanguage('ar-SA', ['ar']), 'ar');
  assert.equal(pickLanguage('de-DE', null), 'en');
  assert.equal(pickLanguage(undefined, null), 'en');
});

test('fa and ar are right to left', () => {
  const root = {};
  setLanguage('ar', root);
  assert.deepEqual(root, { lang: 'ar', dir: 'rtl' });
  assert.equal(t('save'), 'حفظ');
  setLanguage('ms', root);
  assert.equal(root.dir, 'ltr');
});
