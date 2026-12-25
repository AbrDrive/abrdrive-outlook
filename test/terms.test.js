import { test } from 'node:test';
import assert from 'node:assert/strict';
import { loadTerms, legalLinks, checkParts, canSave, afterSave, dropTerms } from '../src/terms.js';
import { withTerms } from '../src/api.js';
import { textsOf } from '../src/texts.js';

const en = {
  footer: { terms: 'Terms of Use', disclaimer: 'Disclaimer' },
  upload: {
    disclaimer: {
      descriptionNoLinks: 'Please read the AbrDrive Terms of Use and Disclaimer carefully, then accept them to go ahead with your upload.',
      notRecorded: 'The upload terms could not be recorded, so nothing was uploaded. Please try again.',
    },
  },
};
const frame = textsOf('en').termsCheck;
const files = (map) => async (lang) => map[lang] ?? null;
const links = legalLinks({ legalBaseUrl: ' https://legal.example.com// ' });

test('links are built as the App builds them, and none without a base', () => {
  assert.deepEqual(links, { termsUrl: 'https://legal.example.com/terms', disclaimerUrl: 'https://legal.example.com/disclaimer' });
  assert.equal(legalLinks({ legalBaseUrl: '  ' }), null);
  assert.equal(legalLinks({}), null);
});

test('the row is the pane sentence around the App words, linked', async () => {
  const terms = await loadTerms('en', links, frame, files({ en }));
  assert.deepEqual(terms.parts, [
    { text: 'I accept the ' },
    { text: 'Terms of Use', href: 'https://legal.example.com/terms' },
    { text: ' and ' },
    { text: 'Disclaimer', href: 'https://legal.example.com/disclaimer' },
  ]);
});

test('every language frames both links once', () => {
  for (const code of ['en', 'fa', 'ar', 'ms']) {
    const parts = checkParts(textsOf(code).termsCheck, { terms: 'T', disclaimer: 'D' }, links);
    assert.equal(parts.filter((p) => p.href).length, 2, code);
  }
  assert.throws(() => checkParts('{terms} only', { terms: 'T' }, links), { key: 'errTerms' });
  assert.throws(() => checkParts('{terms} {terms} {disclaimer}', { terms: 'T', disclaimer: 'D' }, links), { key: 'errTerms' });
});

test('without a legal base the App text without links is used', async () => {
  const noFooter = { upload: en.upload };
  const terms = await loadTerms('en', null, frame, files({ en: noFooter }));
  assert.deepEqual(terms.parts, [{ text: en.upload.disclaimer.descriptionNoLinks }]);
});

test('the pane language first, English for what it lacks', async () => {
  const fa = { footer: { terms: 'شرایط استفاده' } };
  const terms = await loadTerms('fa', links, textsOf('fa').termsCheck, files({ fa, en }));
  assert.equal(terms.terms, 'شرایط استفاده');
  assert.equal(terms.disclaimer, 'Disclaimer');
});

test('a missing key or file refuses the save, and nothing is uploaded', async () => {
  const noWord = structuredClone(en);
  delete noWord.footer.disclaimer;
  await assert.rejects(loadTerms('en', links, frame, files({ en: noWord })), { key: 'errTerms' });
  await assert.rejects(loadTerms('en', links, frame, files({})), { key: 'errTerms' });
  await assert.rejects(loadTerms('en', links, frame, async () => { throw new Error('offline'); }), { key: 'errTerms' });
  const sent = [];
  await assert.rejects(
    withTerms({}, {
      required: async () => true,
      ask: () => loadTerms('en', links, frame, files({ en: noWord })).then(() => true),
      record: async () => ({ id: 'x' }),
      send: async (id) => sent.push(id),
    }),
    { key: 'errTerms' }
  );
  assert.deepEqual(sent, []);
});

test('Save is off until the shown box is ticked', () => {
  const base = { chosen: {}, busy: false, required: true, shown: true };
  assert.equal(canSave({ ...base, ticked: false }), false);
  assert.equal(canSave({ ...base, ticked: true }), true);
  assert.equal(canSave({ ...base, shown: false, ticked: true }), false); // texts not loaded: fail closed
  assert.equal(canSave({ ...base, required: false, ticked: false }), true);
  assert.equal(canSave({ ...base, chosen: null, ticked: true }), false);
});

test('the tick is never remembered: every Save attempt unticks, a held acceptance stays', () => {
  const held = { ticked: true, id: 'kept' };
  afterSave(held);
  assert.deepEqual(held, { ticked: false, id: 'kept' });
  assert.equal(canSave({ chosen: {}, busy: false, required: true, shown: true, ticked: held.ticked }), false);
});

test('sign-out clears the tick and the held acceptance', () => {
  const held = { ticked: true, id: 'kept' };
  dropTerms(held);
  assert.deepEqual(held, { ticked: false, id: null });
});
