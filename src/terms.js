// The upload terms row: the pane's own frame sentence (termsCheck) around the App's own link
// words, read at run time from the App's translation files on this origin (the pane is served
// from the App's address), so the words never drift.
import { ApiError } from './api.js';

const KEYS = {
  terms: 'footer.terms',
  disclaimer: 'footer.disclaimer',
  descriptionNoLinks: 'upload.disclaimer.descriptionNoLinks',
  notRecorded: 'upload.disclaimer.notRecorded',
};

const pick = (json, path) => path.split('.').reduce((o, k) => o?.[k], json);

// The Terms of Use and Disclaimer pages, built as the App's legalLinks() builds them; null when unset.
export function legalLinks(config) {
  const base = (config?.legalBaseUrl || '').trim().replace(/\/+$/, '');
  return base ? { termsUrl: `${base}/terms`, disclaimerUrl: `${base}/disclaimer` } : null;
}

const readFile = (lang) =>
  fetch(`/assets/i18n/${lang}.json`, { cache: 'no-store' }).then((res) => (res.ok ? res.json() : null), () => null);

// The texts the terms row needs, in `lang` with English as the fallback, as the pane's own texts do.
// Any needed one missing: no save (errTerms). `frame` is termsCheck, "... {terms} ... {disclaimer} ...".
// Returns the row as plain parts the pane renders with text nodes and anchors (never as HTML).
export async function loadTerms(lang, links, frame, read = readFile) {
  const files = [await read(lang).catch(() => null), lang === 'en' ? null : await read('en').catch(() => null)];
  const needed = Object.keys(KEYS).filter((k) => links || (k !== 'terms' && k !== 'disclaimer'));
  const texts = {};
  for (const key of needed) {
    const value = files.map((f) => pick(f, KEYS[key])).find((v) => typeof v === 'string' && v.trim());
    if (!value) throw new ApiError(0, 'errTerms');
    texts[key] = value;
  }
  texts.parts = links ? checkParts(frame, texts, links) : [{ text: texts.descriptionNoLinks }];
  return texts;
}

// "I accept the {terms} and {disclaimer}" as parts, each placeholder once, its words linked.
export function checkParts(frame, words, links) {
  const parts = [];
  const seen = new Set();
  let last = 0;
  for (const m of frame.matchAll(/\{(terms|disclaimer)\}/g)) {
    if (seen.has(m[1])) throw new ApiError(0, 'errTerms');
    seen.add(m[1]);
    parts.push({ text: frame.slice(last, m.index) }, { text: words[m[1]], href: links[`${m[1]}Url`] });
    last = m.index + m[0].length;
  }
  if (seen.size !== 2) throw new ApiError(0, 'errTerms');
  parts.push({ text: frame.slice(last) });
  return parts.filter((p) => p.text);
}

// Save waits for a picked attachment, and, when the node asks for terms, for the row to be shown and ticked.
export const canSave = ({ chosen, busy, required, shown, ticked }) => !!chosen && !busy && (!required || (shown && ticked));

// After every Save attempt the box starts unticked again; the acceptance it recorded, if not used yet, stays held.
export function afterSave(held) {
  held.ticked = false;
}

// Signed out: the tick and the recorded acceptance it gave are gone.
export function dropTerms(held) {
  held.ticked = false;
  held.id = null;
}
