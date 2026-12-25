// AbrDrive public API v1 calls, as documented for developers.

export const PAGE_SIZE = 100;
export const TERMS_REFUSAL_CODE = 'UPLOAD_TERMS_NOT_ACCEPTED';

export class ApiError extends Error {
  constructor(status, key, body = null) {
    super(key);
    this.status = status;
    this.key = key;
    this.body = body; // the server's refusal, e.g. a recipient's { code, entry }
  }
}

// What the user is told for a failed call.
export function errorKey(status, body) {
  if (status === 401) return 'errSignIn';
  if (status === 402) return 'errLicence';
  if (status === 403) return body?.code === TERMS_REFUSAL_CODE ? 'errTerms' : body?.code === 'ENCRYPTED' ? 'errEncrypted' : 'errDenied';
  if (status === 404) return 'errGone';
  if (status === 413) return 'errTooLarge';
  // The upload route answers 400 for every failure inside it, scan and type checks included.
  if (status === 400) return 'errRefused';
  return 'errGeneric';
}

async function call(url, init) {
  const res = await fetch(url, init);
  if (!res.ok) {
    const body = await res.json().catch(() => null);
    throw new ApiError(res.status, errorKey(res.status, body), body);
  }
  const text = await res.text(); // share changes may answer with no body
  return text ? JSON.parse(text) : null;
}

const trimSlash = (url) => url.replace(/\/+$/, '');
const headers = (token, container) => ({ Authorization: `Bearer ${token}`, 'x-container': container });

// The user's node: { url, companionUrl, name }. Sent to the global server.
export function assignNode(nbBaseUrl, token, email) {
  return call(`${trimSlash(nbBaseUrl)}/Selection/Assign/${encodeURIComponent(email)}`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}` },
  });
}

// The user's space on that node: container, maxRequestSizeInBytes, ...
export function currentService(nodeUrl, token) {
  return call(`${trimSlash(nodeUrl)}/api/v1/services/current`, { headers: { Authorization: `Bearer ${token}` } });
}

// One page of a folder's rows; folders come first. page is a page number.
export function listFolder(nodeUrl, token, container, box, page) {
  return call(`${trimSlash(nodeUrl)}/api/v1/boxes/sub-boxes-files/skip/${page}/take/${PAGE_SIZE}`, {
    method: 'POST',
    headers: { ...headers(token, container), 'Content-Type': 'application/json' },
    body: JSON.stringify({ box }),
  });
}

export const folderPath = (row) => (row.location ? `${row.location}/${row.name}` : row.name);

// Records an Accept of the upload terms for one upload; the id goes with it.
export function acceptUploadTerms(nodeUrl, token) {
  return call(`${trimSlash(nodeUrl)}/api/v1/services/current/upload-terms`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ uploads: 1 }),
  });
}

// One upload through the terms. With them on: ask before any byte leaves, record the
// Accept, send its id. The id stays in `held` (memory only) until an upload succeeds
// with it, as the server takes one upload from it; a terms refusal asks once more.
export async function withTerms(held, { required, ask, record, send }) {
  if (!(await required())) return send(undefined);
  for (let again = false; ; again = true) {
    if (!held.id) {
      if (!(await ask())) return null;
      const acceptance = await record().catch(() => null);
      if (!acceptance?.id) throw new ApiError(0, 'errTermsNotRecorded');
      held.id = acceptance.id;
    }
    try {
      const result = await send(held.id);
      held.id = null;
      return result;
    } catch (e) {
      if (e instanceof ApiError && e.key === 'errTerms') held.id = null;
      if (again || !(e instanceof ApiError && e.key === 'errTerms')) throw e;
    }
  }
}

// One file per request; the box field must come before the file part.
// fetch sends a FormData body with its Content-Length, which the route requires.
export function uploadRequest(nodeUrl, token, container, box, name, bytes, type, termsId) {
  const form = new FormData();
  form.append('box', box);
  form.append('file', new Blob([bytes], { type: type || 'application/octet-stream' }), name);
  return {
    url: `${trimSlash(nodeUrl)}/api/v1/files/upload`,
    init: {
      method: 'POST',
      headers: { ...headers(token, container), ...(termsId ? { 'x-upload-terms': termsId } : {}) },
      body: form,
    },
  };
}

export function upload(...args) {
  const { url, init } = uploadRequest(...args);
  return call(url, init);
}

// Base64 of the UTF-8 password, as the App sends it.
const passwordBase64 = (text) => btoa(String.fromCharCode(...new TextEncoder().encode(text)));

// A download-only share of one file or folder, through IO's documented proxy route, with the body
// the App sends: for `recipients` a people share (only they, signed in), for none anyone with the link.
export function shareRequest(nodeUrl, token, container, { id, recipients, expiresOn, password, language }) {
  return {
    url: `${trimSlash(nodeUrl)}/api/v1/IOService/Proxy/Shares`,
    init: {
      method: 'POST',
      headers: { ...headers(token, container), 'Content-Type': 'application/json' },
      body: JSON.stringify({
        id,
        ...(recipients ? { forMembersOnly: true, recipients } : { forMembersOnly: false }),
        accessMode: 'downloadOnly',
        expiresOn,
        ...(password ? { password: passwordBase64(password) } : {}),
        language,
      }),
    },
  };
}

// The mail's To, Cc and Bcc as Outlook gives them, as one list: each address once, first spelling kept.
export function mailRecipients(...lists) {
  const seen = new Set();
  const out = [];
  for (const entry of lists.flat()) {
    const address = String(entry?.emailAddress ?? '').trim();
    if (address && !seen.has(address.toLowerCase())) {
      seen.add(address.toLowerCase());
      out.push(address);
    }
  }
  return out;
}

// Adds or removes recipients of a people share (action 'Add' or 'Remove'); Sharing's rules apply.
export function changeRecipients(nodeUrl, token, container, shareId, action, addresses) {
  return call(`${trimSlash(nodeUrl)}/api/v1/IOService/Proxy/Shares/${encodeURIComponent(shareId)}/Recipients/${action}`, {
    method: 'PUT',
    headers: { ...headers(token, container), 'Content-Type': 'application/json' },
    body: JSON.stringify(addresses),
  });
}

// Sharing's list type for people shares, whatever their password or expiry.
export const PEOPLE_SHARE_TYPE = 10;

// The id of the share just created: the create answer has only its stamp, so it is looked up in the
// caller's newest active people shares by file and stamp, which are unique together. null when not found.
export async function findShareId(nodeUrl, token, container, fileId, stamp) {
  const page = await call(
    `${trimSlash(nodeUrl)}/api/v1/IOService/Proxy/Shares/Files/Skip/0/Take/20/Type/${PEOPLE_SHARE_TYPE}/IsActive/true/Stat`,
    { headers: headers(token, container) }
  );
  return (page?.items || []).find((s) => s.fileId === fileId && String(s.stamp) === String(stamp))?.id ?? null;
}

// The pane's text for Sharing's refusal of a recipient list ({ code, entry }), or null for other refusals.
export function recipientRefusal(body) {
  const code = body?.code;
  if (code === 'RECIPIENTS_TOO_MANY') return { key: 'errTooMany' };
  if (code === 'RECIPIENTS_NOT_ALLOWED') return { key: 'errNotAllowed' };
  if (['RECIPIENT_INVALID', 'RECIPIENT_DUPLICATE', 'RECIPIENT_DOMAIN_BLOCKED'].includes(code)) return { key: 'errRecipient', entry: body.entry ?? '' };
  return null;
}

// Brings each inserted share's recipients to the mail's list. `change(id, action, addresses)` sends one
// change; a failure stops the sync and is thrown, so the pane shows it. Each share's list is updated
// as far as the server took it.
export async function syncShares(shares, wanted, change) {
  for (const share of shares) {
    const { add, remove } = recipientChanges(share.recipients, wanted);
    // Remove first: a refused Add must not leave someone taken off the mail on the share.
    if (remove.length) {
      await change(share.id, 'Remove', remove);
      share.recipients = share.recipients.filter((a) => !remove.includes(a));
    }
    if (add.length) {
      await change(share.id, 'Add', add);
      share.recipients = [...share.recipients, ...add];
    }
  }
}

// A folder for anyone with the link opens only with a password: the App has no folder page without one,
// and its own share dialog asks for one too.
export const passwordRequired = (row, people) => !people && row?.type === 'BOX';

// Who a new share is for: the mail's list for a people share, never empty; null for anyone with the link.
export function audienceOf(forPeople, recipients) {
  if (!forPeople) return null;
  if (!recipients.length) throw new ApiError(0, 'errNoRecipients');
  return recipients;
}

// What a share's recipients must change by to match the mail: case does not count.
export function recipientChanges(current, wanted) {
  const has = (list, a) => list.some((b) => b.toLowerCase() === a.toLowerCase());
  return { add: wanted.filter((a) => !has(current, a)), remove: current.filter((a) => !has(wanted, a)) };
}

// Answers { stamp, messagesSkipped, link? }.
export function createShare(...args) {
  const { url, init } = shareRequest(...args);
  return call(url, init);
}

// The finished link the server built, or null: the add-in never builds one itself.
export function shareLink(answer) {
  try {
    const url = new URL(answer?.link);
    return url.protocol === 'https:' || url.protocol === 'http:' ? url.href : null;
  } catch {
    return null;
  }
}

const escapeHtml = (text) =>
  text.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);

// What goes into the mail at the cursor: the link alone, as an anchor in an HTML body.
export const linkInsert = (link, html) => (html ? `<a href="${escapeHtml(link)}">${escapeHtml(link)}</a>` : link);

// Puts the link at the cursor, then reads the body back: Outlook can report success with the cursor outside the
// body and insert nothing. Not there, or the insert failed: the link goes to the top of the body.
export async function placeLink({ atCursor, read, atTop }, data, mark) {
  const placed = await atCursor(data).then(read).then((text) => String(text).includes(mark), () => false);
  if (!placed) await atTop(data);
}

// The App's expiry value: local midnight of the picked day (yyyy-mm-dd), as an ISO time; null when not after today.
export function expiryOf(day, now = new Date()) {
  const [y, m, d] = String(day).split('-').map(Number);
  const at = new Date(y, m - 1, d);
  return y && at > now ? at.toISOString() : null;
}

// yyyy-mm-dd of the day `days` after today, local time.
export function dayAfter(days, now = new Date()) {
  const at = new Date(now.getFullYear(), now.getMonth(), now.getDate() + days);
  return `${at.getFullYear()}-${String(at.getMonth() + 1).padStart(2, '0')}-${String(at.getDate()).padStart(2, '0')}`;
}

// services/current sends maxRequestSizeInBytes as a string ("5368709120"); FileService refuses above it, 0 included.
export const overLimit = (size, limit) => limit != null && size > Number(limit);

export const base64ToBytes = (base64) => Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));
