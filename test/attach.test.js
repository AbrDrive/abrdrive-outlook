import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { shareRequest, shareLink, linkInsert, expiryOf, dayAfter, errorKey, mailRecipients, recipientChanges, syncShares,
  recipientRefusal, findShareId, changeRecipients, audienceOf, passwordRequired, placeLink, ApiError } from '../src/api.js';

test('a people share is never made with no recipients; anyone with the link needs none', () => {
  assert.throws(() => audienceOf(true, mailRecipients([], [], [])), { key: 'errNoRecipients' });
  assert.deepEqual(audienceOf(true, ['a@x.com']), ['a@x.com']);
  assert.equal(audienceOf(false, []), null);
});

test('a people share sends the mail recipients, as the App sends a people share', () => {
  assert.deepEqual(body({ id: 'f1', recipients: ['a@x.com', 'b@y.org'] }), {
    id: 'f1', forMembersOnly: true, recipients: ['a@x.com', 'b@y.org'], accessMode: 'downloadOnly',
  });
});

test('the recipients are To, Cc and Bcc, each address once whatever its case', () => {
  const to = [{ displayName: 'Ann', emailAddress: 'Ann@X.com' }, { displayName: 'Bo', emailAddress: 'bo@y.org' }];
  const cc = [{ displayName: 'ann', emailAddress: 'ann@x.com' }, { displayName: 'Team', emailAddress: 'team@x.com', recipientType: 'distributionList' }];
  const bcc = [{ displayName: 'Cy', emailAddress: ' cy@z.net ' }, { displayName: 'no address', emailAddress: '' }];
  assert.deepEqual(mailRecipients(to, cc, bcc), ['Ann@X.com', 'bo@y.org', 'team@x.com', 'cy@z.net']);
  assert.deepEqual(mailRecipients([], [], []), []);
});

test('a change adds the new addresses and removes the dropped ones, case not counting', () => {
  assert.deepEqual(recipientChanges(['a@x.com', 'B@y.org'], ['b@y.org', 'c@z.net']), { add: ['c@z.net'], remove: ['a@x.com'] });
  assert.deepEqual(recipientChanges(['a@x.com'], ['A@x.com']), { add: [], remove: [] });
});

test('sync sends the right changes to every inserted share and keeps their lists', async () => {
  const shares = [{ id: 's1', recipients: ['a@x.com', 'b@y.org'] }, { id: 's2', recipients: ['b@y.org'] }];
  const sent = [];
  await syncShares(shares, ['b@y.org', 'c@z.net'], async (...args) => sent.push(args));
  assert.deepEqual(sent, [['s1', 'Remove', ['a@x.com']], ['s1', 'Add', ['c@z.net']], ['s2', 'Add', ['c@z.net']]]);
  assert.deepEqual(shares.map((s) => s.recipients), [['b@y.org', 'c@z.net'], ['b@y.org', 'c@z.net']]);
});

test('a failed sync is thrown, not swallowed, and the list keeps what the server took', async () => {
  const shares = [{ id: 's1', recipients: ['a@x.com'] }];
  const refuse = new ApiError(400, 'errRefused', { code: 'RECIPIENT_INVALID', entry: 'Team <team@x.com>' });
  await assert.rejects(syncShares(shares, ['b@y.org'], async (id, action) => { if (action === 'Add') throw refuse; }), refuse);
  assert.deepEqual(shares[0].recipients, []); // taken off the mail, so off the share, although the Add was refused
});

test("Sharing's recipient refusals are named to the user", () => {
  assert.deepEqual(recipientRefusal({ code: 'RECIPIENT_INVALID', entry: 'Team <team@x.com>' }), { key: 'errRecipient', entry: 'Team <team@x.com>' });
  assert.deepEqual(recipientRefusal({ code: 'RECIPIENT_DOMAIN_BLOCKED', entry: 'a@blocked.example' }), { key: 'errRecipient', entry: 'a@blocked.example' });
  assert.deepEqual(recipientRefusal({ code: 'RECIPIENTS_TOO_MANY', entry: null }), { key: 'errTooMany' });
  assert.deepEqual(recipientRefusal({ code: 'RECIPIENTS_NOT_ALLOWED', entry: null }), { key: 'errNotAllowed' });
  assert.equal(recipientRefusal({ code: 'ENCRYPTED' }), null);
  assert.equal(recipientRefusal(null), null);
});

test('the new share is found by file and stamp among the newest people shares, and changed by its id', async (t) => {
  const calls = [];
  t.mock.method(globalThis, 'fetch', async (url, init = {}) => {
    calls.push([url, init.method ?? 'GET', init.body]);
    if (url.includes('/Stat')) {
      return new Response(JSON.stringify({ items: [
        { id: 'other', fileId: 'f1', stamp: 20261219120000 },
        { id: 'mine', fileId: 'f1', stamp: 20261219120501 },
      ] }));
    }
    return new Response('', { status: 202 });
  });
  assert.equal(await findShareId('https://gw', 't', 'c', 'f1', 20261219120501), 'mine');
  assert.equal(await findShareId('https://gw', 't', 'c', 'f2', 20261219120501), null);
  assert.equal(await changeRecipients('https://gw', 't', 'c', 'mine', 'Remove', ['a@x.com']), null);
  assert.equal(calls[0][0], 'https://gw/api/v1/IOService/Proxy/Shares/Files/Skip/0/Take/20/Type/10/IsActive/true/Stat');
  assert.deepEqual(calls[2], ['https://gw/api/v1/IOService/Proxy/Shares/mine/Recipients/Remove', 'PUT', '["a@x.com"]']);
});

const body = (opts) => JSON.parse(shareRequest('https://gw.example.com/', 'tok', 'user_example_com', opts).init.body);

test('the share is created on the proxy route, download only and open to anyone with the link', () => {
  const { url, init } = shareRequest('https://gw.example.com/', 'tok', 'user_example_com', { id: 'f1', expiresOn: '2027-01-18T16:00:00.000Z', password: '', language: 'fa' });
  assert.equal(url, 'https://gw.example.com/api/v1/IOService/Proxy/Shares');
  assert.equal(init.method, 'POST');
  assert.deepEqual(init.headers, { Authorization: 'Bearer tok', 'x-container': 'user_example_com', 'Content-Type': 'application/json' });
  assert.deepEqual(JSON.parse(init.body), {
    id: 'f1', forMembersOnly: false, accessMode: 'downloadOnly', expiresOn: '2027-01-18T16:00:00.000Z', language: 'fa',
  });
});

test('a password goes as base64 of its UTF-8, as the App sends it, and not at all when empty', () => {
  assert.equal(body({ id: 'f1', password: 'رمز pass' }).password, Buffer.from('رمز pass', 'utf8').toString('base64'));
  assert.equal('password' in body({ id: 'f1', password: '' }), false);
});

test('only a link the server built is used, and only http or https', () => {
  assert.equal(shareLink({ stamp: 1, messagesSkipped: 0, link: 'https://app.example.com/download/file/1/a/b/c' }), 'https://app.example.com/download/file/1/a/b/c');
  assert.equal(shareLink({ stamp: 1, messagesSkipped: 0 }), null);
  assert.equal(shareLink({ link: '' }), null);
  assert.equal(shareLink({ link: 'javascript:alert(1)' }), null);
  assert.equal(shareLink({ link: 'not a url' }), null);
  assert.equal(shareLink(null), null);
});

test('the inserted text is the link alone, escaped in an HTML body', () => {
  const link = 'https://app.example.com/download/file/1/a?culture=fa&x="<b>';
  assert.equal(linkInsert(link, false), link);
  assert.equal(linkInsert(link, true),
    '<a href="https://app.example.com/download/file/1/a?culture=fa&amp;x=&quot;&lt;b&gt;">https://app.example.com/download/file/1/a?culture=fa&amp;x=&quot;&lt;b&gt;</a>');
});

test('expiry: 30 days by default, and only a day after today is taken', () => {
  const now = new Date(2026, 11, 19, 15, 30);
  assert.equal(dayAfter(30, now), '2027-01-18');
  assert.equal(dayAfter(1, now), '2026-12-20');
  assert.equal(expiryOf('2027-01-18', now), new Date(2027, 0, 18).toISOString());
  assert.equal(expiryOf('2026-12-19', now), null);
  assert.equal(expiryOf('', now), null);
  assert.equal(expiryOf('rubbish', now), null);
});

test('share refusals map to their own texts', () => {
  assert.equal(errorKey(403, { error: 'Encrypted folders cannot be shared', code: 'ENCRYPTED' }), 'errEncrypted');
  assert.equal(errorKey(404, { error: 'file id not found' }), 'errGone');
});

test('the manifest has both buttons and the write permission the compose button needs', () => {
  const manifest = readFileSync(new URL('../manifest.template.xml', import.meta.url), 'utf8');
  assert.match(manifest, /<Permissions>ReadWriteItem<\/Permissions>/);
  assert.match(manifest, /xsi:type="MessageReadCommandSurface"/);
  assert.match(manifest, /xsi:type="MessageComposeCommandSurface"/);
  assert.match(manifest, /<Version>1\.1\.0\.0<\/Version>/);
});

test('a folder for anyone with the link needs a password; a file or a people share does not', () => {
  assert.equal(passwordRequired({ type: 'BOX' }, false), true);
  assert.equal(passwordRequired({ type: 'BOX' }, true), false);
  assert.equal(passwordRequired({ type: 'FILE' }, false), false);
  assert.equal(passwordRequired(null, false), false);
});

test('the link goes to the top of the body when it is not there after the insert at the cursor', async () => {
  const run = async (atCursor, text) => {
    const top = [];
    await placeLink({ atCursor, read: async () => text, atTop: async (d) => top.push(d) }, '<a>', '/download/x');
    return top.length;
  };
  assert.equal(await run(async () => {}, 'see https://a/download/x here'), 0); // it is there: nothing more
  assert.equal(await run(async () => {}, 'empty body'), 1); // reported done, but not in the body
  assert.equal(await run(async () => { throw new Error('no cursor'); }, 'empty body'), 1); // the insert failed
  await assert.rejects(placeLink({ atCursor: async () => {}, read: async () => '', atTop: async () => { throw new Error('x'); } }, '<a>', '/m'));
});
