import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  pkceChallenge, newPkce, randomString, authorizeUrl, readCallback, codeRequest, refreshRequest, emailFromIdToken, CLIENT_ID,
} from '../src/auth.js';

const config = { nbBaseUrl: 'https://nb.example.com', oidcConfig: { stsServer: 'https://identity.example.com/' } };

test('PKCE challenge matches the RFC 7636 example', async () => {
  assert.equal(
    await pkceChallenge('dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk'),
    'E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM'
  );
});

test('a new verifier is 43 url-safe characters, fresh each time, with its own state', async () => {
  const a = await newPkce();
  const b = await newPkce();
  assert.match(a.verifier, /^[A-Za-z0-9_-]{43}$/);
  assert.notEqual(a.verifier, b.verifier);
  assert.notEqual(a.state, b.state);
  assert.equal(a.challenge, await pkceChallenge(a.verifier));
  assert.match(randomString(16), /^[A-Za-z0-9_-]{22}$/);
});

test('the authorize address goes to the configured Identity with S256 and the state', () => {
  const url = new URL(authorizeUrl(config, 'https://app.example.com/outlook/callback.html', 'chal', 'st8', 'fa'));
  assert.equal(url.origin + url.pathname, 'https://identity.example.com/connect/authorize');
  const q = url.searchParams;
  assert.equal(q.get('client_id'), CLIENT_ID);
  assert.equal(q.get('response_type'), 'code');
  assert.equal(q.get('code_challenge'), 'chal');
  assert.equal(q.get('code_challenge_method'), 'S256');
  assert.equal(q.get('state'), 'st8');
  assert.equal(q.get('culture'), 'fa');
  assert.equal(q.get('redirect_uri'), 'https://app.example.com/outlook/callback.html');
  assert.equal(q.get('scope'), 'openid profile email phone roles offline_access api');
});

test('a value cannot break out of its query parameter', () => {
  const url = new URL(authorizeUrl(config, 'https://app.example.com/cb', 'x&client_id=evil', 's', ''));
  assert.deepEqual(url.searchParams.getAll('client_id'), [CLIENT_ID]);
  assert.equal(url.searchParams.has('culture'), false);
});

test('the callback gives the code only for the expected state', () => {
  assert.equal(readCallback('?code=abc&state=s1', 's1'), 'abc');
  assert.throws(() => readCallback('?code=abc&state=other', 's1'), { key: 'errSignIn' });
  assert.throws(() => readCallback('?code=abc', 's1'), { key: 'errSignIn' });
  assert.throws(() => readCallback('?code=abc&state=', ''), { key: 'errSignIn' });
  assert.throws(() => readCallback('?state=s1', 's1'), { key: 'errSignIn' });
});

test('callback errors map to their texts', () => {
  assert.throws(() => readCallback('?error=access_denied&state=s1', 's1'), { key: 'errConsent' });
  assert.throws(() => readCallback('?error=not_configured', 's1'), { key: 'errNotConfigured' });
  assert.throws(() => readCallback('?error=server_error&state=s1', 's1'), { key: 'errSignIn' });
  // an Identity whose client entry lacks scp:api refuses the api scope
  assert.throws(() => readCallback('?error=invalid_request&error_description=x&state=s1', 's1'), { key: 'errSignIn' });
  assert.throws(() => readCallback('?error=invalid_scope&state=s1', 's1'), { key: 'errSignIn' });
});

test('token requests carry the verifier and the client', () => {
  const code = Object.fromEntries(codeRequest('abc', 'ver', 'https://app.example.com/cb'));
  assert.deepEqual(code, {
    grant_type: 'authorization_code', client_id: CLIENT_ID, code: 'abc', code_verifier: 'ver', redirect_uri: 'https://app.example.com/cb',
  });
  assert.deepEqual(Object.fromEntries(refreshRequest('rt')), { grant_type: 'refresh_token', client_id: CLIENT_ID, refresh_token: 'rt' });
});

test('the email is read from the id token, and a bad token gives none', () => {
  const part = (o) => Buffer.from(JSON.stringify(o)).toString('base64url');
  assert.equal(emailFromIdToken(`${part({ alg: 'RS256' })}.${part({ email: 'user@example.com', name: 'Ü' })}.sig`), 'user@example.com');
  assert.equal(emailFromIdToken('not-a-token'), '');
  assert.equal(emailFromIdToken(undefined), '');
});

test('after a sign-out the next sign-in asks for the password again', () => {
  const forced = new URL(authorizeUrl(config, 'https://app.example.com/cb', 'c', 's', 'en', true));
  assert.equal(forced.searchParams.get('prompt'), 'login');
  const normal = new URL(authorizeUrl(config, 'https://app.example.com/cb', 'c', 's', 'en', false));
  assert.equal(normal.searchParams.has('prompt'), false);
});
