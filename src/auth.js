// Sign-in against the install's own Identity: authorization code with PKCE.
// The verifier never leaves the task pane; the dialog only sees the challenge.

export const CLIENT_ID = 'abrdrive-outlook';
// The App's scopes; offline_access brings the refresh token, api the services' audience (card 711).
export const SCOPE = 'openid profile email phone roles offline_access api';

export class AuthError extends Error {
  constructor(key) {
    super(key);
    this.key = key;
  }
}

// The App's runtime configuration, written by the installer next to the App.
// The add-in is served from the App's own address, so it reads the same file.
export async function loadConfig() {
  const res = await fetch('/assets/config.json', { cache: 'no-store' });
  const config = res.ok ? await res.json() : {};
  if (!config.nbBaseUrl || !config.oidcConfig?.stsServer) throw new AuthError('errNotConfigured');
  return config;
}

const base64url = (bytes) =>
  btoa(String.fromCharCode(...bytes)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');

export function randomString(bytes = 32) {
  return base64url(crypto.getRandomValues(new Uint8Array(bytes)));
}

export async function pkceChallenge(verifier) {
  const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier));
  return base64url(new Uint8Array(digest));
}

export async function newPkce() {
  const verifier = randomString(32);
  return { verifier, challenge: await pkceChallenge(verifier), state: randomString(16) };
}

const trimSlash = (url) => url.replace(/\/+$/, '');

export function authorizeUrl(config, redirectUri, challenge, state, culture, forceLogin) {
  const url = new URL(trimSlash(config.oidcConfig.stsServer) + '/connect/authorize');
  url.search = new URLSearchParams({
    client_id: CLIENT_ID,
    response_type: 'code',
    scope: SCOPE,
    redirect_uri: redirectUri,
    code_challenge: challenge,
    code_challenge_method: 'S256',
    state,
    ...(culture ? { culture } : {}),
    // After a sign-out the Identity cookie still lives: ask for the password again.
    ...(forceLogin ? { prompt: 'login' } : {}),
  });
  return url.href;
}

// The query string the callback page hands back. Returns the code, or throws.
export function readCallback(query, expectedState) {
  const params = new URLSearchParams(query);
  const error = params.get('error');
  if (error) throw new AuthError(error === 'access_denied' ? 'errConsent' : error === 'not_configured' ? 'errNotConfigured' : 'errSignIn');
  if (!expectedState || params.get('state') !== expectedState) throw new AuthError('errSignIn');
  const code = params.get('code');
  if (!code) throw new AuthError('errSignIn');
  return code;
}

export function codeRequest(code, verifier, redirectUri) {
  return new URLSearchParams({
    grant_type: 'authorization_code',
    client_id: CLIENT_ID,
    code,
    code_verifier: verifier,
    redirect_uri: redirectUri,
  });
}

export function refreshRequest(refreshToken) {
  return new URLSearchParams({ grant_type: 'refresh_token', client_id: CLIENT_ID, refresh_token: refreshToken });
}

export async function postToken(config, body) {
  const res = await fetch(trimSlash(config.oidcConfig.stsServer) + '/connect/token', { method: 'POST', body });
  if (!res.ok) throw new AuthError('errSignIn');
  return res.json();
}

// The email claim, which Node Balancer's Assign route takes in its path. The
// token came straight from Identity over TLS; the server checks it again.
export function emailFromIdToken(idToken) {
  try {
    const payload = idToken.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
    const json = new TextDecoder().decode(Uint8Array.from(atob(payload), (c) => c.charCodeAt(0)));
    return JSON.parse(json).email || '';
  } catch {
    return '';
  }
}
