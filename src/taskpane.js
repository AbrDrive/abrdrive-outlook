import { loadConfig, newPkce, readCallback, codeRequest, refreshRequest, postToken, emailFromIdToken, AuthError } from './auth.js';
import { assignNode, currentService, listFolder, folderPath, upload, overLimit, base64ToBytes, acceptUploadTerms, withTerms, ApiError, PAGE_SIZE,
  createShare, shareLink, linkInsert, expiryOf, dayAfter, mailRecipients, changeRecipients, findShareId, recipientRefusal,
  syncShares, audienceOf, passwordRequired, placeLink } from './api.js';
import { pickLanguage, setLanguage, t } from './texts.js';
import { loadTerms, legalLinks, canSave, dropTerms, afterSave } from './terms.js';

// Tokens live for this task pane session only: never in roamingSettings or the mailbox.
const SESSION_KEY = 'abrdrive-outlook-session';
const SIGNED_OUT_KEY = 'abrdrive-outlook-signed-out';

let config = null;
let session = JSON.parse(sessionStorage.getItem(SESSION_KEY) || 'null');
let node = null;
let service = null;
let box = '';
let page = 0;
let chosen = null;
let busy = false;
let loads = 0;
let compose = false; // writing a mail: Attach from AbrDrive; else reading one: Save to AbrDrive
let picked = null; // the file or folder row to share
let pending = null; // a share made whose link is not in the mail yet: the next press puts that link in, it makes no second share
const folderRows = new Map(); // path -> folder row seen in a listing, so the open folder can be shared whole
const inserted = []; // { id, recipients } of the people shares put into this mail by this pane: memory only
let syncTimer = null;
let syncing = Promise.resolve(); // one sync at a time, in order
const termsHeld = { ticked: false, id: null }; // the tick, and the acceptance it recorded not yet used by an upload: memory only

let terms = null; // the App's texts for the terms row, once shown
let termsRequired = false; // the node asks for terms (showingDisclaimer), as last read

// The terms row above Save, never ticked when shown. Fails closed: texts that cannot be loaded keep Save off.
async function showTerms() {
  $('terms-row').hidden = false;
  if (terms) return;
  $('terms-check').disabled = true;
  terms = await loadTerms(document.documentElement.lang, legalLinks(config), t('termsCheck'));
  $('terms-text').replaceChildren(
    ...terms.parts.map(({ text, href }) =>
      href ? Object.assign(document.createElement('a'), { href, textContent: text, target: '_blank', rel: 'noopener' }) : text
    )
  );
  $('terms-check').disabled = false;
}

function updateSave() {
  $('save').disabled = !canSave({ chosen, busy, required: termsRequired, shown: !!terms, ticked: termsHeld.ticked });
}

function untick() {
  dropTerms(termsHeld);
  $('terms-check').checked = false;
}

const $ = (id) => document.getElementById(id);
const sizeText = (bytes) => (bytes < 1048576 ? `${Math.ceil(bytes / 1024)} KB` : `${(bytes / 1048576).toFixed(1)} MB`);
const redirectUri = () => new URL('callback.html', location.href).href;

function status(text, kind = '') {
  $('status').textContent = text;
  $('status').className = kind;
}

const fail = (e) => status(t(e instanceof ApiError || e instanceof AuthError ? e.key : 'errGeneric'), 'error');

function saveSession(tokens) {
  session = {
    access: tokens.access_token,
    refresh: tokens.refresh_token || session?.refresh || '',
    email: emailFromIdToken(tokens.id_token) || session?.email || '',
  };
  sessionStorage.setItem(SESSION_KEY, JSON.stringify(session));
  sessionStorage.removeItem(SIGNED_OUT_KEY);
}

function signOut() {
  untick(); // an acceptance belongs to the account that gave it
  $('terms-row').hidden = true;
  termsRequired = false;
  sessionStorage.removeItem(SESSION_KEY);
  session = node = service = chosen = picked = null;
  folderRows.clear();
  inserted.length = 0; // those shares belong to the account signing out
  pending = null;
  $('follow').hidden = true;
  $('password').value = '';
  showSignedIn(false);
}

// Runs an API call with the access token, refreshing it once on 401.
async function authed(fn) {
  try {
    return await fn(session.access);
  } catch (e) {
    if (!(e instanceof ApiError && e.status === 401) || !session.refresh) throw e;
    try {
      saveSession(await postToken(config, refreshRequest(session.refresh)));
    } catch {
      signOut();
      throw new AuthError('errSignIn');
    }
    return fn(session.access);
  }
}

function showSignedIn(on) {
  $('signed-in').hidden = !on;
  $('who-line').hidden = !on;
  $('do').hidden = !on;
  $('signed-out').hidden = on;
}

function signIn() {
  newPkce().then(({ verifier, challenge, state }) => {
    const url = new URL('signin.html', location.href);
    url.search = new URLSearchParams({
      challenge,
      state,
      culture: document.documentElement.lang,
      ...(sessionStorage.getItem(SIGNED_OUT_KEY) ? { login: '1' } : {}),
    });
    status(t('signingIn'));
    Office.context.ui.displayDialogAsync(url.href, { height: 70, width: 40 }, (opened) => {
      if (opened.status !== Office.AsyncResultStatus.Succeeded) return fail(null);
      const dialog = opened.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
        dialog.close();
        try {
          const code = readCallback(arg.message, state);
          saveSession(await postToken(config, codeRequest(code, verifier, redirectUri())));
          await start();
        } catch (e) {
          fail(e);
        }
      });
      // The user closed the dialog.
      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => status(''));
    });
  });
}

// The App's first calls after sign-in: the node, then the user's space on it.
async function start() {
  if (!session?.email) throw new AuthError('errSignIn');
  untick(); // a start that failed after the box was ticked must not leave it ticked for the next sign-in
  status(t('loading'));
  node = await authed((token) => assignNode(config.nbBaseUrl, token, session.email));
  if (!node?.url) throw new ApiError(0, 'errNoNode');
  service = await authed((token) => currentService(node.url, token));
  $('who').textContent = session.email;
  showSignedIn(true);
  status('');
  if (!compose) {
    renderAttachments();
    termsRequired = service.showingDisclaimer !== false;
    if (termsRequired) await showTerms().catch(fail);
    updateSave();
  }
  await openFolder('');
}

function renderAttachments() {
  const list = $('attachments');
  list.replaceChildren();
  const attachments = Office.context.mailbox.item?.attachments || [];
  if (!attachments.length) {
    list.append(Object.assign(document.createElement('li'), { textContent: t('noAttachments') }));
  }
  for (const attachment of attachments) {
    const li = Object.assign(document.createElement('li'), { className: 'choice-row' });
    const label = document.createElement('label');
    const radio = Object.assign(document.createElement('input'), { type: 'radio', name: 'attachment' });
    const name = document.createElement('span');
    name.append(Object.assign(document.createElement('bdi'), { textContent: attachment.name }));
    label.append(radio, name);
    li.append(label);
    if (attachment.attachmentType === 'file') {
      name.append(Object.assign(document.createElement('small'), { textContent: sizeText(attachment.size), className: 'latin', dir: 'ltr' }));
      radio.addEventListener('change', () => {
        chosen = attachment;
        updateSave();
        if (termsRequired && !terms) showTerms().then(() => status(''), fail); // they did not load when the pane opened: try again
      });
    } else {
      radio.disabled = true;
      li.className = 'choice-row muted';
      const note = t(attachment.attachmentType === 'cloud' ? 'cloudNotSupported' : 'itemNotSupported');
      name.append(Object.assign(document.createElement('small'), { textContent: note }));
    }
    list.append(li);
  }
}

async function openFolder(path) {
  loads += 1;
  box = path;
  page = 0;
  picked = null;
  updateInsert();
  $('path').replaceChildren(Object.assign(document.createElement('bdi'), { textContent: path ? `${t('root')} / ${path.split('/').join(' / ')}` : t('root') }));
  $('folders').replaceChildren();
  if (path) {
    const parent = path.split('/').slice(0, -1).join('/');
    $('folders').append(folderItem(t('up'), parent, 'up'));
    const here = folderRows.get(path); // the open folder itself, to share it whole
    if (compose && here) $('folders').append(pickItem(here, t('shareThisFolder')));
  }
  await loadPage();
}

function folderItem(text, path, className = 'folder') {
  const li = document.createElement('li');
  const button = Object.assign(document.createElement('button'), { type: 'button', className });
  button.append(Object.assign(document.createElement('span'), { textContent: text, dir: 'auto' }));
  button.addEventListener('click', () => openFolder(path).catch(fail));
  li.append(button);
  return li;
}

// Compose: a row that can be picked to share; a folder's name also opens it.
// Insert waits for a picked row and, for a folder with anyone with the link, for a password.
function updateInsert() {
  const need = passwordRequired(picked, forPeople());
  $('need-password').hidden = !need;
  $('insert').disabled = busy || !picked || (need && !$('password').value);
}

function pickItem(row, text = null) {
  const li = Object.assign(document.createElement('li'), { className: 'pick' });
  const radio = Object.assign(document.createElement('input'), { type: 'radio', name: 'pick' });
  radio.addEventListener('change', () => {
    picked = row;
    updateInsert();
  });
  if (row.type === 'BOX' && !text) {
    radio.setAttribute('aria-label', row.name);
    li.append(radio, folderItem(row.name, folderPath(row)).firstChild);
  } else {
    const label = document.createElement('label');
    const name = Object.assign(document.createElement('span'), { textContent: text ?? row.name, dir: 'auto' });
    label.append(radio, Object.assign(document.createElement('span'), { className: row.type === 'BOX' ? 'folder' : 'file' }), name);
    li.append(label);
  }
  return li;
}

// Folders come first, so a page holding a file, or a short page, is the last one with folders.
async function loadPage() {
  const load = loads;
  const rows = await authed((token) => listFolder(node.url, token, service.container, box, page));
  if (load !== loads) return; // the user opened another folder meanwhile
  const shown = compose ? rows : rows.filter((row) => row.type === 'BOX');
  for (const row of rows) if (row.type === 'BOX') folderRows.set(folderPath(row), row);
  for (const row of shown) $('folders').append(compose ? pickItem(row) : folderItem(row.name, folderPath(row)));
  if (!shown.length && page === 0) {
    $('folders').append(Object.assign(document.createElement('li'), { textContent: t(compose ? 'noItems' : 'noFolders'), className: 'muted' }));
  }
  $('more').hidden = !(rows.length === PAGE_SIZE && shown.length === rows.length);
  page += 1;
}

function attachmentContent(id) {
  return new Promise((resolve, reject) =>
    Office.context.mailbox.item.getAttachmentContentAsync(id, (result) =>
      result.status === Office.AsyncResultStatus.Succeeded ? resolve(result.value) : reject(result.error)
    )
  );
}

async function save() {
  if (!chosen || busy) return;
  const attachment = chosen;
  const target = box;
  busy = true;
  $('save').disabled = true;
  status(t('saving'));
  try {
    if (overLimit(attachment.size, service.maxRequestSizeInBytes)) throw new ApiError(0, 'errTooLarge');
    const content = await attachmentContent(attachment.id);
    if (content.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) throw new ApiError(0, 'itemNotSupported');
    const bytes = base64ToBytes(content.content);
    const saved = await withTerms(termsHeld, {
      // read live, as the App does: an administrator may have turned the terms on since sign-in
      required: async () => {
        service = await authed((token) => currentService(node.url, token));
        termsRequired = service.showingDisclaimer !== false;
        if (!termsRequired) $('terms-row').hidden = true;
        return termsRequired;
      },
      // terms turned on since sign-in: show the row and stop; nothing is recorded without a tick
      ask: async () => (await showTerms(), termsHeld.ticked),
      record: () => authed((token) => acceptUploadTerms(node.url, token)),
      send: (termsId) =>
        authed((token) =>
          upload(node.url, token, service.container, target, attachment.name, bytes, attachment.contentType, termsId)
        ),
    });
    if (!saved) return status(terms.descriptionNoLinks);
    status(`${t('saved')} ${target ? `${t('root')} / ${target}` : t('root')}: ${attachment.name}`, 'success');
  } catch (e) {
    if (e instanceof ApiError && e.key === 'errTermsNotRecorded') status(terms.notRecorded, 'error');
    else fail(e);
  } finally {
    busy = false;
    afterSave(termsHeld); // each Save starts unticked; a recorded acceptance not used yet stays held
    $('terms-check').checked = false;
    updateSave();
  }
}

const officeCall = (fn) =>
  new Promise((resolve, reject) => fn((r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error))));

// Refusals of a share create that the upload texts would misname.
const SHARE_KEYS = { errLicence: 'errShareLicence', errRefused: 'errGeneric' };

// A share refusal in the pane's words; a recipient the server refused is named.
function shareFail(e) {
  const refusal = e instanceof ApiError ? recipientRefusal(e.body) : null;
  if (refusal) return status(refusal.entry != null ? `${t(refusal.key)} ${refusal.entry}` : t(refusal.key), 'error');
  fail(e instanceof ApiError && SHARE_KEYS[e.key] ? new ApiError(e.status, SHARE_KEYS[e.key]) : e);
}

const forPeople = () => document.querySelector('input[name=audience]:checked')?.value !== 'anyone';

// To, Cc and Bcc of the mail being written, each address once.
async function readRecipients() {
  const item = Office.context.mailbox.item;
  const lists = await Promise.all([item.to, item.cc, item.bcc].map((field) => officeCall((done) => field.getAsync(done))));
  return mailRecipients(...lists);
}

// Compose: share the picked file or folder and put the server's link at the cursor. The password
// goes in the request only, never in the mail.
async function insert() {
  if (!picked || busy) return;
  const row = picked;
  const expiresOn = expiryOf($('expiry').value);
  if (!expiresOn) return status(t('errExpiry'), 'error');
  if (passwordRequired(row, forPeople()) && !$('password').value) return status(t('needPassword'), 'error');
  busy = true;
  $('insert').disabled = true;
  status(t('inserting'));
  // the choices as they are at this press: a waiting share is reused only for the same ones, so never a wider one
  const people = forPeople();
  const password = $('password').value;
  const key = JSON.stringify([row.id, people, expiresOn]);
  let made = pending?.key === key && !password ? pending : null;
  try {
    if (!made) {
      const recipients = audienceOf(people, people ? await readRecipients() : []);
      const answer = await authed((token) =>
        createShare(node.url, token, service.container, { id: row.id, recipients, expiresOn, password, language: document.documentElement.lang })
      );
      made = pending = { key, recipients, stamp: answer?.stamp, link: shareLink(answer) };
    }
    if (!made.link) return status(t('errNoLink'), 'error');
    const body = Office.context.mailbox.item.body;
    const html = (await officeCall((done) => body.getTypeAsync(done))) === Office.CoercionType.Html;
    const coercionType = html ? Office.CoercionType.Html : Office.CoercionType.Text;
    const data = linkInsert(made.link, html);
    // no cursor in the message body (the pane or the To line has it): the link goes to the top of the body
    await placeLink({
      atCursor: (d) => officeCall((done) => body.setSelectedDataAsync(d, { coercionType }, done)),
      read: () => officeCall((done) => body.getAsync(coercionType, done)),
      atTop: (d) => officeCall((done) => body.prependAsync(d, { coercionType }, done)),
    }, data, new URL(made.link).pathname);
    pending = null;
    const { recipients } = made;
    if (!recipients) return status(`${t('inserted')} ${row.name}`, 'success');
    const id = await authed((token) => findShareId(node.url, token, service.container, row.id, made.stamp)).catch(() => null);
    if (!id) return status(`${t('inserted')} ${row.name}. ${t('errNotFollowed')}`, 'error');
    inserted.push({ id, recipients });
    recipientsChanged(); // a change made while the share was being created is followed too
    $('follow').hidden = false;
    status(`${t('inserted')} ${row.name}`, 'success');
  } catch (e) {
    if (made) status(t('errInsert'), 'error');
    else shareFail(e);
  } finally {
    $('password').value = '';
    busy = false;
    updateInsert();
  }
}

// The inserted people shares follow the mail's To, Cc and Bcc while this pane is open.
function syncRecipients() {
  syncing = syncing.then(async () => {
    if (!inserted.length || !session) return;
    status(t('syncing'));
    try {
      const wanted = await readRecipients();
      await syncShares(inserted, wanted, (id, action, addresses) =>
        authed((token) => changeRecipients(node.url, token, service.container, id, action, addresses))
      );
      status(t('synced'), 'success');
    } catch (e) {
      shareFail(e); // shown, never swallowed: the share keeps its last list until the next sync
    }
  });
  return syncing;
}

// Outlook may send several changes while an address is typed; sync once it settles.
function recipientsChanged() {
  clearTimeout(syncTimer);
  syncTimer = setTimeout(syncRecipients, 2000);
}

// Writing a mail: the pane shares instead of saving.
function setUpCompose() {
  for (const radio of document.querySelectorAll('input[name=audience]')) {
    radio.addEventListener('change', () => {
      $('warn-public').hidden = forPeople();
      updateInsert();
    });
  }
  $('sync').addEventListener('click', syncRecipients);
  $('password').addEventListener('input', updateInsert);
  // RecipientsChanged is Mailbox 1.7; the compose button needs 1.8, so it is there. The button above stays as the manual way.
  Office.context.mailbox.item.addHandlerAsync?.(Office.EventType.RecipientsChanged, recipientsChanged);
  document.querySelector('h1').textContent = t('titleAttach');
  $('folder-legend').textContent = t('pick');
  $('more').textContent = t('loadMoreItems');
  for (const el of document.querySelectorAll('.read-only')) el.hidden = true;
  for (const el of document.querySelectorAll('.compose-only')) el.hidden = false;
  $('expiry').min = dayAfter(1);
  $('expiry').value = dayAfter(30);
  $('insert').addEventListener('click', insert);
}

Office.onReady(async () => {
  try {
    config = await loadConfig();
  } catch (e) {
    return fail(e);
  } finally {
    setLanguage(pickLanguage(Office.context.displayLanguage, config?.enabledLanguages));
    for (const el of document.querySelectorAll('[data-t]')) el.textContent = t(el.dataset.t);
  }
  const item = Office.context.mailbox?.item;
  // attachments is a read-mode property; setSelectedDataAsync a compose-mode one
  compose = !item?.attachments && typeof item?.body?.setSelectedDataAsync === 'function';
  if (!compose && !item?.attachments) return status(t('notReadMode'));
  if (compose) setUpCompose();

  $('sign-in').addEventListener('click', signIn);
  $('sign-out').addEventListener('click', () => {
    sessionStorage.setItem(SIGNED_OUT_KEY, '1');
    signOut();
  });
  $('save').addEventListener('click', save);
  $('terms-check').addEventListener('change', (e) => {
    termsHeld.ticked = e.target.checked;
    updateSave();
  });
  $('more').addEventListener('click', () => loadPage().catch(fail));

  if (!session) return showSignedIn(false);
  try {
    await start();
  } catch (e) {
    if (e instanceof AuthError) signOut();
    else showSignedIn(false);
    fail(e);
  }
});
