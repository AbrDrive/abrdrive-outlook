import { test } from 'node:test';
import assert from 'node:assert/strict';
import { errorKey, uploadRequest, folderPath, base64ToBytes, overLimit, withTerms, ApiError, TERMS_REFUSAL_CODE } from '../src/api.js';

// A save's steps, recorded in order; `refuse` lists the ids the server refuses.
function steps({ on, accept = [true], refuse = [], ids = ['id1', 'id2'] }) {
  const log = [];
  const answers = [...accept];
  return {
    log,
    deps: {
      required: async () => (log.push('check'), on),
      ask: async () => (log.push('ask'), answers.shift() ?? false),
      record: async () => (log.push('record'), { id: ids.shift() }),
      send: async (id) => {
        log.push(`send:${id ?? '-'}`);
        if (refuse.includes(id)) throw new ApiError(403, errorKey(403, { code: TERMS_REFUSAL_CODE }));
        return 'ok';
      },
    },
  };
}

test('terms off: no question, no header', async () => {
  const s = steps({ on: false });
  assert.equal(await withTerms({}, s.deps), 'ok');
  assert.deepEqual(s.log, ['check', 'send:-']);
  assert.equal('x-upload-terms' in uploadRequest('https://n', 't', 'c', '', 'x', new Uint8Array(), '').init.headers, false);
});

test('terms on: asked first, Accept records and sends the id, which is then used up', async () => {
  const s = steps({ on: true });
  const held = {};
  assert.equal(await withTerms(held, s.deps), 'ok');
  assert.deepEqual(s.log, ['check', 'ask', 'record', 'send:id1']);
  assert.equal(held.id, null);
  assert.equal(uploadRequest('https://n', 't', 'c', '', 'x', new Uint8Array(), '', 'id1').init.headers['x-upload-terms'], 'id1');
});

test('Cancel uploads nothing', async () => {
  const s = steps({ on: true, accept: [false] });
  assert.equal(await withTerms({}, s.deps), null);
  assert.deepEqual(s.log, ['check', 'ask']);
});

test('an id the server still accepts is reused without asking', async () => {
  const s = steps({ on: true });
  assert.equal(await withTerms({ id: 'kept' }, s.deps), 'ok');
  assert.deepEqual(s.log, ['check', 'send:kept']);
});

test('a terms refusal asks again once, and only once', async () => {
  const s = steps({ on: true, refuse: ['kept'] });
  assert.equal(await withTerms({ id: 'kept' }, s.deps), 'ok');
  assert.deepEqual(s.log, ['check', 'send:kept', 'ask', 'record', 'send:id1']);
  const twice = steps({ on: true, accept: [true, true], refuse: ['id1', 'id2'] });
  const held = {};
  await assert.rejects(withTerms(held, twice.deps), { key: 'errTerms' });
  assert.deepEqual(twice.log, ['check', 'ask', 'record', 'send:id1', 'ask', 'record', 'send:id2']);
  assert.equal(held.id, null);
});

test('an Accept that could not be recorded uploads nothing', async () => {
  const s = steps({ on: true, ids: [] });
  await assert.rejects(withTerms({}, s.deps), { key: 'errTermsNotRecorded' });
  assert.deepEqual(s.log, ['check', 'ask', 'record']);
});

test('errors map to what the user is told', () => {
  assert.equal(errorKey(403, { code: TERMS_REFUSAL_CODE }), 'errTerms');
  assert.equal(errorKey(403, null), 'errDenied');
  assert.equal(errorKey(413, null), 'errTooLarge');
  assert.equal(errorKey(402, { code: 'LICENCE_RESTRICTED' }), 'errLicence');
  assert.equal(errorKey(400, null), 'errRefused');
  assert.equal(errorKey(401, null), 'errSignIn');
  assert.equal(errorKey(500, null), 'errGeneric');
});

test('the upload is one multipart request with box before file', async () => {
  const bytes = new Uint8Array([1, 2, 3]);
  const { url, init } = uploadRequest('https://gw.example.com/', 'tok', 'user_example_com', 'Mail/2026', 'a b.pdf', bytes, 'application/pdf');
  assert.equal(url, 'https://gw.example.com/api/v1/files/upload');
  assert.equal(init.method, 'POST');
  assert.deepEqual(init.headers, { Authorization: 'Bearer tok', 'x-container': 'user_example_com' });
  assert.deepEqual([...init.body.keys()], ['box', 'file']);
  assert.equal(init.body.get('box'), 'Mail/2026');
  const file = init.body.get('file');
  assert.equal(file.name, 'a b.pdf');
  assert.equal(file.type, 'application/pdf');
  assert.deepEqual(new Uint8Array(await file.arrayBuffer()), bytes);
  // fetch gives a FormData body a fixed length, so Content-Length is sent
  const sized = await new Response(init.body).arrayBuffer();
  assert.ok(sized.byteLength > 3);
});

test('an attachment with no content type is sent as octet-stream', () => {
  const { init } = uploadRequest('https://gw.example.com', 't', 'c', '', 'x', new Uint8Array(), undefined);
  assert.equal(init.body.get('file').type, 'application/octet-stream');
});

test('folder paths and attachment bytes', () => {
  assert.equal(folderPath({ location: '', name: 'Mail' }), 'Mail');
  assert.equal(folderPath({ location: 'Mail', name: '2026' }), 'Mail/2026');
  assert.deepEqual(base64ToBytes('AAEC/w=='), new Uint8Array([0, 1, 2, 255]));
});

test('the upload limit is read as the string services/current sends', () => {
  assert.equal(overLimit(40, '5368709120'), false);
  assert.equal(overLimit(53687091200, '5368709120'), true);
  assert.equal(overLimit(5368709120, '5368709120'), false);
  assert.equal(overLimit(1, '0'), true);
  assert.equal(overLimit(1, undefined), false);
});
