const assert = require('node:assert/strict');
const { randomUUID } = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const { makeHarness, MAP_HEADERS, pinRow, validMp3Bytes } = require('./audio-storage-harness');

const code = fs.readFileSync(path.join(__dirname, '..', 'Code.js'), 'utf8');
const audioId = 'managed_audio_123456';
const pinId = 'pin-a';

function viewer() {
  const storage = makeHarness({ sheets: { map_info: [MAP_HEADERS, pinRow({ id: pinId, audioId })] } });
  const file = storage.addFile(audioId, 'private.mp3', 'audio/mpeg', validMp3Bytes(1024), [storage.audioFolder.id]);
  const cache = new Map();
  const reads = [];
  const api = {
    CacheService: { getScriptCache: () => ({
      put: (key, value) => cache.set(key, value),
      get: key => cache.get(key) ?? null
    }) },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (_, value) => [...require('node:crypto').createHash('sha256').update(value).digest()],
      getUuid: randomUUID, base64Encode: bytes => Buffer.from(bytes).toString('base64') },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getId: () => 'test-map', getSheetByName: name => storage.sheets.get(name) }) },
    DriveApp: {
      getFolderById: id => storage.folders.get(id),
      getFileById(id) {
        reads.push(id);
        return storage.files.get(id);
      }
    }
  };
  vm.runInNewContext(code, api);
  const viewerAudioToken = api.issueViewerAudioToken_();
  const read = (fields = {}) => api.getViewerPinAudioData({ viewerAudioToken, pinId, ...fields });
  return { api, cache, read, reads, file, storage, viewerAudioToken, sheet: storage.sheets.get('map_info') };
}

const unavailable = { code: 'PIN_AUDIO_NOT_FOUND', message: 'pin audio is unavailable.', retryable: false };

test('viewer playback reads only the current pin attachment and returns only audio data', () => {
  const { read, reads, file, storage, sheet } = viewer();
  assert.deepEqual({ ...read({ fileId: 'other', audioId: 'other' }) }, {
    ok: true, mimeType: 'audio/mpeg', byteLength: 1024, base64: Buffer.from(file.bytes).toString('base64')
  });
  sheet.rows[1][15] = '';
  assert.throws(read, unavailable);
  sheet.rows.pop();
  assert.throws(read, unavailable);
  assert.deepEqual(reads, [audioId]);
  assert.equal(storage.audit.sheetWrites, 0);
  assert.equal(storage.audit.drive.shares, 0);
});

test('viewer playback requires a live, exact viewer credential before any data access', t => {
  const { api, cache, read, reads, viewerAudioToken } = viewer();
  const edit = api.issueEditTokenFromRequest_({ mode: 'edit', editKey: 'key' });
  assert.ok(edit);
  const open = t.mock.method(api.SpreadsheetApp, 'getActiveSpreadsheet');
  const denied = { message: 'VIEWER_AUDIO_ACCESS_DENIED' };
  assert.throws(() => api.getViewerPinAudioData(), denied);
  for (const token of [undefined, null, '', ' ', viewerAudioToken + ' ', [viewerAudioToken],
    'vau_' + '0'.repeat(32), edit, 'share-token', 'x'.repeat(300)]) {
    assert.throws(() => read({ viewerAudioToken: token, __editToken: edit, shareToken: 'share-token' }), denied);
  }
  cache.clear();
  assert.throws(read, denied);
  api.CacheService.getScriptCache = () => { throw new Error('private ' + viewerAudioToken); };
  assert.throws(read, denied);
  assert.equal(open.mock.callCount(), 0);
  assert.deepEqual(reads, []);
});

test('viewer credentials cannot authorize editor playback, audio mutations or pin deletion', () => {
  const { api, viewerAudioToken, reads } = viewer();
  for (const method of ['getPinAudioData', 'getPinPhotoData', 'saveImportAudioItem', 'removePinAudio', 'deletePin']) {
    assert.throws(() => api[method]({ pinId, viewerAudioToken, __editToken: viewerAudioToken }), /EDIT_ACCESS_DENIED/);
  }
  assert.deepEqual(reads, []);
});

test('unknown layouts and absent, malformed or ambiguous pin IDs never reach a Drive file', () => {
  const { sheet, read, reads } = viewer();
  for (const id of [undefined, '', '=formula', [pinId], audioId, 'missing']) {
    assert.throws(() => read({ pinId: id, audioId }), unavailable);
  }
  sheet.rows.push(pinRow({ id: pinId }));
  assert.throws(read, unavailable);
  sheet.rows.pop();
  sheet.rows[0][15] = 'Unrecognized';
  assert.throws(read, unavailable);
  assert.deepEqual(reads, []);
});

test('a row shifted after the ID lookup cannot supply another pin’s audio', t => {
  const { sheet, read, reads } = viewer();
  const original = sheet.getRange.bind(sheet);
  t.mock.method(sheet, 'getRange', (row, column, ...rest) => {
    if (row === 2 && column === 1) sheet.rows[1][8] = 'pin-b';
    return original(row, column, ...rest);
  });
  assert.throws(read, unavailable);
  assert.deepEqual(reads, []);
});

test('viewer playback rejects unmanaged, invalid and unreadable audio without exposing details', () => {
  const { file, storage, read } = viewer();
  file.parentIds = [storage.rootId];
  assert.throws(read, unavailable);
  file.parentIds = [storage.audioFolder.id];
  file.trashed = true;
  assert.throws(read, unavailable);
  file.trashed = false;
  file.mimeType = 'text/html';
  assert.throws(read, unavailable);
  file.mimeType = 'audio/mpeg';
  for (const size of [1023, Number.MAX_SAFE_INTEGER]) {
    file.getSize = () => size;
    assert.throws(read, unavailable);
  }
  file.getSize = () => 1024;
  file.getBlob = () => ({ getContentType: () => 'audio/mpeg', getBytes: () => [] });
  assert.throws(read, unavailable);
  file.getBlob = () => { throw new Error('private ' + audioId); };
  assert.throws(read, unavailable);
});

test('a burst of viewer loads reuses playback permission without refreshing or evicting edit sessions', () => {
  const { api, cache, read, viewerAudioToken } = viewer();
  const edit = api.issueEditTokenFromRequest_({ mode: 'edit', editKey: 'key' });
  const before = new Map(cache);
  for (let i = 0; i < 1100; i++) api.issueViewerAudioToken_();
  assert.deepEqual(cache, before);
  assert.doesNotThrow(() => api.assertEditToken_({ __editToken: edit }));
  cache.delete('VIEWER_AUDIO_CURRENT');
  const rotated = api.issueViewerAudioToken_();
  assert.notEqual(rotated, viewerAudioToken);
  assert.equal(read().ok, true);
  assert.equal(read({ viewerAudioToken: rotated }).ok, true);
  cache.delete('VIEWER_AUDIO_TOKEN_' + rotated);
  const replacement = api.issueViewerAudioToken_();
  assert.notEqual(replacement, rotated);
  assert.throws(() => read({ viewerAudioToken: rotated }), /VIEWER_AUDIO_ACCESS_DENIED/);
  assert.equal(read({ viewerAudioToken: replacement }).ok, true);
});
