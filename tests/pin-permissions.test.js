const test = require('node:test');
const assert = require('node:assert/strict');
const { randomUUID } = require('node:crypto');
const vm = require('node:vm');
const { membersFixture, address, installer, other } = require('./access-harness');
const { makeHarness, pinRow, audioPayload } = require('./audio-storage-harness');

const denied = /EDIT_ACCESS_DENIED/;
const admin = address('admin');
const version = '2026-01-01T00:00:00.000Z';
const permissions = on => ({ canEdit: on, canDelete: on, canDuplicate: on });
const plain = value => JSON.parse(JSON.stringify(value));
function setup(active = other) {
  const f = membersFixture(active);
  const h = makeHarness();
  const { api, sheets, state } = f;
  for (const [name, sheet] of h.sheets) if (name !== 'config') sheets.set(name, sheet);
  f.book.insertSheet = name => {
    assert.equal(state.locked, true);
    assert.equal(sheets.has(name), false);
    const sheet = h.makeSheet(name, []);
    sheets.set(name, sheet);
    return sheet;
  };
  const owners = h.makeSheet('pin_owners', [['pinId', 'creatorId', 'groupId', 'requestHash', 'state']]);
  sheets.set('pin_owners', owners);
  const createPhoto = h.photosFolder.createFile;
  h.photosFolder.createFile = blob => {
    const file = createPhoto(blob);
    file.setSharing = (access, permission) => {
      h.audit.drive.shares++;
      file.getSharingAccess = () => access;
      file.getSharingPermission = () => permission;
    };
    return file;
  };
  api.DriveApp = h.drive;
  api.Session.getScriptTimeZone = () => 'UTC';
  api.Utilities = { ...h.utilities, ...api.Utilities };
  api.SpreadsheetApp.flush = () => assert.equal(state.locked, true);
  const getLock = api.LockService.getScriptLock;
  api.LockService.getScriptLock = () => {
    assert.equal(state.locked, false);
    const lock = getLock();
    return { ...lock, tryLock() {
      f.wait?.();
      return lock.tryLock();
    } };
  };
  const rows = sheets.get('map_info').rows;
  function add(id, creatorId, groupId = '', extra = {}) {
    rows.push(pinRow({ id, updatedAt: version, ...extra }));
    if (creatorId) owners.rows.push([id, creatorId, groupId, String(owners.rows.length).padStart(64, 'f'), 'active']);
  }
  const post = (name, args) => api[name]({ ...f.session(), ...args });
  function unchanged(fn, expectedCode) {
    const snapshot = () => JSON.stringify([Array.from(sheets, ([k, v]) => [k, v.rows]),
      h.audit.events, h.audit.drive, [...h.files.values()].map(f => f.name)]);
    const before = snapshot();
    if (expectedCode) {
      const writes = h.audit.sheetWrites;
      const result = fn();
      assert.equal(result.ok, false);
      assert.equal(result.errorCode, expectedCode);
      assert.equal(result.retryable, false);
      assert.equal(h.audit.sheetWrites, writes);
    } else assert.throws(fn, denied);
    assert.ok(snapshot() === before, 'no sheet or Drive changes');
    assert.equal(state.locked, false);
  }
  return Object.assign(f, { h, rows, owners: owners.rows, add, post, unchanged });
}
const draft = () => ({ title: 'New', requestId: randomUUID(), color: '#e53935' });
const move = { id: 'mine', lat: 0, lng: 1, expectedUpdatedAt: version };
const imported = { ...draft(), icon: 'default', tags: [], links: [], jobId: 'test', itemId: 'one', idempotencyKey: 'test:one' };
const photo = { ...imported, base64: 'data:image/jpeg;base64,/9j/', filename: 'sample.jpg' };
const attach = { operationMode: 'attach-existing-pin', targetPinId: 'mine', expectedUpdatedAt: version };

test('only explicit editing sessions get permissions, never roster fields', () => {
  const f = setup();
  f.add('mine', 'b', 'former');
  f.add('group', 'c', 'g');
  f.add('other', 'c', 'former');
  f.add('old');
  assert.ok(f.api.getMapData().every(p => !('permissions' in p)));
  assert.throws(() => f.api.getMapData({ __editToken: '' }), denied);
  const pins = f.post('getMapData');
  assert.deepEqual(plain(pins.map(p => p.permissions)), [true, true, false, false].map(permissions));
  assert.doesNotMatch(JSON.stringify(pins), /creatorId|groupId|memberId|requestHash|@/);
  f.roster.groups[0].scope = 'all';
  assert.deepEqual(plain(f.post('getMapData').map(p => p.permissions)), [true, true, true, false].map(permissions));
  f.state.active = address('peer');
  assert.equal(f.post('getMapData')[0].permissions.canEdit, false);
  for (const role of [admin, installer]) {
    f.state.active = role;
    assert.ok(f.post('getMapData').every(p => p.permissions.canEdit));
  }
});

test('new pin and copy bind the caller and original group, retries never transfer ownership', () => {
  const f = setup();
  f.sheets.delete('pin_owners');
  const input = { ...draft(), creatorId: 'a', groupId: 'forged', id: 'mine' };
  const saved = f.post('saveMapData', input);
  assert.equal(saved.ok, true);
  assert.notEqual(saved.id, 'mine');
  assert.equal(f.rows[1].length, 16);
  assert.deepEqual(plain(saved.pin.permissions), permissions(true));
  assert.equal(f.post('saveMapData', input).id, saved.id);
  const copy = { sourcePinId: saved.id, expectedUpdatedAt: '', requestId: randomUUID() };
  const id = f.post('duplicatePin', copy).pin.id;
  assert.notEqual(id, saved.id);
  assert.equal(f.post('duplicatePin', copy).pin.id, id);
  assert.equal(f.rows.length, 3);
  const owners = f.sheets.get('pin_owners').rows;
  assert.deepEqual(plain(owners.slice(1).map(row => row.slice(0, 3))), [[saved.id,'b','g'],[id,'b','g']]);
  f.roster.members[1].groupId = '';
  assert.equal(f.post('saveMapData', input).id, saved.id);
  assert.equal(owners[1][2], 'g');
  f.state.active = admin;
  f.unchanged(() => f.post('saveMapData', input));
});

test('ownership write lost after append can be retried with one server issued ID', () => {
  const f = setup();
  const sheet = f.sheets.get('pin_owners');
  const get = sheet.getRange;
  sheet.getRange = (...args) => {
    const range = get(...args);
    if (args[1] === 5) range.setValue = () => { throw new Error('interrupted'); };
    return range;
  };
  const data = draft();
  assert.equal(f.post('saveMapData', data).ok, false);
  assert.equal(f.rows.length, 2);
  assert.equal(f.post('getMapData')[0].permissions.canEdit, false);
  sheet.getRange = get;
  const result = f.post('saveMapData', data);
  assert.equal(result.id, f.rows[1][8]);
  assert.equal(f.rows.length, 2);
  assert.equal(result.pin.permissions.canEdit, true);
});

test('editor cannot change missing, ambiguous, other or stale permissions', () => {
  for (const type of ['old', 'duplicate', 'duplicate-owner', 'foreign', 'stopped', 'moved']) {
    const f = setup();
    f.add('mine', type === 'old' ? '' : type === 'foreign' ? 'c' : 'b');
    if (type === 'duplicate') f.add('mine');
    if (type === 'duplicate-owner') f.owners.push(f.owners[1].slice());
    if (type === 'stopped') f.wait = () => { f.roster.members[1].enabled = false; };
    if (type === 'moved') f.wait = () => { f.roster.members[1].groupId = ''; };
    f.unchanged(() => f.post('movePin', { ...move, actor: { role: 'owner' }, creatorId: 'b' }));
  }
});

test('single and bulk operations authorize every row and version before writing', () => {
  const f = setup();
  f.add('mine', 'b');
  f.add('theirs', 'c');
  const ids = ['mine', 'theirs'];
  const versions = ids.map(id => ({ id, expectedUpdatedAt: version }));
  const mixed = { ids, versions, status: 'done', pins: versions, expectedFileIds: { mine: '', theirs: '' } };
  for (const op of ['bulkUpdatePinStatus','bulkUpdatePinMetadata','bulkUnplacePins','bulkDeletePins']) {
    f.unchanged(() => f.post(op, mixed));
  }
  f.owners[2][2] = 'g';
  const stale = { ...versions[1], expectedUpdatedAt: '' };
  for (const op of ['bulkUnplacePins', 'bulkDeletePins']) {
    const before = f.h.audit.sheetWrites;
    const pins = [versions[0], stale];
    assert.equal(f.post(op, { ...mixed, pins, versions: pins }).ok, false);
    assert.equal(f.h.audit.sheetWrites, before);
  }
  assert.equal(f.post('bulkUpdatePinStatus', mixed).updatedCount, 2);
  assert.equal(f.post('movePin', { ...move, expectedUpdatedAt: f.rows[1][13] }).ok, true);
});

test('route, journey and shared media prevent deletion, cleanup requires management', () => {
  for (const type of ['route', 'journey', 'file', 'audio', 'none']) {
    const f = setup();
    const extra = type === 'file' ? { fileId: 'shared_photo_12345' } : type === 'audio' ? { audioId: 'shared_audio_12345' } : {};
    f.add('mine', 'b', '', extra);
    f.add('other', 'c', '', extra);
    if (type === 'route') f.sheets.get('route_pins').rows.push(['r', 'mine']);
    if (type === 'journey') f.sheets.set('journey_stops', f.h.makeSheet('journey_stops', [[], ['j', 1, 1, '"mine"']]));
    const args = { ...move, expectedFileIds: { mine: extra.fileId || '' } };
    assert.equal(f.post('getMapData')[0].permissions.canDelete, type === 'none');
    if (type === 'none') assert.equal(f.post('deletePin', args).ok, true);
    else f.unchanged(() => f.post('deletePin', args));
    f.unchanged(() => f.post('bulkDeletePins', { cleanupOnly: true, ids: ['mine'] }));
    f.unchanged(() => f.post('resumePinCleanup', { ids: ['mine'] }));
  }
});

test('only managers import new rows, including media, with durable owner and replay', () => {
  for (const [name, args] of [['saveImportPinItem', imported], ['saveImportAudioItem', audioPayload({ __editToken: undefined })],
    ['saveImportPhotoItem', photo]]) {
    const f = setup();
    const payload = { ...args };
    delete payload.__editToken;
    f.unchanged(() => f.post(name, payload));
    f.state.active = admin;
    const result = f.post(name, payload);
    assert.equal(result.ok, true, name + ' ' + result.errorCode);
    assert.equal(result.pin.folderUrl, '');
    assert.equal(result.pin.permissions.canEdit, true);
    assert.equal(f.post(name, payload).pin.id, result.pin.id);
    assert.equal(f.rows.length, 2);
    assert.deepEqual(plain(f.owners[1].slice(0, 3)), [result.pin.id, 'a', '']);
    f.state.active = installer;
    f.unchanged(() => f.post(name, payload));
  }
});

test('media rejects arbitrary files, foreign pins and lock-time suspension before preparation', () => {
  const f = setup();
  f.add('mine','b');
  f.add('other','c');
  for (const [name, args] of [['saveImportPhotoItem', photo], ['saveImportAudioItem', audioPayload()]]) {
    const payload = { ...args, ...attach };
    delete payload.__editToken;
    for (const fields of [{ targetPinId: 'other' }, { sourceDriveFileId: 'forged_file_12345' }, { targetFolderId: 'x' }]) {
      f.unchanged(() => f.post(name, { ...payload, ...fields }));
    }
    f.wait = () => { f.roster.groups[0].enabled = false; };
    f.unchanged(() => f.post(name, payload));
    f.roster.groups[0].enabled = true;
    delete f.wait;
  }
  f.unchanged(() => f.post('removePinAudio', { pinId: 'other', expectedUpdatedAt: version }));
});

test('editor attaches, plays, replaces and removes local audio without nested locks', () => {
  const f = setup();
  f.add('mine', 'b');
  const data = audioPayload(attach);
  delete data.__editToken;
  const first = f.post('saveImportAudioItem', data);
  assert.equal(first.ok, true, first.errorCode);
  assert.equal(f.post('saveImportAudioItem', data).deduplicated, true);
  assert.equal(f.post('getPinAudioData', { pinId: 'mine' }).ok, true);
  const replaced = f.post('saveImportAudioItem', { ...data, itemId: 'two', idempotencyKey: data.jobId + ':two',
    expectedUpdatedAt: first.pin.updatedAt, operationMode: 'replace-existing-audio' });
  assert.equal(replaced.ok, true);
  assert.equal(f.post('removePinAudio', { pinId: 'mine', expectedUpdatedAt: replaced.pin.updatedAt }).ok, true);
  assert.equal(f.rows[1][15], '');
  assert.equal(f.h.audit.drive.trashes, 2);
});

test('photo attach and title sync are confined to a single authorized, managed file', () => {
  const f = setup();
  f.add('mine', 'b');
  f.sheets.get('config').rows.push(['RENAME_FILE_WITH_TITLE','true']);
  const request = { ...photo, ...attach };
  const first = f.post('saveImportPhotoItem', request);
  assert.equal(first.ok, true);
  assert.equal(first.pin.folderUrl, '');
  assert.equal(f.post('saveImportPhotoItem', request).deduplicated, true);
  assert.equal(f.h.audit.drive.creates, 1);
  const fileId = first.pin.fileId;
  const file = f.h.files.get(fileId);
  assert.equal(f.post('getPinPhotoData', { pinId: 'mine' }).ok, true);
  f.unchanged(() => f.post('getPinPhotoData', { pinId: 'mine', fileId: 'arbitrary' }));
  f.unchanged(() => f.post('getPinAudioData', { pinId: 'mine', folderId: 'arbitrary' }));
  const edited = f.post('updatePinDetails', { id: 'mine', title: 'safe', expectedUpdatedAt: first.pin.updatedAt });
  assert.equal(edited.ok, true);
  assert.equal(file.name, 'safe.jpg');
  f.add('other', 'c', '', { fileId });
  const result = f.post('updatePinDetails', { id: 'mine', title: 'private', expectedUpdatedAt: edited.updatedAt });
  assert.equal(result.ok, true);
  assert.equal(file.name, 'safe.jpg');
  assert.equal(f.h.audit.drive.moves, 0);
  f.state.active = admin;
  f.unchanged(() => f.post('saveImportPhotoItem', request));
});

test('a recovered temporary photo cannot adopt or publish a different pin’s file', () => {
  const f = setup();
  f.add('mine','b');
  const hash = f.api.sha256Hex_(photo.idempotencyKey);
  const fileId = 'unrelated_photo_12345';
  f.add('other','c','',{ fileId });
  f.h.addFile(fileId, f.api.importPhotoAttachTempFileName_(hash), 'image/jpeg', [255,216,255], [f.h.photosFolder.id]);
  f.unchanged(() => f.post('saveImportPhotoItem', { ...photo, ...attach }));
});

test('deleted IDs do not recover edit rights if old rows reappear, or permit replay', () => {
  const f = setup();
  const data = draft();
  const saved = f.post('saveMapData', data);
  const row = f.rows[1];
  assert.equal(f.post('deletePin', { id: saved.id, expectedUpdatedAt: '', expectedFileIds: { [saved.id]: '' } }).ok, true);
  f.unchanged(() => f.post('saveMapData', data));
  f.rows.push(row);
  assert.equal(f.post('getMapData')[0].permissions.canEdit, false);
  f.unchanged(() => f.post('saveMapData', data));
});

test('owner or admin may change old pins, students may not mutate another pin via any single RPC', () => {
  const f = setup();
  f.add('mine', 'c');
  f.add('old');
  f.unchanged(() => f.post('duplicatePin', { sourcePinId: 'mine', requestId: randomUUID(), expectedUpdatedAt: version }));
  f.unchanged(() => f.post('updatePinDetails', { ...move, title: 'changed' }));
  f.unchanged(() => f.post('unplacePin', move));
  f.unchanged(() => f.post('deletePin', { ...move, expectedFileIds: { mine: '' } }));
  f.state.active = admin;
  assert.equal(f.post('updatePinDetails', { id: 'old', title: 'changed', expectedUpdatedAt: version }).ok, true);
  f.state.active = installer;
  assert.equal(f.post('unplacePin', { ...move, id: 'old', expectedUpdatedAt: f.rows[2][13] }).ok, true);
});

test('duplicate or empty bulk selection never changes the permitted subset', () => {
  const f = setup();
  f.add('mine','b');
  for (const ids of [['mine','mine'], ['mine','']]) {
    f.unchanged(() => f.post('bulkUpdatePinMetadata', { ids, versions: [move], status: 'done' }));
  }
});

test('valid student photo append fails closed before receipt if folders are unprepared', () => {
  const f = setup();
  f.add('mine','b');
  f.h.photosFolder.trashed = true;
  const result = f.post('saveImportPhotoItem', { ...photo, ...attach });
  assert.equal(result.ok, false);
  assert.equal(f.h.audit.events.length, 0);
  assert.equal(f.h.audit.drive.moves, 0);
});

test('a mismatched audio receipt cannot be used for cleanup by an editor', () => {
  const f = setup();
  f.add('mine', 'b');
  const data = audioPayload(attach);
  delete data.__editToken;
  const saved = f.post('saveImportAudioItem', data);
  f.h.receipt()[7] = 'another';
  f.unchanged(() => f.post('removePinAudio', { pinId: 'mine', expectedUpdatedAt: saved.pin.updatedAt }));
  f.unchanged(() => f.post('deletePin', { id: 'mine', expectedUpdatedAt: saved.pin.updatedAt, expectedFileIds: { mine: '' } }));
});

test('member inbox read rejection cannot trigger preparation or legacy file migration', () => {
  const f = setup(installer);
  f.h.photosFolder.trashed = true;
  const result = f.post('readDrivePhotoImportFile', { fileId: 'not_in_inbox_123456' });
  assert.equal(result.ok, false);
  assert.equal(f.h.audit.events.length, 0);
});

test('ambiguous ownership masks editing without hiding ordinary map data', () => {
  const f = setup();
  f.add('mine', 'b');
  f.owners.push(f.owners[1].slice());
  assert.deepEqual(plain(f.post('getMapData')[0].permissions), permissions(false));
  f.unchanged(() => f.post('movePin', move));
});

test('an incomplete owner reservation before receipt creation retains its stable ID', () => {
  const f = setup();
  const history = f.sheets.get('import_receipts');
  const append = history.appendRow;
  history.appendRow = () => { throw new Error('interrupted'); };
  const data = draft();
  assert.equal(f.post('saveMapData', data).ok, false);
  assert.equal(f.rows.length, 1);
  assert.equal(f.owners[1][4], 'pending');
  const id = f.owners[1][0];
  history.appendRow = append;
  f.state.active = admin;
  f.unchanged(() => f.post('saveMapData', data));
  f.state.active = other;
  assert.equal(f.post('saveMapData', data).id, id);
  assert.equal(f.owners.length, 2);
});

test('legacy import cannot continue after losing its session while waiting for the receipt lock', () => {
  const { api, sheets, cache } = require('./access-harness').fixture();
  const config = sheets.get('config');
  const payload = { ...imported, __editToken: 'test-session' };
  cache.set(api.getEditTokenCacheKey_(payload.__editToken), '1');
  assert.ok(config.getLastRow() > 1);
  api.SpreadsheetApp.flush = () => {};
  api.LockService.getScriptLock = () => ({ tryLock() { cache.clear(); return true; }, releaseLock() {} });
  assert.throws(() => api.saveImportPinItem(payload), denied);
  assert.equal(sheets.get('import_receipts').getLastRow(), 1);
});

test('members folder navigation stays inside the configured media tree even for the owner', () => {
  const f = setup(installer);
  f.unchanged(() => f.post('navigateToFolder', { folderId: 'foreign_folder_12345' }));
  assert.equal(f.post('navigateToFolder', { folderId: f.h.originalPhotosFolder.id }).folderId, f.h.originalPhotosFolder.id);
});

test('member bulk delete, single delete and cleanup work only after whole-selection checks', () => {
  const f = setup();
  f.add('mine','b');
  f.add('team','c','g');
  const ids = ['mine','team'];
  const data = { ids, expectedFileIds: { mine: '', team: '' }, versions: ids.map(id => ({ id, expectedUpdatedAt: version })) };
  f.wait = () => { f.roster.groups[0].enabled = false; };
  f.unchanged(() => f.post('bulkDeletePins', data));
  delete f.wait;
  f.roster.groups[0].enabled = true;
  assert.equal(f.post('bulkDeletePins', data).deletedCount, 2);
  assert.equal(f.rows.length, 1);
  assert.ok(f.owners.slice(1).every(row => row[4] === 'deleted'));
  f.state.active = admin;
  assert.equal(f.post('resumePinCleanup', { allPending: true }).ok, true);
  assert.equal(f.post('bulkDeletePins', { ids, cleanupOnly: true }).ok, true);
});

test('retries after media creation cannot revive a deleted import', () => {
  const f = setup(admin);
  const saved = f.post('saveImportPhotoItem', photo);
  assert.equal(saved.ok, true);
  const { id, updatedAt, fileId } = saved.pin;
  assert.equal(f.post('deletePin', { id, expectedUpdatedAt: updatedAt, expectedFileIds: { [id]: fileId } }).ok, true);
  assert.equal(f.h.audit.drive.trashes, 1);
  f.unchanged(() => f.post('saveImportPhotoItem', photo));
});

test('member creation and copy reject missing request IDs and stale versions', () => {
  const f = setup();
  f.add('mine','b');
  f.unchanged(() => f.post('saveMapData', { title: 'missing' }));
  f.unchanged(() => f.post('duplicatePin', { sourcePinId: 'mine', expectedUpdatedAt: version }));
  assert.equal(f.post('duplicatePin', { sourcePinId: 'mine', requestId: randomUUID(), expectedUpdatedAt: '' }).ok, false);
  assert.equal(f.h.audit.sheetWrites, 0);
});

test('an ID reused with a different duplication source must not create a second pin', () => {
  const f = setup();
  f.add('mine','b');
  f.add('second','b');
  const args = { requestId: randomUUID(), sourcePinId: 'mine', expectedUpdatedAt: version };
  assert.equal(f.post('duplicatePin', args).ok, true);
  assert.equal(f.post('duplicatePin', { ...args, sourcePinId: 'second' }).ok, false);
  assert.equal(f.rows.length, 4);
});

test('new owner records can exceed the default sheet row limit', () => {
  const f = setup();
  const sheet = f.sheets.get('pin_owners');
  const get = sheet.getRange;
  let limit = sheet.getLastRow();
  sheet.getMaxRows = () => limit;
  sheet.insertRowsAfter = (n, extra) => { assert.equal(n, limit); limit += extra; };
  sheet.getRange = (n,...rest) => {
    if (n > limit) throw new Error('out of range');
    return get(n,...rest);
  };
  assert.equal(f.post('saveMapData', draft()).ok, true);
});

test('interrupted audio replacement can resume only its own verified cleanup', () => {
  const f = setup();
  f.add('mine','b');
  const input = audioPayload(attach);
  delete input.__editToken;
  const first = f.post('saveImportAudioItem', input);
  const old = f.h.files.get(f.rows[1][15]);
  const trash = old.setTrashed;
  old.setTrashed = () => { throw new Error('transient'); };
  const replacement = { ...input, itemId: 'two', idempotencyKey: input.jobId + ':two',
    operationMode: 'replace-existing-audio', expectedUpdatedAt: first.pin.updatedAt };
  assert.equal(f.post('saveImportAudioItem', replacement).cleanupRequired, true);
  old.setTrashed = trash;
  const history = f.sheets.get('import_receipts').rows;
  const current = history[2];
  const foreign = f.h.addFile('unrelated_audio_12345', 'another.mp3', 'audio/mpeg', [1], [f.h.audioFolder.id]);
  current[20] = foreign.id;
  f.unchanged(() => f.post('saveImportAudioItem', replacement));
  current[20] = old.id;
  const resumed = f.post('saveImportAudioItem', replacement);
  assert.equal(resumed.ok, true);
  assert.equal(resumed.cleanupRequired, false);
  assert.equal(f.h.audit.drive.creates, 2);
  assert.equal(old.trashed, true);
  assert.equal(foreign.trashed, false);
});

test('an interrupted photo receipt never grants a second pin access to an existing managed photo', () => {
  const f = setup();
  f.add('mine','b');
  const input = { ...photo, ...attach };
  const first = f.post('saveImportPhotoItem', input);
  const fileId = first.pin.fileId;
  f.rows[1][6] = f.rows[1][7] = '';
  f.rows[1][13] = version;
  f.add('another','c','',{ fileId });
  f.h.receipt()[4] = 'failed';
  f.unchanged(() => f.post('saveImportPhotoItem', input));
});

test('a student cannot turn a stale removal journal into deletion of an arbitrary audio file', () => {
  const f = setup();
  f.add('mine','b');
  const input = audioPayload(attach);
  delete input.__editToken;
  const saved = f.post('saveImportAudioItem', input);
  const remove = { pinId: 'mine', expectedUpdatedAt: saved.pin.updatedAt };
  assert.equal(f.post('removePinAudio', remove).ok, true);
  const foreign = f.h.addFile('unrelated_audio_12345', 'another.mp3', 'audio/mpeg', [1], [f.h.audioFolder.id]);
  const journal = f.sheets.get('import_receipts').rows[2];
  journal[4] = 'cleanup_pending';
  journal[20] = foreign.id;
  f.unchanged(() => f.post('removePinAudio', remove));
});

test('a lost receipt completion never exposes active ownership before verification', () => {
  const f = setup();
  const sheet = f.sheets.get('import_receipts');
  const get = sheet.getRange;
  sheet.getRange = (...args) => {
    const range = get(...args);
    if (args[1] === 5) range.setValue = () => range;
    return range;
  };
  const input = draft();
  assert.equal(f.post('saveMapData', input).ok, false);
  assert.equal(f.owners[1][4], 'pending');
  sheet.getRange = get;
  assert.equal(f.post('saveMapData', input).id, f.rows[1][8]);
  assert.equal(f.rows.length, 2);
  assert.equal(f.owners[1][4], 'active');
});

test('editor preview accepts a scalar pin ID only, not a coerced list', () => {
  const f = setup();
  f.add('mine','b');
  assert.equal(f.post('saveImportPhotoItem', { ...photo, ...attach }).ok, true);
  f.unchanged(() => f.post('getPinPhotoData', { pinId: ['mine'] }));
});

test('member import cannot leave an ownership reservation on a temporary audio collision', () => {
  const f = setup(admin);
  const data = audioPayload();
  delete data.__editToken;
  const hash = f.api.sha256Hex_(data.idempotencyKey);
  f.h.addFile('existing_audio_12345', f.api.importAudioTempFileName_(hash), 'audio/mpeg', [1], [f.h.audioFolder.id]);
  f.unchanged(() => f.post('saveImportAudioItem', data));
});

for (const failure of ['busy', 'moved', 'rename', 'expired', 'newer', 'config']) {
  test('saved metadata survives photo sync failure: ' + failure, () => {
    const f = setup();
    f.add('mine', 'b');
    f.sheets.get('config').rows.push(['RENAME_FILE_WITH_TITLE','true']);
    const { pin } = f.post('saveImportPhotoItem', { ...photo, ...attach });
    const file = f.h.files.get(pin.fileId);
    const original = file.name;
    const edit = () => f.post('updatePinDetails', { id: pin.id, title: 'changed', expectedUpdatedAt: pin.updatedAt });
    f.state.busy = true;
    assert.equal(edit().errorCode, 'SPREADSHEET_MUTATION_BUSY');
    assert.equal(f.rows[1][13], pin.updatedAt);
    f.state.busy = false;
    let locks = 0;
    f.wait = () => {
      if (++locks !== 2) return;
      if (failure === 'busy') f.state.busy = true;
      if (failure === 'moved') file.parentIds = [f.h.rootId];
      if (failure === 'expired') f.roster.groups[0].enabled = false;
      if (failure === 'newer') f.rows[1][13] = 'newer';
    };
    const fail = () => { throw Error('synthetic-failure'); };
    if (failure === 'rename') file.setName = fail;
    if (failure === 'config') f.api.getRenameFileWithTitle_ = fail;
    const result = edit();
    assert.equal(result.ok, true);
    assert.equal(result.photoNameSyncIncomplete, true);
    assert.equal(!!result.accessExpired, failure === 'expired');
    assert.notEqual(result.updatedAt, pin.updatedAt);
    assert.equal(f.rows[1][1], 'changed');
    if (failure !== 'newer') assert.equal(result.updatedAt, f.rows[1][13]);
    assert.equal(file.name, original);
    assert.equal(f.state.locked, false);
    assert.doesNotMatch(JSON.stringify(result), /synthetic-failure/);
  });
}

function interruptedDrivePhoto(stage = 'create', attaching = false, eventAt = '') {
  const f = setup(installer);
  const { h } = f;
  const source = h.addFile('fixture_source_12345', 'photo.jpg', 'image/jpeg', [255,216,255], [h.rootId]);
  const original = { ...photo, sourceDriveFileId: source.id, eventAt };
  if (attaching) {
    f.add('mine', 'b');
    Object.assign(original, attach);
  }
  const retry = { ...original, jobId: 'again', itemId: 'new', idempotencyKey: 'again:new' };
  const save = item => f.post('saveImportPhotoItem', item);
  const create = h.photosFolder.createFile;
  const fail = () => { throw Error('synthetic-failure'); };
  h.photosFolder.createFile = blob => {
    if (stage === 'create') fail();
    const file = create(blob);
    if (stage === 'rename') {
      const setName = file.setName;
      file.setName = () => { file.setName = setName; fail(); };
    }
    return file;
  };
  if (stage === 'completion') h.setFailReceiptState('completed');
  assert.equal(save(original).errorCode, {
    create: attaching ? 'PIN_PHOTO_ATTACH_FILE_CREATE_FAILED' : 'DRIVE_MANAGED_COPY_CREATE_FAILED',
    rename: 'DRIVE_MANAGED_COPY_FINALIZE_FAILED',
    completion: 'IMPORT_ITEM_SAVE_FAILED'
  }[stage]);
  h.photosFolder.createFile = create;
  assert.equal(h.receipt()[4], 'failed');
  assert.equal(f.owners[1][4], attaching ? 'active' : 'pending');
  return Object.assign(f, { source, save, original, retry });
}

for (const stage of ['create', 'rename', 'completion']) {
  test('Drive photo retry with fresh IDs resumes the original pending creation after ' + stage, () => {
    const { h, owners, rows, save, original, retry, source, sheets } = interruptedDrivePhoto(stage);
    const id = owners[1][0];
    const copyId = h.receipt()[10];
    const result = save(retry);
    assert.equal(result.ok, true);
    assert.equal(result.pin.id, id);
    if (copyId) assert.equal(result.pin.fileId, copyId);
    assert.notEqual(result.pin.fileId, source.id);
    assert.equal(save(original).deduplicated, true);
    assert.equal(save(retry).errorCode, 'DRIVE_SOURCE_ALREADY_LINKED');
    assert.equal(h.receipt()[4], 'completed');
    assert.equal(sheets.get('import_receipts').getLastRow(), 2);
    assert.equal(owners.length, 2);
    assert.equal(owners[1][4], 'active');
    assert.equal(rows.length, 2);
    assert.equal(h.audit.drive.creates, 1);
    assert.equal(h.audit.drive.shares, 1);
    assert.equal(h.audit.drive.moves, 1);
    assert.equal(source.trashed, false);
    assert.equal(source.name, 'photo.jpg');
    assert.equal(source.getSharingAccess(), 'PRIVATE');
  });
}

for (const stage of ['create', 'rename', 'completion']) {
  test('fresh Drive attachment resumes only the original receipt after ' + stage, () => {
    const { h, owners, rows, save, original, retry, source, sheets } = interruptedDrivePhoto(stage, true);
    const key = h.receipt().slice(0, 4);
    const owner = owners[1].slice();
    const result = save(retry);
    assert.equal(result.ok, true);
    assert.equal(result.pin.id, 'mine');
    assert.notEqual(result.pin.fileId, source.id);
    assert.equal(save(original).deduplicated, true);
    assert.equal(save(retry).errorCode, 'DRIVE_SOURCE_ALREADY_LINKED');
    assert.deepEqual(h.receipt().slice(0, 4), key);
    assert.equal(h.receipt()[4], 'completed');
    assert.equal(sheets.get('import_receipts').getLastRow(), 2);
    assert.equal(rows.length, 2);
    assert.deepEqual(owners.slice(1), [owner]);
    assert.equal(h.audit.drive.creates, 1);
    assert.equal(h.audit.drive.shares, 1);
    assert.equal(h.audit.drive.moves, 1);
    assert.equal(source.trashed, false);
    assert.equal(source.getSharingAccess(), 'PRIVATE');
  });
}

test('fresh Drive retries reject changes to the title or JPEG and keep the original retry usable', () => {
  for (const change of [{ title: 'Changed' }, { base64: 'data:image/jpeg;base64,/9j/AA==' }]) {
    const f = interruptedDrivePhoto();
    const before = f.h.audit.sheetWrites;
    const result = f.save({ ...f.retry, ...change });
    assert.equal(result.errorCode, 'IDEMPOTENCY_PAYLOAD_CONFLICT');
    assert.equal(result.retryable, false);
    assert.equal(f.h.audit.sheetWrites, before);
    assert.equal(f.h.audit.drive.creates, 0);
    assert.equal(f.save(f.original).ok, true);
  }
});

test('an edited appended row needs reconciliation before either Drive request can complete', () => {
  for (const column of [1, 7, 13, 15]) {
    const f = interruptedDrivePhoto('completion');
    f.rows[1][column] = 'changed';
    const writes = f.h.audit.sheetWrites;
    const drive = plain(f.h.audit.drive);
    for (const item of [f.retry, f.original]) {
      const result = f.save(item);
      assert.equal(result.errorCode, 'DRIVE_PHOTO_RECOVERY_REQUIRED');
      assert.equal(result.retryable, false);
    }
    assert.equal(f.h.audit.sheetWrites, writes);
    assert.deepEqual(f.h.audit.drive, drive);
    assert.equal(f.owners[1][4], 'pending');
    assert.equal(f.state.locked, false);
  }
});

test('fresh Drive attachments cannot cross actor, target, operation, version or stored evidence', () => {
  for (const mode of ['admin', 'pin', 'create', 'version', 'hash', 'bytes', 'copy', 'key', 'lease']) {
    const f = interruptedDrivePhoto('rename', true);
    const receipt = f.h.receipt();
    f.add('other', 'c');
    if (mode === 'admin') f.state.active = admin;
    if (mode === 'pin') f.retry.targetPinId = 'other';
    if (mode === 'create') delete f.retry.operationMode;
    if (mode === 'version') f.retry.expectedUpdatedAt = 'another';
    if (mode === 'hash') receipt[3] = 'altered';
    if (mode === 'bytes') f.h.files.get(receipt[10]).bytes.push(1);
    if (mode === 'copy') receipt[10] = f.source.id;
    if (mode === 'key') receipt[1] = 'changed';
    if (mode === 'lease') receipt[5] = 'incomplete';
    if (mode === 'version') f.unchanged(() => f.save(f.retry), 'DRIVE_PHOTO_RECOVERY_REQUIRED');
    else f.unchanged(() => f.save(f.retry));
  }
});

for (const mode of ['jpeg', 'updated']) {
  test('a fresh Drive attachment with a different ' + mode + ' value stops without expiring the session', () => {
    const f = interruptedDrivePhoto('create', true);
    if (mode === 'jpeg') f.retry.base64 = 'data:image/jpeg;base64,/9j/AA==';
    else f.retry.expectedUpdatedAt = f.rows[1][13] = '2026-02-01T00:00:00.000Z';
    f.unchanged(() => f.save(f.retry), 'DRIVE_PHOTO_RECOVERY_REQUIRED');
    if (mode === 'updated') {
      f.unchanged(() => f.save(f.original), 'PIN_PHOTO_ATTACH_CONFLICT');
    } else {
      assert.equal(f.save(f.original).ok, true);
      assert.equal(f.h.audit.drive.creates, 1);
    }
  });
}

test('a changed Drive attachment cannot mask a damaged record or reuse the original ID', () => {
  for (const column of [3, 8, 9, 17, 18, 19]) {
    const f = interruptedDrivePhoto('create', true);
    f.retry.base64 = 'data:image/jpeg;base64,/9j/AA==';
    f.h.receipt()[column] = 'altered';
    f.unchanged(() => f.save(f.retry));
  }
  const f = interruptedDrivePhoto('create', true);
  f.unchanged(() => f.save({ ...f.original, base64: 'data:image/jpeg;base64,/9j/AA==' }));
});

function pendingEvent(eventAt, seconds) {
  const f = interruptedDrivePhoto('completion', false, eventAt);
  f.book.getSpreadsheetTimeZone = () => 'Asia/Tokyo';
  f.api.Utilities.formatDate = (date, zone, format) => {
    assert.equal(zone, 'Asia/Tokyo');
    assert.equal(format, "yyyy-MM-dd'T'HH:mm:ss");
    return new Date(date.getTime() + 9 * 3600000).toISOString().slice(0, 19);
  };
  const SheetDate = vm.runInContext('Date', f.api);
  f.rows[1][12] = new SheetDate(Date.UTC(2026, 0, 27, 8, 20, seconds));
  return f;
}

for (const id of ['original', 'retry']) {
  test('an equivalent sheet Date resumes a pending Drive creation with ' + id + ' IDs', () => {
    for (const eventAt of ['2026-01-27T17:20:00', '2026-01-27T17:20']) {
      const f = pendingEvent(eventAt, 0);
      const date = f.rows[1][12];
      const result = f.save(f[id]);
      assert.equal(result.ok, true);
      assert.equal(result.deduplicated, true);
      assert.equal(result.pin.eventAt, '2026-01-27T17:20:00');
      assert.equal(result.pin.id, f.owners[1][0]);
      assert.equal(f.rows[1][12], date);
      assert.equal(f.rows.length, 2);
      assert.equal(f.h.audit.drive.creates, 1);
      assert.equal(f.h.audit.drive.moves, 1);
      assert.equal(f.h.receipt()[4], 'completed');
      assert.equal(f.owners[1][4], 'active');
      assert.equal(f.state.locked, false);
    }
  });
}

test('only a matching valid Date in the event column can reconcile a pending Drive pin', () => {
  for (const mode of ['second', 'invalid', 'blank', 'blank-invalid', 'empty-cell', 'text', 'formula', 'other']) {
    const f = pendingEvent(mode.startsWith('blank') ? '' : '2026-01-27T17:20:00', mode === 'second' ? 1 : 0);
    if (mode.endsWith('invalid')) f.rows[1][12].setTime(NaN);
    if (mode === 'empty-cell') f.rows[1][12] = '';
    if (mode === 'text') f.rows[1][12] = '2026-01-27T17:20:00 ';
    if (mode === 'other') f.rows[1][1] = 'changed';
    if (mode === 'formula') {
      const sheet = f.sheets.get('map_info');
      const getRange = sheet.getRange;
      sheet.getRange = (...args) => {
        const range = getRange(...args);
        const getFormulas = range.getFormulas;
        range.getFormulas = () => {
          const formulas = getFormulas();
          const row = formulas[2 - args[0]];
          if (row && 13 >= args[1] && 13 - args[1] < row.length) row[13 - args[1]] = '=NOW()';
          return formulas;
        };
        return range;
      };
    }
    for (const item of [f.original, f.retry]) f.unchanged(() => f.save(item), 'DRIVE_PHOTO_RECOVERY_REQUIRED');
    assert.equal(f.owners[1][4], 'pending');
  }
});

test('a busy Drive attachment waits and an updated empty target rejects the original version', () => {
  const f = interruptedDrivePhoto('create', true);
  const receipt = f.h.receipt();
  receipt[5] = 'busy';
  receipt[6] = new Date(Date.now() + 60000).toISOString();
  const writes = f.h.audit.sheetWrites;
  assert.equal(f.save(f.retry).errorCode, 'IMPORT_ITEM_IN_PROGRESS');
  receipt[6] = new Date(Date.now() - 60000).toISOString();
  f.rows[1][13] = 'updated';
  assert.equal(f.save(f.retry).errorCode, 'PIN_PHOTO_ATTACH_CONFLICT');
  assert.equal(f.h.audit.sheetWrites, writes);
  assert.equal(f.h.audit.drive.creates, 0);
});

test('Drive recovery never adopts a missing media kind or forged managed copy metadata', () => {
  for (const column of [11, 12, 17]) {
    const f = interruptedDrivePhoto('completion', true);
    const row = f.h.receipt();
    row[column] = column === 17 ? '' : 'changed';
    if (column === 11) f.rows[1][7] = row[column];
    f.unchanged(() => f.save(f.retry));
    f.unchanged(() => f.save(f.original));
  }
});

test('both Drive IDs wait for a live lease even when the pin row is already visible', () => {
  for (const attaching of [true, false]) {
    const f = interruptedDrivePhoto('completion', attaching);
    const row = f.h.receipt();
    row[4] = 'file_saved';
    row[5] = 'busy';
    row[6] = new Date(Date.now() + 60000).toISOString();
    const writes = f.h.audit.sheetWrites;
    for (const item of [f.retry, f.original]) assert.equal(f.save(item).errorCode, 'IMPORT_ITEM_IN_PROGRESS');
    assert.equal(f.h.audit.sheetWrites, writes);
    assert.equal(f.h.audit.drive.moves, 0);
    row[6] = new Date(Date.now() - 60000).toISOString();
    assert.equal(f.save(f.retry).deduplicated, true);
    assert.equal(f.h.audit.drive.moves, 1);
  }
});

test('Drive photo recovery rejects active leases and mismatched or ambiguous evidence', () => {
  for (const mode of ['admin', 'creator', 'missing', 'payload', 'pin', 'folder', 'active', 'ambiguous', 'protected', 'other', 'bytes']) {
    const f = interruptedDrivePhoto(['protected','other','bytes'].includes(mode) ? 'rename' : 'create');
    const receipt = f.h.receipt();
    if (mode === 'admin') f.state.active = admin;
    if (mode === 'creator') f.owners[1][1] = 'other';
    if (mode === 'missing') f.owners.pop();
    if (mode === 'payload') f.retry.title = 'different';
    if (mode === 'pin') f.add(receipt[7]);
    if (mode === 'folder') receipt[8] = f.h.rootId;
    if (mode === 'active') {
      receipt[5] = 'busy';
      receipt[6] = new Date(Date.now() + 60000).toISOString();
    }
    if (mode === 'ambiguous') f.sheets.get('import_receipts').rows.push([...receipt]);
    if (mode === 'protected') f.sheets.get('import_receipts').rows.push(
      receipt.map((v, i) => ({ 0:'another', 4:'completed', 7:'other', 10:'', 16:receipt[10] }[i] ?? v)));
    if (mode === 'other') f.add('other', 'c', '', { fileId: receipt[10] });
    if (mode === 'bytes') f.h.files.get(receipt[10]).bytes.push(4);
    const writes = f.h.audit.sheetWrites;
    const drive = plain(f.h.audit.drive);
    try {
      assert.equal(f.save(f.retry).ok, false, mode);
    } catch (error) {
      assert.match(error.message, denied, mode);
    }
    assert.equal(f.h.audit.sheetWrites, writes, mode);
    assert.deepEqual(f.h.audit.drive, drive, mode);
    assert.equal(f.state.locked, false);
  }
});

function deletion(ids, bulk) {
  const versions = ids.map(id => ({ id, expectedUpdatedAt: version }));
  return { expectedFileIds: Object.fromEntries(ids.map(id => [id, ''])),
    ...(bulk ? { ids, versions } : versions[0]) };
}

function linkedPins() {
  const f = setup(admin);
  f.add('mine', 'b');
  f.add('keep', 'c');
  f.add('old');
  const links = f.sheets.get('route_pins').rows;
  const routes = f.sheets.get('routes').rows;
  const cache = f.sheets.get('route_cache').rows;
  links.push(['r', 'mine', 1], ['r', 'keep', 2], ['r', 'old', 3], ['safe', 'keep', 1]);
  routes.push(['r', 'Route', '', '', false, 'mine', 'old'], ['safe', 'Keep', '', '', false, 'keep', ''],
    ['end', 'Endpoint only', '', '', false, 'keep', 'mine']);
  cache.push(['a', 'r'], ['b', 'safe'], ['c', 'end']);
  const resume = (data = { allPending: true }) => f.post('resumePinCleanup', data);
  return Object.assign(f, { links, routes, cache, resume });
}

function interruptDeletion(f, operation, data, stage) {
  const original = f.api[stage];
  f.api[stage] = () => { throw Error('synthetic-failure'); };
  assert.throws(() => f.post(operation, data), /synthetic-failure/);
  f.api[stage] = original;
  assert.equal(f.state.locked, false);
  assert.equal(f.rows.some(row => row[8] === 'mine'), false);
}

for (const bulk of [false, true]) {
  const operation = bulk ? 'bulkDeletePins' : 'deletePin';
  for (const stage of ['retirePinOwners_', 'invalidateRouteCacheForRoutes_', 'commitPreparedRoutePinDeletion_']) {
    test(operation + ' resumes media-free deletion after ' + stage, () => {
      const f = linkedPins();
      const data = deletion(bulk ? ['mine','old'] : ['mine'], bulk);
      interruptDeletion(f, operation, data, stage);
      assert.equal(f.resume({ ids:['unknown'] }).completedCount, 0);
      const result = f.resume();
      assert.equal(result.completedCount, bulk ? 2 : 1);
      assert.equal(result.deletedCount, 0);
      assert.equal(result.pendingCount, 0);
      assert.equal(f.owners[1][4], 'deleted');
      assert.equal(f.owners[2][4], 'active');
      assert.equal(f.owners.length, 3);
      assert.deepEqual(f.links.slice(1).map(row => row[1]).filter(Boolean), bulk ? ['keep','keep'] : ['keep','old','keep']);
      assert.deepEqual(f.routes.slice(1).map(row => row.slice(5,7)), [['', bulk ? '' : 'old'], ['keep',''], ['keep','']]);
      assert.deepEqual(f.cache.slice(1).map(row => row[1]).filter(Boolean), ['safe']);
      assert.equal(f.rows.length, bulk ? 2 : 3);
      const before = f.h.audit.sheetWrites;
      assert.equal(f.resume().completedCount, 0);
      assert.equal(f.h.audit.sheetWrites, before);
    });
  }

  test(operation + ' recognizes only the same authorized deletion as a reload conflict', () => {
    const f = setup();
    f.add('mine', 'b');
    f.add('other', 'c');
    if (bulk) f.add('team', 'c', 'g');
    const ids = bulk ? ['mine','team'] : ['mine'];
    const data = deletion(ids, bulk);
    assert.equal(f.post(operation, data).ok, true);
    const writes = f.h.audit.sheetWrites;
    const replay = f.post(operation, data);
    assert.equal(replay.ok, false);
    assert.equal(replay.errorCode, 'PIN_DELETE_CONFLICT');
    assert.equal(f.h.audit.sheetWrites, writes);
    for (const id of ['unknown', 'other']) f.unchanged(() => f.post(operation, deletion([id], bulk)));
    const stale = deletion(ids, bulk);
    (bulk ? stale.versions[0] : stale).expectedUpdatedAt = '';
    f.unchanged(() => f.post(operation, stale));
    f.unchanged(() => f.post(operation, { ...data, expectedFileIds: { ...data.expectedFileIds, mine:'fake' } }));
    f.state.active = address('peer');
    f.unchanged(() => f.post(operation, data));
    f.state.active = other;
    f.wait = () => { f.roster.groups[0].enabled = false; };
    f.unchanged(() => f.post(operation, data));
  });
}

test('cleanup skips reappeared pins and refuses changed or lost owner evidence', () => {
  for (const mode of ['live', 'changed', 'lost', 'altered']) {
    const f = linkedPins();
    const row = f.rows[1];
    interruptDeletion(f, 'deletePin', deletion(['mine'], false), 'retirePinOwners_');
    if (mode === 'live') f.rows.push(row);
    if (mode === 'changed') f.owners[1][1] = 'c';
    if (mode === 'lost') f.owners.splice(1,1);
    if (mode === 'altered') f.h.receipt()[3] = 'altered';
    const before = f.h.audit.sheetWrites;
    const result = f.resume();
    if (mode === 'live') {
      assert.equal(result.skippedCount, 1);
      assert.equal(result.completedCount, 0);
      assert.equal(f.rows.at(-1), row);
    } else assert.equal(result.ok, false);
    assert.equal(f.h.audit.sheetWrites, before);
    assert.equal(f.links[1][1], 'mine');
    assert.equal(f.state.locked, false);
  }
});

test('resuming partial bulk deletion leaves a failed live row and its route endpoint alone', () => {
  const f = linkedPins();
  const sheet = f.sheets.get('map_info');
  const remove = sheet.deleteRows;
  sheet.deleteRows = (at, count) => {
    if (at === 4) throw Error('synthetic-live');
    remove(at, count);
  };
  interruptDeletion(f, 'bulkDeletePins', deletion(['mine','old'], true), 'retirePinOwners_');
  const result = f.resume();
  assert.equal(result.completedCount, 1);
  assert.equal(result.skippedCount, 1);
  assert.equal(f.rows[2][8], 'old');
  assert.equal(f.routes[1][6], 'old');
  assert.ok(f.links.some(row => row[1] === 'old'));
  assert.equal(f.owners[1][4], 'deleted');
});

test('member cleanup recovers the owner and media together without trashing a shared file', () => {
  for (const shared of [true,false]) {
    const f = setup(admin);
    const { id, updatedAt, fileId } = f.post('saveImportPhotoItem', photo).pin;
    const retire = f.api.retirePinOwners_;
    f.api.retirePinOwners_ = () => { throw Error('synthetic-failure'); };
    assert.throws(() => f.post('deletePin', { id, expectedUpdatedAt: updatedAt,
      expectedFileIds: { [id]: fileId } }), /synthetic-failure/);
    f.api.retirePinOwners_ = retire;
    if (shared) f.add('keep', 'c', '', { fileId });
    assert.equal(f.post('resumePinCleanup', { allPending:true }).completedCount, 1);
    assert.equal(f.owners[1][4], 'deleted');
    assert.equal(f.h.files.get(fileId).trashed, !shared);
    assert.equal(f.post('resumePinCleanup', { allPending:true }).completedCount, 0);
    assert.equal(f.h.audit.drive.trashes, shared ? 0 : 1);
  }
});

test('cleanup never coerces target IDs or counts unknown IDs as finished', () => {
  const f = linkedPins();
  interruptDeletion(f, 'deletePin', deletion(['mine'], false), 'retirePinOwners_');
  const writes = f.h.audit.sheetWrites;
  assert.equal(f.resume({ ids:[['mine']] }).ok, false);
  assert.equal(f.post('bulkDeletePins', { ids:[['mine']], cleanupOnly:true }).ok, false);
  assert.equal(f.h.audit.sheetWrites, writes);
  const result = f.resume({ ids:['mine','unknown','keep'] });
  assert.equal(result.completedCount, 1);
  assert.equal(result.skippedCount, 2);
  assert.deepEqual(plain(result.failedIds), ['unknown','keep']);
  assert.equal(f.owners[2][4], 'active');
  assert.equal(f.rows[1][8], 'keep');
});

test('silent loss of delete evidence or follow-up writes cannot report completion', () => {
  for (const stage of ['reserve','pin_owners','routes','route_pins','route_cache','complete']) {
    const f = linkedPins();
    const target = f.sheets.get(['reserve','complete'].includes(stage) ? 'import_receipts' : stage);
    const get = target.getRange;
    target.getRange = (...args) => {
      const range = get(...args);
      if (stage !== 'complete' || args[1] === 5) range.setValues = () => range;
      return range;
    };
    const remove = () => f.post('deletePin', deletion(['mine'], false));
    assert.throws(remove, /missing pin cleanup journal|PIN_DELETE_CONFLICT/, stage);
    target.getRange = get;
    if (stage === 'reserve') {
      assert.equal(f.rows[1][8], 'mine');
      assert.equal(f.resume().completedCount, 0);
      assert.equal(remove().ok, true);
    } else assert.equal(f.resume().completedCount, 1);
    assert.equal(f.owners[1][4], 'deleted');
    assert.equal(f.routes[1][5], '');
    assert.equal(f.links.some(row => row[1] === 'mine'), false);
    assert.equal(f.state.locked, false);
  }
});

test('unconfirmed audio cleanup after a member deletion remains pending until ownership is verified', () => {
  const f = setup(admin);
  f.add('mine', 'b');
  const input = audioPayload(attach);
  delete input.__editToken;
  const { pin } = f.post('saveImportAudioItem', input);
  const audio = f.h.files.get(f.rows[1][15]);
  audio.parentIds = [f.h.rootId];
  const data = { id: 'mine', expectedFileIds: { mine:'' }, expectedUpdatedAt: pin.updatedAt };
  interruptDeletion(f, 'deletePin', data, 'retirePinOwners_');
  const resume = () => f.post('resumePinCleanup', { allPending:true });
  assert.equal(resume().pendingCount, 1);
  assert.equal(audio.trashed, false);
  assert.equal(f.owners[1][4], 'deleted');
  audio.parentIds = [f.h.audioFolder.id];
  assert.equal(resume().completedCount, 1);
  assert.equal(audio.trashed, true);
  assert.equal(f.h.audit.drive.trashes, 1);
});

test('a temporary copy that became a protected source cannot be shared on a fresh Drive retry', () => {
  const f = interruptedDrivePhoto();
  const receipt = f.h.receipt();
  const file = f.h.addFile('protected_fixture_12345', receipt[9], 'image/jpeg', [255,216,255], [f.h.photosFolder.id]);
  f.sheets.get('import_receipts').rows.push(receipt.map((v, i) =>
    ({ 0:'different', 4:'completed', 7:'other', 16:file.id }[i] ?? v)));
  f.unchanged(() => f.save(f.retry));
  assert.equal(file.trashed, false);
});

test('original Drive request cannot adopt a different pin at a pending ID', () => {
  for (const stage of ['create', 'rename']) {
    const f = interruptedDrivePhoto(stage);
    f.add(f.owners[1][0]);
    f.unchanged(() => f.save(f.original));
    assert.equal(f.owners[1][4], 'pending');
  }
});

test('inconsistent cleanup flags are never interpreted as a new member deletion', () => {
  const f = linkedPins();
  const writes = f.h.audit.sheetWrites;
  assert.equal(f.post('deletePin', { ...deletion(['mine'], false), cleanupOnly:true }).ok, false);
  assert.equal(f.post('bulkDeletePins', { ...deletion(['mine'], true), cleanupOnly:'true' }).ok, false);
  assert.equal(f.post('bulkDeletePins', { ...deletion(['mine'], true), allPending:true }).ok, false);
  assert.equal(f.h.audit.sheetWrites, writes);
  assert.equal(f.rows[1][8], 'mine');
});
