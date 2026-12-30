const test = require('node:test');
const assert = require('node:assert/strict');
const { randomUUID } = require('node:crypto');
const { fixture, other, membersFixture, address, installer } = require('./access-harness');

function fresh({ realRoster = false } = {}) {
  const f = fixture();
  f.sheets.clear();
  f.api.bindContainer_();
  f.api.SpreadsheetApp.flush = () => {};
  f.book.insertSheet = name => {
    const sheet = fixture().sheets.get('config');
    sheet.rows.length = 0;
    sheet.setColumnWidth = sheet.setFrozenRows = () => {};
    const range = sheet.getRange;
    sheet.getRange = (...args) => {
      const result = Object.assign(range(...args), { setNumberFormat() {} });
      if (name === 'members' && realRoster) {
        // Sheets consumes the leading apostrophe used to store literal text.
        const set = result.setValues;
        result.setValues = values => set(values.map(row => row.map(value =>
          typeof value === 'string' ? value.replace(/^'/, '') : value)));
      }
      return result;
    };
    f.sheets.set(name, sheet);
    return sheet;
  };
  const folderId = 'synthetic_folder';
  const folder = {
    getId: () => folderId, isTrashed: () => false, getAccess: () => 'owner',
    getSharingAccess: () => 'private', getEditors: () => [], getViewers: () => []
  };
  f.calls.created = 0;
  f.api.DriveApp = {
    Permission: { OWNER: 'owner', EDIT: 'edit' }, Access: { PRIVATE: 'private' },
    createFolder() { f.calls.created++; return folder; },
    getFolderById(id) { assert.equal(id, folderId); return folder; }
  };
  f.api.ScriptApp.getService = () => ({ getUrl: () => 'https://script.google.com/macros/s/synthetic/exec' });
  if (!realRoster) {
    f.api.createMemberRoster_ = ss => ss.insertSheet('members');
    f.api.readMemberRoster_ = () => ({ revision: 0, groups: [], members: [] });
  }
  const request = () => ({ name: 'Sample', requestId: randomUUID(), folderMode: 'auto', folderId: '',
    __editToken: f.api.issueEditTokenFromRequest_({}) });
  return { ...f, request, folder, folderId };
}

test('installer initializes only once with a verified roster and no legacy key', () => {
  const f = fresh();
  const input = f.request();
  assert.equal(typeof f.api.initializeMap, 'function');
  assert.equal(f.api.initializeMap(input).ok, true);
  assert.throws(() => f.api.initializeMap(input), /EDIT_ACCESS_DENIED/);
  assert.equal(f.calls.created, 1);
  assert.equal(f.api.readAccessContext_().mode, 'members');
  const config = Object.fromEntries(f.sheets.get('config').rows);
  assert.equal(config.EDIT_KEY, undefined);
  assert.equal(config.MAP_NAME, input.name);
  assert.match(config.WEB_APP_URL, /\/exec$/);
  assert.equal(f.state.locked, false);
});

test('web setup creates an empty roster, enrolls 35 editors and invalidates their tabs on group pause', () => {
  const { api, request, state, calls } = fresh({ realRoster: true });
  const session = () => ({ __editToken: api.issueEditTokenFromRequest_({}) });
  const apply = (revision, changes) =>
    api.applyMemberChanges({ ...session(), revision, requestId: randomUUID(), changes });

  assert.equal(api.initializeMap(request()).ok, true);
  assert.equal(calls.created, 1);
  assert.deepEqual(structuredClone(api.listMembers(session())), { revision: 0, groups: [], members: [] });
  assert.equal(apply(0, [{ type: 'createGroup', name: 'Group A', scope: 'self' }]).revision, 1);
  const { groupId } = api.listMembers(session()).groups[0];
  const editors = Array.from({ length: 35 }, (_, i) => address('editor' + i));
  const text = [...editors, editors[0], editors[1], 'invalid'].join('\n');
  const preview = api.previewMembers({ ...session(), text, role: 'editor', groupId });
  assert.equal(preview.revision, 1);
  assert.deepEqual(structuredClone(preview.counts),
    { add: 35, existing: 0, duplicate: 2, invalid: 1, changeRequired: 0 });
  const changes = preview.rows.filter(row => row.status === 'add')
    .map(row => ({ type: 'add', email: row.email, role: 'editor', groupId }));
  assert.equal(apply(preview.revision, changes).revision, 2);
  const { members } = api.listMembers(session());
  assert.equal(members.length, 35);
  assert.ok(editors.every(email => members.some(m => m.email === email && m.groupId === groupId && m.role === 'editor')));

  state.active = editors[0];
  const tab = session();
  assert.equal(api.getAppSettings(tab).permissions.canCreatePin, true);
  assert.throws(() => api.listMembers(tab), /EDIT_ACCESS_DENIED/);
  state.active = installer;
  assert.equal(apply(2, [{ type: 'updateGroup', groupId, enabled: false }]).revision, 3);
  assert.equal(api.listMembers(session()).groups[0].enabled, false);
  state.active = editors[0];
  assert.throws(() => api.getAppSettings(tab), /EDIT_ACCESS_DENIED/);
  assert.equal(session().__editToken, '');
  assert.equal(state.locked, false);
});

test('rechecks identity under lock, rejects copies, existing maps, history and unavailable parent', () => {
  for (const change of [
    f => { f.state.active = ''; }, f => { f.state.active = other; },
    f => { f.state.script = 'copy'; }, f => { f.state.effective = other; },
    f => f.book.insertSheet('import_receipts').appendRow(['broken']),
    f => { f.api.SpreadsheetApp.openById = () => { throw Error(); }; }
  ]) {
    const f = fresh();
    const input = f.request();
    const lock = f.api.LockService.getScriptLock();
    f.api.LockService.getScriptLock = () => ({ ...lock, tryLock() { change(f); return lock.tryLock(); } });
    assert.throws(() => f.api.initializeMap(input), /EDIT_ACCESS_DENIED/);
    assert.equal(f.calls.created, 0);
    assert.equal(f.state.locked, false);
    assert.doesNotThrow(() => f.api.doGet({}));
  }
  const f = membersFixture();
  assert.throws(() => f.api.initializeMap(f.session()), /EDIT_ACCESS_DENIED/);
});

test('refuses dev, missing adapter, corrupted empty receipt sheet or unwritable destination before changes', () => {
  for (const change of [
    f => { f.api.ScriptApp.getService = () => ({ getUrl: () => 'https://script.google.com/macros/s/synthetic/dev' }); },
    // Deleting the override would expose the VM's original roster reader.
    f => { f.api.readMemberRoster_ = undefined; },
    f => f.book.insertSheet('import_receipts'),
    f => { f.folder.getAccess = () => 'view'; }
  ]) {
    const f = fresh();
    change(f);
    assert.equal(f.api.initializeMap({ ...f.request(), folderMode: 'existing', folderId: f.folderId }).ok, false);
    assert.equal(f.entries.has('DTP_ACCESS_V1'), false);
    assert.equal(f.calls.created, 0);
  }
});

test('unknown folder outcome cannot create another folder even after reload', () => {
  const f = fresh();
  f.api.DriveApp.createFolder = () => { f.calls.created++; throw Error(); };
  assert.equal(f.api.initializeMap(f.request()).ok, false);
  assert.equal(f.api.initializeMap(f.request()).ok, false);
  assert.equal(f.calls.created, 1);
  assert.equal(f.sheets.size, 0);
});

test('reload reuses recorded folder only with matching inputs and empty sheets', () => {
  const f = fresh();
  f.folder.getSharingAccess = () => 'unknown';
  assert.equal(f.api.initializeMap(f.request()).ok, false);
  f.folder.getSharingAccess = () => 'private';
  assert.equal(f.api.initializeMap({ ...f.request(), name: 'changed' }).ok, false);
  assert.equal(f.api.initializeMap(f.request()).ok, true);
  assert.equal(f.calls.created, 1);
});

test('interruption in sheet creation requires private recovery and leaves original cells intact', () => {
  const f = fresh();
  f.api.createMemberRoster_ = () => { throw Error(); };
  assert.equal(f.api.initializeMap(f.request()).ok, false);
  const sheet = f.sheets.get('map_info');
  sheet.appendRow(['protected']);
  assert.equal(f.api.initializeMap(f.request()).ok, false);
  assert.equal(sheet.rows[1][0], 'protected');
  assert.equal(f.calls.created, 1);
});

test('existing writable destination is reused, and the setup hint is installer-only', () => {
  const f = fresh();
  const create = f.api.HtmlService.createTemplate;
  let setup;
  f.api.HtmlService.createTemplate = source => {
    setup = source.includes('window.__DTP_SETUP__ = true;');
    return create(source);
  };
  f.api.doGet({});
  assert.equal(setup, true);
  f.state.active = other;
  f.api.doGet({});
  assert.equal(setup, false);
  f.state.active = f.state.effective;
  f.folder.getAccess = () => 'edit';
  f.folder.getSharingAccess = () => 'existing';
  assert.equal(f.api.initializeMap({ ...f.request(), folderMode: 'existing', folderId: f.folderId }).ok, true);
  assert.equal(f.calls.created, 0);
  f.api.doGet({});
  assert.equal(setup, false);
});

test('a nonempty or advanced roster cannot become a completed installation', () => {
  for (const roster of [{ revision: 1, members: [], groups: [] }, { revision: 0, members: [{}], groups: [] }]) {
    const f = fresh();
    f.api.readMemberRoster_ = () => roster;
    assert.equal(f.api.initializeMap(f.request()).ok, false);
    assert.match(f.entries.get('DTP_ACCESS_V1'), /^initializing\//);
    assert.equal(f.api.initializeMap(f.request()).ok, false);
    assert.equal(f.calls.created, 1);
  }
});

const setupKey = 'DTP_WEB_SETUP_V1';
const setupDenied = /SETUP_RECOVERY_UNAVAILABLE/;
function interrupted(stage) {
  const f = fresh({ realRoster: true });
  const write = f.properties.setProperties;
  f.properties.setProperties = values => {
    const next = JSON.parse(values[setupKey]).stage;
    if ((stage === 'sheets' && next === 'verified') || (stage === 'verified' && next === 'complete')) throw Error();
    write(values);
  };
  if (stage === 'creating') f.api.DriveApp.createFolder = () => { f.calls.created++; throw Error(); };
  if (stage === 'folder') f.folder.getSharingAccess = () => 'unknown';
  assert.equal(f.api.initializeMap(f.request()).ok, false);
  assert.equal(JSON.parse(f.entries.get(setupKey)).stage, stage);
  f.properties.setProperties = write;
  f.folder.getSharingAccess = () => 'private';
  return f;
}

test('lost setup checkpoints cannot look like a fresh map even before sheets exist', () => {
  for (const stage of ['folder','creating']) for (const all of [false,true]) {
    const f = interrupted(stage);
    f.entries.delete(setupKey);
    f.entries.delete('DTP_ACCESS_V1');
    if (all) f.entries.clear();
    assert.throws(() => f.api.bindContainer_(), /CONTAINER_UNAVAILABLE/);
    assert.ok(!f.request().__editToken);
    assert.equal(f.calls.created, 1);
  }
});

test('unknown folder creation needs private matching evidence and never calls create again', () => {
  const f = interrupted('creating');
  assert.throws(() => f.api.recoverWebSetup_(), setupDenied);
  const evidence = 'DTP_RECOVER_FOLDER_V1';
  f.entries.set(evidence, 'foreign/' + f.folderId);
  assert.throws(() => f.api.recoverWebSetup_(), setupDenied);
  f.entries.set(evidence, f.entries.get('DTP_ACCESS_V1') + '/' + f.folderId);
  f.state.active = other;
  assert.throws(() => f.api.recoverWebSetup_(), setupDenied);
  f.state.active = installer;
  assert.equal(f.api.recoverWebSetup_(), true);
  assert.throws(() => f.api.recoverWebSetup_(), setupDenied);
  assert.equal(f.api.initializeMap(f.request()).ok, true);
  assert.equal(f.calls.created, 1);
});

test('private setup recovery verifies all headers, original destination, empty roster and exact marker before commit', () => {
  for (const stage of ['sheets','verified']) {
    const f = interrupted(stage);
    const before = f.sheets.get('members').rows;
    assert.equal(f.api.recoverWebSetup_(), true);
    assert.equal(f.api.readAccessContext_().mode, 'members');
    assert.equal(f.sheets.get('members').rows, before);
    assert.throws(() => f.api.recoverWebSetup_(), setupDenied);
    assert.equal(f.calls.created, 1);
    assert.equal(f.state.locked, false);
  }
});

test('a torn final setup property pair never grants edit access', () => {
  const f = interrupted('verified');
  f.entries.set('DTP_ACCESS_V1', f.sheets.get('config').rows[1][1]);
  assert.ok(!f.request().__editToken);
  assert.equal(f.api.recoverWebSetup_(), true);
  assert.equal(f.api.readAccessContext_().mode, 'members');
  assert.equal(f.calls.created, 1);
});

test('changed installer, sheet, app or roster at setup recovery is never repaired automatically', () => {
  for (const change of [
    f => { f.state.active = ''; }, f => { f.state.effective = other; },
    f => { f.state.script = 'copy'; }, f => { f.state.book = null; },
    f => { f.folder.isTrashed = () => true; }, f => { f.folder.getViewers = () => [other]; },
    f => f.entries.delete(setupKey), f => f.entries.delete('DTP_ACCESS_V1'),
    f => { f.sheets.get('config').rows[2][1] = 'other'; },
    f => { f.sheets.get('config').rows[1][1] += 'x'; },
    f => { f.sheets.get('config').rows[3][1] = 'changed'; },
    f => f.sheets.get('map_info').appendRow(['preserve']),
    f => f.sheets.delete('import_receipts'), f => f.sheets.delete('members'),
    f => { f.sheets.get('tracks').rows[0][1] = 'other'; },
    f => { f.sheets.get('members').rows[1][1]++; }
  ]) {
    const f = interrupted('verified');
    const lock = f.api.LockService.getScriptLock();
    let before;
    const snapshot = () => JSON.stringify([f.calls.writes, Array.from(f.sheets.values(), sheet => sheet.rows)]);
    f.api.LockService.getScriptLock = () => ({ ...lock, tryLock() {
      change(f);
      before = snapshot();
      return lock.tryLock();
    } });
    assert.throws(() => f.api.recoverWebSetup_(), setupDenied);
    assert.ok(before === snapshot());
    assert.equal(f.calls.created, 1);
    assert.equal(f.state.locked, false);
  }
});
