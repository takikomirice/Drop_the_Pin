const assert = require('node:assert/strict');
const test = require('node:test');
const { pinRow } = require('./audio-storage-harness');
const { fixture, membersFixture, address, installer, other } = require('./access-harness');
const unavailable = { message: 'CONTAINER_UNAVAILABLE' };
function fail() { throw Error('private provider detail'); }

test('active and effective are normalized independently without alias folding or substitution', () => {
  const { api, state, calls } = fixture();
  state.active = ' ' + address('A.B+test').toUpperCase() + ' ';
  assert.deepEqual({ ...api.readIdentity_() }, { active: address('a.b+test'), effective: installer });
  for (const value of ['', ' ', null, [installer], 'bad address', 'bad@@invalid']) {
    state.active = value;
    assert.deepEqual({ ...api.readIdentity_() }, { active: '', effective: installer });
  }
  api.Session.getActiveUser = fail;
  assert.deepEqual({ ...api.readIdentity_() }, { active: '', effective: installer });
  api.Session.getActiveUser = () => ({ getEmail: () => other });
  api.Session.getEffectiveUser = () => ({ getEmail: fail });
  assert.deepEqual({ ...api.readIdentity_() }, { active: other, effective: '' });
  delete api.Session;
  assert.deepEqual({ ...api.readIdentity_() }, { active: '', effective: '' });
  assert.deepEqual(calls.logs, []);
});

test('an unbound visit keeps legacy reads and never installs the visitor', () => {
  const { api, entries, calls, state } = fixture();
  state.active = other;
  api.doGet({ parameter: { spreadsheetId: 'foreign', bind: '1' } });
  assert.equal(api.getAppSettings({ spreadsheetId: 'foreign' }).ok, true);
  assert.equal(calls.active, 3);
  assert.deepEqual(calls.opened, []);
  assert.equal(entries.size, 0);
  assert.equal(api.readContainerBinding_(), null);
});

test('unavailable script properties are never treated as a legacy map', () => {
  const { api, properties, calls } = fixture();
  properties.getProperty = fail;
  assert.throws(() => api.getAppSettings(), unavailable);
  assert.throws(() => api.getMediaDriveAssociations_(), { code: 'DRIVE_MEDIA_INBOX_READ_FAILED' });
  assert.equal(calls.active, 0);
  assert.deepEqual(calls.sheets, []);
});

test('binding requires an editor parent, a script id and two matching nonempty identities', () => {
  for (const overrides of [{ book: null }, { book: { getId: () => '' } }, { script: '' },
    { active: '' }, { effective: '' }, { active: other }, { active: '', effective: '' }, { busy: true }]) {
    const { api, state, entries, calls } = fixture();
    Object.assign(state, overrides);
    assert.throws(() => api.bindContainer_(), unavailable);
    assert.equal(entries.size, 0);
    assert.equal(!!state.locked, false);
    assert.deepEqual(calls.opened, []);
  }
  const { api, entries } = fixture();
  assert.throws(() => api.bindContainer_('foreign'), unavailable);
  assert.equal(entries.size, 0);
});

test('one private locked installation fixes the script, parent and installer without returning identity', () => {
  const { api, state, entries, calls } = fixture();
  entries.set('unrelated', 'preserve');
  assert.equal(api.bindContainer_(), true);
  assert.equal(entries.get('unrelated'), 'preserve');
  assert.ok(!JSON.stringify([...entries]).includes(installer));
  const original = [...entries];
  for (const change of [{}, { active: other, effective: other }, { book: { getId: () => 'copy' } }, { script: 'copy' }]) {
    Object.assign(state, change);
    assert.throws(() => api.bindContainer_(), unavailable);
    assert.deepEqual([...entries], original);
  }
  assert.equal(calls.writes, 1);
  assert.equal(calls.releases, 5);
  assert.deepEqual(calls.logs, []);
});

test('binding verifies persistence, masks failures and releases the lock', () => {
  for (const write of [fail, () => {}]) {
    const { api, properties, calls } = fixture();
    properties.setProperties = write;
    assert.throws(() => api.bindContainer_(), unavailable);
    assert.equal(calls.releases, 1);
    assert.deepEqual(calls.logs, []);
  }
});

test('doGet and RPC independently check booleans without adding diagnostics to responses or logs', () => {
  const { api, state, calls, template } = fixture();
  api.bindContainer_();
  api.SpreadsheetApp.getActiveSpreadsheet = fail;
  const checks = api.identityChecks_;
  const seen = [];
  api.identityChecks_ = (...args) => {
    const result = checks(...args);
    seen.push({ ...result });
    return result;
  };
  for (const [active, effective, expected] of [
    [installer, installer, [true, true, true, true]],
    [other, installer, [true, false, false, true]],
    [other.replace('example', 'external'), installer, [true, false, false, true]],
    ['', installer, [false, false, false, true]],
    [other, other, [true, true, false, false]],
    [installer, other, [true, false, true, false]],
    [installer, '', [true, false, true, false]],
    ['', '', [false, false, false, false]]
  ]) {
    state.active = active;
    state.effective = effective;
    const [hasActive, matchesEffective, matchesInstaller, effectiveMatchesInstaller] = expected;
    const forged = { active: installer, role: 'owner', spreadsheetId: 'foreign' };
    for (const [run, reads] of [[() => api.doGet({ parameter: forged }), 2], [() => api.getAppSettings(forged), 1]]) {
      const before = calls.opened.length;
      seen.length = 0;
      if (effectiveMatchesInstaller) {
        const result = run();
        const visible = JSON.stringify([result, template, calls.logs]);
        assert.doesNotMatch(visible, /@|bound-book|bound-script|matchesInstaller|hasActive|installerHash/);
        assert.deepEqual(calls.opened.slice(before), Array(reads).fill('bound-book'));
      } else {
        if (reads === 2) {
          assert.doesNotThrow(run);
          assert.equal(template.editToken, '');
          assert.equal(template.execUrl, '');
        } else assert.throws(run, unavailable);
        assert.equal(calls.opened.length, before);
      }
      assert.deepEqual(seen, Array(reads).fill({ hasActive, matchesEffective, matchesInstaller, effectiveMatchesInstaller }));
    }
  }
});

test('media pin and receipt associations come from one fixed book even without an active spreadsheet', () => {
  const { api, calls, sheets } = fixture();
  api.bindContainer_();
  api.SpreadsheetApp.getActiveSpreadsheet = fail;
  sheets.get('map_info').appendRow(pinRow({ audioId: 'audio_fixture_12345' }));
  const receipts = sheets.get('import_receipts');
  receipts.appendRow(receipts.rows[0].map(key => ({ state: 'completed', sourceDriveFileId: 'source_fixture_12345' })[key] || ''));
  const associations = api.getMediaDriveAssociations_();
  assert.deepEqual([...associations.managedAudioIds], ['audio_fixture_12345']);
  assert.deepEqual([...associations.completedSourceIds], ['source_fixture_12345']);
  assert.deepEqual(calls.opened, ['bound-book']);
  assert.deepEqual(calls.sheets, ['members', 'pin_owners', 'config', 'map_info', 'import_receipts']);
});

test('copy, partial binding, altered destination and unreadable properties stop before any sheet access', () => {
  const { api, calls, state, entries, properties } = fixture();
  api.bindContainer_();
  function denied() {
    assert.throws(() => api.openDataSpreadsheet_(), unavailable);
    assert.throws(() => api.getMediaDriveAssociations_(), { code: 'DRIVE_MEDIA_INBOX_READ_FAILED' });
    assert.throws(() => api.bindContainer_(), unavailable);
    assert.equal(calls.active, 1);
    assert.deepEqual(calls.opened, []);
    assert.deepEqual(calls.sheets, ['members', 'pin_owners', 'config']); // initial binding only
    assert.equal(calls.writes, 1);
  }
  state.script = 'copied-script';
  denied();
  state.script = 'bound-script';
  const original = [...entries];
  for (const [key, value] of original) {
    entries.delete(key);
    denied();
    for (const damaged of ['', '{', 'null', value.replace('bound-book', 'other-book')]) {
      if (damaged === value) continue;
      entries.set(key, damaged);
      denied();
    }
    entries.set(key, value);
  }
  properties.getProperty = fail;
  denied();
  delete api.PropertiesService;
  denied();
});

test('failed open or wrong returned book never falls back or reads cells', () => {
  const { api, calls } = fixture();
  api.bindContainer_();
  for (const open of [fail, () => null, () => ({ getId: () => 'different', getSheetByName: fail })]) {
    api.SpreadsheetApp.openById = open;
    assert.throws(() => api.getAppSettings(), unavailable);
    assert.equal(calls.active, 1);
    assert.deepEqual(calls.sheets, ['members', 'pin_owners', 'config']); // initial binding only
    assert.doesNotMatch(JSON.stringify(calls.logs), /private|bound-book|@/);
  }
});

test('sheet menu uses the UI parent and stops when the parent differs', () => {
  const { api, state, calls, book } = fixture();
  api.bindContainer_();
  assert.equal(api.openMenuSpreadsheet_(), book);
  state.book = { getId: () => 'other-book', getSheetByName: book.getSheetByName };
  assert.throws(() => api.setupSheet());
  assert.throws(() => api.refreshAndOpenEditUrl());
  assert.deepEqual(calls.sheets, ['members', 'pin_owners', 'config']); // initial binding only
  assert.deepEqual(calls.opened, []);
});

const denied = { message: 'EDIT_ACCESS_DENIED' };

test('only the verified installer is owner and the server derives each live group scope', () => {
  const { api, state, roster } = membersFixture();
  const forged = { active: installer, role: 'owner', memberId: 'owner', scope: 'all' };
  assert.deepEqual({ ...api.resolveActor_() },
    { role: 'owner', memberId: 'owner', groupId: '', scope: 'all', revision: 7 });
  state.active = other;
  assert.deepEqual({ ...api.resolveActor_(forged) },
    { role: 'editor', memberId: 'b', groupId: 'g', scope: 'group', revision: 7 });
  roster.groups[0].enabled = false;
  assert.equal(api.resolveActor_().role, 'viewer');
  roster.members[1].enabled = false;
  roster.groups[0].enabled = true;
  assert.equal(api.resolveActor_().role, 'viewer');
  state.active = address('peer');
  assert.equal(api.resolveActor_().scope, 'self');
  state.active = address('admin');
  assert.equal(api.resolveActor_().role, 'admin');
  for (const value of ['', ' ', 'malformed', 'x@@y', 'x@bad.', 'a@b\u0000c', address('viewer'), address('unknown')]) {
    state.active = value;
    assert.equal(api.resolveActor_(forged).role, 'viewer');
    assert.equal(api.issueEditTokenFromRequest_(forged), '');
  }
  state.active = state.effective = other;
  assert.equal(api.issueEditTokenFromRequest_(forged), '');
  state.active = installer;
  assert.equal(api.issueEditTokenFromRequest_(forged), '');
});

test('missing or damaged roster fails closed even for the installer, with no key rescue', () => {
  for (const damage of [
    f => { f.api.readMemberRoster_ = undefined; },
    f => { f.api.readMemberRoster_ = fail; },
    f => f.sheets.delete('members'),
    f => { f.roster.revision = -1; },
    f => f.roster.members.push({ ...f.roster.members[1], memberId: 'new' }),
    f => { f.roster.members[1].memberId = 'owner'; },
    f => { f.roster.members[1].role = 'owner'; },
    f => { f.roster.members[1].enabled = 'false'; },
    f => { f.roster.members[0].email = installer; },
    f => { f.roster.groups[0].scope = 'invalid'; },
    f => { f.roster.groups = []; }
  ]) {
    const f = membersFixture();
    const payload = f.session();
    assert.ok(payload.__editToken);
    damage(f);
    assert.equal(f.api.issueEditTokenFromRequest_({}), '');
    assert.equal(f.api.issueEditTokenFromRequest_({ mode: 'edit', editKey: 'key' }), '');
    assert.throws(() => f.api.updateAppSettings(payload), denied);
    assert.doesNotMatch(JSON.stringify(f.calls.logs), /private|@|bound-book/);
  }
});

test('old tab cannot survive identity, grant, revision, map, mode or cache changes', () => {
  for (const change of [
    f => { f.state.active = address('peer'); },
    f => { f.state.active = ''; },
    f => { f.state.effective = other; },
    f => { f.roster.members[1].enabled = false; },
    f => { f.roster.members[1].role = 'admin'; },
    f => { f.roster.groups[0].enabled = false; },
    f => { f.roster.groups[0].scope = 'all'; },
    f => { f.roster.revision++; },
    f => { f.marker[1] = f.marker[1].replace('members', 'migrating'); f.entries.set(f.marker[0], f.marker[1]); },
    f => { f.entries.delete(f.marker[0]); },
    f => { f.cache.clear(); },
    f => {
      const binding = { ...f.api.readContainerBinding_(), spreadsheetId: 'another' };
      const raw = JSON.stringify(binding);
      f.entries.set('DTP_CONTAINER_V1', raw);
      f.entries.set('DTP_CONTAINER_CHECK_V1', f.api.sha256Hex_(raw));
      f.book.getId = () => 'another';
      f.marker[1] = f.marker[1].replace(/[^/]+$/, f.api.sha256Hex_(raw));
      f.entries.set(f.marker[0], f.marker[1]);
      assert.equal(f.api.resolveActor_().role, 'editor');
    }
  ]) {
    const f = membersFixture(other);
    const payload = { ...f.session(), role: 'owner', email: installer, scope: 'all' };
    assert.equal(f.api.requireAction_('pin.create', payload).role, 'editor');
    change(f);
    assert.throws(() => f.api.requireAction_('pin.create', payload), denied);
    assert.throws(() => f.api.getAppSettings(payload), denied);
  }
});

test('permissions distinguish management, owner-only settings and unconnected operations', () => {
  for (const [active, owner, manager] of [[installer, true, true], [address('admin'), false, true], [other, false, false]]) {
    const { api, session, calls, cache, sheets } = membersFixture(active);
    const payload = { ...session(), role: 'owner', email: installer, renameFileWithTitle: true };
    const settings = api.getAppSettings(payload);
    assert.equal(!!settings.rootFolderId, owner);
    assert.equal(!!settings.rootFolderUrl, owner);
    assert.equal(settings.permissions.canManageMembers, manager);
    assert.equal(settings.permissions.canManageAdmins, owner);
    assert.equal(settings.permissions.canChangeSettings, owner);
    assert.equal(settings.permissions.canExpandScope, owner);
    for (const [action, allowed] of Object.entries({
      'members.manage': manager, 'members.admin': owner, 'scope.expand': owner,
      'map.manage': manager, 'pin.create': true, settings: owner,
      initialize: false, unknown: false, constructor: false
    })) {
      if (allowed) assert.ok(api.requireAction_(action, payload));
      else assert.throws(() => api.requireAction_(action, payload), denied);
    }
    if (owner) {
      assert.equal(api.updateAppSettings(payload).renameFileWithTitle, true);
      assert.equal(calls.releases, 2);
    } else {
      const before = JSON.stringify(sheets.get('config').rows);
      assert.throws(() => api.updateAppSettings(payload), denied);
      assert.throws(() => api.navigateToFolder(payload), denied);
      assert.equal(JSON.stringify(sheets.get('config').rows), before);
    }
    assert.doesNotMatch(JSON.stringify([settings, calls.logs, [...cache.values()]]), /@|bound-book|bound-script|memberId|groupId|installerHash/);
  }
});

test('settings recheck the session under the mutation lock and release it on denial', () => {
  const { api, state, session, calls, sheets } = membersFixture();
  const payload = session();
  const before = JSON.stringify(sheets.get('config').rows);
  const lock = api.LockService.getScriptLock();
  api.LockService.getScriptLock = () => ({ ...lock, tryLock() { state.active = other; return lock.tryLock(); } });
  assert.throws(() => api.updateAppSettings(payload), denied);
  assert.equal(calls.releases, 2);
  assert.equal(JSON.stringify(sheets.get('config').rows), before);
});

test('bound empty map issues setup-only session, never an ordinary mutation token', () => {
  const { api, state, sheets, entries } = fixture();
  api.bindContainer_();
  sheets.clear();
  sheets.set('blank', { getLastRow: () => 0 });
  const payload = { __editToken: api.issueEditTokenFromRequest_({}) };
  assert.ok(payload.__editToken);
  assert.equal(api.getAppSettings(payload).permissions.canInitialize, true);
  assert.equal(api.requireAction_('initialize', payload).role, 'owner');
  assert.throws(() => api.assertEditToken_(payload), denied);
  assert.throws(() => api.updateAppSettings(payload), denied);
  state.active = other;
  assert.equal(api.issueEditTokenFromRequest_({ role: 'owner' }), '');
  state.active = installer;
  sheets.set('data', { getLastRow: () => 2 });
  assert.equal(api.issueEditTokenFromRequest_({}), '');
  entries.set('DTP_ACCESS_V1', 'initializing/' + require('node:crypto').randomUUID() + '/' + entries.get('DTP_CONTAINER_CHECK_V1'));
  assert.throws(() => api.requireAction_('initialize', payload), denied);
  const resume = { __editToken: api.issueEditTokenFromRequest_({}) };
  assert.equal(api.requireAction_('initialize', resume).role, 'owner');
  assert.throws(() => api.assertEditToken_(resume), denied);
});

test('replaced binding cannot claim an existing roster, and lost binding cannot be reinstalled over it', () => {
  const f = membersFixture();
  f.entries.delete('DTP_CONTAINER_V1');
  f.entries.delete('DTP_CONTAINER_CHECK_V1');
  f.state.active = f.state.effective = address('replacement');
  assert.throws(() => f.api.bindContainer_(), unavailable);
  const raw = JSON.stringify({ scriptId: f.state.script, spreadsheetId: f.book.getId(),
    installerHash: f.api.sha256Hex_(f.state.active) });
  f.entries.set('DTP_CONTAINER_V1', raw);
  f.entries.set('DTP_CONTAINER_CHECK_V1', f.api.sha256Hex_(raw));
  assert.equal(f.api.issueEditTokenFromRequest_({}), '');
});

test('membership read and cache failures never log provider details or issue a credential', () => {
  const f = membersFixture();
  const payload = f.session();
  assert.ok(payload.__editToken);
  f.api.CacheService.getScriptCache = fail;
  assert.throws(() => f.api.requireAction_('settings', payload), denied);
  assert.equal(f.api.issueEditTokenFromRequest_({}), '');
  assert.doesNotMatch(JSON.stringify(f.calls.logs), /private|@|bound-book/);
});

test('settings read and write stay on the session book and mask provider errors', () => {
  const f = membersFixture();
  const payload = f.session();
  const before = f.calls.opened.length;
  assert.ok(f.api.getAppSettings(payload).rootFolderId);
  assert.equal(f.calls.opened.length - before, 1);
  const sheet = f.sheets.get('config');
  sheet.appendRow = fail;
  assert.throws(() => f.api.updateAppSettings(payload), { message: 'SETTINGS_UPDATE_FAILED' });
  assert.equal(f.calls.releases, 2);
  assert.doesNotMatch(JSON.stringify(f.calls.logs), /private|@|bound-book/);
});
