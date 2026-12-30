const test = require('node:test');
const assert = require('node:assert/strict');
const { randomUUID } = require('node:crypto');
const { fixture, installer, other } = require('./access-harness');
const { makeHarness, pinRow, audioPayload } = require('./audio-storage-harness');

const access = 'DTP_ACCESS_V1';
const proof = 'DTP_MIGRATION_INSTALLER_V1';
const job = 'DTP_MIGRATION_V1';
const stopped = 'DTP_LEGACY_STOPPED_V1';
const unavailable = /MIGRATION_UNAVAILABLE/;
const denied = /EDIT_ACCESS_DENIED/;
const duration = 6 * 60 * 60 * 1000;

function legacy() {
  const f = fixture();
  const h = makeHarness();
  const { api, sheets, state, entries, book } = f;
  for (const [name, sheet] of h.sheets) sheets.set(name, sheet);
  const config = sheets.get('config').rows;
  const oldRequest = { mode: 'edit', editKey: randomUUID() };
  config[2][1] = oldRequest.editKey;
  config.push(['EDIT_URL', 'retired'], ['RENAME_FILE_WITH_TITLE', 'true']);
  const binding = { scriptId: state.script, spreadsheetId: book.getId(), installerHash: api.sha256Hex_(installer) };
  entries.set(proof, api.sha256Hex_(JSON.stringify(binding)));
  book.insertSheet = name => {
    assert.equal(state.locked, true);
    assert.equal(sheets.has(name), false);
    const sheet = h.makeSheet(name, []);
    if (name === 'members') {
      const range = sheet.getRange;
      sheet.getRange = (...args) => {
        const result = range(...args);
        const write = result.setValues;
        result.setValues = values => write(values.map(row => row.map(value =>
          typeof value === 'string' ? value.replace(/^'/, '') : value)));
        return result;
      };
    }
    sheets.set(name, sheet);
    return sheet;
  };
  api.SpreadsheetApp.flush = () => assert.equal(state.locked, true);
  api.DriveApp = h.drive;
  api.Utilities = { ...h.utilities, ...api.Utilities };
  api.Session.getScriptTimeZone = () => 'UTC';
  let now = Date.now();
  api.Date = class extends Date { static now() { return now; } };
  const session = (params = {}) => ({ __editToken: api.issueEditTokenFromRequest_(params) });
  const confirm = () => api.confirmAccessMigration({ ...session(), confirmed: true });
  const advance = ms => { now += ms; };
  const retire = () => {
    entries.set(stopped, entries.get(access));
    assert.equal(api.recordLegacyShutdown_(), true);
    advance(duration);
  };
  return Object.assign(f, { config, oldRequest, session, confirm, advance, retire, h });
}

function wait(f, change) {
  const lock = f.api.LockService.getScriptLock();
  f.api.LockService.getScriptLock = () => ({ ...lock, tryLock() { change(f); return lock.tryLock(); } });
}

function unchanged(f) {
  return JSON.stringify([Array.from(f.sheets, ([name, sheet]) => [name, sheet.rows]), f.h.audit.drive,
    f.h.audit.events.length, f.calls.writes]);
}

function legacyPhoto() {
  const f = legacy();
  const { h, sheets } = f;
  const id = 'existing-photo';
  const updatedAt = '2026-07-22T11:59:00.000Z';
  const file = h.addFile('legacy_photo_12345', 'sample.jpg', 'image/jpeg', [255, 216, 255], [h.photosFolder.id]);
  const source = h.addFile('original_photo_12345', 'sample.jpg', 'image/jpeg', [255, 216, 255], [h.originalFolder.id]);
  sheets.get('map_info').rows.push(pinRow({ id, updatedAt, fileId: file.id }));
  sheets.get('import_receipts').rows.push(['import', 'job', 'item', 'hash', 'completed', '', '', id,
    h.photosFolder.id, '', file.id, '', '', updatedAt, updatedAt, '', source.id, 'photo', 'create-pin', '', '']);
  return Object.assign(f, { id, updatedAt, file, source });
}

for (const location of ['root', 'other child']) {
  test('legacy photo in ' + location + ' stops migration before revocation or Drive changes', () => {
    const f = legacyPhoto();
    f.file.parentIds = [location === 'root' ? f.h.rootId : f.h.originalFolder.id];
    const tab = f.session(f.oldRequest);
    assert.equal(f.api.getPinPhotoData({ ...tab, pinId: f.id }).ok, true);
    const before = unchanged(f);
    assert.throws(() => f.api.startAccessMigration_(), unavailable);
    assert.ok(unchanged(f) === before);
    f.api.assertEditToken_(tab);
    assert.equal(f.state.locked, false);
  });
}

test('legacy Drive copy failure blocks migration before revocation even with no photo rows', () => {
  const f = legacy();
  const { api, h, entries } = f;
  const tab = f.session(f.oldRequest);
  const source = h.addFile('fixture_source_12345', 'photo.jpg', 'image/jpeg', [255,216,255], [h.rootId]);
  h.photosFolder.createFile = () => { throw Error('synthetic-failure'); };
  const result = api.saveImportPhotoItem({ ...tab, title: 'New', color: '#e53935', icon: 'default', tags: [], links: [],
    jobId: 'test', itemId: 'one', idempotencyKey: 'test:one', filename: 'sample.jpg',
    base64: 'data:image/jpeg;base64,/9j/', sourceDriveFileId: source.id });
  assert.equal(result.errorCode, 'DRIVE_MANAGED_COPY_CREATE_FAILED');
  assert.equal(h.receipt()[4], 'failed');
  const before = unchanged(f);
  assert.throws(() => api.startAccessMigration_(), unavailable);
  assert.ok(unchanged(f) === before);
  assert.equal(entries.has(job), false);
  api.assertEditToken_(tab);
  assert.ok(f.session(f.oldRequest).__editToken);
  assert.equal(f.state.locked, false);
});

test('migration checks orphaned Drive photo receipts without rejecting completed or cleanup history', () => {
  for (const state of ['reserved', 'file_saved', 'linked', 'unknown', 'completed', 'cleanup_pending']) {
    const f = legacyPhoto();
    f.sheets.get('map_info').rows.pop();
    const row = f.h.receipt();
    row[4] = state;
    if (state === 'cleanup_pending') {
      row[20] = row[10];
      row[10] = row[16] = '';
      row[18] = 'delete-pin-photo';
      row[19] = row[7];
    }
    if (state === 'completed' || state === 'cleanup_pending') {
      assert.equal(f.api.startAccessMigration_(), true);
    } else {
      assert.throws(() => f.api.startAccessMigration_(), unavailable);
      assert.equal(f.entries.has(job), false);
    }
  }
});

test('unknown photo ownership, invalid metadata and failed reads leave legacy data intact', () => {
  for (const change of [
    f => { f.file.parentIds.push(f.h.rootId); },
    f => { f.h.photosFolder.trashed = true; },
    f => { f.h.rootFolder.trashed = true; },
    f => { f.file.trashed = true; },
    f => { f.file.bytes = []; },
    f => { f.h.receipt()[16] = f.file.id; },
    f => { f.h.receipt()[4] = 'pending'; },
    f => { f.h.receipt()[7] = 'another'; },
    f => { f.sheets.get('import_receipts').rows.pop(); },
    f => { f.api.DriveApp.getFileById = () => { throw Error('private'); }; },
    f => { f.file.getBlob = () => { throw Error('private'); }; }
  ]) {
    const f = legacyPhoto();
    change(f);
    const before = unchanged(f);
    assert.throws(() => f.api.startAccessMigration_(), unavailable);
    assert.ok(unchanged(f) === before);
    assert.deepEqual(f.calls.logs, []);
  }
});

test('moving a photo during migration blocks publication until rechecked, then only the managed copy is cleaned', () => {
  const f = legacyPhoto();
  const { api, id, updatedAt, file, h } = f;
  api.startAccessMigration_();
  f.confirm();
  f.retire();
  file.parentIds = [h.rootId];
  const before = unchanged(f);
  assert.throws(() => api.finishAccessMigration_(), unavailable);
  assert.ok(unchanged(f) === before);
  assert.equal(f.session(f.oldRequest).__editToken, '');
  file.parentIds = [h.photosFolder.id];
  assert.equal(api.finishAccessMigration_(), true);
  assert.equal(api.getPinPhotoData({ ...f.session(), pinId: id }).ok, true);
  assert.equal(api.deletePin({ ...f.session(), id, expectedUpdatedAt: updatedAt, expectedFileIds: { [id]: file.id } }).ok, true);
  assert.equal(api.resumePinCleanup({ ...f.session(), allPending: true }).pendingCount, 0);
  assert.equal(file.trashed, true);
  assert.equal(f.source.trashed, false);
  assert.equal(h.audit.drive.moves + h.audit.drive.shares, 0);
});

test('a changed target during photo inspection cannot revoke legacy access', () => {
  const f = legacyPhoto();
  const read = f.file.getBlob;
  f.file.getBlob = () => {
    f.entries.delete(proof);
    return read();
  };
  const before = unchanged(f);
  assert.throws(() => f.api.startAccessMigration_(), unavailable);
  assert.ok(unchanged(f) === before);
  assert.ok(f.session(f.oldRequest).__editToken);
});

test('a failed or unconfirmed first checkpoint does not remove the key or touch the sheet', () => {
  for (const recorded of [false, true]) {
    const f = legacy();
    const write = f.properties.setProperties;
    f.properties.setProperties = values => {
      if (!recorded) return;
      write(values);
      throw Error('lost');
    };
    assert.throws(() => f.api.startAccessMigration_(), unavailable);
    assert.equal(f.h.audit.sheetWrites, 0);
    assert.equal(!!f.session(f.oldRequest).__editToken, !recorded);
    f.properties.setProperties = write;
    if (recorded) assert.equal(f.api.resumeAccessMigration_(), true);
    else assert.throws(() => f.api.resumeAccessMigration_(), unavailable);
  }
});

test('a last URL row or absent URL does not require reconstructing any old key on restart', () => {
  for (const last of [true, false]) {
    const f = legacy();
    f.config.pop();
    if (!last) f.config.pop();
    interruptStart(f, 'before access');
    assert.equal(f.api.resumeAccessMigration_(), true);
    assert.equal(f.api.getAppSettings(f.session()).permissions.migration, 'review');
  }
});

test('loss of shutdown evidence or a photo moved during the sheet switch prevents completion', () => {
  for (const change of [
    f => f.entries.delete(stopped),
    f => f.entries.delete(job),
    f => { f.file.parentIds = [f.h.rootId]; }
  ]) {
    const f = legacyPhoto();
    f.api.startAccessMigration_();
    f.confirm();
    f.retire();
    f.api.SpreadsheetApp.flush = () => change(f);
    assert.throws(() => f.api.finishAccessMigration_(), unavailable);
    assert.equal(f.session().__editToken, '');
    assert.equal(f.session(f.oldRequest).__editToken, '');
    assert.throws(() => f.api.resumeAccessMigration_(), unavailable);
  }
});

test('a previous fully completed installation remains readable but cannot be used to repair a partial pair', () => {
  const f = legacy();
  f.api.startAccessMigration_();
  f.confirm();
  f.retire();
  f.api.finishAccessMigration_();
  const { stage, marker, fingerprint, stoppedAt } = JSON.parse(f.entries.get(job));
  f.entries.set(job, JSON.stringify({ stage, marker, fingerprint, stoppedAt }));
  assert.equal(f.api.getAppSettings(f.session()).permissions.canManageMembers, true);
  f.entries.set(access, marker);
  assert.equal(f.session().__editToken, '');
  assert.throws(() => f.api.resumeAccessMigration_(), unavailable);
});

test('deleting the checksum from a current migration cannot grant access or enable recovery', () => {
  const f = legacyPhoto();
  f.api.startAccessMigration_();
  f.confirm();
  f.retire();
  f.api.finishAccessMigration_();
  const record = JSON.parse(f.entries.get(job));
  delete record.checksum;
  f.entries.set(job, JSON.stringify(record));
  assert.equal(f.session().__editToken, '');
  assert.throws(() => f.api.resumeAccessMigration_(), unavailable);
});

test('only the independently verified installer starts privately, even on a previously bound legacy map', () => {
  for (const bound of [false, true]) {
    const f = legacy();
    if (bound) f.api.bindContainer_();
    f.entries.delete(proof);
    assert.throws(() => f.api.startAccessMigration_(), unavailable);
    assert.equal(f.sheets.has('members'), false);
    const ok = legacy();
    if (bound) ok.api.bindContainer_();
    assert.equal(ok.api.startAccessMigration_(), true);
    assert.throws(() => ok.api.startAccessMigration_(), unavailable);
    assert.equal(ok.api.getAppSettings(ok.session()).permissions.migration, 'review');
  }
});

test('start refuses a changed target under lock, ambiguous legacy data and copies without side effects', () => {
  for (const change of [
    f => { f.state.active = ''; }, f => { f.state.active = other; },
    f => { f.state.active = f.state.effective = other; }, f => { f.state.script = 'copy'; },
    f => { f.state.book = null; }, f => { f.book.getId = () => 'copy'; },
    f => { f.api.SpreadsheetApp.openById = () => ({ getId: () => 'different' }); },
    f => f.entries.delete(proof), f => f.entries.set('DTP_WEB_SETUP_V1', '{}'),
    f => f.sheets.set('members', {}), f => f.sheets.set('pin_owners', {}),
    f => f.sheets.delete('import_receipts'), f => f.sheets.delete('map_info'),
    f => f.config.push(['EDIT_URL', 'duplicate']), f => f.config.push(['EDIT_KEY', 'duplicate']),
    f => { f.config[2][1] = randomUUID(); }, f => { f.config[1][1] = 'changed'; }
  ]) {
    const f = legacy();
    wait(f, change);
    assert.throws(() => f.api.startAccessMigration_(), unavailable);
    assert.equal(f.h.audit.sheetWrites + f.calls.writes, 0);
    assert.equal(f.state.locked, false);
    assert.deepEqual(f.calls.logs, []);
  }
});

test('legacy URL, both cached sessions and ordinary edits stop before review, only private release plus TTL finishes', () => {
  const f = legacy();
  const { api, session, oldRequest, entries, config } = f;
  const old = { __editToken: 'previous' };
  f.cache.set('EDIT_TOKEN_previous', '1');
  const tab = session(oldRequest);
  for (const p of [tab, old]) {
    api.assertEditToken_(p);
    assert.throws(() => api.confirmAccessMigration({ ...p, confirmed: true }), denied);
  }
  assert.equal(session().__editToken, '');
  api.startAccessMigration_();
  assert.equal(config.some(([name, value]) => name === 'EDIT_KEY' || name === 'EDIT_URL' && value), false);
  assert.equal(session(oldRequest).__editToken, '');
  const review = session();
  for (const p of [tab, old, review]) {
    for (const name of ['saveMapData','updateAppSettings','applyMemberChanges','initializeMap','createShareLink']) {
      assert.throws(() => api[name](p), denied);
    }
  }
  let setup;
  const create = api.HtmlService.createTemplate;
  api.HtmlService.createTemplate = source => { setup = source.includes('window.__DTP_SETUP__ = true;'); return create(source); };
  api.doGet({});
  assert.equal(setup, true);
  api.doGet({ parameter: { view: 'shared', token: 'sample' } });
  assert.equal(f.template.editToken, '');
  assert.equal(api.getAppSettings().permissions.migration, undefined);
  assert.throws(() => api.recordLegacyShutdown_(), unavailable);
  assert.throws(() => api.confirmAccessMigration({ ...review, confirmed: false }), denied);
  assert.throws(() => api.confirmAccessMigration({ ...review, confirmed: true, stopped: true }), denied);
  assert.equal(f.confirm().ok, true);
  assert.throws(() => api.confirmAccessMigration({ ...review, confirmed: true }), denied);
  assert.equal(api.getAppSettings(session()).permissions.migration, 'confirmed');
  assert.throws(() => api.recordLegacyShutdown_(), unavailable);
  entries.set(stopped, 'another');
  assert.throws(() => api.recordLegacyShutdown_(), unavailable);
  entries.set(stopped, entries.get(access));
  api.recordLegacyShutdown_();
  assert.equal(api.getAppSettings(session()).permissions.migration, 'waiting');
  f.advance(duration - 1);
  assert.throws(() => api.finishAccessMigration_(), unavailable);
  f.advance(1);
  const evidence = entries.get(stopped);
  entries.delete(stopped);
  assert.throws(() => api.finishAccessMigration_(), unavailable);
  entries.set(stopped, evidence);
  assert.equal(api.finishAccessMigration_(), true);
  assert.throws(() => api.finishAccessMigration_(), unavailable);
  assert.equal(session(oldRequest).__editToken, '');
  for (const p of [tab, old, review]) assert.throws(() => api.assertEditToken_(p), denied);
  const settings = api.getAppSettings(session());
  assert.equal(settings.permissions.canManageMembers, true);
  assert.equal(settings.renameFileWithTitle, true);
  assert.doesNotMatch(JSON.stringify([settings, f.calls.logs]), /installerHash|bound-book|bound-script|@|migrating\//);
  assert.ok(!JSON.stringify([...entries]).includes(oldRequest.editKey));
});

test('access and release recheck the active installer, binding, proof and clean config after a lock wait', () => {
  for (const finish of [false, true]) for (const change of [
    f => { f.state.active = ''; }, f => { f.state.active = other; },
    f => { f.state.effective = other; }, f => { f.state.script = 'another'; },
    f => f.entries.delete(proof), f => f.entries.delete(job),
    f => f.config.push(['EDIT_KEY', randomUUID()]), f => f.config.push(['EDIT_URL', 'reborn']),
    f => { f.config[1][1] = 'another'; }, f => f.sheets.get('members').rows.push(['unknown'])
  ]) {
    const f = legacy();
    f.api.startAccessMigration_();
    if (finish) { f.confirm(); f.retire(); }
    const before = f.calls.writes;
    wait(f, change);
    assert.throws(() => finish ? f.api.finishAccessMigration_() : f.confirm(), finish ? unavailable : denied);
    assert.equal(f.calls.writes, before);
    assert.equal(f.state.locked, false);
    assert.equal(f.session(f.oldRequest).__editToken, '');
  }
});

test('neither loss of properties nor loss of config can reactivate old links, old cache, menu or setup', () => {
  for (const complete of [false, true]) for (const damage of [
    f => f.entries.clear(), f => f.sheets.delete('config'),
    f => { f.entries.clear(); f.sheets.delete('config'); },
    f => { f.entries.clear(); f.config.splice(1, f.config.length, ['EDIT_KEY', f.oldRequest.editKey]); },
    f => f.entries.delete(job), f => f.entries.delete(access),
    f => f.entries.delete('DTP_CONTAINER_V1'), f => f.entries.delete('DTP_CONTAINER_CHECK_V1'),
    f => { f.entries.clear(); f.sheets.delete('members'); },
    f => { f.sheets.delete('members'); f.sheets.delete('config'); }
  ]) {
    const f = legacy();
    f.api.startAccessMigration_();
    if (complete) { f.confirm(); f.retire(); f.api.finishAccessMigration_(); }
    damage(f);
    f.cache.set('EDIT_TOKEN_previous', '1');
    const before = unchanged(f);
    assert.equal(f.session(f.oldRequest).__editToken, '');
    assert.equal(f.session().__editToken, '');
    assert.throws(() => f.api.assertEditToken_({ __editToken: 'previous' }), denied);
    assert.throws(() => f.api.regenerateEditKeyFromMenu());
    assert.throws(() => f.api.bindContainer_());
    assert.ok(unchanged(f) === before);
  }
});

test('interrupted roster and final property writes require private reconciliation, no replay or overwrite', () => {
  const f = legacy();
  const { api, properties } = f;
  const create = api.createMemberRoster_;
  api.createMemberRoster_ = ss => { create(ss); throw Error('lost'); };
  assert.throws(() => api.startAccessMigration_(), unavailable);
  assert.equal(f.session().__editToken, '');
  assert.equal(f.session(f.oldRequest).__editToken, '');
  f.state.active = other;
  assert.throws(() => api.resumeAccessMigration_(), unavailable);
  f.state.active = installer;
  const roster = f.sheets.get('members').rows;
  roster.push(['protect']);
  assert.throws(() => api.resumeAccessMigration_(), unavailable);
  assert.equal(roster.pop()[0], 'protect');
  assert.equal(api.resumeAccessMigration_(), true);
  f.confirm();
  f.retire();
  const write = properties.setProperties;
  properties.setProperties = values => {
    if (values[access]?.startsWith('members/')) throw Error('private detail');
    write(values);
  };
  assert.throws(() => api.finishAccessMigration_(), unavailable);
  assert.equal(f.session().__editToken, '');
  assert.equal(f.session(f.oldRequest).__editToken, '');
  properties.setProperties = write;
  const saved = f.config[1][1];
  f.config[1][1] = 'changed';
  assert.throws(() => api.resumeAccessMigration_(), unavailable);
  f.config[1][1] = saved;
  assert.equal(api.resumeAccessMigration_(), true);
  assert.equal(api.getAppSettings(f.session()).permissions.canManageMembers, true);
  assert.equal(roster.length, 2);
  assert.equal(f.state.locked, false);
});

function interruptStart(f, point) {
  const { properties, api, config, sheets } = f;
  const write = properties.setProperties;
  const sheet = sheets.get('config');
  const getRange = sheet.getRange;
  sheet.getRange = (...args) => {
    const range = getRange(...args);
    const set = range.setValues;
    range.setValues = values => {
      if (point === 'before key') throw Error('lost');
      set(values);
      if (point === 'after key' && values[0][0] === access) throw Error('lost');
    };
    return range;
  };
  properties.setProperties = values => {
    if (values[access]) {
      if (point === 'after access') write({ [access]: values[access] });
      throw Error('lost');
    }
    write(values);
  };
  assert.throws(() => api.startAccessMigration_(), unavailable);
  properties.setProperties = write;
  sheet.getRange = getRange;
  assert.equal(config.some(([name]) => name === 'EDIT_KEY'), point === 'before key');
  assert.equal(config.some(([name]) => name === 'EDIT_URL'), ['before key', 'after key'].includes(point));
  assert.equal(f.session(f.oldRequest).__editToken, '');
  assert.equal(f.session().__editToken, '');
  assert.throws(() => api.regenerateEditKeyFromMenu());
  assert.ok(!JSON.stringify([...f.entries]).includes(f.oldRequest.editKey));
}

for (const point of ['before key', 'after key', 'before access', 'after access']) {
  test('private restart ' + point + ' checks the saved installation and never restores legacy access', () => {
    const f = legacyPhoto();
    const old = f.session(f.oldRequest);
    interruptStart(f, point);
    assert.throws(() => f.api.assertEditToken_(old), denied);
    assert.throws(() => f.api.startAccessMigration_(), unavailable);
    assert.equal(f.api.resumeAccessMigration_(), true);
    assert.equal(f.api.getAppSettings(f.session()).permissions.migration, 'review');
    assert.equal(f.config.some(([name]) => name === 'EDIT_KEY' || name === 'EDIT_URL'), false);
    assert.equal(f.session(f.oldRequest).__editToken, '');
    assert.throws(() => f.api.resumeAccessMigration_(), unavailable);
    assert.equal(f.state.locked, false);
  });
}

test('a changed legacy URL, identity, photo or missing evidence blocks retirement without further writes', () => {
  for (const change of [
    f => { f.state.active = f.state.effective = other; },
    f => { f.state.script = 'copy'; },
    f => { f.book.getId = () => 'copy'; },
    f => f.entries.delete(proof), f => f.entries.delete(job),
    f => f.entries.set(access, 'wrong'),
    f => f.entries.set(stopped, f.config[2][1]),
    f => f.entries.delete('DTP_CONTAINER_CHECK_V1'),
    f => { f.config[1][1] = 'changed'; },
    f => { f.config[2][1] += 'changed'; },
    f => { f.config[3][1] = 'another'; },
    f => { f.file.parentIds = [f.h.rootId]; },
    f => { f.sheets.get('map_info').rows[1][6] = ''; },
    f => f.sheets.set('members', f.h.makeSheet('members', [['protect']]))
  ]) {
    const f = legacyPhoto();
    interruptStart(f, 'after key');
    change(f);
    const before = unchanged(f);
    assert.throws(() => f.api.resumeAccessMigration_(), unavailable);
    assert.ok(unchanged(f) === before);
    assert.equal(f.state.locked, false);
  }
});

function interruptFinish(f, saved, silent = false) {
  const { api, properties } = f;
  api.startAccessMigration_();
  f.confirm();
  f.retire();
  const write = properties.setProperties;
  properties.setProperties = values => {
    if (!values[access]?.startsWith('members/')) return write(values);
    write({ [saved]: values[saved] });
    if (!silent) throw Error('lost');
  };
  assert.throws(() => api.finishAccessMigration_(), unavailable);
  properties.setProperties = write;
  assert.equal(f.session().__editToken, '');
  assert.equal(f.session(f.oldRequest).__editToken, '');
}

for (const saved of [access, job]) {
  test('partial completion with only ' + saved + ' saved requires private restart and matching evidence', () => {
    for (const silent of [false, true]) {
      const f = legacyPhoto();
      interruptFinish(f, saved, silent);
      assert.throws(() => f.api.finishAccessMigration_(), unavailable);
      assert.equal(f.api.resumeAccessMigration_(), true);
      assert.equal(f.api.getAppSettings(f.session()).permissions.canManageMembers, true);
      assert.throws(() => f.api.resumeAccessMigration_(), unavailable);
      assert.equal(f.session(f.oldRequest).__editToken, '');
    }
  });

  test('partial completion with ' + saved + ' alone cannot bypass the lock, proof, wait, roster or photo checks', () => {
    for (const change of [
      f => { f.state.active = f.state.effective = other; },
      f => { f.state.script = 'copy'; },
      f => f.entries.delete(proof), f => f.entries.delete(stopped),
      f => f.entries.set(stopped, 'unrelated'), f => f.entries.delete(access),
      f => f.entries.delete('DTP_CONTAINER_V1'),
      f => f.advance(-1),
      f => { const record = JSON.parse(f.entries.get(job)); record.stoppedAt--; f.entries.set(job, JSON.stringify(record)); },
      f => { f.config[2][1] = f.entries.get(stopped); },
      f => { f.config[1][1] = 'changed'; },
      f => { f.file.parentIds = [f.h.rootId]; },
      f => f.sheets.get('members').rows.push(['protect'])
    ]) {
      const f = legacyPhoto();
      interruptFinish(f, saved);
      change(f);
      const before = unchanged(f);
      assert.throws(() => f.api.resumeAccessMigration_(), unavailable);
      assert.ok(unchanged(f) === before);
      assert.equal(f.state.locked, false);
    }
  });
}

test('migration preserves pin, audio, route, receipt IDs and live share scope through student creation and pause', () => {
  const f = legacy();
  const { api, session, sheets, h } = f;
  const share = randomUUID();
  sheets.get('map_info').rows.push(pinRow({ id: 'visible', tags: 'alpha', audioId: 'sample_audio_visible' }),
    pinRow({ id: 'hidden', tags: 'beta', audioId: 'sample_audio_hidden' }));
  sheets.get('routes').rows.push(['route-a', 'A', '#1e88e5', 'straight', false, '', '', '', '', 0, true, true, true, 'solid']);
  sheets.get('route_pins').rows.push(['route-a', 'visible', 0, '', '']);
  sheets.get('import_receipts').rows.push(['first', 'job', 'item', '', 'completed', '', '', 'visible']);
  sheets.set('share_links', h.makeSheet('share_links', [
    ['createdAt','label','token','tags','tagMode','enabled','revokedAt','colors','routeIds','routeTargetsJson'],
    ['2026-01-01', 'Sample', share, 'alpha', 'or', true, '', '', 'route-a', '']
  ]));
  const snapshot = () => {
    const view = api.getSharedViewData(share);
    assert.equal(view.ok, true);
    assert.deepEqual(Array.from(view.pins, p => p.id), ['visible']);
    assert.doesNotMatch(JSON.stringify(view), /permissions|memberId|@|sample_audio_hidden/);
    return JSON.stringify([view, ...['map_info','routes','route_pins','import_receipts','share_links']
      .map(name => sheets.get(name).rows)]);
  };
  const before = snapshot();
  api.startAccessMigration_();
  assert.ok(snapshot() === before);
  f.confirm();
  f.retire();
  api.finishAccessMigration_();
  assert.ok(snapshot() === before);
  const apply = (revision, change) => api.applyMemberChanges({ ...session(), revision,
    requestId: randomUUID(), changes: [change] });
  assert.equal(apply(0, { type: 'createGroup', name: 'Team', scope: 'self' }).revision, 1);
  const { groupId } = api.listMembers(session()).groups[0];
  assert.equal(apply(1, { type: 'add', role: 'editor', email: other, groupId }).revision, 2);
  f.state.active = other;
  const tab = session();
  assert.ok(api.getMapData(tab).every(p => !p.permissions.canEdit));
  const pin = api.saveMapData({ ...tab, requestId: randomUUID(), title: 'Student', color: '#e53935' });
  assert.equal(pin.ok, true, pin.errorCode);
  const attach = audioPayload({ ...tab, operationMode: 'attach-existing-pin', targetPinId: pin.id,
    expectedUpdatedAt: pin.pin.updatedAt });
  const result = api.saveImportAudioItem(attach);
  assert.equal(result.ok, true, result.errorCode);
  assert.equal(api.getPinAudioData({ ...tab, pinId: pin.id }).ok, true);
  f.state.active = installer;
  assert.equal(apply(2, { type: 'updateGroup', groupId, enabled: false }).revision, 3);
  f.state.active = other;
  const paused = unchanged(f);
  assert.throws(() => api.saveImportAudioItem(attach), denied);
  assert.throws(() => api.saveMapData({ ...tab, requestId: randomUUID(), title: 'Blocked' }), denied);
  assert.equal(session().__editToken, '');
  assert.ok(unchanged(f) === paused);
  assert.deepEqual(Array.from(api.getSharedViewData(share).pins, p => p.id), ['visible']);
});
