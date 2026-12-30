const test = require('node:test');
const assert = require('node:assert/strict');
const { membersFixture, address, other } = require('./access-harness');

const groups = {
  menu: 'onOpen setupSheet promptWebAppUrl refreshAndOpenEditUrl showEditUrlDialog regenerateEditKeyFromMenu',
  public: 'doGet getAppSettings getMapData getTracks getRouteGroups getRouteCache',
  separate: 'getViewerPinAudioData getSharedPinAudioData getSharedRoadRouteCache getSharedViewData getJourney',
  settings: 'updateAppSettings navigateToFolder getRootFolderContents getPinDriveMeta',
  storage: 'listDrivePhotoImportFolder readDrivePhotoImportFile readDriveAudioImportFile ensureMediaDriveStructure listDriveMediaInbox',
  manager: 'saveJourney saveRouteGroup setRoutePins putRouteCache invalidateRouteCacheForPin invalidateRouteCacheForRoute '
    + 'deleteRouteGroup updateRoutesOrder createShareLink listShareLinks setShareLinkEnabled deleteShareLink saveImportPinItem '
    + 'saveInputPreset deleteInputPreset updateInputPresetOrder saveTrackBundle updateTrackDisplaySettings deleteTrack updateTracksOrder resumePinCleanup',
  editor: 'listInputPresets getPinAudioData getPinPhotoData getAudioVendorBundle saveMapData duplicatePin updatePinDetails movePin unplacePin '
    + 'bulkUnplacePins bulkUpdatePinMetadata bulkUpdatePinStatus deletePin bulkDeletePins saveImportPhotoItem saveImportAudioItem removePinAudio',
  members: 'listMembers previewMembers applyMemberChanges listClassroomCourses listClassroomStudents',
  setup: 'initializeMap confirmAccessMigration'
};

test('every deployed global entry is classified, including member management and setup', () => {
  const { api } = membersFixture();
  const expected = Object.values(groups).join(' ').split(' ');
  const actual = Object.keys(api).filter(name => typeof api[name] === 'function' && !name.endsWith('_'));
  assert.equal(expected.length, 71);
  assert.deepEqual(actual.sort(), expected.sort());
});

test('a live student session cannot manage the map, imports, settings or storage', () => {
  for (const actor of [other, address('admin')]) {
    const f = membersFixture(actor);
    const payload = { ...f.session(), role: 'owner', scope: 'all' };
    const before = JSON.stringify(Array.from(f.sheets.values(), sheet => sheet.rows));
    assert.throws(() => f.api.confirmAccessMigration({ ...payload, confirmed: true }), /EDIT_ACCESS_DENIED/);
    for (const name of groups.settings.split(' ')) assert.throws(() => f.api[name](payload), /EDIT_ACCESS_DENIED/, name);
    for (const name of groups.storage.split(' ')) assert.match(f.api[name](payload).errorCode, /ACCESS_DENIED$/, name);
    if (actor === other) {
      for (const name of groups.manager.split(' ')) assert.throws(() => f.api[name](payload), /EDIT_ACCESS_DENIED/, name);
    }
    assert.ok(before === JSON.stringify(Array.from(f.sheets.values(), sheet => sheet.rows)));
  }
});

test('admin updates route, editor denied and lock wait invalidates a demoted admin', () => {
  const f = membersFixture(address('admin'));
  const payload = { ...f.session(), name: 'first' };
  f.api.SpreadsheetApp.flush = () => assert.equal(f.state.locked, true);
  const sheet = f.sheets.get('routes');
  assert.equal(f.api.saveRouteGroup(payload).ok, true);
  const before = JSON.stringify(sheet.rows);
  const getLock = f.api.LockService.getScriptLock;
  f.api.LockService.getScriptLock = () => {
    const lock = getLock();
    return { ...lock, tryLock() { f.roster.members[0].enabled = false; return lock.tryLock(); } };
  };
  assert.throws(() => f.api.saveRouteGroup(payload), /EDIT_ACCESS_DENIED/);
  assert.equal(JSON.stringify(sheet.rows), before);
  assert.equal(f.state.locked, false);
});

test('every editing RPC checks a current session before parsing a request or reading media', () => {
  const f = membersFixture(address('admin'));
  const payload = { ...f.session(), role: 'owner', scope: 'all', permissions: { canEdit: true } };
  const protectedNames = [groups.manager, groups.editor, groups.settings, groups.members, groups.setup, 'getMapData getAppSettings getJourney'];
  const before = JSON.stringify(Array.from(f.sheets.values(), sheet => sheet.rows));
  f.roster.revision++;
  for (const name of protectedNames.join(' ').split(' ')) {
    assert.equal(typeof f.api[name], 'function', name);
    assert.throws(() => f.api[name](payload), /EDIT_ACCESS_DENIED/, name);
  }
  assert.ok(before === JSON.stringify(Array.from(f.sheets.values(), sheet => sheet.rows)));
});

test('owner media setup rechecks the session under lock before any Drive change', () => {
  const f = membersFixture();
  const payload = f.session();
  const getLock = f.api.LockService.getScriptLock;
  f.api.LockService.getScriptLock = () => {
    const lock = getLock();
    return { ...lock, tryLock() { f.cache.clear(); return lock.tryLock(); } };
  };
  let driveCalls = 0;
  f.api.DriveApp = { getFolderById() { driveCalls++; throw new Error('unexpected Drive read'); } };
  assert.equal(f.api.ensureMediaDriveStructure(payload).errorCode, 'DRIVE_MEDIA_ACCESS_DENIED');
  assert.equal(driveCalls, 0);
  assert.equal(f.state.locked, false);
});
