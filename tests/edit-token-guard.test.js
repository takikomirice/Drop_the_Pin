const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const codeJs = fs.readFileSync(path.join(root, 'Code.js'), 'utf8');
const indexHtml = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
const sharedHtml = fs.readFileSync(path.join(root, 'shared.html'), 'utf8');

const guardedServerFunctions = [
  'listDrivePhotoImportFolder',
  'readDrivePhotoImportFile',
  'navigateToFolder',
  'getRootFolderContents',
  'getPinDriveMeta',
  'saveJourney',
  'saveRouteGroup',
  'setRoutePins',
  'putRouteCache',
  'invalidateRouteCacheForPin',
  'invalidateRouteCacheForRoute',
  'deleteRouteGroup',
  'updateRoutesOrder',
  'createShareLink',
  'listShareLinks',
  'setShareLinkEnabled',
  'deleteShareLink',
  'saveMapData',
  'saveImportPhotoItem',
  'saveImportPinItem',
  'saveImportAudioItem',
  'removePinAudio',
  'duplicatePin',
  'updatePinDetails',
  'movePin',
  'unplacePin',
  'bulkUnplacePins',
  'bulkUpdatePinMetadata',
  'bulkUpdatePinStatus',
  'deletePin',
  'bulkDeletePins',
  'resumePinCleanup',
  'updateAppSettings',
  'saveInputPreset',
  'deleteInputPreset',
  'updateInputPresetOrder',
  'saveTrackBundle',
  'updateTrackDisplaySettings',
  'deleteTrack',
  'updateTracksOrder'
];

const pinEntries = new Set([
  'saveMapData', 'saveImportPhotoItem', 'saveImportAudioItem', 'removePinAudio',
  'duplicatePin', 'updatePinDetails', 'movePin', 'unplacePin', 'bulkUnplacePins',
  'bulkUpdatePinMetadata', 'bulkUpdatePinStatus', 'deletePin', 'bulkDeletePins'
]);
const ownerEntries = new Set([
  'listDrivePhotoImportFolder', 'readDrivePhotoImportFile', 'navigateToFolder',
  'getRootFolderContents', 'getPinDriveMeta', 'updateAppSettings'
]);

const unguardedReadOnlyFunctions = [
  'doGet',
  'getMapData',
  'getAppSettings',
  'getRouteGroups',
  'getRouteCache',
  'getTracks',
  'getSharedViewData',
  'getSharedPinAudioData',
  'getSharedRoadRouteCache'
];

const clientMutationCalls = [
  'duplicatePin',
  'putRouteCache',
  'setRoutePins',
  'updateRoutesOrder',
  'updateTracksOrder',
  'updateTrackDisplaySettings',
  'updateAppSettings',
  'createShareLink',
  'setShareLinkEnabled',
  'deleteShareLink',
  'unplacePin',
  'bulkUnplacePins',
  'updatePinDetails',
  'bulkDeletePins',
  'resumePinCleanup',
  'deletePin',
  'movePin',
  'saveJourney',
  'saveRouteGroup',
  'deleteRouteGroup',
  'bulkUpdatePinMetadata',
  'bulkUpdatePinStatus',
  'getRootFolderContents',
  'navigateToFolder',
  'getPinDriveMeta',
  'saveMapData',
  'listShareLinks'
];

function assertIncludes(source, needle, message) {
  assert.ok(source.includes(needle), message || `Expected source to include ${needle}`);
}

function sourceFunctionBody(source, name) {
  const index = source.indexOf(`function ${name}(`);
  assert.notEqual(index, -1, `Expected function ${name} to exist`);
  const openIndex = source.indexOf('{', index);
  assert.notEqual(openIndex, -1, `Expected function ${name} to have a body`);
  let depth = 0;
  for (let i = openIndex; i < source.length; i += 1) {
    const char = source[i];
    if (char === '{') depth += 1;
    if (char === '}') depth -= 1;
    if (depth === 0) return source.slice(openIndex + 1, i);
  }
  assert.fail(`Could not parse function ${name}`);
}

function withGasCallExpression(source, methodName) {
  const marker = `withGAS('${methodName}'`;
  const start = source.indexOf(marker);
  assert.notEqual(start, -1, `Expected withGAS call for ${methodName}`);
  const end = source.indexOf(');', start);
  assert.notEqual(end, -1, `Expected withGAS call for ${methodName} to terminate`);
  return source.slice(start, end + 2);
}

test('server edit token assertion validates script cache entries', () => {
  assertIncludes(codeJs, 'function getEditTokenCacheKey_(token)');
  const body = sourceFunctionBody(codeJs, 'requireEditSession_');
  assertIncludes(body, 'payload.__editToken');
  assertIncludes(body, 'CacheService.getScriptCache().get(getEditTokenCacheKey_(token))');
  assertIncludes(body, "cached === '1' ? context.mode === 'legacy'");
  assertIncludes(body, 'cached === editSessionValue_(context)');
  assertIncludes(body, 'EDIT_ACCESS_DENIED');

  const issueBody = sourceFunctionBody(codeJs, 'issueEditTokenFromRequest_');
  assertIncludes(issueBody, 'CacheService.getScriptCache().put(getEditTokenCacheKey_(editToken)');
  assertIncludes(issueBody, 'EDIT_TOKEN_TTL_SECONDS');
});

test('deployed GAS and Node exports omit retired endpoints', () => {
  const gas = {};
  vm.runInNewContext(codeJs, gas);
  const exported = require('../Code.js');
  const retired = ['updatePin', 'testSaveMapData', 'testUpdatePin', 'testRouteCRUD', 'debugSpreadsheet', 'revokeShareLink'];
  assert.deepEqual({
    gas: retired.filter(name => name in gas),
    node: retired.filter(name => name in exported)
  }, { gas: [], node: [] });
});

test('server mutation and edit-management functions reject requests without an edit token', () => {
  const gas = {};
  vm.runInNewContext(codeJs, gas);
  for (const name of guardedServerFunctions) {
    if (name === 'listDrivePhotoImportFolder' || name === 'readDrivePhotoImportFile') {
      assert.equal(gas[name]({}).errorCode, 'DRIVE_IMPORT_ACCESS_DENIED', name);
    } else {
      assert.throws(() => gas[name]({}), /EDIT_ACCESS_DENIED/, name);
    }
  }
  assert.equal(gas.ensureMediaDriveStructure({}).errorCode, 'DRIVE_MEDIA_ACCESS_DENIED');
});

test('server mutation and edit-management functions assert edit token near entry', () => {
  guardedServerFunctions.forEach((name) => {
    const body = sourceFunctionBody(codeJs, name);
    const prologue = body.slice(0, 260);
    if (name === 'navigateToFolder') assertIncludes(prologue, "requireActionContext_('settings', payload)", name);
    else if (ownerEntries.has(name)) assertIncludes(prologue, 'assertEditToken_', name);
    else {
      const action = pinEntries.has(name) ? 'pin.create' : 'map.manage';
      assert.ok(prologue.includes("requireAction_('" + action + "', ")
        || prologue.includes("requireActionContext_('" + action + "', "), name);
    }
  });
});

test('read-only and shared-view server functions remain unguarded', () => {
  unguardedReadOnlyFunctions.forEach((name) => {
    const body = sourceFunctionBody(codeJs, name);
    assert.equal(body.includes('assertEditToken_'), false, `${name} should remain readable without edit token`);
  });
});

test('index mutation calls pass edit token payloads', () => {
  clientMutationCalls.forEach((methodName) => {
    const call = withGasCallExpression(indexHtml, methodName);
    assertIncludes(call, 'withEditToken(', `${methodName} call should include withEditToken`);
  });
});

test('index read-only calls are not forced through edit token', () => {
  ['getMapData', 'getRouteGroups', 'getRouteCache', 'getAppSettings'].forEach((methodName) => {
    const marker = indexHtml.includes(`withGASNoArg('${methodName}'`)
      ? `withGASNoArg('${methodName}'`
      : `withGAS('${methodName}'`;
    const start = indexHtml.indexOf(marker);
    assert.notEqual(start, -1, `Expected read-only call for ${methodName}`);
    const end = indexHtml.indexOf(');', start);
    assert.equal(indexHtml.slice(start, end + 2).includes('withEditToken('), false);
  });
});

test('shared view keeps read-only GAS calls without edit token dependency', () => {
  assertIncludes(sharedHtml, "withGAS('getSharedViewData', state.token)");
  assertIncludes(sharedHtml, "withGAS('getSharedPinAudioData', {");
  assertIncludes(sharedHtml, "withGAS('getSharedRoadRouteCache', { token: state.token, routeId: key })");
  assert.equal(sharedHtml.includes('withEditToken'), false);
  assert.equal(sharedHtml.includes('__EDIT_TOKEN__'), false);
  assert.equal(sharedHtml.includes('resumePinCleanup'), false);
});

test('public client does not expose raw edit keys', () => {
  assert.equal(indexHtml.includes('editKey='), false);
  assert.equal(sharedHtml.includes('editKey='), false);
});

const { membersFixture, other } = require('./access-harness');

test('a live editor session cannot enter any unconnected mutation or folder API', () => {
  const { api, session } = membersFixture(other);
  const payload = { ...session(), role: 'owner', scope: 'all' };
  assert.ok(payload.__editToken);
  for (const name of guardedServerFunctions) {
    if (pinEntries.has(name)) {
      // An editor can now reach individual pin checks. A stale session never can.
      assert.throws(() => api[name]({ ...payload, __editToken: 'expired' }), /EDIT_ACCESS_DENIED/, name);
      continue;
    }
    if (name === 'listDrivePhotoImportFolder' || name === 'readDrivePhotoImportFile') {
      assert.equal(api[name](payload).errorCode, 'DRIVE_IMPORT_ACCESS_DENIED', name);
    } else {
      assert.throws(() => api[name](payload), /EDIT_ACCESS_DENIED/, name);
    }
  }
  assert.equal(api.ensureMediaDriveStructure(payload).errorCode, 'DRIVE_MEDIA_ACCESS_DENIED');
});

test('public settings redact storage, do not promote a signed-in owner, and reject a forged session', () => {
  const { api, session } = membersFixture();
  for (const request of [undefined, { role: 'owner', email: 'forged' }]) {
    const settings = api.getAppSettings(request);
    assert.equal(settings.ok, true);
    assert.equal(settings.rootFolderId, '');
    assert.equal(settings.rootFolderUrl, '');
    assert.ok(Object.values(settings.permissions).every(value => value === false));
  }
  assert.ok(api.getAppSettings(session()).rootFolderId);
  for (const token of ['invalid', ['invalid'], {}, ' ']) {
    assert.throws(() => api.getAppSettings({ __editToken: token }), /EDIT_ACCESS_DENIED/);
  }
});

test('startup sends the existing session only for the editor settings request', async () => {
  for (const hasEditToken of [false, true]) {
    const calls = [];
    const client = {
      hasEditToken, state: {}, updateRootDriveLinks() {}, refreshRenameNotes() {},
      startupDiagnostics: { measurePromise: (_, run) => run() },
      withEditToken: payload => ({ ...payload, __editToken: 'synthetic' }),
      withGAS(...args) { calls.push(args); return { ok: true }; },
      withGASNoArg(...args) { calls.push(args); return { ok: true }; }
    };
    const source = fs.readFileSync(path.join(root, 'src/client/startup.js'), 'utf8');
    vm.runInNewContext(source.split('// @dtp data')[0], client);
    await client.loadAppSettings();
    assert.deepEqual(calls, [hasEditToken ? ['getAppSettings', { __editToken: 'synthetic' }] : ['getAppSettings']]);
  }
});
