const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const { makeHarness } = require('./audio-storage-harness');
const createWorkbook = require('./fixtures/v3/workbook');

const source = fs.readFileSync(path.join(__dirname, '..', 'Code.js'), 'utf8');

function workbook() {
  const { sheets, formulas } = createWorkbook();
  sheets.config.push(['EDIT_KEY', 'synthetic', '']);
  const h = makeHarness({ sheets });
  const spreadsheet = {
    getSheetByName: name => h.sheets.get(name),
    getSpreadsheetTimeZone: () => 'Asia/Tokyo'
  };
  // The existing in-memory sheet returns calculated values and empty formulas.
  for (const [name, cells] of Object.entries(formulas)) {
    const sheet = h.sheets.get(name);
    const getRange = sheet.getRange.bind(sheet);
    sheet.getRange = (row, col, height = 1, width = 1) => {
      const range = getRange(row, col, height, width);
      range.getFormulas = () => Array.from({ length: height }, (_, i) =>
        Array.from({ length: width }, (_, j) => cells[row + i]?.[col + j] || ''));
      return range;
    };
  }
  const api = vm.createContext({
    Date, console: { log() {}, warn() {} },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    Utilities: {
      formatDate(date, timeZone, pattern) {
        assert.equal(pattern, "yyyy-MM-dd'T'HH:mm:ss");
        return date.toLocaleString('sv-SE', { timeZone }).replace(' ', 'T');
      }
    },
    CacheService: { getScriptCache: () => ({ get: key => key === 'EDIT_TOKEN_fixture' ? '1' : null }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) }
  });
  vm.runInContext(source, api);
  return { api, h, sheets };
}

test('v2 workbook matches the legacy map and other supported headers with extensions after the standard columns', () => {
  const { api, sheets } = workbook();
  const blank = makeHarness({ sheets: { config: [] } }).sheets.get('config');
  api.prepareConfigSheetFirst_({ getSheetByName: () => blank });
  const headers = vm.runInContext(`({
    [SHEET_NAME]: LEGACY_MAP_INFO_HEADERS, [SHARE_LINKS_SHEET_NAME]: SHARE_LINKS_HEADERS,
    [ROUTES_SHEET_NAME]: ROUTES_HEADERS, [ROUTE_PINS_SHEET_NAME]: ROUTE_PINS_HEADERS,
    [ROUTE_CACHE_SHEET_NAME]: ROUTE_CACHE_HEADERS, [TRACKS_SHEET_NAME]: TRACKS_HEADERS,
    [TRACK_SEGMENTS_SHEET_NAME]: TRACK_SEGMENTS_HEADERS, [INPUT_PRESETS_SHEET_NAME]: INPUT_PRESET_HEADERS,
    [IMPORT_RECEIPTS_SHEET_NAME]: IMPORT_RECEIPT_HEADERS
  })`, api);
  assert.deepEqual(blank.rows[0], ['key', 'value', 'description']);
  headers.config = vm.runInContext('LEGACY_CONFIG_HEADERS_', api);
  assert.equal(Object.keys(sheets).length, 10);
  assert.deepEqual(Object.keys(sheets).sort(), Object.keys(headers).sort());
  for (const [name, rows] of Object.entries(sheets)) {
    assert.deepEqual(rows[0].slice(0, headers[name].length), Array.from(headers[name]), name);
    assert.ok(rows.length > 1, name);
    for (const row of rows) assert.equal(row.length, rows[0].length, name);
  }
});

test('v2 reads sheet-local Date, legacy blanks, preset and both media receipts without writes', () => {
  const { api, h, sheets } = workbook();
  assert.equal(api.getAppConfig_().RENAME_FILE_WITH_TITLE, 'false');
  assert.ok(sheets.map_info[1][12] instanceof Date);
  const pins = api.getMapData();
  assert.deepEqual(Array.from(pins, pin => pin.id), ['a', 'b', 'c', 'old']);
  assert.deepEqual(Array.from(pins, pin => pin.status), ['in_progress', 'done', 'on_hold', '']);
  assert.equal(pins[0].eventAt, '2026-01-02T00:05:00');
  assert.equal(pins[1].eventAt, '2026-01-02T00:10');
  assert.equal(pins[0].hasAudio, true);
  assert.ok(pins.every(pin => !('audioId' in pin)));
  const old = pins[3];
  assert.deepEqual([old.lat, old.lng, old.eventAt, old.icon, old.hasAudio], [null, null, '', 'default', false]);
  assert.throws(() => api.listInputPresets({}), /EDIT_ACCESS_DENIED/);
  assert.throws(() => api.listInputPresets({ __editToken: 'expired' }), /EDIT_ACCESS_DENIED/);
  const [preset] = api.listInputPresets({ __editToken: 'fixture' }).presets;
  assert.equal(preset.presetId, 'preset-a');
  assert.equal(preset.status, 'in_progress');
  assert.deepEqual(Array.from(preset.tags), ['観察', '春']);
  const receipts = h.sheets.get('import_receipts');
  const [photo, audio] = sheets.import_receipts.slice(1).map(row => api.findImportReceipt_(receipts, row[0]));
  assert.equal(sheets.import_receipts[1][17], '');
  assert.deepEqual([photo.mediaKind, photo.pinId, photo.fileId, photo.imageUrl],
    ['photo', 'a', pins[0].fileId, pins[0].imageUrl]);
  assert.ok(photo.sourceDriveFileId && photo.sourceDriveFileId !== photo.fileId);
  assert.equal(photo.targetFolderId, h.photosFolder.id);
  assert.equal(audio.targetFolderId, h.audioFolder.id);
  assert.deepEqual([audio.mediaKind, audio.targetPinId, audio.pinId, audio.fileId],
    ['audio', 'a', 'a', h.mapRow('a')[15]]);
  assert.equal(h.audit.sheetWrites, 0);
});

test('v2 restores ordered routes, exact road cache, and active track revisions with isolated corruption', () => {
  const { api, h } = workbook();
  const groups = api.getRouteGroups();
  assert.deepEqual(Array.from(groups, g => [g.id, g.routeMode, g.closed, ...g.pinIds]),
    [['road', 'road', false, 'a', 'b'], ['loop', 'straight', true, 'a', 'c']]);
  for (const group of groups) {
    assert.equal(group.startPinId, group.pinIds[0]);
    if (!group.closed) assert.equal(group.endPinId, group.pinIds.at(-1));
    for (const id of group.pinIds) assert.ok(h.mapRow(id));
  }
  assert.equal(api.getSharedRoadRouteCache('sample-mixed', 'road').ok, false);
  assert.equal(api.getSharedRoadRouteCache({ token: 'sample-mixed', routeId: ['road'] }).ok, false);
  const cache = api.getSharedRoadRouteCache({ token: 'sample-mixed', routeId: 'road' });
  assert.equal(cache.ok, true);
  assert.deepEqual(Array.from(cache.coords, pair => Array.from(pair)), [[35, 139], [35.01, 139]]);
  const result = api.getTracks();
  assert.equal(result.warnings.length, 0);
  assert.deepEqual(Array.from(result.tracks, t => [t.trackId, t.revisionId, t.sourceType, t.pointCount]),
    [['walk', 'rev-1', 'gpx', 2], ['path', 'rev-2', 'geojson', 2]]);
  assert.equal(result.tracks[0].segments[0].points[0].time, '2026-01-01T15:05:00.000Z');
  h.sheets.get('track_segments').rows[1][4] = '[';
  const partial = api.getTracks();
  assert.deepEqual(Array.from(partial.tracks, t => t.trackId), ['path']);
  assert.deepEqual(Array.from(partial.warnings, w => [w.trackId, w.code]), [['walk', 'TRACK_SEGMENTS_CORRUPTED']]);
});

test('sharing preserves pin filters on old links and refuses untyped routes, inactive links and out-of-scope caches', () => {
  const { api, h } = workbook();
  const mixed = api.getSharedViewData('sample-mixed');
  assert.equal(mixed.ok, true);
  assert.deepEqual(Array.from(mixed.pins, p => p.id), ['a', 'b']);
  assert.deepEqual(Array.from(mixed.pins[0].tags), ['観察', '春']);
  assert.ok(mixed.pins.every(pin => !('fileId' in pin) && !('audioId' in pin)));
  assert.equal(mixed.pins[0].hasAudio, true);
  assert.equal(mixed.pins[0].imageUrl, h.mapRow('a')[7]);
  assert.deepEqual(Array.from(mixed.routes, r => [r.type, r.id]), [['pin-route', 'road'], ['gpx-route', 'walk']]);
  const legacy = api.getSharedViewData('sample-old');
  assert.deepEqual(Array.from(legacy.pins, p => p.id), ['a', 'c']);
  assert.equal(legacy.noRoutes, true);
  assert.equal(legacy.routes.length, 0);
  const all = api.getSharedViewData('sample-all');
  assert.equal(all.ok, true);
  assert.equal(all.noRoutes, true);
  assert.equal(all.routes.length, 0);
  assert.equal(api.getSharedRoadRouteCache({ token: 'sample-all', routeId: 'road' }).ok, false);
  const none = api.getSharedViewData('sample-none');
  assert.equal(none.noRoutes, true);
  assert.equal(none.routes.length, 0);
  assert.deepEqual(Array.from(none.pins, p => p.id), Array.from(all.pins, p => p.id));
  assert.equal(api.getSharedRoadRouteCache({ token: 'sample-old', routeId: 'road' }).ok, false);
  for (const token of ['sample-off', 'sample-revoked']) {
    assert.equal(api.getSharedViewData(token).error, 'revoked_share_link');
    assert.equal(api.getSharedRoadRouteCache({ token, routeId: 'road' }).ok, false);
  }
  assert.equal(api.getSharedViewData('missing').error, 'invalid_share_link');
  h.mapRow('b')[11] = '春';
  assert.deepEqual(Array.from(api.getSharedViewData('sample-mixed').pins, p => p.id), ['a']);
  assert.equal(api.getSharedRoadRouteCache({ token: 'sample-mixed', routeId: 'road' }).ok, false);
  assert.equal(h.audit.sheetWrites, 0);
});

test('v2 editing one route preserves the other route’s extra column and formula, not just its value', () => {
  const { api, h } = workbook();
  const relations = h.sheets.get('route_pins');
  assert.deepEqual(relations.rows[1].slice(5), ['残す', 3]);
  assert.equal(api.setRoutePins({ __editToken: 'fixture', routeId: 'loop', pinIds: ['c', 'a'] }).ok, true);
  assert.deepEqual(relations.rows[1].slice(5), ['残す', '=1+2']);
  assert.deepEqual(Array.from(api.getRouteGroups()[1].pinIds), ['c', 'a']);
});
