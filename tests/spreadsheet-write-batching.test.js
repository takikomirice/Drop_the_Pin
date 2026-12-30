const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const codeJs = fs.readFileSync(path.join(root, 'Code.js'), 'utf8');
const TEST_EDIT_TOKEN = 'test-edit-token';

const MAP_INFO_HEADERS = [
  'タイムスタンプ', 'タイトル', '説明', '緯度', '経度', 'ピンの色',
  'ファイルID', '画像URL', 'ID', '参考URL一覧', '状態', 'タグ',
  'イベント時刻', '更新時刻', 'アイコン', '音声ID'
];
const ROUTES_HEADERS = [
  'routeId', 'name', 'color', 'routeMode', 'closed', 'startPinId', 'endPinId',
  'createdAt', 'updatedAt', 'orderIndex', 'visible', 'showNumbers', 'showLine', 'lineStyle'
];
const ROUTE_PINS_HEADERS = ['routeId', 'pinId', 'pinOrder', 'createdAt', 'updatedAt'];
const ROUTE_CACHE_HEADERS = ['cacheKey', 'routeId', 'coordsJson', 'provider', 'createdAt', 'expiresAt'];
const IMPORT_RECEIPT_HEADERS = [
  'idempotencyKey', 'jobId', 'itemId', 'payloadHash', 'state', 'leaseOwner',
  'leaseUntil', 'pinId', 'targetFolderId', 'tempFileName', 'fileId', 'imageUrl',
  'folderUrl', 'createdAt', 'updatedAt', 'lastErrorCode', 'sourceDriveFileId',
  'mediaKind', 'operationMode', 'targetPinId', 'cleanupFileId'
];

function importReceiptRow({ pinId, fileId, sourceDriveFileId, targetFolderId = 'managed-folder' }) {
  const values = {
    idempotencyKey: `key-${pinId}`,
    jobId: 'job',
    itemId: pinId,
    payloadHash: `hash-${pinId}`,
    state: 'completed',
    pinId,
    targetFolderId,
    fileId,
    sourceDriveFileId
  };
  return IMPORT_RECEIPT_HEADERS.map((header) => values[header] || '');
}

function cloneMatrix(matrix) {
  return matrix.map((row) => row.slice());
}

function toColumnNumber(letters) {
  return letters.split('').reduce((value, char) => value * 26 + char.charCodeAt(0) - 64, 0);
}

function parseA1(a1) {
  const match = /^([A-Z]+)(\d+)$/.exec(a1);
  if (!match) throw new Error(`Unsupported A1 notation: ${a1}`);
  return { row: Number(match[2]), column: toColumnNumber(match[1]) };
}

function createAudit() {
  return {
    reads: [],
    writes: [],
    dataRangeCalls: [],
    driveCalls: [],
    logs: [],
    errors: [],
    lock: {
      held: false,
      available: true,
      availabilitySequence: [],
      tryCalls: [],
      releaseCalls: 0,
      nestedAttempts: 0,
      maxDepth: 0
    }
  };
}

function createSheet(name, rows, formulas, audit) {
  const sheet = {
    name,
    rows: cloneMatrix(rows),
    formulas: cloneMatrix(formulas || rows.map((row) => row.map(() => ''))),
    maxRows: rows.length,
    failNextSetValues: false,
    failDeleteRowsStarts: new Set(),
    getLastRow() {
      for (let index = Math.max(this.rows.length, this.formulas.length) - 1; index >= 0; index -= 1) {
        const values = this.rows[index] || [];
        const formulasRow = this.formulas[index] || [];
        if (values.some((value) => value !== '' && value != null)
          || formulasRow.some((value) => value !== '' && value != null)) {
          return index + 1;
        }
      }
      return 0;
    },
    getLastColumn() {
      return this.rows.reduce((max, row) => Math.max(max, row.length), 0);
    },
    getMaxColumns() {
      return Math.max(26, this.getLastColumn());
    },
    getDataRange() {
      audit.dataRangeCalls.push({ sheet: name, lockHeld: audit.lock.held });
      return createRange(this, 1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn()), audit);
    },
    getRange(row, column, numRows = 1, numColumns = 1) {
      if (typeof row === 'string') {
        const parsed = parseA1(row);
        return createRange(this, parsed.row, parsed.column, 1, 1, audit);
      }
      return createRange(this, row, column, numRows, numColumns, audit);
    },
    appendRow(row) {
      const rowIndex = this.getLastRow();
      this.rows[rowIndex] = row.slice();
      this.formulas[rowIndex] = row.map(() => '');
      this.maxRows = Math.max(this.maxRows, rowIndex + 1);
      audit.writes.push({ sheet: name, method: 'appendRow', values: row.slice(), lockHeld: audit.lock.held });
    },
    getMaxRows() {
      return this.maxRows;
    },
    insertRowsAfter(afterPosition, howMany) {
      assert.equal(afterPosition, this.maxRows);
      this.maxRows += howMany;
      audit.writes.push({ sheet: name, method: 'insertRowsAfter', afterPosition, howMany, lockHeld: audit.lock.held });
    },
    deleteRow(rowPosition) {
      this.rows.splice(rowPosition - 1, 1);
      this.formulas.splice(rowPosition - 1, 1);
      this.maxRows = Math.max(0, this.maxRows - 1);
      audit.writes.push({ sheet: name, method: 'deleteRow', row: rowPosition, count: 1, lockHeld: audit.lock.held });
    },
    deleteRows(startRow, howMany) {
      audit.writes.push({ sheet: name, method: 'deleteRows', row: startRow, count: howMany, lockHeld: audit.lock.held });
      if (this.failDeleteRowsStarts.has(startRow)) throw new Error('simulated deleteRows failure');
      this.rows.splice(startRow - 1, howMany);
      this.formulas.splice(startRow - 1, howMany);
      this.maxRows = Math.max(0, this.maxRows - howMany);
    },
    setFrozenRows() {}
  };
  return sheet;
}

function ensureCell(sheet, rowIndex, columnIndex) {
  while (sheet.rows.length <= rowIndex) sheet.rows.push([]);
  while (sheet.formulas.length <= rowIndex) sheet.formulas.push([]);
  while (sheet.rows[rowIndex].length <= columnIndex) sheet.rows[rowIndex].push('');
  while (sheet.formulas[rowIndex].length <= columnIndex) sheet.formulas[rowIndex].push('');
}

function setCell(sheet, rowIndex, columnIndex, value, formula) {
  ensureCell(sheet, rowIndex, columnIndex);
  sheet.rows[rowIndex][columnIndex] = value;
  sheet.formulas[rowIndex][columnIndex] = formula || '';
}

function createRange(sheet, row, column, numRows, numColumns, audit) {
  function matrixFrom(source) {
    return Array.from({ length: numRows }, (_, rowOffset) =>
      Array.from({ length: numColumns }, (_, columnOffset) => {
        const value = (source[row - 1 + rowOffset] || [])[column - 1 + columnOffset];
        return value == null ? '' : value;
      })
    );
  }

  return {
    getValue() {
      audit.reads.push({ sheet: sheet.name, method: 'getValue', row, column, numRows, numColumns, lockHeld: audit.lock.held });
      return (sheet.rows[row - 1] || [])[column - 1] || '';
    },
    getValues() {
      audit.reads.push({ sheet: sheet.name, method: 'getValues', row, column, numRows, numColumns, lockHeld: audit.lock.held });
      return matrixFrom(sheet.rows);
    },
    getFormulas() {
      audit.reads.push({ sheet: sheet.name, method: 'getFormulas', row, column, numRows, numColumns, lockHeld: audit.lock.held });
      return matrixFrom(sheet.formulas);
    },
    setValue(value) {
      audit.writes.push({ sheet: sheet.name, method: 'setValue', row, column, numRows, numColumns, value, lockHeld: audit.lock.held });
      setCell(sheet, row - 1, column - 1, value, typeof value === 'string' && value.startsWith('=') ? value : '');
      return this;
    },
    setValues(values) {
      audit.writes.push({ sheet: sheet.name, method: 'setValues', row, column, numRows, numColumns, values: cloneMatrix(values), lockHeld: audit.lock.held });
      if (sheet.failNextSetValues) {
        sheet.failNextSetValues = false;
        throw new Error('simulated Spreadsheet write failure');
      }
      values.forEach((valuesRow, rowOffset) => {
        valuesRow.forEach((value, columnOffset) => {
          const formula = typeof value === 'string' && value.startsWith('=') ? value : '';
          setCell(sheet, row - 1 + rowOffset, column - 1 + columnOffset, value, formula);
        });
      });
      return this;
    },
    setBackground() {
      return this;
    },
    setFontColor() {
      return this;
    },
    setFontWeight() {
      return this;
    },
    clearContent() {
      audit.writes.push({ sheet: sheet.name, method: 'clearContent', row, column, numRows, numColumns, lockHeld: audit.lock.held });
      for (let rowOffset = 0; rowOffset < numRows; rowOffset += 1) {
        for (let columnOffset = 0; columnOffset < numColumns; columnOffset += 1) {
          setCell(sheet, row - 1 + rowOffset, column - 1 + columnOffset, '', '');
        }
      }
      return this;
    }
  };
}

const initialPinVersion = '2026-07-10T01:00:00.000Z';

function mapRow(overrides = {}) {
  return [
    overrides.timestamp || '2026/07/10 10:00:00',
    Object.prototype.hasOwnProperty.call(overrides, 'title') ? overrides.title : 'Original title',
    Object.prototype.hasOwnProperty.call(overrides, 'description') ? overrides.description : 'Original description',
    Object.prototype.hasOwnProperty.call(overrides, 'lat') ? overrides.lat : 35,
    Object.prototype.hasOwnProperty.call(overrides, 'lng') ? overrides.lng : 139,
    Object.prototype.hasOwnProperty.call(overrides, 'color') ? overrides.color : '#43a047',
    overrides.fileId || '',
    overrides.imageUrl || 'computed-image-url',
    overrides.id || 'pin-1',
    Object.prototype.hasOwnProperty.call(overrides, 'links') ? overrides.links : 'https://example.com/original',
    Object.prototype.hasOwnProperty.call(overrides, 'status') ? overrides.status : '対応中',
    Object.prototype.hasOwnProperty.call(overrides, 'tags') ? overrides.tags : 'alpha|beta',
    Object.prototype.hasOwnProperty.call(overrides, 'eventAt') ? overrides.eventAt : '2026-07-10T12:00',
    overrides.updatedAt || initialPinVersion,
    Object.prototype.hasOwnProperty.call(overrides, 'icon') ? overrides.icon : 'food',
    overrides.audioId || ''
  ];
}

function routeRow(id, orderIndex, name = id) {
  return [id, name, '#1e88e5', 'straight', false, '', '', '', '', orderIndex, true, true, true, 'solid'];
}

function routePinRow(routeId, pinId, pinOrder = 0, createdAt = 'created', updatedAt = 'updated') {
  return [routeId, pinId, pinOrder, createdAt, updatedAt];
}

function routeCacheRow(cacheKey, routeId, coordsJson = '[[35,139],[36,140]]', provider = 'osrm', createdAt = '2026-07-10T00:00:00.000Z', expiresAt = '') {
  return [cacheKey, routeId, coordsJson, provider, createdAt, expiresAt];
}

function nonEmptyDataRows(sheet) {
  return sheet.rows.slice(1, sheet.getLastRow()).map((row) => row.slice());
}

function writesFor(audit, sheetName, method) {
  return audit.writes.filter((write) => write.sheet === sheetName && (!method || write.method === method));
}

function createHarness(options = {}) {
  const audit = createAudit();
  audit.lock.available = options.lockAvailable !== false;
  audit.lock.availabilitySequence = Array.isArray(options.lockAvailabilitySequence)
    ? options.lockAvailabilitySequence.slice()
    : [];
  const mapRows = options.mapRows || [MAP_INFO_HEADERS, mapRow()];
  const routeRows = options.routeRows || [ROUTES_HEADERS];
  const defaultImportReceiptRows = [IMPORT_RECEIPT_HEADERS].concat(
    mapRows.slice(1).filter((row) => row[6]).map((row) => importReceiptRow({
      pinId: String(row[8] || 'pin'),
      fileId: String(row[6]),
      sourceDriveFileId: ''
    }))
  );
  const sheets = {
    map_info: createSheet('map_info', mapRows, options.mapFormulas, audit),
    config: createSheet('config', [
      ['設定項目', '値', '説明'],
      ['EDIT_KEY', 'synthetic', ''],
      ['RENAME_FILE_WITH_TITLE', options.renameFileWithTitle ? 'true' : 'false', '']
    ], null, { ...audit, reads: [] }), // isolate access checks from mutation-row read counts
    routes: createSheet('routes', routeRows, options.routeFormulas, audit),
    route_pins: createSheet('route_pins', options.routePinRows || [ROUTE_PINS_HEADERS], options.routePinFormulas, audit),
    route_cache: createSheet('route_cache', options.routeCacheRows || [ROUTE_CACHE_HEADERS], options.routeCacheFormulas, audit),
    share_links: createSheet('share_links', options.shareRows || [['createdAt', 'label', 'token', 'tags', 'tagMode', 'enabled', 'revokedAt', 'colors', 'routeIds']], null, audit)
  };
  if (options.includeImportReceipts !== false) {
    sheets.import_receipts = createSheet(
      'import_receipts',
      Object.prototype.hasOwnProperty.call(options, 'importReceiptRows')
        ? options.importReceiptRows : defaultImportReceiptRows,
      null,
      audit
    );
  }
  Object.entries(options.failDeleteRowsStarts || {}).forEach(([sheetName, starts]) => {
    (starts || []).forEach((start) => sheets[sheetName].failDeleteRowsStarts.add(start));
  });
  const spreadsheet = {
    getSheetByName(name) {
      return sheets[name] || null;
    },
    insertSheet(name) {
      const sheet = createSheet(name, [], null, audit);
      sheets[name] = sheet;
      return sheet;
    }
  };
  const lock = {
    tryLock(timeoutMs) {
      if (typeof options.beforeLockAttempt === 'function') {
        options.beforeLockAttempt({ attempt: audit.lock.tryCalls.length + 1, sheets, audit });
      }
      audit.lock.tryCalls.push(timeoutMs);
      if (audit.lock.held) {
        audit.lock.nestedAttempts += 1;
        return false;
      }
      const available = audit.lock.availabilitySequence.length > 0
        ? audit.lock.availabilitySequence.shift()
        : audit.lock.available;
      if (!available) return false;
      audit.lock.held = true;
      audit.lock.maxDepth = Math.max(audit.lock.maxDepth, 1);
      return true;
    },
    releaseLock() {
      assert.equal(audit.lock.held, true, 'releaseLock should only run while held');
      audit.lock.held = false;
      audit.lock.releaseCalls += 1;
    }
  };
  const driveFiles = {};
  (options.mapRows || mapRows).slice(1).forEach((row) => {
    if (row[6]) driveFiles[row[6]] = { name: options.driveFileName || 'original.jpg', trashed: false };
  });
  Object.entries(options.driveFiles || {}).forEach(([fileId, value]) => {
    driveFiles[fileId] = { name: value.name || 'original.jpg', trashed: value.trashed === true };
  });
  const context = {
    console: {
      error(message) { audit.errors.push(String(message)); },
      log: console.log.bind(console),
      warn: console.warn.bind(console)
    },
    Date,
    JSON,
    Set,
    Logger: { log(message) { audit.logs.push(String(message)); } },
    Session: { getScriptTimeZone: () => 'Asia/Tokyo' },
    Utilities: {
      getUuid: options.getUuid || (() => 'generated-id'),
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' },
      computeDigest: (_algorithm, value) => Array.from(crypto.createHash('sha256').update(value).digest()),
      formatDate: () => '2026/07/10 10:00:00'
    },
    CacheService: {
      getScriptCache: () => ({ get: (key) => key === `EDIT_TOKEN_${TEST_EDIT_TOKEN}` ? '1' : null })
    },
    LockService: { getScriptLock: () => lock },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => spreadsheet,
      flush() { if (options.onFlush) options.onFlush({ sheets, audit }); }
    },
    DriveApp: {
      getFileById(fileId) {
        audit.driveCalls.push({ method: 'getFileById', fileId, lockHeld: audit.lock.held });
        const file = driveFiles[fileId] || (driveFiles[fileId] = { name: 'unknown.jpg', trashed: false });
        return {
          getName() {
            audit.driveCalls.push({ method: 'getName', fileId, lockHeld: audit.lock.held });
            return file.name;
          },
          setName(name) {
            audit.driveCalls.push({ method: 'setName', fileId, name, lockHeld: audit.lock.held });
            if (options.driveRenameError) throw new Error('simulated Drive rename failure');
            file.name = name;
          },
          isTrashed() { return file.trashed; },
          setTrashed(trashed) {
            audit.driveCalls.push({ method: 'setTrashed', fileId, trashed, lockHeld: audit.lock.held });
            if ((options.driveTrashErrors || []).includes(fileId)) {
              throw new Error('simulated Drive trash failure');
            }
            file.trashed = trashed;
            if (options.afterTrash) options.afterTrash({ sheets, fileId });
          }
        };
      }
    }
  };

  vm.runInNewContext(`${codeJs}
globalThis.__writeBatchApi = {
  saveMapData,
  updatePinDetails,
  movePin,
  unplacePin,
  bulkUnplacePins,
  bulkUpdatePinStatus,
  updateRoutesOrder,
  saveRouteGroup,
  setRoutePins,
  deleteRoutePinsForRoute_,
  deletePinRelationsAndCaches_,
  deleteRouteCacheRowsForRouteIds_,
  putRouteCache,
  invalidateRouteCacheForPin,
  invalidateRouteCacheForRoute,
  deleteRouteGroup,
  deletePin,
  bulkDeletePins,
  resumePinCleanup: globalThis.resumePinCleanup,
  getRouteCache,
  readLatestRouteCacheEntryByCacheKey_,
  getSharedRoadRouteCache
};`, context);

  return { api: context.__writeBatchApi, audit, sheets, driveFiles, spreadsheet };
}

function withEditToken(payload) {
  return { ...payload, __editToken: TEST_EDIT_TOKEN };
}

function plain(value) {
  return JSON.parse(JSON.stringify(value));
}

function mapWrites(audit) {
  return audit.writes.filter((write) => write.sheet === 'map_info');
}

const mapDraft = withEditToken({requestId:'74078a36-41b5-430f-9992-3a919f4a06f3', title:'private draft', lat:35, lng:139});

for (const missing of [true, false]) {
  test('saveMapData requires explicit receipt setup before saving and replaying a draft, missing=' + missing, () => {
    const {api, audit, sheets} = createHarness({includeImportReceipts:!missing, importReceiptRows:[]});
    const before = cloneMatrix(sheets.map_info.rows);
    const result = api.saveMapData(mapDraft);
    assert.equal(result.ok, false);
    assert.equal(audit.writes.length, 0);
    assert.equal(Boolean(sheets.import_receipts), !missing);
    assert.equal(audit.lock.held, false);
    assert.match(result.error, /Copy your input/);
    assert.match(result.error, /administrator/);
    assert.match(result.error, /import_receipts/);
    assert.match(result.error, /Only if.+never.+Initial setup/);
    assert.match(result.error, /history.+Restore/);
    assert.doesNotMatch(result.error, /reload|Reload|再読み込み|private draft|test-edit-token|74078a36/);

    // After the administrator completed setup for a legacy installation or restored a valid backup.
    sheets.import_receipts = createSheet('import_receipts', [IMPORT_RECEIPT_HEADERS], null, audit);
    assert.deepEqual(sheets.import_receipts.rows, [IMPORT_RECEIPT_HEADERS]);
    const first = api.saveMapData(mapDraft);
    assert.equal(first.ok, true);
    const replay = api.saveMapData({...mapDraft, lat:42});
    assert.equal(replay.deduplicated, true);
    assert.equal(replay.id, first.id);
    assert.equal(replay.pin.lat, 35);
    assert.deepEqual(sheets.map_info.rows.slice(0, before.length), before);
    assert.equal(sheets.map_info.rows.length, before.length + 1);
    assert.equal(sheets.import_receipts.rows.length, 2);
    assert.equal(sheets.import_receipts.rows[1][4], 'completed');
    assert.equal(audit.lock.held, false);
  });
}

test('saveMapData never creates replacement history if the legacy sheet disappears before the lock', () => {
  const {api, audit, sheets} = createHarness({
    importReceiptRows:[IMPORT_RECEIPT_HEADERS.slice(0, 16)],
    beforeLockAttempt({sheets, attempt}) { if (attempt === 1) delete sheets.import_receipts; }
  });
  assert.equal(api.saveMapData(mapDraft).ok, false);
  assert.equal(sheets.import_receipts, undefined);
  assert.equal(audit.writes.length, 0);
  assert.equal(audit.lock.held, false);
  assert.equal(api.saveMapData(withEditToken({title:'legacy'})).ok, true);
  assert.equal(sheets.map_info.rows.length, 3);
});

test('saveMapData does not diagnose an inaccessible receipt sheet as an uninitialized one', () => {
  const {api, audit, sheets} = createHarness();
  sheets.import_receipts.getRange = () => { throw Error('private access details'); };
  const result = api.saveMapData(mapDraft);
  assert.equal(result.ok, false);
  assert.match(result.error, /Copy your input/);
  assert.doesNotMatch(result.error, /setup|never|missing|Restore|初期設定|未導入|見つかりません|復元|private|test-edit-token|74078a36/);
  assert.equal(audit.writes.length, 0);
  assert.equal(audit.lock.held, false);
});

test('updatePinDetails batches a full edit into one formula-preserving A:P write', () => {
  const existingRow = mapRow({ audioId: 'private-audio-id' });
  const formulas = [MAP_INFO_HEADERS.map(() => ''), existingRow.map(() => '')];
  formulas[1][7] = '=IMAGE("https://example.com/photo")';
  const harness = createHarness({ mapRows: [MAP_INFO_HEADERS, existingRow], mapFormulas: formulas });

  const result = plain(harness.api.updatePinDetails(withEditToken({
    expectedUpdatedAt: initialPinVersion, id: 'pin-1',
    title: ' Updated ',
    description: '',
    color: '#e53935',
    icon: '',
    links: [],
    status: '',
    tags: [],
    eventAt: ''
  })));

  assert.equal(result.ok, true);
  assert.deepEqual(result.links, []);
  assert.equal(harness.sheets.map_info.rows[1][1], 'Updated');
  assert.equal(harness.sheets.map_info.rows[1][2], '');
  assert.equal(harness.sheets.map_info.rows[1][5], '#e53935');
  assert.equal(harness.sheets.map_info.rows[1][9], '');
  assert.equal(harness.sheets.map_info.rows[1][10], '');
  assert.equal(harness.sheets.map_info.rows[1][11], '');
  assert.equal(harness.sheets.map_info.rows[1][12], '');
  assert.equal(harness.sheets.map_info.rows[1][14], 'default');
  assert.equal(harness.sheets.map_info.rows[1][15], 'private-audio-id');
  assert.equal(harness.sheets.map_info.formulas[1][7], '=IMAGE("https://example.com/photo")');
  assert.match(String(harness.sheets.map_info.rows[1][13]), /^\d{4}-\d{2}-\d{2}T/);
  const writes = mapWrites(harness.audit);
  assert.equal(writes.length, 1);
  assert.deepEqual({ method: writes[0].method, row: writes[0].row, column: writes[0].column, numRows: writes[0].numRows, numColumns: writes[0].numColumns }, {
    method: 'setValues', row: 2, column: 1, numRows: 1, numColumns: 16
  });
  assert.equal(writes[0].lockHeld, true);
  assert.equal(harness.audit.reads.every((read) => read.lockHeld), true);
});

test('updatePinDetails preserves omitted values while normalizing an omitted icon', () => {
  const harness = createHarness({ mapRows: [MAP_INFO_HEADERS, mapRow({ icon: 'legacy-invalid' })] });

  const result = plain(harness.api.updatePinDetails(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'Partial' })));

  const row = harness.sheets.map_info.rows[1];
  assert.equal(result.ok, true);
  assert.deepEqual(result.links, ['https://example.com/original']);
  assert.equal(row[2], 'Original description');
  assert.equal(row[5], '#43a047');
  assert.equal(row[9], 'https://example.com/original');
  assert.equal(row[10], '対応中');
  assert.equal(row[11], 'alpha|beta');
  assert.equal(row[12], '2026-07-10T12:00');
  assert.equal(row[14], 'default');
});

test('updatePinDetails keeps existing null compatibility and referenceUrls support', () => {
  let harness = createHarness({ mapRows: [MAP_INFO_HEADERS, mapRow({ icon: 'legacy-invalid' })] });

  harness.api.updatePinDetails(withEditToken({
    expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'Nulls', description: null, links: null,
    color: null, icon: null, status: null, tags: null, eventAt: null
  }));
  let row = harness.sheets.map_info.rows[1];
  assert.equal(row[2], '');
  assert.equal(row[5], '#43a047');
  assert.equal(row[9], '');
  assert.equal(row[10], '対応中');
  assert.equal(row[11], 'alpha|beta');
  assert.equal(row[12], '2026-07-10T12:00');
  assert.equal(row[14], 'default');

  harness = createHarness();
  const result = plain(harness.api.updatePinDetails(withEditToken({
    expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'References', referenceUrls: ['https://example.com/new', 'invalid']
  })));
  row = harness.sheets.map_info.rows[1];
  assert.equal(row[9], 'https://example.com/new');
  assert.deepEqual(result.links, ['https://example.com/new']);
});

test('updatePinDetails renames photos only when enabled and never while locked', () => {
  let harness = createHarness({
    renameFileWithTitle: true,
    mapRows: [MAP_INFO_HEADERS, mapRow({ fileId: 'photo-file' })]
  });
  harness.api.updatePinDetails(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'Renamed' }));
  assert.equal(harness.audit.driveCalls.some((call) => call.method === 'setName'), true);
  assert.equal(harness.audit.driveCalls.every((call) => call.lockHeld === false), true);

  harness = createHarness({
    renameFileWithTitle: false,
    mapRows: [MAP_INFO_HEADERS, mapRow({ fileId: 'photo-file' })]
  });
  harness.api.updatePinDetails(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'No rename' }));
  assert.equal(harness.audit.driveCalls.length, 0);

  harness = createHarness({ renameFileWithTitle: true });
  harness.api.updatePinDetails(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'No photo' }));
  assert.equal(harness.audit.driveCalls.length, 0);
});

test('updatePinDetails never renames a directly linked Drive import source', () => {
  const harness = createHarness({
    renameFileWithTitle: true,
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-source', fileId: 'source-file' })],
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-source', fileId: 'source-file', sourceDriveFileId: 'source-file'
      })
    ]
  });

  const result = plain(harness.api.updatePinDetails(withEditToken({
    expectedUpdatedAt: initialPinVersion, id: 'pin-source', title: 'Source stays unchanged'
  })));

  assert.equal(result.ok, true);
  assert.equal(harness.sheets.map_info.rows[1][1], 'Source stays unchanged');
  assert.equal(harness.audit.driveCalls.length, 0);
  assert.equal(harness.driveFiles['source-file'].name, 'original.jpg');
});

test('updatePinDetails fails closed on Drive rename when ownership receipts are missing', () => {
  const harness = createHarness({
    includeImportReceipts: false,
    renameFileWithTitle: true,
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-unknown', fileId: 'unknown-file' })]
  });

  const result = plain(harness.api.updatePinDetails(withEditToken({
    expectedUpdatedAt: initialPinVersion, id: 'pin-unknown', title: 'Metadata only'
  })));

  assert.equal(result.ok, true);
  assert.equal(harness.sheets.map_info.rows[1][1], 'Metadata only');
  assert.equal(harness.audit.driveCalls.length, 0);
  assert.equal(harness.driveFiles['unknown-file'].name, 'original.jpg');
});

test('updatePinDetails also fails closed when the ownership receipt row is missing', () => {
  const harness = createHarness({
    importReceiptRows: [IMPORT_RECEIPT_HEADERS],
    renameFileWithTitle: true,
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-unknown-row', fileId: 'unknown-row-file' })]
  });

  const result = plain(harness.api.updatePinDetails(withEditToken({
    expectedUpdatedAt: initialPinVersion, id: 'pin-unknown-row', title: 'Metadata only'
  })));

  assert.equal(result.ok, true);
  assert.equal(harness.sheets.map_info.rows[1][1], 'Metadata only');
  assert.equal(harness.audit.driveCalls.length, 0);
  assert.equal(harness.driveFiles['unknown-row-file'].name, 'original.jpg');
});

test('Drive rename failure reports only the incomplete rename after commit and lock release', () => {
  const harness = createHarness({
    renameFileWithTitle: true,
    driveRenameError: true,
    mapRows: [MAP_INFO_HEADERS, mapRow({ fileId: 'photo-file' })]
  });

  const result = harness.api.updatePinDetails(withEditToken({
    expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'Committed title'
  }));
  assert.equal(result.ok, true);
  assert.equal(result.photoNameSyncIncomplete, true);
  assert.equal(result.updatedAt, harness.sheets.map_info.rows[1][13]);
  assert.doesNotMatch(JSON.stringify(result), /simulated/);
  assert.equal(harness.audit.driveCalls.filter(call => call.method === 'setName').length, 1);
  assert.equal(harness.driveFiles['photo-file'].name, 'original.jpg');
  assert.equal(harness.sheets.map_info.rows[1][1], 'Committed title');
  assert.equal(harness.audit.lock.held, false);
  assert.equal(harness.audit.lock.releaseCalls, 1);
  assert.equal(harness.audit.driveCalls.every((call) => call.lockHeld === false), true);
});

test('lock failure returns a retry message without Spreadsheet access', () => {
  const harness = createHarness({ lockAvailable: false });

  const result = plain(harness.api.updatePinDetails(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'Blocked' })));

  assert.deepEqual(result, { ok: false, errorCode: 'SPREADSHEET_MUTATION_BUSY', error: 'Another update is in progress. Wait a moment and try again.' });
  assert.equal(harness.audit.reads.length, 0);
  assert.equal(harness.audit.writes.length, 0);
  assert.equal(harness.audit.lock.releaseCalls, 0);
  assert.equal(harness.audit.lock.tryCalls.length, 1);
  assert.equal(Number.isFinite(harness.audit.lock.tryCalls[0]), true);
});

test('Spreadsheet exceptions release the shared lock', () => {
  const harness = createHarness();
  harness.sheets.map_info.failNextSetValues = true;

  assert.throws(
    () => harness.api.updatePinDetails(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1', title: 'Fails' })),
    /simulated Spreadsheet write failure/
  );
  assert.equal(harness.audit.lock.held, false);
  assert.equal(harness.audit.lock.releaseCalls, 1);
});

test('movePin and unplacePin retain two narrow writes under the lock', () => {
  let harness = createHarness();
  let result = plain(harness.api.movePin(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1', lat: 36, lng: 140 })));
  assert.equal(result.ok, true);
  let writes = mapWrites(harness.audit);
  assert.equal(writes.length, 2);
  assert.deepEqual(writes.map((write) => [write.column, write.numColumns]), [[4, 2], [14, 1]]);
  assert.equal(writes.every((write) => write.lockHeld), true);

  harness = createHarness();
  result = plain(harness.api.unplacePin(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1' })));
  assert.equal(result.ok, true);
  writes = mapWrites(harness.audit);
  assert.equal(writes.length, 2);
  assert.deepEqual(writes.map((write) => [write.column, write.numColumns]), [[4, 2], [14, 1]]);
  assert.equal(writes.every((write) => write.lockHeld), true);
});

test('unplacePin clears coordinates and invalidates only routes that contain the pin under one lock', () => {
  const routePinRows = [
    ROUTE_PINS_HEADERS,
    routePinRow('route-target', 'pin-1'),
    routePinRow('route-other', 'pin-2')
  ];
  const routeCacheRows = [
    ROUTE_CACHE_HEADERS,
    routeCacheRow('target-cache', 'route-target'),
    routeCacheRow('other-cache', 'route-other')
  ];
  const harness = createHarness({ routePinRows, routeCacheRows });
  const originalRoutePins = cloneMatrix(harness.sheets.route_pins.rows);

  const result = plain(harness.api.unplacePin(withEditToken({ expectedUpdatedAt: initialPinVersion, id: 'pin-1' })));

  assert.deepEqual(result, { ok: true, updatedAt: harness.sheets.map_info.rows[1][13] });
  assert.deepEqual(harness.sheets.map_info.rows[1].slice(3, 5), ['', '']);
  assert.match(String(harness.sheets.map_info.rows[1][13]), /^\d{4}-\d{2}-\d{2}T/);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-other']);
  assert.deepEqual(harness.sheets.route_pins.rows, originalRoutePins);
  assert.equal(harness.audit.reads.every((read) => read.lockHeld), true);
  assert.equal(harness.audit.writes.every((write) => write.lockHeld), true);
  assert.equal(harness.audit.lock.releaseCalls, 1);
  assert.equal(harness.audit.lock.held, false);
});

test('bulk unplace scans 20 pins once and writes only coordinates and versions under one lock', () => {
  const pins = Array.from({length:20}, (_, i) => ({id: 'p' + i, expectedUpdatedAt: '2099-01-01T00:00:00.000Z'}));
  const mapRows = [MAP_INFO_HEADERS, ...pins.map(p => [...mapRow({id:p.id, updatedAt:p.expectedUpdatedAt}), 'keep'])];
  const routePinRows = [ROUTE_PINS_HEADERS, ...pins.map((p,i) => routePinRow('route', p.id, i))];
  const routeCacheRows = [ROUTE_CACHE_HEADERS, routeCacheRow('cached', 'route')];
  let flushes = 0;
  const {api, audit, sheets} = createHarness({mapRows, routePinRows, routeCacheRows,
    onFlush({audit}) { assert.ok(audit.lock.held); flushes++; }});
  sheets.map_info.formulas[1][7] = '=IMAGE(G2)';
  const result = plain(api.bulkUnplacePins(withEditToken({pins})));
  assert.deepEqual(result, {ok:true, failedIds:[], updated:pins.map(p => ({id:p.id, updatedAt:'2099-01-01T00:00:00.001Z'}))});
  for (let i = 1; i <= pins.length; i++) {
    const row = mapRows[i].slice();
    row[3] = row[4] = '';
    row[13] = '2099-01-01T00:00:00.001Z';
    assert.deepEqual(sheets.map_info.rows[i], row);
  }
  assert.equal(sheets.map_info.formulas[1][7], '=IMAGE(G2)');
  assert.deepEqual(audit.reads.filter(r => r.sheet === 'map_info').map(r => [r.method, r.numRows]),
    [['getValues', 1], ['getFormulas', 1], ['getValues', 20]]);
  assert.equal(audit.reads.filter(r => r.sheet === 'route_pins').length, 1);
  assert.deepEqual(mapWrites(audit).map(w => [w.column,w.numRows,w.numColumns]).sort(), [[14,20,1],[4,20,2]]);
  assert.deepEqual(nonEmptyDataRows(sheets.route_cache), []);
  assert.deepEqual(sheets.route_pins.rows, routePinRows);
  assert.ok([...audit.reads,...audit.writes].every(item => item.lockHeld));
  assert.equal(audit.lock.releaseCalls, 1);
  assert.equal(audit.lock.held, false);
  assert.equal(flushes, 1);
});

test('bulk unplace checks every version under lock and keeps failed IDs and unrelated caches intact', () => {
  const mapRows = [MAP_INFO_HEADERS, ...['p1','p2','p3','p4','p4'].map(id => mapRow({id,updatedAt:'before'}))];
  mapRows[3][13] = '';
  const routePinRows = [ROUTE_PINS_HEADERS, ...['p1','p2','p3','p4'].map(id => routePinRow('r'+id, id))];
  const routeCacheRows = [ROUTE_CACHE_HEADERS, ...['p1','p2','p3','p4'].map(id => routeCacheRow(id, 'r'+id))];
  const {api, audit, sheets} = createHarness({mapRows, routePinRows, routeCacheRows,
    beforeLockAttempt({sheets}) { sheets.map_info.rows[2][13] = 'newer'; }});
  const pins = ['p3','p2','missing','p1','p4'].map(id => ({id,expectedUpdatedAt:id === 'p3' ? '' : 'before'}));
  const result = plain(api.bulkUnplacePins(withEditToken({pins})));
  assert.deepEqual(result, {ok:true, failedIds:['p2','missing','p4'], updated:[
    {id:'p3',updatedAt:sheets.map_info.rows[3][13]}, {id:'p1',updatedAt:sheets.map_info.rows[1][13]}
  ]});
  assert.equal(sheets.map_info.rows[2][13], 'newer');
  assert.deepEqual(sheets.map_info.rows.slice(1).map(row => row[3]), ['',35,'',35,35]);
  assert.deepEqual(nonEmptyDataRows(sheets.route_cache).map(row => row[0]), ['p2','p4']);
  assert.equal(audit.lock.held, false);
});

test('bulk unplace invalidates only exact ID matches including prototype-like route and pin names', () => {
  const {api,sheets} = createHarness({
    mapRows:[MAP_INFO_HEADERS, mapRow({id:'__proto__',updatedAt:'old'})],
    routePinRows:[ROUTE_PINS_HEADERS,routePinRow('__proto__','__proto__'),routePinRow('other','constructor')],
    routeCacheRows:[ROUTE_CACHE_HEADERS,routeCacheRow('a','__proto__'),routeCacheRow('b','other'),routeCacheRow('c','toString')]
  });
  const result = api.bulkUnplacePins(withEditToken({pins:[{id:'__proto__',expectedUpdatedAt:'old'}]}));
  assert.equal(result.updated.length, 1);
  assert.deepEqual(nonEmptyDataRows(sheets.route_cache).map(row => row[0]), ['b','c']);
});

test('bulk unplace validates token, IDs and mandatory versions before taking a lock, even for one pin', () => {
  const {api, audit, sheets} = createHarness();
  const pin = {id:'pin-1', expectedUpdatedAt:sheets.map_info.rows[1][13]};
  assert.throws(() => api.bulkUnplacePins({pins:[pin]}), /EDIT_ACCESS_DENIED/);
  const inheritedVersion = Object.assign(Object.create(pin), {id:pin.id});
  for (const pins of [[], [null], [{id:pin.id}], [inheritedVersion], [pin,pin], [{...pin,id:''}], [{...pin,expectedUpdatedAt:null}]]) {
    assert.equal(api.bulkUnplacePins(withEditToken({pins})).ok, false);
  }
  assert.equal(audit.lock.tryCalls.length, 0);
  audit.lock.available = false;
  assert.equal(api.bulkUnplacePins(withEditToken({pins:[pin]})).ok, false);
  assert.equal(audit.reads.length, 0);
  audit.lock.available = true;
  assert.deepEqual(plain(api.bulkUnplacePins(withEditToken({pins:[pin]}))),
    {ok:true, failedIds:[], updated:[{id:pin.id, updatedAt:sheets.map_info.rows[1][13]}]});
  assert.deepEqual(sheets.map_info.rows[1].slice(3,5), ['','']);
  assert.deepEqual(plain(api.bulkUnplacePins(withEditToken({pins:[pin]}))).failedIds, [pin.id]);
  assert.equal(audit.lock.held, false);
});

test('bulk unplace isolates a failed run and does not report success on a failed flush', () => {
  const mapRows = [MAP_INFO_HEADERS, ...['a','b','c'].map(id => mapRow({id,updatedAt:'before'}))];
  const payload = withEditToken({pins:['a','c'].map(id => ({id,expectedUpdatedAt:'before'}))});
  const {api, audit, sheets} = createHarness({mapRows});
  sheets.map_info.failNextSetValues = true;
  const result = plain(api.bulkUnplacePins(payload));
  assert.equal(result.updated.length, 1);
  assert.equal(result.failedIds.length, 1);
  const [changed, failed] = [result.updated[0].id, result.failedIds[0]].map(id => sheets.map_info.rows.find(row => row[8] === id));
  assert.deepEqual(changed.slice(3,5), ['','']);
  assert.equal(changed[13], result.updated[0].updatedAt);
  assert.deepEqual(failed.slice(3,5), [35,139]);
  assert.equal(failed[13], 'before');
  assert.equal(audit.lock.held, false);
  const flush = createHarness({mapRows, onFlush() { throw new Error('failed flush'); }});
  assert.throws(() => flush.api.bulkUnplacePins(payload), /failed flush/);
  assert.equal(flush.audit.lock.held, false);
});

test('bulk unplace reconciles a partially applied coordinate write before invalidating caches', () => {
  const pins = ['p1','p2'].map(id => ({id,expectedUpdatedAt:'before'}));
  const {api, sheets, audit} = createHarness({
    mapRows:[MAP_INFO_HEADERS,...pins.map(p => mapRow({id:p.id,updatedAt:p.expectedUpdatedAt}))],
    routePinRows:[ROUTE_PINS_HEADERS,routePinRow('r1','p1'),routePinRow('r2','p2')],
    routeCacheRows:[ROUTE_CACHE_HEADERS,routeCacheRow('one','r1'),routeCacheRow('two','r2')]
  });
  const sheet = sheets.map_info;
  const getRange = sheet.getRange.bind(sheet);
  sheet.getRange = (row, column, count, width) => {
    const range = getRange(row, column, count, width);
    if (column === 4 && width === 2) range.setValues = values => {
      getRange(row, column, 1, width).setValues([values[0]]);
      throw new Error('partial write');
    };
    return range;
  };
  assert.deepEqual(plain(api.bulkUnplacePins(withEditToken({pins}))), {
    ok:true, updated:[{id:'p1',updatedAt:sheet.rows[1][13]}], failedIds:['p2']
  });
  assert.deepEqual(nonEmptyDataRows(sheets.route_cache).map(row => row[0]), ['two']);
  assert.deepEqual(sheet.rows[2].slice(3,5), [35,139]);
  assert.equal(audit.lock.held, false);
});

for (const failure of ['before coordinates', 'after coordinates', 'version only']) {
  test('bulk unplace invalidates only affected routes when verification also fails, ' + failure, () => {
    const ids = ['a','b','c'];
    const pins = ['a','c'].map(id => ({id, expectedUpdatedAt:'before'}));
    const routePinRows = [ROUTE_PINS_HEADERS,...ids.map(id => routePinRow('r'+id,id))];
    let flushes = 0;
    const {api, sheets, audit} = createHarness({
      mapRows:[MAP_INFO_HEADERS,...ids.map(id => mapRow({id, updatedAt:'before'}))],
      routePinRows,
      routeCacheRows:[ROUTE_CACHE_HEADERS,...ids.map(id => routeCacheRow(id,'r'+id))],
      onFlush({audit}) { assert.ok(audit.lock.held); flushes++; }
    });
    const sheet = sheets.map_info;
    sheet.formulas[1][7] = '=IMAGE(G2)';
    sheets.route_cache.formulas[2][5] = '=TODAY()+1';
    const getRange = sheet.getRange.bind(sheet);
    const versionOnly = failure === 'version only';
    let failedReads = 0;
    sheet.getRange = (row, column, count, width) => {
      const range = getRange(row, column, count, width);
      if (row === 2 && column === (versionOnly ? 14 : 4) && width === (versionOnly ? 1 : 2)) {
        const write = range.setValues.bind(range);
        range.setValues = values => {
          if (failure !== 'before coordinates') write(values);
          throw Error('write interrupted');
        };
      }
      if (row === 2 && column === 4 && width > 2) {
        range.getValues = () => { failedReads++; throw Error('verification interrupted'); };
      }
      return range;
    };
    const result = plain(api.bulkUnplacePins(withEditToken({pins})));
    if (!versionOnly) assert.equal(failedReads, 1);
    assert.deepEqual(result, {ok:true, failedIds:['a'], updated:[{id:'c',updatedAt:sheet.rows[3][13]}]});
    assert.deepEqual(sheet.rows[1].slice(3,5), failure === 'after coordinates' ? ['',''] : [35,139]);
    assert.deepEqual(sheet.rows[3].slice(3,5), ['','']);
    assert.notEqual(sheet.rows[1][13], 'before');
    assert.notEqual(sheet.rows[3][13], 'before');
    assert.equal(sheet.rows[2][13], 'before');
    assert.equal(sheet.formulas[1][7], '=IMAGE(G2)');
    assert.deepEqual(sheets.route_pins.rows, routePinRows);
    assert.deepEqual(nonEmptyDataRows(sheets.route_cache).map(row => row[0]), versionOnly ? ['a','b'] : ['b']);
    assert.equal(sheets.route_cache.formulas[versionOnly ? 2 : 1][5], '=TODAY()+1');
    assert.ok([...audit.reads,...audit.writes].every(item => item.lockHeld));
    assert.equal(flushes, 1);
    assert.equal(audit.lock.releaseCalls, 1);
    assert.equal(audit.lock.held, false);
  });
}

test('bulk unplace invalidates a partially cleared coordinate pair without claiming success', () => {
  const {api, sheets} = createHarness({
    routePinRows:[ROUTE_PINS_HEADERS,routePinRow('r','pin-1')],
    routeCacheRows:[ROUTE_CACHE_HEADERS,routeCacheRow('cached','r')]
  });
  const sheet = sheets.map_info;
  const getRange = sheet.getRange.bind(sheet);
  sheet.getRange = (...args) => {
    const range = getRange(...args);
    if (args[1] === 4 && args[3] === 2) range.setValues = () => {
      getRange(2, 4).setValue('');
      throw Error('partial coordinate write');
    };
    return range;
  };
  const pins = [{id:'pin-1',expectedUpdatedAt:sheet.rows[1][13]}];
  assert.deepEqual(plain(api.bulkUnplacePins(withEditToken({pins}))), {ok:true, updated:[], failedIds:['pin-1']});
  assert.deepEqual(nonEmptyDataRows(sheets.route_cache), []);
});

test('bulk unplace flushes before releasing the lock even if cache rewriting fails', () => {
  let flushes = 0;
  const {api, sheets, audit} = createHarness({
    routePinRows:[ROUTE_PINS_HEADERS,routePinRow('r','pin-1')],
    routeCacheRows:[ROUTE_CACHE_HEADERS,routeCacheRow('cached','r')],
    onFlush({audit}) { assert.ok(audit.lock.held); flushes++; }
  });
  sheets.route_cache.failNextSetValues = true;
  const pins = [{id:'pin-1',expectedUpdatedAt:sheets.map_info.rows[1][13]}];
  assert.throws(() => api.bulkUnplacePins(withEditToken({pins})), /write failure/);
  assert.deepEqual(sheets.map_info.rows[1].slice(3,5), ['','']);
  assert.equal(flushes, 1);
  assert.equal(audit.lock.held, false);
});

test('an edit and a move use separate locks and reject stale versions in both directions', () => {
  const { api, audit, sheets } = createHarness();
  const row = sheets.map_info.rows[1];
  const originalVersion = row[13];
  const edit = api.updatePinDetails(withEditToken({
    id: 'pin-1', title: 'Edited', expectedUpdatedAt: originalVersion
  }));
  assert.equal(edit.ok, true);
  assert.equal(edit.updatedAt, row[13]);
  assert.notEqual(edit.updatedAt, originalVersion);

  const move = { id: 'pin-1', lat: 36, lng: 140 };
  const staleMove = api.movePin(withEditToken({ ...move, expectedUpdatedAt: originalVersion }));
  assert.equal(staleMove.ok, false);
  assert.match(staleMove.error, /Updated elsewhere/);
  assert.equal(audit.writes.length, 1);
  assert.deepEqual(row.slice(3, 5), [35, 139]);

  const moved = api.movePin(withEditToken({ ...move, expectedUpdatedAt: edit.updatedAt }));
  assert.equal(moved.ok, true);
  assert.equal(moved.updatedAt, row[13]);
  assert.notEqual(moved.updatedAt, edit.updatedAt);
  const staleEdit = api.updatePinDetails(withEditToken({
    id: 'pin-1', title: 'Stale', expectedUpdatedAt: edit.updatedAt
  }));
  assert.equal(staleEdit.ok, false);
  assert.match(staleEdit.error, /Updated elsewhere/);
  assert.equal(audit.writes.length, 3);
  assert.equal(row[1], 'Edited');
  assert.deepEqual(row.slice(3, 5), [36, 140]);
  assert.equal(audit.lock.tryCalls.length, 4);
  assert.equal(audit.lock.releaseCalls, 4);
  assert.equal(audit.lock.nestedAttempts, 0);
  assert.equal(audit.lock.held, false);
});

test('bulkUpdatePinStatus deduplicates IDs and writes selected versions before status', () => {
  const harness = createHarness({ mapRows: [
    MAP_INFO_HEADERS,
    mapRow({ id: 'pin-a', status: '未対応' }),
    mapRow({ id: 'pin-b', status: '未対応' }),
    mapRow({ id: 'pin-c', status: '未対応' })
  ] });

  const result = plain(harness.api.bulkUpdatePinStatus(withEditToken({
    ids: ['pin-a', 'pin-a', 'pin-c'], status: '完了',
    versions: ['pin-a', 'pin-c'].map(id => ({ id, expectedUpdatedAt: initialPinVersion }))
  })));

  assert.equal(result.ok, true);
  assert.equal(result.updatedCount, 2);
  assert.deepEqual(result.updates.map(update => update.id), ['pin-a', 'pin-c']);
  assert.equal(harness.sheets.map_info.rows[1][10], 'done');
  assert.equal(harness.sheets.map_info.rows[2][10], '未対応');
  assert.equal(harness.sheets.map_info.rows[3][10], 'done');
  assert.deepEqual(result.updates.map(update => update.updatedAt), [1, 3].map(i => harness.sheets.map_info.rows[i][13]));
  assert.deepEqual(mapWrites(harness.audit).map(write => [write.column, write.row]), [[14, 2], [14, 4], [11, 2], [11, 4]]);
  assert.equal(harness.audit.writes.every(write => write.lockHeld), true);
  assert.equal(harness.audit.reads.every(read => read.lockHeld), true);
});

test('bulkUpdatePinStatus validates empty IDs and invalid status before locking', () => {
  let harness = createHarness();
  let result = plain(harness.api.bulkUpdatePinStatus(withEditToken({ ids: [], status: '完了' })));
  assert.equal(result.ok, false);
  assert.equal(harness.audit.lock.tryCalls.length, 0);

  harness = createHarness();
  result = plain(harness.api.bulkUpdatePinStatus(withEditToken({ ids: ['pin-1'], status: 'invalid' })));
  assert.equal(result.ok, false);
  assert.equal(harness.audit.lock.tryCalls.length, 0);
});

test('bulkUpdatePinStatus rejects the whole selection if one ID disappeared', () => {
  const harness = createHarness();
  const ids = ['pin-1', 'missing'];
  const versions = ids.map(id => ({ id, expectedUpdatedAt: initialPinVersion }));
  const result = harness.api.bulkUpdatePinStatus(withEditToken({ ids, versions, status: '完了' }));
  assert.equal(result.ok, false);
  assert.match(result.error, /reload/i);
  assert.equal(harness.audit.writes.length, 0);
});

test('bulkUpdatePinStatus batches contiguous rows across 500 pins', () => {
  const ids = Array.from({ length: 501 }, (_, i) => `pin-${i}`);
  const versions = ids.map(id => ({ id, expectedUpdatedAt: initialPinVersion }));
  const harness = createHarness({ mapRows: [MAP_INFO_HEADERS, ...ids.map(id => mapRow({ id, status: '未対応' }))] });
  const result = harness.api.bulkUpdatePinStatus(withEditToken({ ids, versions, status: '対応中' }));
  assert.equal(result.updatedCount, 501);
  assert.equal(result.updates.length, 501);
  assert.deepEqual(mapWrites(harness.audit).map(write => [write.column, write.numRows]), [[14, 501], [11, 501]]);
});

test('updateRoutesOrder writes one J range and keeps unspecified physical order and formulas', () => {
  const routeRows = [
    ROUTES_HEADERS,
    routeRow('route-a', 8),
    ['', '', '', '', '', '', '', '', '', 77, '', '', '', ''],
    routeRow('route-b', 3),
    routeRow('route-c', 4)
  ];
  const formulas = routeRows.map((row) => row.map(() => ''));
  formulas[2][9] = '=ROW()';
  const harness = createHarness({ routeRows, routeFormulas: formulas });

  const result = plain(harness.api.updateRoutesOrder(withEditToken({ orderedIds: ['route-c'] })));

  assert.equal(result.ok, true);
  assert.deepEqual(result.routeGroups.map((group) => group.routeId), ['route-c', 'route-a', 'route-b']);
  assert.equal(harness.sheets.routes.rows[1][9], 1);
  assert.equal(harness.sheets.routes.rows[3][9], 2);
  assert.equal(harness.sheets.routes.rows[4][9], 0);
  assert.equal(harness.sheets.routes.formulas[2][9], '=ROW()');
  const routeWrites = harness.audit.writes.filter((write) => write.sheet === 'routes');
  assert.equal(routeWrites.length, 1);
  assert.deepEqual([routeWrites[0].method, routeWrites[0].row, routeWrites[0].column, routeWrites[0].numRows, routeWrites[0].numColumns], ['setValues', 2, 10, 4, 1]);
  assert.equal(routeWrites[0].lockHeld, true);
  assert.equal(harness.audit.reads.every((read) => read.lockHeld), true);
});

test('updateRoutesOrder supports full, one-route, and zero-route orders', () => {
  let harness = createHarness({ routeRows: [ROUTES_HEADERS, routeRow('a', 0), routeRow('b', 1)] });
  let result = plain(harness.api.updateRoutesOrder(withEditToken({ orderedIds: ['b', 'a'] })));
  assert.deepEqual(result.routeGroups.map((group) => group.routeId), ['b', 'a']);
  assert.equal(harness.audit.writes.filter((write) => write.sheet === 'routes').length, 1);

  harness = createHarness({ routeRows: [ROUTES_HEADERS, routeRow('only', 9)] });
  result = plain(harness.api.updateRoutesOrder(withEditToken({ orderedIds: [] })));
  assert.deepEqual(result.routeGroups.map((group) => group.routeId), ['only']);
  assert.equal(harness.sheets.routes.rows[1][9], 0);

  harness = createHarness({ routeRows: [ROUTES_HEADERS] });
  result = plain(harness.api.updateRoutesOrder(withEditToken({ orderedIds: [] })));
  assert.deepEqual(result, { ok: true, routeGroups: [] });
  assert.equal(harness.audit.writes.filter((write) => write.sheet === 'routes').length, 0);
});

test('updateRoutesOrder rejects duplicate and missing route IDs before writing', () => {
  let harness = createHarness({ routeRows: [ROUTES_HEADERS, routeRow('a', 0)] });
  let result = plain(harness.api.updateRoutesOrder(withEditToken({ orderedIds: ['a', 'a'] })));
  assert.deepEqual(result, { ok: false, error: 'duplicate_route_id', routeId: 'a' });
  assert.equal(harness.audit.writes.length, 0);

  harness = createHarness({ routeRows: [ROUTES_HEADERS, routeRow('a', 0)] });
  result = plain(harness.api.updateRoutesOrder(withEditToken({ orderedIds: ['missing'] })));
  assert.deepEqual(result, { ok: false, error: 'route_not_found', routeId: 'missing' });
  assert.equal(harness.audit.writes.length, 0);
});

test('setRoutePins replaces memberships with one padded fixed-width write and preserves the header and other routes', () => {
  const originalHeader = ROUTE_PINS_HEADERS.slice();
  const harness = createHarness({
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0), routeRow('route-b', 1)],
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'new-pin' }), mapRow({ id: 'other-1' }), mapRow({ id: 'other-2' })],
    routePinRows: [
      ROUTE_PINS_HEADERS,
      routePinRow('route-a', 'old-1', 0, 'old-created-1', 'old-updated-1'),
      routePinRow('route-b', 'other-1', 0, 'keep-created-1', 'keep-updated-1'),
      routePinRow('route-a', 'old-2', 1, 'old-created-2', 'old-updated-2'),
      routePinRow('route-b', 'other-2', 1, 'keep-created-2', 'keep-updated-2'),
      routePinRow('route-a', 'old-3', 2, 'old-created-3', 'old-updated-3')
    ]
  });

  const result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds: ['new-pin'] })));

  assert.deepEqual(result, { ok: true, routeId: 'route-a', pinIds: ['new-pin'] });
  assert.deepEqual(harness.sheets.route_pins.rows[0], originalHeader);
  const rows = nonEmptyDataRows(harness.sheets.route_pins);
  assert.deepEqual(rows.slice(0, 2), [
    routePinRow('route-b', 'other-1', 0, 'keep-created-1', 'keep-updated-1'),
    routePinRow('route-b', 'other-2', 1, 'keep-created-2', 'keep-updated-2')
  ]);
  assert.equal(rows[2][0], 'route-a');
  assert.equal(rows[2][1], 'new-pin');
  assert.equal(rows[2][2], 0);
  assert.equal(rows[2][3], rows[2][4]);
  assert.match(String(rows[2][3]), /^\d{4}-\d{2}-\d{2}T/);
  assert.equal(writesFor(harness.audit, 'route_pins', 'setValues').length, 1);
  assert.equal(writesFor(harness.audit, 'route_pins', 'deleteRow').length, 0);
  assert.equal(writesFor(harness.audit, 'route_pins', 'deleteRows').length, 0);
  assert.equal(writesFor(harness.audit, 'route_pins', 'appendRow').length, 0);
  const rewrite = writesFor(harness.audit, 'route_pins', 'setValues')[0];
  assert.deepEqual([rewrite.row, rewrite.column, rewrite.numRows, rewrite.numColumns], [2, 1, 5, 5]);
  assert.deepEqual(plain(rewrite.values.slice(3)), [new Array(5).fill(''), new Array(5).fill('')]);
  assert.equal(rewrite.lockHeld, true);
  assert.equal(harness.audit.lock.tryCalls.length, 1);
  assert.equal(harness.audit.lock.releaseCalls, 1);
  assert.equal(harness.audit.lock.held, false);
  assert.equal(harness.audit.dataRangeCalls.filter((call) => call.sheet === 'route_pins').length, 0);
  assert.equal(harness.audit.reads.filter((read) => read.sheet === 'route_pins' && read.method === 'getValues').length, 1);
  assert.equal(harness.audit.driveCalls.length, 0);
});

test('setRoutePins supports zero, one, multiple, and MAX_ROUTE_PINS memberships', () => {
  function run(pinCount, existingRows = []) {
    const pinIds = Array.from({ length: pinCount }, (_, index) => `pin-${index}`);
    const harness = createHarness({
      routeRows: [ROUTES_HEADERS, routeRow('route-a', 0)],
      mapRows: [MAP_INFO_HEADERS].concat(pinIds.map((id) => mapRow({ id }))),
      routePinRows: [ROUTE_PINS_HEADERS].concat(existingRows)
    });
    const result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds })));
    return { harness, result, pinIds };
  }

  let execution = run(0, [routePinRow('route-a', 'legacy', 0)]);
  assert.deepEqual(execution.result, { ok: true, routeId: 'route-a', pinIds: [] });
  assert.equal(execution.harness.sheets.route_pins.getLastRow(), 1);
  assert.equal(writesFor(execution.harness.audit, 'route_pins', 'setValues').length, 1);

  for (const count of [1, 3, 100]) {
    execution = run(count);
    assert.equal(execution.result.ok, true);
    assert.deepEqual(execution.result.pinIds, execution.pinIds);
    assert.deepEqual(nonEmptyDataRows(execution.harness.sheets.route_pins).map((row) => row[2]),
      Array.from({ length: count }, (_, index) => index));
    assert.equal(writesFor(execution.harness.audit, 'route_pins', 'setValues').length, 1);
  }
});

test('setRoutePins rejects unplaced and invalid coordinates atomically inside the mutation lock', () => {
  const invalidCoordinates = [
    { label: 'both null', lat: null, lng: null },
    { label: 'latitude null', lat: null, lng: 139 },
    { label: 'longitude null', lat: 35, lng: null },
    { label: 'latitude NaN equivalent', lat: 'not-a-number', lng: 139 },
    { label: 'longitude NaN equivalent', lat: 35, lng: Number.NaN },
    { label: 'latitude below range', lat: -90.0001, lng: 139 },
    { label: 'latitude above range', lat: 90.0001, lng: 139 },
    { label: 'longitude below range', lat: 35, lng: -180.0001 },
    { label: 'longitude above range', lat: 35, lng: 180.0001 }
  ];

  invalidCoordinates.forEach(({ label, lat, lng }) => {
    const harness = createHarness({
      routeRows: [ROUTES_HEADERS, routeRow('route-a', 0), routeRow('route-b', 1)],
      mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'candidate', lat, lng })],
      routePinRows: [
        ROUTE_PINS_HEADERS,
        routePinRow('route-a', 'existing', 0, 'existing-created', 'existing-updated'),
        routePinRow('route-b', 'other', 0, 'other-created', 'other-updated')
      ]
    });
    const before = cloneMatrix(harness.sheets.route_pins.rows);

    const result = plain(harness.api.setRoutePins(withEditToken({
      routeId: 'route-a',
      pinIds: ['candidate']
    })));

    assert.deepEqual(result, { ok: false, error: 'pin_unplaced', pinId: 'candidate' }, label);
    assert.deepEqual(harness.sheets.route_pins.rows, before, `${label}: memberships must remain unchanged`);
    assert.equal(writesFor(harness.audit, 'route_pins').length, 0, `${label}: no route_pins writes`);
    const mapReads = harness.audit.dataRangeCalls.filter((call) => call.sheet === 'map_info');
    assert.equal(mapReads.length, 1, `${label}: map_info must be read once`);
    assert.equal(mapReads[0].lockHeld, true, `${label}: validation must run inside the lock`);
  });
});

test('setRoutePins rejects a placed and unplaced mixed batch without partially replacing memberships', () => {
  const harness = createHarness({
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0), routeRow('route-b', 1)],
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'placed', lat: 35, lng: 139 }),
      mapRow({ id: 'unplaced', lat: null, lng: null })
    ],
    routePinRows: [
      ROUTE_PINS_HEADERS,
      routePinRow('route-a', 'existing-a', 0, 'a-created', 'a-updated'),
      routePinRow('route-b', 'existing-b', 0, 'b-created', 'b-updated')
    ]
  });
  const before = cloneMatrix(harness.sheets.route_pins.rows);

  const result = plain(harness.api.setRoutePins(withEditToken({
    routeId: 'route-a',
    pinIds: ['placed', 'unplaced']
  })));

  assert.deepEqual(result, { ok: false, error: 'pin_unplaced', pinId: 'unplaced' });
  assert.deepEqual(harness.sheets.route_pins.rows, before);
  assert.equal(writesFor(harness.audit, 'route_pins').length, 0);
});

test('setRoutePins route existence lookup uses the calculated routeId value without rewriting its formula', () => {
  const routeRows = [ROUTES_HEADERS, routeRow('route-a', 0)];
  const routeFormulas = routeRows.map((row) => row.map(() => ''));
  routeFormulas[1][0] = '=CONCAT("route-","a")';
  const harness = createHarness({
    routeRows,
    routeFormulas,
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a' })]
  });

  const result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds: ['pin-a'] })));

  assert.deepEqual(result, { ok: true, routeId: 'route-a', pinIds: ['pin-a'] });
  assert.equal(harness.sheets.routes.formulas[1][0], '=CONCAT("route-","a")');
  assert.equal(writesFor(harness.audit, 'routes').length, 0);
});

test('setRoutePins keeps validation errors and performs no write for invalid inputs', () => {
  const baseOptions = {
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0)],
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-1' })]
  };

  let harness = createHarness(baseOptions);
  let result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds: ['pin-1', 'pin-1'] })));
  assert.deepEqual(result, { ok: false, error: 'pin_ids_duplicated', pinId: 'pin-1' });
  assert.equal(writesFor(harness.audit, 'route_pins').length, 0);

  harness = createHarness(baseOptions);
  result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds: ['missing'] })));
  assert.deepEqual(result, { ok: false, error: 'pin_not_found', pinId: 'missing' });
  assert.equal(writesFor(harness.audit, 'route_pins').length, 0);

  harness = createHarness(baseOptions);
  result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds: null })));
  assert.deepEqual(result, { ok: false, error: 'pin_ids_invalid' });
  assert.equal(writesFor(harness.audit, 'route_pins').length, 0);

  harness = createHarness(baseOptions);
  result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'missing', pinIds: [] })));
  assert.deepEqual(result, { ok: false, error: 'route_not_found' });
  assert.equal(writesFor(harness.audit, 'route_pins').length, 0);

  const tooManyIds = Array.from({ length: 101 }, (_, index) => `pin-${index}`);
  harness = createHarness({
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0)],
    mapRows: [MAP_INFO_HEADERS].concat(tooManyIds.map((id) => mapRow({ id })))
  });
  result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds: tooManyIds })));
  assert.deepEqual(result, { ok: false, error: 'too_many_pins' });
  assert.equal(writesFor(harness.audit, 'route_pins').length, 0);
});

test('setRoutePins returns the shared busy error without Spreadsheet access and releases the lock after rewrite exceptions', () => {
  let harness = createHarness({
    lockAvailable: false,
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0)]
  });
  let result = plain(harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds: [] })));
  assert.deepEqual(result, { ok: false, errorCode: 'SPREADSHEET_MUTATION_BUSY', error: 'Another update is in progress. Wait a moment and try again.' });
  assert.equal(harness.audit.reads.length, 0);
  assert.equal(harness.audit.writes.length, 0);
  assert.equal(harness.audit.lock.releaseCalls, 0);

  harness = createHarness({
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0)],
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-1' })]
  });
  harness.sheets.route_pins.failNextSetValues = true;
  assert.throws(
    () => harness.api.setRoutePins(withEditToken({ routeId: 'route-a', pinIds: ['pin-1'] })),
    /simulated Spreadsheet write failure/
  );
  assert.equal(harness.audit.lock.held, false);
  assert.equal(harness.audit.lock.releaseCalls, 1);
});

test('GAS omits the standalone membership rewrite and route-only cache lookup', () => {
  const gas = {};
  vm.runInNewContext(codeJs, gas);
  const retired = ['deleteRoutePinsForPinIds_', 'readLatestRouteCacheEntryForRoute_'];
  assert.deepEqual(retired.filter(name => name in gas), []);
});

test('route_pins route and pin deletion use stable single rewrites and preserve headers', () => {
  let harness = createHarness({ routePinRows: [
    ROUTE_PINS_HEADERS,
    routePinRow('route-a', 'pin-a', 0),
    routePinRow('route-b', 'pin-a', 0, 'b-created', 'b-updated'),
    routePinRow('route-a', 'pin-b', 1),
    routePinRow('route-c', 'pin-c', 0, 'c-created', 'c-updated')
  ] });

  let removedRoutes = plain(harness.api.deleteRoutePinsForRoute_('route-a'));
  assert.deepEqual(removedRoutes, ['route-a']);
  assert.deepEqual(harness.sheets.route_pins.rows[0], ROUTE_PINS_HEADERS);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins), [
    routePinRow('route-b', 'pin-a', 0, 'b-created', 'b-updated'),
    routePinRow('route-c', 'pin-c', 0, 'c-created', 'c-updated')
  ]);
  assert.equal(writesFor(harness.audit, 'route_pins', 'setValues').length, 1);
  assert.equal(writesFor(harness.audit, 'route_pins', 'deleteRow').length, 0);

  harness = createHarness({ routePinRows: [
    ROUTE_PINS_HEADERS,
    routePinRow('route-a', 'pin-a', 0),
    routePinRow('route-b', 'pin-a', 0),
    routePinRow('route-b', 'pin-b', 1),
    routePinRow('route-c', 'pin-c', 0)
  ] });
  removedRoutes = plain(harness.api.deletePinRelationsAndCaches_(['pin-a', 'missing'])).sort();
  assert.deepEqual(removedRoutes, ['route-a', 'route-b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => [row[0], row[1]]), [
    ['route-b', 'pin-b'], ['route-c', 'pin-c']
  ]);
  assert.equal(writesFor(harness.audit, 'route_pins', 'setValues').length, 1);
  assert.equal(writesFor(harness.audit, 'route_pins', 'deleteRow').length, 0);

  harness = createHarness({ routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a', 0)] });
  removedRoutes = plain(harness.api.deletePinRelationsAndCaches_(['missing']));
  assert.deepEqual(removedRoutes, []);
  assert.equal(writesFor(harness.audit, 'route_pins').length, 0);
  assert.deepEqual(harness.sheets.route_pins.rows[0], ROUTE_PINS_HEADERS);
});

test('route_cache deletion preserves unrelated rows and all cache fields while returning the exact count', () => {
  const keepOne = routeCacheRow('keep-1', 'route-b', '[[1,2],[3,4]]', 'provider-b', 'created-b', 'expires-b');
  const keepTwo = routeCacheRow('keep-2', 'route-c', '[[5,6],[7,8]]', 'osrm', 'created-c', '2999-01-01');
  let harness = createHarness({ routeCacheRows: [
    ROUTE_CACHE_HEADERS,
    routeCacheRow('drop-1', 'route-a'),
    keepOne,
    routeCacheRow('drop-2', 'route-d'),
    keepTwo,
    routeCacheRow('drop-3', 'route-a')
  ] });

  let deleted = harness.api.deleteRouteCacheRowsForRouteIds_(['route-a', 'route-d']);
  assert.equal(deleted, 3);
  assert.deepEqual(harness.sheets.route_cache.rows[0], ROUTE_CACHE_HEADERS);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache), [keepOne, keepTwo]);
  assert.equal(writesFor(harness.audit, 'route_cache', 'setValues').length, 1);
  assert.equal(writesFor(harness.audit, 'route_cache', 'deleteRow').length, 0);
  assert.deepEqual(plain(harness.api.readLatestRouteCacheEntryByCacheKey_('keep-2')), {
    cacheKey: 'keep-2', routeId: 'route-c', coords: [[5, 6], [7, 8]], provider: 'osrm', createdAt: 'created-c'
  });

  harness = createHarness({ routeCacheRows: [ROUTE_CACHE_HEADERS, keepOne] });
  deleted = harness.api.deleteRouteCacheRowsForRouteIds_(['missing']);
  assert.equal(deleted, 0);
  assert.equal(writesFor(harness.audit, 'route_cache').length, 0);
});

test('route_pins and route_cache rewrites keep formulas and extension columns attached to retained rows', () => {
  const routePinRows = [
    ROUTE_PINS_HEADERS.concat(['extension']),
    routePinRow('route-drop', 'pin-drop').concat(['drop-extra']),
    routePinRow('route-keep', 'pin-keep', 0, 'keep-created', 'computed-updated').concat(['computed-extra'])
  ];
  const routePinFormulas = routePinRows.map((row) => row.map(() => ''));
  routePinFormulas[1][0] = '=CONCAT("route-","drop")';
  routePinFormulas[2][4] = '=ROW()';
  routePinFormulas[2][5] = '=A3';
  let harness = createHarness({ routePinRows, routePinFormulas });

  assert.deepEqual(plain(harness.api.deleteRoutePinsForRoute_('route-drop')), ['route-drop']);
  assert.deepEqual(harness.sheets.route_pins.rows[0], ROUTE_PINS_HEADERS.concat(['extension']));
  assert.equal(harness.sheets.route_pins.formulas[1][4], '=ROW()');
  assert.equal(harness.sheets.route_pins.formulas[1][5], '=A3');
  assert.equal(harness.sheets.route_pins.getLastRow(), 2);
  assert.equal(writesFor(harness.audit, 'route_pins', 'setValues')[0].numColumns, 6);

  const routeCacheRows = [
    ROUTE_CACHE_HEADERS.concat(['extension']),
    routeCacheRow('drop', 'route-drop').concat(['drop-extra']),
    routeCacheRow('keep', 'route-keep', '[[1,2],[3,4]]', 'osrm', 'computed-created', 'computed-expires').concat(['computed-extra'])
  ];
  const routeCacheFormulas = routeCacheRows.map((row) => row.map(() => ''));
  routeCacheFormulas[1][1] = '=CONCAT("route-","drop")';
  routeCacheFormulas[2][4] = '=NOW()';
  routeCacheFormulas[2][5] = '=E3+1';
  routeCacheFormulas[2][6] = '=B3';
  harness = createHarness({ routeCacheRows, routeCacheFormulas });

  assert.equal(harness.api.deleteRouteCacheRowsForRouteIds_(['route-drop']), 1);
  assert.deepEqual(harness.sheets.route_cache.rows[0], ROUTE_CACHE_HEADERS.concat(['extension']));
  assert.equal(harness.sheets.route_cache.formulas[1][4], '=NOW()');
  assert.equal(harness.sheets.route_cache.formulas[1][5], '=E3+1');
  assert.equal(harness.sheets.route_cache.formulas[1][6], '=B3');
  assert.equal(harness.sheets.route_cache.getLastRow(), 2);
  assert.equal(writesFor(harness.audit, 'route_cache', 'setValues')[0].numColumns, 7);
});

test('shared road-route cache lookup still returns an unrelated retained cache after rewrite deletion', () => {
  const cacheKey = 'osrm|driving|road|false|p1:35,139>p2:36,140';
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'p1', lat: 35, lng: 139 }),
      mapRow({ id: 'p2', lat: 36, lng: 140 })
    ],
    routeRows: [
      ROUTES_HEADERS,
      ['route-keep', 'Keep', '#1e88e5', 'road', false, '', '', '', '', 0, true, true, true, 'solid']
    ],
    routePinRows: [
      ROUTE_PINS_HEADERS,
      routePinRow('route-keep', 'p1', 0),
      routePinRow('route-keep', 'p2', 1)
    ],
    routeCacheRows: [
      ROUTE_CACHE_HEADERS,
      routeCacheRow('drop-cache', 'route-drop'),
      routeCacheRow(cacheKey, 'route-keep', '[[35,139],[36,140]]')
    ],
    shareRows: [
      ['createdAt', 'label', 'token', 'tags', 'tagMode', 'enabled', 'revokedAt', 'colors', 'routeIds', 'routeTargetsJson'],
      ['2026-07-10T00:00:00.000Z', 'Shared keep route', 'share-token', '', 'or', true, '', '', 'route-keep',
        JSON.stringify({ v: 1, targets: [{ type: 'pin-route', id: 'route-keep' }] })]
    ]
  });

  assert.equal(harness.api.deleteRouteCacheRowsForRouteIds_(['route-drop']), 1);
  assert.deepEqual(plain(harness.api.getSharedRoadRouteCache({ token: 'share-token', routeId: 'route-keep' })), {
    ok: true,
    routeId: 'route-keep',
    coords: [[35, 139], [36, 140]]
  });
});

test('a 3,000-point cache write failure preserves the route, previous cache and sharing on reload', () => {
  const coords = Array.from({length:3000}, (_, i) => [35 + i/100000, 139 + i/100000]);
  assert.equal(JSON.stringify(coords).length, 62329);
  const cacheKey = 'osrm|driving|road|false|p1:35,139>p2:36,140';
  const routeId = 'r';
  const payload = withEditToken({cacheKey, routeId, coords, provider:'osrm'});
  const targets = id => JSON.stringify({ v: 1, targets: [{ type: 'pin-route', id }] });
  const shareRows = [
    ['createdAt','label','token','tags','tagMode','enabled','revokedAt','colors','routeIds','routeTargetsJson'],
    ['','Shared','allow','','or',true,'','',routeId,targets(routeId)],
    ['','Other','deny','','or',true,'','','other',targets('other')],
    ['','Revoked','revoked','','or',false,'revoked','',routeId,targets(routeId)]
  ];
  const original = {
    mapRows: [MAP_INFO_HEADERS, mapRow({id:'p1'}), mapRow({id:'p2', lat:36, lng:140})],
    routeRows: [ROUTES_HEADERS, [routeId,'Road','#1e88e5','road',false,'','','','',0,true,true,true,'solid']],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow(routeId,'p1',0), routePinRow(routeId,'p2',1)],
    shareRows
  };
  for (const previous of [null, routeCacheRow(cacheKey,routeId)]) {
    const routeCacheRows = previous ? [ROUTE_CACHE_HEADERS, previous] : [ROUTE_CACHE_HEADERS];
    const {api, sheets, audit} = createHarness({...original, routeCacheRows});
    const cache = sheets.route_cache;
    const range = cache.getRange.bind(cache);
    function rejectLongCell(row) {
      if (row[2].length > 50000) throw new Error('simulated cell limit');
    }
    cache.appendRow = rejectLongCell;
    cache.getRange = (...args) => ({...range(...args), setValues(rows) { rejectLongCell(rows[0]); }});
    assert.throws(() => api.putRouteCache(payload), /simulated cell limit/);
    assert.equal(audit.lock.held, false);
    assert.deepEqual(cache.rows, routeCacheRows);
    assert.deepEqual(sheets.routes.rows, original.routeRows);
    assert.deepEqual(sheets.route_pins.rows, original.routePinRows);
    assert.deepEqual(sheets.share_links.rows, shareRows);
    const reload = createHarness({...original, routeCacheRows:cache.rows});
    for (const result of [reload.api.getRouteCache({cacheKey}), reload.api.getSharedRoadRouteCache({token:'allow', routeId})]) {
      assert.equal(result.ok, !!previous);
      if (previous) assert.deepEqual(plain(result.coords), [[35,139],[36,140]]);
    }
    // An unrestricted mock can round-trip the text. Real Sheets acceptance is checked separately.
    assert.equal(reload.api.putRouteCache(payload).ok, true);
    const fresh = createHarness({...original, routeCacheRows:reload.sheets.route_cache.rows}).api;
    assert.deepEqual(plain(fresh.getRouteCache({cacheKey}).coords), coords);
    assert.deepEqual(plain(fresh.getSharedRoadRouteCache({token:'allow', routeId}).coords), coords);
    for (const token of ['deny','revoked']) assert.equal(fresh.getSharedRoadRouteCache({token, routeId}).ok, false);
  }
});

test('public route/cache writers share one non-nested lock and report lock failure', () => {
  let harness = createHarness({
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0)],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a')]
  });
  let result = plain(harness.api.invalidateRouteCacheForRoute(withEditToken({ routeId: 'route-a' })));
  assert.deepEqual(result, { ok: true, deleted: 1 });
  assert.equal(harness.audit.lock.tryCalls.length, 1);
  assert.equal(harness.audit.lock.releaseCalls, 1);
  assert.equal(harness.audit.lock.nestedAttempts, 0);
  assert.equal(writesFor(harness.audit, 'route_cache').every((write) => write.lockHeld), true);

  harness = createHarness({ lockAvailable: false });
  result = plain(harness.api.putRouteCache(withEditToken({
    cacheKey: 'new-cache', routeId: 'route-a', coords: [[35, 139], [36, 140]], provider: 'osrm'
  })));
  assert.deepEqual(result, { ok: false, errorCode: 'SPREADSHEET_MUTATION_BUSY', error: 'Another update is in progress. Wait a moment and try again.' });
  assert.equal(harness.audit.reads.length, 0);
  assert.equal(harness.audit.writes.length, 0);
});

test('saveRouteGroup validates input before locking and locks Spreadsheet work', () => {
  let harness = createHarness();
  let result = plain(harness.api.saveRouteGroup(withEditToken({ name: '' })));
  assert.deepEqual(result, { ok: false, error: 'route_name_required' });
  assert.equal(harness.audit.lock.tryCalls.length, 0);
  assert.equal(harness.audit.reads.length, 0);
  assert.equal(harness.audit.writes.length, 0);

  harness = createHarness({ lockAvailable: false });
  result = plain(harness.api.saveRouteGroup(withEditToken({ name: 'New route' })));
  assert.deepEqual(result, { ok: false, errorCode: 'SPREADSHEET_MUTATION_BUSY', error: 'Another update is in progress. Wait a moment and try again.' });
  assert.equal(harness.audit.reads.length, 0);
  assert.equal(harness.audit.writes.length, 0);
});

test('deleteRouteGroup requires an authorized string routeId before touching routes, memberships or cache', () => {
  const { api, audit } = createHarness({
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0)],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a')]
  });
  assert.throws(() => api.deleteRouteGroup('route-a'), /EDIT_ACCESS_DENIED/);
  for (const payload of [{ id: 'route-a' }, { routeId: '', id: 'route-a' }, { routeId: ['route-a'] }]) {
    assert.deepEqual(plain(api.deleteRouteGroup(withEditToken(payload))), { ok: false, error: 'missing_route_id' });
  }
  assert.equal(audit.lock.tryCalls.length, 0);
  assert.deepEqual(audit.writes, []);
});

test('deleteRouteGroup removes route, memberships, and cache under one lock without duplicate route_pins scans', () => {
  const harness = createHarness({
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0), routeRow('route-b', 1)],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a'), routePinRow('route-b', 'pin-b')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a'), routeCacheRow('cache-b', 'route-b')]
  });

  const result = plain(harness.api.deleteRouteGroup(withEditToken({ routeId: 'route-a' })));

  assert.deepEqual(result, { ok: true });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.routes).map((row) => row[0]), ['route-b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[0]), ['route-b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-b']);
  assert.equal(harness.audit.lock.tryCalls.length, 1);
  assert.equal(harness.audit.lock.releaseCalls, 1);
  assert.equal(harness.audit.dataRangeCalls.filter((call) => call.sheet === 'route_pins').length, 0);
  assert.equal(harness.audit.reads.filter((read) => read.sheet === 'route_pins' && read.method === 'getValues').length, 1);
  assert.equal(writesFor(harness.audit, 'route_pins', 'setValues').length, 1);
  assert.equal(writesFor(harness.audit, 'route_cache', 'setValues').length, 1);
});

for (const method of ['deletePin', 'bulkDeletePins']) {
  test(method + ' rejects missing photo expectations before deleting a pin or repairing its relations', () => {
    for (const fileId of ['', 'managed-photo', null]) {
      const mapRows = [MAP_INFO_HEADERS, mapRow({ id: 'b' })];
      if (fileId !== null) mapRows.push(mapRow({ id: 'a', fileId }));
      for (const invalid of [{}, { expectedFileIds: { b: '' } }, { expectedFileIds: { a: null, b: '' } }]) {
        const h = createHarness({ mapRows, routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'a')] });
        const selection = method === 'deletePin' ? { id: 'a' } : { ids: ['a', 'b'] };
        const result = h.api[method](withEditToken({ ...selection, ...invalid }));
        assert.equal(result.ok, false);
        assert.match(result.error, /reload/i);
        assert.deepEqual(h.audit.writes, []);
        assert.deepEqual(h.audit.driveCalls, []);
        assert.equal(h.audit.lock.held, false);
      }
    }
  });
}

test('bulkDeletePins commits descending contiguous runs and reports Drive failures separately outside the lock', () => {
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'pin-a', fileId: 'file-aaaaaaaaaa' }),
      mapRow({ id: 'pin-c' }),
      mapRow({ id: 'pin-b', fileId: 'file-bbbbbbbbbb' }),
      mapRow({ id: 'keep' }),
      mapRow({ id: 'pin-d', fileId: 'file-dddddddddd' })
    ],
    routePinRows: [
      ROUTE_PINS_HEADERS,
      routePinRow('route-a', 'pin-a'),
      routePinRow('route-fail', 'pin-b'),
      routePinRow('route-c', 'pin-c'),
      routePinRow('route-d', 'pin-d'),
      routePinRow('route-keep', 'keep')
    ],
    routeCacheRows: [
      ROUTE_CACHE_HEADERS,
      routeCacheRow('cache-a', 'route-a'),
      routeCacheRow('cache-fail', 'route-fail'),
      routeCacheRow('cache-c', 'route-c'),
      routeCacheRow('cache-d', 'route-d'),
      routeCacheRow('cache-keep', 'route-keep')
    ],
    driveTrashErrors: ['file-bbbbbbbbbb']
  });

  const result = plain(harness.api.bulkDeletePins(withEditToken({
    expectedFileIds: { 'pin-a': 'file-aaaaaaaaaa', 'pin-c': '', 'pin-b': 'file-bbbbbbbbbb', 'pin-d': 'file-dddddddddd', missing: '' },
    ids: ['pin-a', 'pin-c', 'pin-b', 'pin-d', 'missing', 'pin-a']
  })));

  assert.deepEqual(result, {
    ok: true, deletedCount: 4, failedIds: [], cleanupRequired: true, cleanupPendingIds: ['pin-b']
  });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['keep']);
  assert.deepEqual(writesFor(harness.audit, 'map_info', 'deleteRows').map((write) => [write.row, write.count]), [[6, 1], [2, 3]]);
  assert.equal(writesFor(harness.audit, 'map_info', 'deleteRow').length, 0);
  const mapReads = harness.audit.reads.filter((read) => read.sheet === 'map_info' && read.method === 'getValues');
  assert.equal(mapReads.filter(read => read.column === 1 && read.numRows > 1).length, 3, 'snapshot, commit, reconciliation');
  assert.equal(mapReads.filter(read => read.column === 1 && read.numRows === 1).length, 7, 'schema checks');
  assert.equal(mapReads.filter((read) => read.column === 7 && read.lockHeld).length, 2, 'verify each run');
  assert.equal(mapReads.filter((read) => read.column === 7 && !read.lockHeld).length, 3, 'check each photo');

  const getFileCalls = harness.audit.driveCalls.filter((call) => call.method === 'getFileById');
  const trashCalls = harness.audit.driveCalls.filter((call) => call.method === 'setTrashed');
  assert.equal(getFileCalls.length, 3);
  assert.equal(trashCalls.length, 3);
  assert.equal(harness.audit.driveCalls.every((call) => call.lockHeld === false), true);

  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => [row[0], row[1]]), [
    ['route-keep', 'keep']
  ]);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-keep']);
  assert.equal(writesFor(harness.audit, 'route_pins', 'setValues').length, 1);
  assert.equal(writesFor(harness.audit, 'route_cache', 'setValues').length, 1);
  assert.equal(writesFor(harness.audit, 'route_pins', 'deleteRow').length, 0);
  assert.equal(writesFor(harness.audit, 'route_cache', 'deleteRow').length, 0);
  assert.equal(harness.audit.lock.tryCalls.length, harness.audit.lock.releaseCalls);
  assert.equal(harness.audit.lock.nestedAttempts, 0);
  assert.equal(harness.audit.writes.every((write) => write.lockHeld), true);
});

test('bulkDeletePins leaves Drive untouched on lock failure and converges on retry', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'secret-file-a' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a')],
    lockAvailabilitySequence: [false, true]
  });

  let result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': 'secret-file-a' }, ids: ['pin-a'] })));
  assert.deepEqual(result, { ok: false, errorCode: 'SPREADSHEET_MUTATION_BUSY', error: 'Another update is in progress. Wait a moment and try again.' });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['pin-a']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['pin-a']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-a']);
  assert.equal(harness.driveFiles['secret-file-a'].trashed, false);
  assert.deepEqual(harness.audit.driveCalls, []);
  assert.equal(harness.audit.logs.some((line) => line.includes('secret-file-a')), false);
  assert.equal(harness.audit.writes.length, 0);

  result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': 'secret-file-a' }, ids: ['pin-a'] })));
  assert.deepEqual(result, { ok: true, deletedCount: 1, failedIds: [] });
  assert.equal(harness.audit.driveCalls.filter((call) => call.method === 'setTrashed' && call.fileId === 'secret-file-a').length, 1);
  assert.equal(harness.sheets.map_info.getLastRow(), 1);
  assert.equal(harness.sheets.route_pins.getLastRow(), 1);
  assert.equal(harness.sheets.route_cache.getLastRow(), 1);
  assert.equal(harness.audit.lock.held, false);
  assert.equal(harness.audit.lock.releaseCalls, harness.audit.lock.tryCalls.length - 1);
});

test('bulkDeletePins treats a row removed before commit as completed without deleting its old row occupant', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'file-aaaaaaaaaa' }), mapRow({ id: 'pin-b' })],
    beforeLockAttempt({ sheets }) {
      sheets.map_info.rows.splice(1, 1);
      sheets.map_info.formulas.splice(1, 1);
      sheets.map_info.maxRows -= 1;
    }
  });

  const result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': 'file-aaaaaaaaaa' }, ids: ['pin-a'] })));

  assert.deepEqual(result, { ok: true, deletedCount: 0, failedIds: [] });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['pin-b']);
  assert.equal(writesFor(harness.audit, 'map_info', 'deleteRows').length, 0);
  assert.equal(writesFor(harness.audit, 'map_info', 'deleteRow').length, 0);
});

test('bulkDeletePins re-resolves moved rows by pinId and never deletes a different pin at the stale row number', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'file-aaaaaaaaaa' }), mapRow({ id: 'pin-b' })],
    beforeLockAttempt({ attempt, sheets }) {
      if (attempt !== 1) return;
      sheets.map_info.rows.splice(1, 0, mapRow({ id: 'inserted' }));
      sheets.map_info.formulas.splice(1, 0, MAP_INFO_HEADERS.map(() => ''));
      sheets.map_info.maxRows += 1;
    }
  });

  const result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': 'file-aaaaaaaaaa' }, ids: ['pin-a'] })));

  assert.deepEqual(result, { ok: true, deletedCount: 1, failedIds: [] });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['inserted', 'pin-b']);
  assert.deepEqual(writesFor(harness.audit, 'map_info', 'deleteRows').map((write) => [write.row, write.count]), [[3, 1]]);
});

test('bulkDeletePins isolates a fileId conflict and commits other verified photo deletions', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'old-file-aaaa' }), mapRow({ id: 'pin-b', fileId: 'file-bbbbbbbbbb' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a'), routePinRow('route-b', 'pin-b')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a'), routeCacheRow('cache-b', 'route-b')],
    beforeLockAttempt({ sheets }) {
      sheets.map_info.rows[1][6] = 'replacement-file';
    }
  });

  const result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': 'old-file-aaaa', 'pin-b': 'file-bbbbbbbbbb' }, ids: ['pin-a', 'pin-b'] })));

  assert.deepEqual(result, { ok: true, deletedCount: 1, failedIds: ['pin-a'] });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['pin-a']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['pin-a']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-a']);
  assert.deepEqual(harness.audit.driveCalls.filter((call) => call.method === 'setTrashed').map((call) => call.fileId), ['file-bbbbbbbbbb']);
  assert.equal(harness.driveFiles['old-file-aaaa'].trashed, false);
  assert.equal(harness.audit.logs.some((line) => line.includes('pinId=pin-a') && line.includes('file_id_conflict')), true);
  assert.equal(harness.audit.logs.some((line) => line.includes('old-file-aaaa') || line.includes('replacement-file') || line.includes('file-bbbbbbbbbb')), false);
  assert.equal(harness.audit.lock.releaseCalls, harness.audit.lock.tryCalls.length);
  assert.equal(harness.audit.lock.held, false);
});

test('bulkDeletePins reports every ID in a failed contiguous deleteRows run and leaves related route data intact', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a' }), mapRow({ id: 'pin-b' }), mapRow({ id: 'keep' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a'), routePinRow('route-b', 'pin-b')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a'), routeCacheRow('cache-b', 'route-b')],
    failDeleteRowsStarts: { map_info: [2] }
  });

  const result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': '', 'pin-b': '' }, ids: ['pin-a', 'pin-b'] })));

  assert.deepEqual(result, { ok: true, deletedCount: 0, failedIds: ['pin-b', 'pin-a'] });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['pin-a', 'pin-b', 'keep']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['pin-a', 'pin-b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-a', 'route-b']);
  assert.equal(writesFor(harness.audit, 'route_pins').length, 0);
  assert.equal(writesFor(harness.audit, 'route_cache').length, 0);
  assert.equal(harness.audit.lock.held, false);
  assert.equal(harness.audit.lock.releaseCalls, 1);
});

test('bulkDeletePins commits successful runs and cleans only those IDs when another run fails', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a' }), mapRow({ id: 'keep' }), mapRow({ id: 'pin-b' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a'), routePinRow('route-b', 'pin-b')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a'), routeCacheRow('cache-b', 'route-b')],
    failDeleteRowsStarts: { map_info: [4] }
  });

  const result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': '', 'pin-b': '' }, ids: ['pin-a', 'pin-b'] })));

  assert.deepEqual(result, { ok: true, deletedCount: 1, failedIds: ['pin-b'] });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['keep', 'pin-b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['pin-b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-b']);
  assert.equal(harness.audit.lock.held, false);
  assert.equal(harness.audit.lock.releaseCalls, 1);
});

test('bulkDeletePins retry repairs route memberships after post-map cache cleanup failure', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a')]
  });
  harness.sheets.route_cache.failNextSetValues = true;

  assert.throws(
    () => harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': '' }, ids: ['pin-a'] })),
    /simulated Spreadsheet write failure/
  );
  assert.equal(harness.sheets.map_info.getLastRow(), 1);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['pin-a']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-a']);
  assert.equal(harness.audit.lock.held, false);

  const result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': '' }, ids: ['pin-a'] })));
  assert.deepEqual(result, { ok: true, deletedCount: 0, failedIds: [] });
  assert.equal(harness.sheets.route_pins.getLastRow(), 1);
  assert.equal(harness.sheets.route_cache.getLastRow(), 1);
  assert.equal(harness.audit.lock.held, false);
});

test('bulkDeletePins handles all-missing batches and does not attempt Drive on lock failure', () => {
  let harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'keep' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-keep', 'keep')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-keep', 'route-keep')]
  });
  let result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { missing: '' }, ids: ['missing'] })));
  assert.deepEqual(result, { ok: true, deletedCount: 0, failedIds: [] });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['keep']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-keep']);

  harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'file-aaaaaaaaaa' }), mapRow({ id: 'pin-b', fileId: 'file-bbbbbbbbbb' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a'), routePinRow('route-b', 'pin-b')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a'), routeCacheRow('cache-b', 'route-b')],
    driveTrashErrors: ['file-aaaaaaaaaa', 'file-bbbbbbbbbb'],
    lockAvailable: false
  });
  result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': 'file-aaaaaaaaaa', 'pin-b': 'file-bbbbbbbbbb' }, ids: ['pin-a', 'pin-b'] })));
  assert.equal(result.ok, false);
  assert.match(result.error, /try again/i);
  assert.deepEqual(harness.audit.driveCalls, []);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['pin-a', 'pin-b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['pin-a', 'pin-b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_cache).map((row) => row[1]), ['route-a', 'route-b']);
  assert.equal(harness.audit.lock.tryCalls.length, 1);
});

test('single pin and route deletion retries repair cleanup after the parent row was committed', () => {
  let harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a')]
  });
  harness.sheets.route_cache.failNextSetValues = true;
  assert.throws(() => harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-a': '' }, id: 'pin-a' })), /simulated Spreadsheet write failure/);
  assert.equal(harness.sheets.map_info.getLastRow(), 1);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['pin-a']);
  let result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-a': '' }, id: 'pin-a' })));
  assert.deepEqual(result, { ok: false, error: 'id not found' });
  assert.equal(harness.sheets.route_pins.getLastRow(), 1);
  assert.equal(harness.sheets.route_cache.getLastRow(), 1);

  harness = createHarness({
    routeRows: [ROUTES_HEADERS, routeRow('route-a', 0)],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a')],
    routeCacheRows: [ROUTE_CACHE_HEADERS, routeCacheRow('cache-a', 'route-a')]
  });
  harness.sheets.route_cache.failNextSetValues = true;
  assert.throws(() => harness.api.deleteRouteGroup(withEditToken({ routeId: 'route-a' })), /simulated Spreadsheet write failure/);
  assert.equal(harness.sheets.routes.getLastRow(), 1);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[0]), ['route-a']);
  result = plain(harness.api.deleteRouteGroup(withEditToken({ routeId: 'route-a' })));
  assert.deepEqual(result, { ok: false, error: 'route_not_found' });
  assert.equal(harness.sheets.route_pins.getLastRow(), 1);
  assert.equal(harness.sheets.route_cache.getLastRow(), 1);
});

test('deletePin preserves photos on lock failure, missing row, and fileId conflict', () => {
  let harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'file-aaaaaaaaaa' })],
    lockAvailable: false
  });
  let result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-a': 'file-aaaaaaaaaa' }, id: 'pin-a' })));
  assert.deepEqual(result, { ok: false, errorCode: 'SPREADSHEET_MUTATION_BUSY', error: 'Another update is in progress. Wait a moment and try again.' });
  assert.equal(harness.sheets.map_info.getLastRow(), 2);
  assert.deepEqual(harness.audit.driveCalls, []);

  harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'file-aaaaaaaaaa' }), mapRow({ id: 'pin-b' })],
    beforeLockAttempt({ sheets }) {
      sheets.map_info.rows.splice(1, 1);
      sheets.map_info.formulas.splice(1, 1);
      sheets.map_info.maxRows -= 1;
    }
  });
  result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-a': 'file-aaaaaaaaaa' }, id: 'pin-a' })));
  assert.deepEqual(result, { ok: true });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['pin-b']);
  assert.equal(writesFor(harness.audit, 'map_info').length, 0);
  assert.deepEqual(harness.audit.driveCalls, []);

  harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'old-file-aaaa' })],
    beforeLockAttempt({ sheets }) { sheets.map_info.rows[1][6] = 'new-file-aaaa'; }
  });
  result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-a': 'old-file-aaaa' }, id: 'pin-a' })));
  assert.equal(result.ok, false);
  assert.match(result.error, /changed|conflict|try again/i);
  assert.deepEqual(harness.audit.driveCalls, []);
  assert.equal(harness.sheets.map_info.getLastRow(), 2);
  assert.equal(harness.audit.logs.some((line) => line.includes('pinId=pin-a') && line.includes('file_id_conflict')), true);
  assert.equal(harness.audit.lock.held, false);
});

test('pin deletion does not trash a Drive file still referenced by another surviving pin', () => {
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'pin-a', fileId: 'shared-file' }),
      mapRow({ id: 'pin-b', fileId: 'shared-file' })
    ]
  });
  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-a': 'shared-file' }, id: 'pin-a' })));
  assert.deepEqual(result, { ok: true });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['pin-b']);
  assert.equal(harness.audit.driveCalls.filter((call) => call.method === 'getFileById').length, 0);
  assert.equal(harness.driveFiles['shared-file'].trashed, false);
});

test('pin deletion removes the pin but never trashes a directly linked Drive import source', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-source', fileId: 'source-file' })],
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-source', fileId: 'source-file', sourceDriveFileId: 'source-file'
      })
    ]
  });

  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-source': 'source-file' }, id: 'pin-source' })));

  assert.deepEqual(result, { ok: true });
  assert.equal(harness.sheets.map_info.getLastRow(), 1);
  assert.equal(harness.audit.driveCalls.length, 0);
  assert.equal(harness.driveFiles['source-file'].trashed, false);
});

test('pin deletion trashes only the managed JPEG and preserves its Drive source', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-managed', fileId: 'managed-jpeg' })],
    driveFiles: { 'source-photo': { name: 'source.jpg' } },
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-managed',
        fileId: 'managed-jpeg',
        sourceDriveFileId: 'source-photo',
        targetFolderId: 'managed-folder'
      })
    ]
  });

  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-managed': 'managed-jpeg' }, id: 'pin-managed' })));

  assert.deepEqual(result, { ok: true });
  assert.equal(harness.sheets.map_info.getLastRow(), 1);
  assert.equal(harness.driveFiles['managed-jpeg'].trashed, true);
  assert.equal(harness.driveFiles['source-photo'].trashed, false);
  assert.deepEqual(
    harness.audit.driveCalls.filter((call) => call.method === 'setTrashed').map((call) => call.fileId),
    ['managed-jpeg']
  );
});

for (const operation of ['deletePin', 'bulkDeletePins', 'resumePinCleanup', 'cleanupOnly']) {
  test(operation + ' cannot silently re-enable duplicate draft saves after history loss', () => {
    for (const damage of ['missing', 'empty', 'headers', 16, 17]) {
      let uuid = 0;
      const { api, audit, sheets } = createHarness({ getUuid: () => 'id-' + ++uuid });
      assert.equal(api.saveMapData(mapDraft).ok, true);
      const receipts = sheets.import_receipts;
      const history = cloneMatrix(receipts.rows);
      if (damage === 'missing') delete sheets.import_receipts;
      if (damage === 'empty') receipts.rows.length = 0;
      if (damage === 'headers') receipts.rows[0][1] = 'wrong';
      if (typeof damage === 'number') receipts.rows.forEach(row => { row.length = damage; });
      const before = cloneMatrix(sheets.map_info.rows);
      assert.equal(api.saveMapData(mapDraft).ok, false);
      const result = operation === 'cleanupOnly'
        ? api.bulkDeletePins(withEditToken({ ids: ['pin-1'], cleanupOnly: true }))
        : api[operation](withEditToken({ expectedFileIds: { 'pin-1': '' }, id: 'pin-1', ids: ['pin-1'] }));
      const replay = api.saveMapData(mapDraft);
      assert.equal(sheets.map_info.rows.filter(row => row[1] === mapDraft.title).length, 1);
      assert.equal(replay.ok, false);
      assert.equal(result.ok, false);
      assert.match(result.error, /Copy your input.*administrator.*Restore/);
      assert.deepEqual(sheets.map_info.rows, before);
      assert.equal(!!sheets.import_receipts, damage !== 'missing');
      assert.equal(audit.lock.held, false);
      receipts.rows = history;
      sheets.import_receipts = receipts;
      assert.equal(api.saveMapData(mapDraft).deduplicated, true);
    }
  });
}

for (const bulk of [false, true]) {
  for (const failedRead of [1, 2]) {
    test(`protection read ${failedRead} fails before ${bulk ? 'bulk' : 'single'} deletion, retry is safe`, () => {
      const h = createHarness({ mapRows: [MAP_INFO_HEADERS, mapRow({ fileId: 'managed-photo' })] });
      const receipts = h.sheets.import_receipts;
      const getRange = receipts.getRange.bind(receipts);
      let reads = 0;
      receipts.getRange = (row, col, ...rest) => {
        const range = getRange(row, col, ...rest);
        if (row === 2 && col === 5 && ++reads === failedRead) {
          range.getValues = () => { throw Error('private details'); };
        }
        return range;
      };
      const remove = () => bulk ? h.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-1': 'managed-photo' }, ids: ['pin-1'] }))
        : h.api.deletePin(withEditToken({ expectedFileIds: { 'pin-1': 'managed-photo' }, id: 'pin-1' }));
      const failure = remove();
      assert.equal(failure.ok, false);
      assert.equal(failure.retryable, true);
      assert.match(failure.error, /photo.*try again/);
      assert.doesNotMatch(failure.error, /private/);
      assert.equal(h.sheets.map_info.rows.length, 2);
      assert.deepEqual(h.audit.driveCalls, []);
      assert.deepEqual(h.audit.writes, []);
      assert.equal(h.audit.lock.held, false);
      assert.equal(remove().ok, true);
      assert.equal(h.driveFiles['managed-photo'].trashed, true);
    });
  }
}

test('deleting a plain pin rechecks history after acquiring the mutation lock', () => {
  const h = createHarness({
    beforeLockAttempt({ sheets }) { delete sheets.import_receipts; }
  });
  const result = h.api.deletePin(withEditToken({ expectedFileIds: { 'pin-1': '' }, id: 'pin-1' }));
  assert.equal(result.ok, false);
  assert.equal(result.errorCode, 'IMPORT_RECEIPT_SHEET_MISSING');
  assert.equal(h.sheets.map_info.rows.length, 2);
  assert.equal(h.audit.lock.held, false);
});

for (const locked of [false, true]) {
  test('failed header read remains retryable without false setup advice, locked=' + locked, () => {
    const h = createHarness({ mapRows: [MAP_INFO_HEADERS, mapRow({ fileId: 'managed-photo' })] });
    const sheet = h.sheets.import_receipts;
    const getRange = sheet.getRange;
    sheet.getRange = (...args) => {
      if (h.audit.lock.held !== locked) return getRange.apply(sheet, args);
      sheet.getRange = getRange;
      throw Error('private details');
    };
    const failure = h.api.deletePin(withEditToken({ expectedFileIds: { 'pin-1': 'managed-photo' }, id: 'pin-1' }));
    assert.equal(failure.ok, false);
    assert.equal(failure.retryable, true);
    assert.match(failure.error, /deleted.*try again/);
    assert.doesNotMatch(failure.error, /private|Initial setup|初期設定/);
    assert.equal(h.sheets.map_info.rows.length, 2);
    assert.deepEqual(h.audit.driveCalls, []);
    assert.equal(h.audit.lock.held, false);
    assert.equal(h.api.deletePin(withEditToken({ expectedFileIds: { 'pin-1': 'managed-photo' }, id: 'pin-1' })).ok, true);
    assert.equal(h.driveFiles['managed-photo'].trashed, true);
  });
}

test('receipt header corruption during lock acquisition blocks deletion with recovery guidance', () => {
  const h = createHarness({
    beforeLockAttempt({ sheets }) { sheets.import_receipts.rows[0][0] = 'wrong'; }
  });
  const result = h.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-1': '' }, ids: ['pin-1'] }));
  assert.equal(result.ok, false);
  assert.match(result.error, /administrator.*Restore/);
  assert.equal(h.sheets.map_info.rows.length, 2);
  assert.deepEqual(h.audit.writes, []);
  assert.equal(h.audit.lock.held, false);
});

test('pin deletion stops before deleting a row when the ownership receipt sheet is missing', () => {
  const harness = createHarness({
    includeImportReceipts: false,
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-unknown', fileId: 'unknown-file' })]
  });

  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-unknown': 'unknown-file' }, id: 'pin-unknown' })));

  assert.equal(result.ok, false);
  assert.equal(result.errorCode, 'IMPORT_RECEIPT_SHEET_MISSING');
  assert.equal(harness.sheets.map_info.getLastRow(), 2);
  assert.equal(harness.sheets.import_receipts, undefined);
  assert.equal(harness.audit.driveCalls.length, 0);
  assert.equal(harness.driveFiles['unknown-file'].trashed, false);
});

test('pin deletion also fails closed when the ownership receipt row is missing', () => {
  const harness = createHarness({
    importReceiptRows: [IMPORT_RECEIPT_HEADERS],
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-unknown-row', fileId: 'unknown-row-file' })]
  });

  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-unknown-row': 'unknown-row-file' }, id: 'pin-unknown-row' })));

  assert.deepEqual(result, { ok: true });
  assert.equal(harness.sheets.map_info.getLastRow(), 1);
  assert.equal(harness.audit.driveCalls.length, 0);
  assert.equal(harness.driveFiles['unknown-row-file'].trashed, false);
});

test('pin deletion fails closed when a receipt cannot prove local or Drive managed ownership', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-ambiguous', fileId: 'ambiguous-file' })],
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-ambiguous',
        fileId: 'ambiguous-file',
        sourceDriveFileId: '',
        targetFolderId: ''
      })
    ]
  });

  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-ambiguous': 'ambiguous-file' }, id: 'pin-ambiguous' })));

  assert.deepEqual(result, { ok: true });
  assert.equal(harness.driveFiles['ambiguous-file'].trashed, false);
  assert.equal(harness.audit.driveCalls.length, 0);
});

test('pin deletion treats malformed source ownership ids as unknown and fails closed', () => {
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'pin-malformed-source', fileId: 'photo_DIRECTVALID' })
    ],
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-malformed-source',
        fileId: 'photo_DIRECTVALID',
        sourceDriveFileId: 'bad',
        targetFolderId: 'managed-folder'
      })
    ]
  });

  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-malformed-source': 'photo_DIRECTVALID' }, id: 'pin-malformed-source' })));

  assert.deepEqual(result, { ok: true });
  assert.equal(harness.driveFiles['photo_DIRECTVALID'].trashed, false);
  assert.equal(harness.audit.driveCalls.length, 0);
});

test('pin deletion treats a malformed nonempty managed target id as unknown', () => {
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'pin-malformed-target', fileId: 'photo_MANAGEDVALID' })
    ],
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-malformed-target',
        fileId: 'photo_MANAGEDVALID',
        sourceDriveFileId: 'photo_SOURCEVALIDA',
        targetFolderId: 'bad'
      })
    ]
  });

  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-malformed-target': 'photo_MANAGEDVALID' }, id: 'pin-malformed-target' })));

  assert.deepEqual(result, { ok: true });
  assert.equal(harness.driveFiles['photo_MANAGEDVALID'].trashed, false);
  assert.equal(harness.audit.driveCalls.length, 0);
});

test('source ownership protects the Drive file globally across legacy duplicate pin references', () => {
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'pin-source', fileId: 'source-file' }),
      mapRow({ id: 'pin-legacy', fileId: 'source-file' })
    ],
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-source', fileId: 'source-file', sourceDriveFileId: 'source-file'
      })
    ]
  });

  const result = plain(harness.api.bulkDeletePins(withEditToken({
    expectedFileIds: { 'pin-source': 'source-file', 'pin-legacy': 'source-file' },
    ids: ['pin-source', 'pin-legacy']
  })));

  assert.deepEqual(result, { ok: true, deletedCount: 2, failedIds: [] });
  assert.equal(harness.driveFiles['source-file'].trashed, false);
  assert.equal(harness.audit.driveCalls.length, 0);
});

test('managed-copy ownership also protects its source when a legacy pin references that source', () => {
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'pin-managed', fileId: 'managed-copy' }),
      mapRow({ id: 'pin-legacy-source', fileId: 'private-source' })
    ],
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-managed', fileId: 'managed-copy', sourceDriveFileId: 'private-source'
      })
    ]
  });

  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-legacy-source': 'private-source' }, id: 'pin-legacy-source' })));

  assert.deepEqual(result, { ok: true });
  assert.equal(harness.driveFiles['private-source'].trashed, false);
  assert.equal(harness.audit.driveCalls.length, 0);
});

test('bulk deletion trashes a shared Drive file once only when every referencing pin is deleted', () => {
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'pin-a', fileId: 'shared-file' }),
      mapRow({ id: 'pin-b', fileId: 'shared-file' })
    ]
  });
  const result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { 'pin-a': 'shared-file', 'pin-b': 'shared-file' }, ids: ['pin-a', 'pin-b'] })));
  assert.deepEqual(result, { ok: true, deletedCount: 2, failedIds: [] });
  assert.equal(harness.audit.driveCalls.filter((call) => call.method === 'getFileById').length, 1);
  assert.equal(harness.audit.driveCalls.filter((call) => call.method === 'setTrashed').length, 1);
  assert.equal(harness.sheets.map_info.getLastRow(), 1);
});

test('bulk deletion preserves direct sources and trashes only app-managed display copies', () => {
  const harness = createHarness({
    mapRows: [
      MAP_INFO_HEADERS,
      mapRow({ id: 'pin-source', fileId: 'source-file' }),
      mapRow({ id: 'pin-copy', fileId: 'managed-copy' })
    ],
    importReceiptRows: [
      IMPORT_RECEIPT_HEADERS,
      importReceiptRow({
        pinId: 'pin-source', fileId: 'source-file', sourceDriveFileId: 'source-file'
      }),
      importReceiptRow({
        pinId: 'pin-copy', fileId: 'managed-copy', sourceDriveFileId: 'private-source'
      })
    ]
  });

  const result = plain(harness.api.bulkDeletePins(withEditToken({
    expectedFileIds: { 'pin-source': 'source-file', 'pin-copy': 'managed-copy' },
    ids: ['pin-source', 'pin-copy']
  })));

  assert.deepEqual(result, { ok: true, deletedCount: 2, failedIds: [] });
  assert.equal(harness.driveFiles['source-file'].trashed, false);
  assert.equal(harness.driveFiles['managed-copy'].trashed, true);
  assert.deepEqual(
    harness.audit.driveCalls.filter((call) => call.method === 'setTrashed').map((call) => call.fileId),
    ['managed-copy']
  );
});

function photoJournals(harness) {
  return nonEmptyDataRows(harness.sheets.import_receipts).filter((row) => row[18] === 'delete-pin-photo');
}

for (const bulk of [false, true]) {
  const operation = bulk ? 'bulkDeletePins' : 'deletePin';
  const request = withEditToken({ expectedFileIds: { 'pin-a': 'managed-photo' }, ...(bulk ? { ids: ['pin-a'] } : { id: 'pin-a' }) });
  const remove = (harness) => plain(harness.api[operation](request));
  const mapRows = [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'managed-photo' }), mapRow({ id: 'keep' })];

  test(operation + ' flushes a recoverable journal before touching the row and stops on failed persistence', () => {
    let flushed = false;
    const harness = createHarness({
      mapRows,
      onFlush({ sheets, audit }) {
        if (!sheets.import_receipts.rows.some((row) => row[18] === 'delete-pin-photo')) return;
        assert.equal(audit.lock.held, true);
        assert.equal(sheets.map_info.rows[1][8], 'pin-a');
        flushed = true;
        throw new Error('journal flush failed');
      }
    });
    assert.throws(() => remove(harness), /journal flush failed/);
    assert.equal(flushed, true);
    assert.deepEqual(harness.sheets.map_info.rows, mapRows);
    assert.deepEqual(harness.audit.driveCalls, []);
    assert.equal(harness.audit.lock.held, false);
  });

  test(operation + ' recovers from interruption after row removal with only persisted sheets and no stale row number', () => {
    const harness = createHarness({
      mapRows,
      routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a'), routePinRow('route-keep', 'keep')]
    });
    harness.sheets.route_pins.failNextSetValues = true;
    assert.throws(() => remove(harness), /Spreadsheet write failure/);
    assert.equal(harness.sheets.map_info.rows[1][8], 'keep');
    assert.deepEqual(harness.audit.driveCalls, []);
    assert.equal(photoJournals(harness).length, 1);
    assert.equal(photoJournals(harness)[0][20], 'managed-photo');
    const retry = createHarness({
      mapRows: harness.sheets.map_info.rows,
      routePinRows: harness.sheets.route_pins.rows,
      importReceiptRows: harness.sheets.import_receipts.rows,
      driveFiles: harness.driveFiles
    });
    assert.equal(remove(retry).ok, true);
    assert.equal(retry.driveFiles['managed-photo'].trashed, true);
    assert.equal(photoJournals(retry)[0][4], 'completed');
    assert.deepEqual(nonEmptyDataRows(retry.sheets.route_pins).map((row) => row[1]), ['keep']);
    assert.equal(remove(retry).ok, true);
    assert.equal(retry.sheets.map_info.rows[1][8], 'keep');
    assert.equal(retry.audit.driveCalls.filter((call) => call.method === 'setTrashed').length, 1);
  });

  test(operation + ' retries only pending Drive cleanup and preserves formulas and import history', () => {
    const errors = ['managed-photo'];
    const harness = createHarness({ mapRows, driveTrashErrors: errors });
    const history = harness.sheets.import_receipts.rows[1].slice();
    harness.sheets.map_info.formulas[2][7] = '=IMAGE("keep")';
    harness.sheets.import_receipts.formulas[1][11] = '=HYPERLINK("keep")';
    const result = remove(harness);
    assert.equal(result.ok, true);
    assert.equal(result.cleanupRequired, true);
    assert.deepEqual(result.cleanupPendingIds, ['pin-a']);
    assert.equal(harness.sheets.map_info.rows[1][8], 'keep');
    assert.equal(photoJournals(harness)[0][4], 'cleanup_pending');
    assert.equal(harness.driveFiles['managed-photo'].trashed, false);
    errors.pop();
    const replay = remove(harness);
    assert.equal(replay.ok, true);
    assert.equal(!!replay.cleanupRequired, false);
    assert.equal(harness.driveFiles['managed-photo'].trashed, true);
    assert.deepEqual(harness.sheets.import_receipts.rows[1], history);
    assert.equal(harness.sheets.import_receipts.formulas[1][11], '=HYPERLINK("keep")');
    assert.equal(harness.sheets.map_info.formulas[1][7], '=IMAGE("keep")');
    assert.equal(harness.audit.driveCalls.every((call) => !call.lockHeld), true);
    assert.equal(harness.audit.lock.held, false);
    assert.equal(harness.audit.lock.nestedAttempts, 0);
  });

  test(operation + ' checks new source protection and surviving references on replay', () => {
    for (const mode of ['source', 'pin', 'blank-id', 'unknown', 'audio']) {
      const errors = ['managed-photo'];
      const harness = createHarness({ mapRows, driveTrashErrors: errors });
      assert.equal(remove(harness).cleanupRequired, true);
      errors.pop();
      if (mode === 'source') harness.sheets.import_receipts.rows[1][16] = 'managed-photo';
      if (mode === 'unknown') harness.sheets.import_receipts.rows[1][8] = '';
      if (mode === 'pin' || mode === 'blank-id') harness.sheets.map_info.rows[1][6] = 'managed-photo';
      if (mode === 'blank-id') harness.sheets.map_info.rows[1][8] = '';
      if (mode === 'audio') harness.sheets.map_info.rows[1][15] = 'managed-photo';
      remove(harness);
      assert.equal(harness.driveFiles['managed-photo'].trashed, false, mode);
      assert.equal(harness.sheets.map_info.getLastRow(), 2);
    }
  });

  test(operation + ' protects references and originals acquired during row deletion', () => {
    for (const mode of ['pin', 'source']) {
      const harness = createHarness({ mapRows });
      const sheet = harness.sheets.map_info;
      const method = bulk ? 'deleteRows' : 'deleteRow';
      const original = sheet[method];
      sheet[method] = function(...args) {
        original.apply(this, args);
        if (mode === 'pin') this.rows[1][6] = 'managed-photo';
        else harness.sheets.import_receipts.rows[1][16] = 'managed-photo';
      };
      assert.equal(remove(harness).ok, true);
      assert.equal(harness.driveFiles['managed-photo'].trashed, false, mode);
    }
  });

  test(operation + ' refuses duplicate pin IDs and protects their relations', () => {
    const harness = createHarness({
      mapRows: [...mapRows, mapRow({ id: 'pin-a', fileId: 'another-file' })],
      routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a')]
    });
    const result = remove(harness);
    if (bulk) assert.deepEqual(result.failedIds, ['pin-a']);
    else assert.equal(result.ok, false);
    assert.equal(harness.sheets.map_info.getLastRow(), 4);
    assert.equal(harness.sheets.route_pins.getLastRow(), 2);
    assert.deepEqual(harness.audit.driveCalls, []);
  });
}

test('deletePin never trashes on row write failure and retries with the row relocated', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'managed-photo' })]
  });
  const sheet = harness.sheets.map_info;
  const original = sheet.deleteRow;
  sheet.deleteRow = () => { throw new Error('row failure'); };
  const request = withEditToken({ expectedFileIds: { 'pin-a': 'managed-photo' }, id: 'pin-a' });
  assert.throws(() => harness.api.deletePin(request), /row failure/);
  assert.deepEqual(harness.audit.driveCalls, []);
  assert.equal(harness.audit.lock.held, false);
  sheet.deleteRow = original;
  sheet.rows.splice(1, 0, mapRow({ id: 'other' }));
  assert.equal(harness.api.deletePin(request).ok, true);
  assert.equal(sheet.rows[1][8], 'other');
  assert.equal(harness.driveFiles['managed-photo'].trashed, true);
  assert.equal(photoJournals(harness).length, 1);
});

test('bulkDeletePins reconciles a partial row write and a failed run before cleaning photos and routes', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS,
      mapRow({ id: 'a', fileId: 'managed-shared' }), mapRow({ id: 'keep' }),
      mapRow({ id: 'b', fileId: 'managed-solo' }), mapRow({ id: 'c', fileId: 'managed-shared' })],
    routePinRows: [ROUTE_PINS_HEADERS, ...['a', 'b', 'c', 'keep'].map((id) => routePinRow('route-' + id, id))]
  });
  const sheet = harness.sheets.map_info;
  const original = sheet.deleteRows;
  sheet.deleteRows = function(row) {
    if (row === 4) original.call(this, row, 1);
    throw new Error('partial write');
  };
  const request = withEditToken({ expectedFileIds: { a: 'managed-shared', b: 'managed-solo', c: 'managed-shared' }, ids: ['a', 'b', 'c'] });
  assert.deepEqual(plain(harness.api.bulkDeletePins(request)), { ok: true, deletedCount: 1, failedIds: ['c', 'a'] });
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map((row) => row[1]), ['a', 'c', 'keep']);
  assert.equal(harness.driveFiles['managed-shared'].trashed, false);
  assert.equal(harness.driveFiles['managed-solo'].trashed, true);
  sheet.deleteRows = original;
  assert.equal(harness.api.bulkDeletePins(request).deletedCount, 2);
  assert.deepEqual(nonEmptyDataRows(sheet).map((row) => row[8]), ['keep']);
  assert.equal(harness.driveFiles['managed-shared'].trashed, true);
  assert.equal(harness.audit.driveCalls.filter((call) => call.method === 'setTrashed').length, 2);
});

test('a cleanup-only retry cannot delete a new occupant, even with a reused pin ID', () => {
  const errors = ['managed-photo'];
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'managed-photo' })],
    driveTrashErrors: errors
  });
  assert.equal(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-a': 'managed-photo' }, id: 'pin-a' })).cleanupRequired, true);
  errors.pop();
  harness.sheets.map_info.appendRow(mapRow({ id: 'pin-a', fileId: 'new-photo' }));
  harness.sheets.route_pins.appendRow(routePinRow('route-new', 'pin-a'));
  const request = { ids: ['pin-a'], cleanupOnly: true };
  assert.throws(() => harness.api.bulkDeletePins(request), /EDIT_ACCESS_DENIED/);
  const replay = plain(harness.api.bulkDeletePins(withEditToken(request)));
  assert.deepEqual(replay.failedIds, ['pin-a']);
  assert.equal(harness.sheets.map_info.rows[1][6], 'new-photo');
  assert.equal(harness.sheets.route_pins.getLastRow(), 2);
  assert.equal(harness.driveFiles['managed-photo'].trashed, false);
});

test('manual recovery requires authorization and a scope and skips missing, unrelated and completed history', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'keep' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'missing')],
    importReceiptRows: [IMPORT_RECEIPT_HEADERS, importReceiptRow({ pinId: 'missing', fileId: 'other-file' })]
  });
  const resume = harness.api.resumePinCleanup;
  assert.equal(typeof resume, 'function');
  assert.throws(() => resume({ allPending: true }), /EDIT_ACCESS_DENIED/);
  assert.throws(() => resume({ allPending: true, __editToken: 'expired' }), /EDIT_ACCESS_DENIED/);
  for (const invalid of [{}, { ids: [] }, { ids: 'missing' }, { allPending: true, ids: [] }]) {
    assert.equal(resume(withEditToken(invalid)).ok, false);
  }
  for (const scope of [{ allPending: true }, { ids: ['keep', 'missing'] }]) {
    const result = resume(withEditToken(scope));
    assert.equal(result.ok, true);
    assert.equal(result.completedCount, 0);
    assert.equal(result.pendingCount, 0);
  }
  assert.deepEqual(harness.audit.writes, []);
  assert.deepEqual(harness.audit.driveCalls, []);
});

test('after interruption a fresh editor resumes pending IDs only and counts per pin across failures', () => {
  const first = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'photo-file-aa' }),
      mapRow({ id: 'b', fileId: 'photo-file-bb' }), mapRow({ id: 'keep' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('r', 'a'), routePinRow('r', 'b'), routePinRow('r', 'keep')]
  });
  first.sheets.route_pins.failNextSetValues = true;
  assert.throws(() => first.api.bulkDeletePins(withEditToken({ expectedFileIds: { a: 'photo-file-aa', b: 'photo-file-bb' }, ids: ['a', 'b'] })), /write failure/);
  const errors = ['photo-file-bb'];
  const harness = createHarness({
    mapRows: first.sheets.map_info.rows, routePinRows: first.sheets.route_pins.rows,
    importReceiptRows: first.sheets.import_receipts.rows, driveFiles: first.driveFiles,
    driveTrashErrors: errors, lockAvailabilitySequence: [false]
  });
  const resume = (scope = { allPending: true }) => plain(harness.api.resumePinCleanup(withEditToken(scope)));
  assert.equal(resume().ok, false);
  assert.deepEqual(harness.audit.driveCalls, []);
  assert.deepEqual(harness.audit.writes, []);
  const selected = resume({ ids: ['b', 'b', 'missing'] });
  assert.deepEqual(selected.cleanupPendingIds, ['b']);
  assert.equal(selected.completedCount, 0);
  assert.equal(selected.pendingCount, 1);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map(row => row[1]), ['a', 'keep']);
  const mixed = resume();
  assert.equal(mixed.completedCount, 1);
  assert.equal(mixed.pendingCount, 1);
  assert.deepEqual(mixed.cleanupPendingIds, ['b']);
  assert.deepEqual(nonEmptyDataRows(harness.sheets.route_pins).map(row => row[1]), ['keep']);
  errors.pop();
  harness.audit.lock.availabilitySequence.push(true, false);
  assert.equal(resume().pendingCount, 1);
  assert.equal(resume().completedCount, 1);
  assert.equal(resume().completedCount, 0);
  assert.equal(harness.audit.driveCalls.filter(call => call.method === 'setTrashed' && call.fileId === 'photo-file-bb').length, 3);
  assert.equal(harness.audit.driveCalls.every(call => !call.lockHeld), true);
  assert.equal(harness.audit.lock.held, false);
  assert.equal(harness.audit.lock.nestedAttempts, 0);
});

for (const bulk of [false, true]) {
  test('reused ID survives recovery and stale deletes until current photo is confirmed (' + (bulk ? 'bulk' : 'single') + ')', () => {
    const errors = ['managed-photo'];
    const harness = createHarness({
      mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'managed-photo' })],
      driveTrashErrors: errors
    });
    const remove = (payload = {}) => bulk
      ? harness.api.bulkDeletePins(withEditToken({ ids: ['a'], ...payload })).deletedCount === 1
      : harness.api.deletePin(withEditToken({ id: 'a', ...payload })).ok;
    assert.equal(remove({ expectedFileIds: { a: 'managed-photo' } }), true);
    errors.pop();
    harness.sheets.map_info.appendRow(mapRow({ id: 'a', fileId: 'new-photo-123' }));
    harness.sheets.import_receipts.appendRow(importReceiptRow({ pinId: 'a', fileId: 'new-photo-123' }));
    harness.sheets.route_pins.appendRow(routePinRow('route-new', 'a'));
    assert.equal(remove(), false);
    const skipped = harness.api.resumePinCleanup(withEditToken({ allPending: true }));
    assert.equal(skipped.skippedCount, 1);
    assert.equal(skipped.completedCount, 0);
    assert.equal(remove(), false);
    assert.equal(remove({ expectedFileIds: { a: 'managed-photo' } }), false);
    assert.equal(harness.sheets.map_info.rows[1][6], 'new-photo-123');
    assert.equal(harness.sheets.route_pins.getLastRow(), 2);
    assert.equal(harness.driveFiles['managed-photo'].trashed, false);
    assert.equal(remove({ expectedFileIds: { a: 'new-photo-123' } }), true);
    assert.equal(harness.driveFiles['managed-photo'].trashed, false);
    assert.equal(harness.driveFiles['new-photo-123'].trashed, true);
    assert.equal(harness.sheets.map_info.getLastRow(), 1);
    assert.equal(harness.sheets.route_pins.getLastRow(), 1);
    assert.deepEqual(photoJournals(harness).map(row => row[4]), ['completed', 'completed']);
    harness.sheets.map_info.appendRow(mapRow({ id: 'a', fileId: 'different-photo' }));
    assert.equal(remove(), false);
    assert.equal(remove({ expectedFileIds: { a: 'new-photo-123' } }), false);
  });
}

test('recovery fails closed on an altered journal and preserves both source and remaining references', () => {
  for (const mode of ['corrupt', 'source', 'reference']) {
    const errors = ['managed-photo'];
    const harness = createHarness({
      mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'managed-photo' }), mapRow({ id: 'b' })],
      driveTrashErrors: errors
    });
    assert.equal(harness.api.deletePin(withEditToken({ expectedFileIds: { a: 'managed-photo' }, id: 'a' })).cleanupRequired, true);
    errors.pop();
    if (mode === 'corrupt') harness.sheets.import_receipts.rows[2][20] = 'different-photo';
    if (mode === 'source') harness.sheets.import_receipts.rows[1][16] = 'managed-photo';
    if (mode === 'reference') harness.sheets.map_info.rows[1][15] = 'managed-photo';
    const result = harness.api.resumePinCleanup(withEditToken({ allPending: true }));
    assert.equal(result.ok, mode !== 'corrupt');
    assert.equal(harness.driveFiles['managed-photo'].trashed, false);
    assert.equal(harness.driveFiles['different-photo'], undefined);
    assert.equal(harness.audit.lock.held, false);
  }
});

test('Drive success followed by a busy completion lock is recorded on retry without trashing twice', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'managed-photo' })],
    lockAvailabilitySequence: [true, false]
  });
  const request = withEditToken({ expectedFileIds: { 'pin-a': 'managed-photo' }, id: 'pin-a' });
  const first = plain(harness.api.deletePin(request));
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.driveFiles['managed-photo'].trashed, true);
  assert.equal(photoJournals(harness)[0][4], 'cleanup_pending');
  assert.equal(harness.api.deletePin(request).ok, true);
  assert.equal(photoJournals(harness)[0][4], 'completed');
  assert.equal(harness.audit.driveCalls.filter((call) => call.method === 'setTrashed').length, 1);
});

test('single deletion confirms row absence before route cleanup even if the deletion silently failed', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'managed-photo' })],
    routePinRows: [ROUTE_PINS_HEADERS, routePinRow('route-a', 'pin-a')]
  });
  harness.sheets.map_info.deleteRow = () => {};
  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { 'pin-a': 'managed-photo' }, id: 'pin-a' })));
  assert.equal(result.ok, false);
  assert.equal(harness.sheets.route_pins.getLastRow(), 2);
  assert.equal(harness.driveFiles['managed-photo'].trashed, false);
});

test('a retry with a corrupted photo target cannot trash an unrelated managed file', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'pin-a', fileId: 'managed-photo' })],
    driveTrashErrors: ['managed-photo']
  });
  const request = withEditToken({ expectedFileIds: { 'pin-a': 'managed-photo' }, id: 'pin-a' });
  assert.equal(harness.api.deletePin(request).cleanupRequired, true);
  const receipts = harness.sheets.import_receipts;
  receipts.rows[2][20] = 'another-file';
  receipts.appendRow(importReceiptRow({ pinId: 'other', fileId: 'another-file' }));
  const result = harness.api.deletePin(request);
  assert.equal(result.ok, false);
  assert.equal(result.errorCode, 'IMPORT_RECEIPT_CORRUPTED');
  assert.match(result.error, /administrator.*Restore/);
  assert.equal(harness.audit.driveCalls.some((call) => call.fileId === 'another-file'), false);
  assert.equal(harness.audit.lock.held, false);
});

test('bulk replay isolates a replaced or detached photo after a failed row deletion', () => {
  for (const replacement of ['new-photo-1234', '']) {
    const harness = createHarness({
      mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'managed-photo' }), mapRow({ id: 'b' })],
      failDeleteRowsStarts: { map_info: [2] }
    });
    const request = withEditToken({ expectedFileIds: { a: 'managed-photo', b: '' }, ids: ['a', 'b'] });
    assert.equal(harness.api.bulkDeletePins(request).deletedCount, 0);
    harness.sheets.map_info.failDeleteRowsStarts.clear();
    harness.sheets.map_info.rows[1][6] = replacement;
    const single = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { a: 'managed-photo' }, id: 'a' })));
    assert.equal(single.ok, false);
    const result = plain(harness.api.bulkDeletePins(request));
    assert.deepEqual(result.failedIds, ['a']);
    assert.equal(result.deletedCount, 1);
    assert.equal(harness.sheets.map_info.rows[1][6], replacement);
    assert.deepEqual(harness.audit.driveCalls, []);
  }
});

test('bulk cleanup rechecks later photos after preceding Drive writes', () => {
  for (const mode of ['source', 'pin', 'superseded']) {
    const harness = createHarness({
      mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'managed-first' }),
        mapRow({ id: 'b', fileId: 'managed-second' }), mapRow({ id: 'keep' })],
      afterTrash({ sheets, fileId }) {
        if (fileId !== 'managed-first') return;
        if (mode === 'superseded') {
          // Another editor confirmed a different photo for this ID and finished cleanup without deleting the old photo.
          sheets.import_receipts.rows.find(row => row[20] === 'managed-second')[4] = 'completed';
        } else if (mode === 'source') sheets.import_receipts.rows[1][16] = 'managed-second';
        else sheets.map_info.rows[1][6] = 'managed-second';
      }
    });
    const result = plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { a: 'managed-first', b: 'managed-second' }, ids: ['a', 'b'] })));
    assert.equal(result.deletedCount, 2);
    assert.equal(harness.driveFiles['managed-first'].trashed, true);
    assert.equal(harness.driveFiles['managed-second'].trashed, false, mode);
  }
});

test('pin deletion never adopts a source that looks managed only after the initial read', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'source-original' })],
    importReceiptRows: [IMPORT_RECEIPT_HEADERS,
      importReceiptRow({ pinId: 'a', fileId: 'source-original', sourceDriveFileId: 'source-original' })],
    beforeLockAttempt({ sheets }) { sheets.import_receipts.rows[1][16] = ''; }
  });
  assert.equal(harness.api.deletePin(withEditToken({ expectedFileIds: { a: 'source-original' }, id: 'a' })).ok, true);
  assert.equal(harness.driveFiles['source-original'].trashed, false);
});

for (const bulk of [false, true]) {
  test((bulk ? 'bulk' : 'single') + ' delete rechecks the row after journal flush before deleting a different occupant', () => {
    let inserted = false;
    const harness = createHarness({
      mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'managed-photo' })],
      onFlush({ sheets }) {
        if (inserted) return;
        inserted = true;
        sheets.map_info.rows.splice(1, 0, mapRow({ id: 'other' }));
        sheets.map_info.formulas.splice(1, 0, MAP_INFO_HEADERS.map(() => ''));
      }
    });
    const result = bulk ? plain(harness.api.bulkDeletePins(withEditToken({ expectedFileIds: { a: 'managed-photo' }, ids: ['a'] })))
      : plain(harness.api.deletePin(withEditToken({ expectedFileIds: { a: 'managed-photo' }, id: 'a' })));
    if (bulk) assert.deepEqual(result.failedIds, ['a']);
    else assert.equal(result.ok, false);
    assert.deepEqual(nonEmptyDataRows(harness.sheets.map_info).map((row) => row[8]), ['other', 'a']);
    assert.deepEqual(harness.audit.driveCalls, []);
  });
}

test('a pending import or an unresolved file formula cannot authorize trashing', () => {
  for (const mode of ['import', 'formula']) {
    const owner = importReceiptRow({ pinId: 'a', fileId: 'managed-photo' });
    if (mode === 'import') owner[4] = 'file_saved';
    const harness = createHarness({
      mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'managed-photo' }),
        mapRow({ id: 'keep', fileId: mode === 'formula' ? '#REF!' : '' })],
      importReceiptRows: [IMPORT_RECEIPT_HEADERS, owner]
    });
    if (mode === 'formula') harness.sheets.map_info.formulas[2][6] = '=A999';
    const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { a: 'managed-photo' }, id: 'a' })));
    assert.equal(harness.driveFiles['managed-photo'].trashed, false, mode);
    if (mode === 'formula') assert.equal(result.cleanupRequired, true);
  }
});

test('a failed reference read and uncertain ownership remain pending until both can be verified', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS, mapRow({ id: 'a', fileId: 'managed-photo' })]
  });
  const sheet = harness.sheets.map_info;
  const getRange = sheet.getRange;
  sheet.getRange = function(row, column, ...args) {
    if (row === 1 && column === 7 && !harness.audit.lock.held) throw new Error('reference read failed');
    return getRange.call(this, row, column, ...args);
  };
  const request = withEditToken({ expectedFileIds: { a: 'managed-photo' }, id: 'a' });
  assert.equal(harness.api.deletePin(request).cleanupRequired, true);
  sheet.getRange = getRange;
  harness.sheets.import_receipts.rows[1][8] = '';
  assert.equal(harness.api.deletePin(request).cleanupRequired, true);
  assert.deepEqual(harness.audit.driveCalls, []);
  assert.equal(photoJournals(harness)[0][4], 'cleanup_pending');
  harness.sheets.import_receipts.rows[1][8] = 'managed-folder';
  assert.equal(harness.api.deletePin(request).ok, true);
  assert.equal(harness.driveFiles['managed-photo'].trashed, true);
});

test('single and bulk deletion recheck English headers under lock before any destructive step', () => {
  const headers = [
    'timestamp', 'title', 'description', 'latitude', 'longitude', 'pinColor', 'fileId', 'imageUrl',
    'id', 'referenceUrls', 'status', 'tags', 'eventAt', 'updatedAt', 'icon', 'audioId', 'custom'
  ];
  for (const bulk of [false, true]) {
    for (const change of ['shift', 'formula', 'none']) {
      const h = createHarness({
        mapRows: [headers, mapRow({ id: 'a', fileId: 'managed-photo' })],
        beforeLockAttempt({ sheets, attempt }) {
          if (attempt !== 1) return;
          if (change === 'shift') sheets.map_info.rows[0][15] = 'custom';
          if (change === 'formula') sheets.map_info.formulas[0][6] = '="fileId"';
        }
      });
      const request = withEditToken({ expectedFileIds: { a: 'managed-photo' }, ...(bulk ? { ids: ['a'] } : { id: 'a' }) });
      const result = bulk ? h.api.bulkDeletePins(request) : h.api.deletePin(request);
      assert.equal(result.ok, change === 'none');
      assert.equal(h.driveFiles['managed-photo'].trashed, change === 'none');
      assert.equal(h.sheets.map_info.rows.length, change === 'none' ? 1 : 2);
      if (change !== 'none') assert.deepEqual(h.audit.writes, []);
      assert.equal(h.audit.lock.held, false);
    }
  }
});

test('a legacy map with no sixteenth column can still delete verified photos without adding a column', () => {
  const harness = createHarness({
    mapRows: [MAP_INFO_HEADERS.slice(0, 15), mapRow({ id: 'a', fileId: 'managed-photo' }).slice(0, 15)]
  });
  const sheet = harness.sheets.map_info;
  sheet.getMaxColumns = () => 15;
  const getRange = sheet.getRange;
  sheet.getRange = function(row, column, count, width) {
    if (column + width - 1 > 15) throw new Error('exceeds grid limits');
    return getRange.call(this, row, column, count, width);
  };
  const result = plain(harness.api.deletePin(withEditToken({ expectedFileIds: { a: 'managed-photo' }, id: 'a' })));
  assert.equal(result.ok, true);
  assert.equal(harness.driveFiles['managed-photo'].trashed, true);
  assert.equal(sheet.getLastColumn(), 15);
});
