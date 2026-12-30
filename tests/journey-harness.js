const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { glassRoute } = require('./fixtures/glass-route');

const source = name => fs.readFileSync(path.join(__dirname, '../src/server', name + '.js'), 'utf8');
const base = ['main', 'i18n', 'access', 'pin-read', 'pin-write', 'routes', 'tracks', 'share-links', 'share', 'import-receipts']
  .map(source).join('\n');
const plain = value => JSON.parse(JSON.stringify(value));
const edit = { __editToken: 'synthetic' };
const view = { mode: 'viewer' };

// Simulate Sheets consuming one literal-input apostrophe on append, or
// interpreting unprotected share filters as numbers, booleans or dates.
function shareTagCell(value) {
  if (typeof value !== 'string') return value;
  if (value.startsWith("'")) return value.slice(1);
  if (/^[+-]?\d+$/.test(value)) return Number(value);
  if (/^(true|false)$/i.test(value)) return value.toLowerCase() === 'true';
  if (value === '1/2') return new Date('2026-01-02T00:00:00Z');
  return value;
}

function harness() {
  const { journeys, pins, sharedPinIds } = glassRoute();
  const audit = { locked: false, busy: false, writes: [], notes: [], releases: 0 };
  const sheets = {};
  function sheet(name, rows = []) {
    sheets[name] = {
      rows, getLastRow: () => rows.length, getLastColumn: () => rows[0]?.length || 0,
      appendRow(row) {
        const stored = row.slice();
        if (name === 'share_links') {
          const index = rows[0].indexOf('tags');
          stored[index] = shareTagCell(stored[index]);
        }
        rows.push(stored);
      },
      getMaxRows: () => 1000, setFrozenRows() {},
      getDataRange() { return this.getRange(1, 1, rows.length, this.getLastColumn()); },
      getRange(row, col, height = 1, width = 1) {
        return {
          getValues: () => Array.from({ length: height }, (_, i) =>
            Array.from({ length: width }, (_, j) => rows[row - 1 + i]?.[col - 1 + j] ?? '')),
          setValue(value) { return this.setValues([[value]]); },
          setValues(values) {
            const write = { name, row, col, height, width, locked: audit.locked };
            audit.writes.push(write);
            audit.before?.(write);
            values.forEach((cells, i) => cells.forEach((cell, j) => {
              (rows[row - 1 + i] ||= [])[col - 1 + j] = cell;
            }));
            audit.after?.(write);
            return this;
          },
          setNote(text) { audit.notes.push({ name, row, col, text, locked: audit.locked }); },
          setBackground() { return this; }, setFontColor() { return this; }, setFontWeight() { return this; }
        };
      }
    };
    return sheets[name];
  }
  const book = { getSheetByName: name => sheets[name] || (name === 'config' ? require('./legacy-access-fixture').legacyConfig() : null), insertSheet: sheet };
  const properties = new Map();
  const api = {
    PropertiesService: { getScriptProperties: () => ({
      getProperty: key => properties.get(key) || null,
      setProperty: (key, value) => properties.set(key, value),
      deleteProperty: key => properties.delete(key),
      getProperties: () => Object.fromEntries(properties)
    }) },
    Logger: { log() {} }, DTP_ENGLISH_: {},
    SpreadsheetApp: { getActiveSpreadsheet: () => book, flush() { audit.flush?.(); } },
    CacheService: { getScriptCache: () => ({ get: key => key === 'EDIT_TOKEN_synthetic' ? '1' : null }) },
    LockService: { getScriptLock: () => ({
      tryLock() {
        if (audit.busy || audit.locked) return false;
        audit.locked = true;
        audit.onLock?.();
        return true;
      },
      releaseLock() { audit.releases++; audit.locked = false; }
    }) },
    Utilities: {
      getUuid: crypto.randomUUID, DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (_, value) => [...crypto.createHash('sha256').update(value).digest()]
    }
  };
  vm.createContext(api);
  vm.runInContext(base, api);
  if (fs.existsSync(path.join(__dirname, '../src/server/journeys.js'))) vm.runInContext(source('journeys'), api);
  api.getMapPinsForShare_ = () => pins;
  const headers = key => plain(vm.runInContext(key + '_HEADERS', api));
  sheet('routes', [headers('ROUTES'), ['tokyo-road', 'Tokyo', '#22643d', 'road', false, '', '', '', '', 0, true, true, true, 'solid']]);
  sheet('route_pins', [headers('ROUTE_PINS'), ...sharedPinIds.map((id, i) => ['tokyo-road', id, i])]);
  const cacheKey = api.buildSharedRoadRouteCacheKey_(api.getRouteGroups()[0], api.indexSharedPinsById_(pins), 'osrm');
  sheet('route_cache', [headers('ROUTE_CACHE'), [cacheKey, 'tokyo-road',
    JSON.stringify(journeys.tokyo.plan.segments[0].map(p => [p.lat, p.lng])), 'osrm', '2026-10-01', '']]);
  sheet('tracks', [headers('TRACKS')]);
  sheet('track_segments', [headers('TRACK_SEGMENTS')]);
  function track(path, revisionId = 'rev1', sourceType = 'gpx') {
    const t = api.normalizeTrackBundle_({
      trackId: path.sourceId, revisionId, name: 'Track', sourceType, color: '#2196f3', orderIndex: 0,
      segments: path.segments.map(points => ({ points: points.map(p => ({ elevation: null, time: '', ...p })) }))
    });
    sheets.tracks.rows.push(plain(api.trackMetadataToRow_(t, api.hashTrackPayload_(t))));
    for (const c of api.chunkTrackSegments_(t)) {
      sheets.track_segments.rows.push([c.trackId, c.revisionId, c.segmentIndex, c.chunkIndex, c.pointsJson, c.pointCount]);
    }
  }
  track(journeys.tokyo.actual);
  sheet('share_links', [headers('SHARE_LINKS')]);
  const read = id => plain(api.readJourney_(id, view));
  const ref = p => ({ kind: p.kind, sourceId: p.sourceId, sourceType: p.sourceType, sourceRevision: p.sourceRevision });
  const request = () => ({
    ...edit, expectedRevision: 0, requestId: 'first',
    journey: { name: journeys.tokyo.name, stops: journeys.tokyo.stops,
      plan: ref(read('pin-route:tokyo-road').plan), actual: { ...ref(read('track:split').actual), kind: 'recorded' } }
  });
  const update = (req, receipt) => ({ ...structuredClone(req), requestId: crypto.randomUUID(),
    expectedRevision: receipt.revision, journey: { ...structuredClone(req.journey), id: receipt.id } });
  return { api, pins, sheets, audit, read, request, update, track, ref, journeys };
}

module.exports = { harness, source, plain, edit, view };
