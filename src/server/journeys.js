// getJourney and saveJourney are RPCs. Read scopes are built by the server, never passed
// through from the client. See docs/journey-storage.md for integration and recovery.
const JOURNEY_HEADERS_ = ['journeyId', 'revision', 'nameJson', 'planJson', 'actualJson',
  'attempt', 'requestKey', 'requestHash', 'checksum', 'state'];
const JOURNEY_STOP_HEADERS_ = ['journeyId', 'revision', 'order', 'pinIdJson',
  'occurrence', 'segmentIndex', 'pointIndex', 'match', 'attempt'];

function journeyCheck_(condition, code) {
  if (!condition) {
    const error = new Error(code || 'JOURNEY_INVALID');
    error.journeyCode = error.message;
    throw error;
  }
}

function journeyHash_(value) {
  return sha256Hex_(JSON.stringify(value));
}

function journeyFields_(value, keys) {
  journeyCheck_(value && typeof value === 'object' && !Array.isArray(value)
    && Object.keys(value).every(key => keys.includes(key)));
}

function journeyIdValid_(value) {
  return typeof value === 'string' && value !== '' && normalizeShareRouteTargetId_(value) === value;
}

function journeyNameValid_(name) {
  return typeof name === 'string' && name.trim() !== '' && name.length <= TRACK_NAME_MAX_LENGTH;
}

function journeyRef_(value, isPlan) {
  if (value == null) return null;
  journeyFields_(value, ['kind', 'sourceType', 'sourceId', 'sourceRevision']);
  const { kind, sourceType, sourceId, sourceRevision } = value;
  journeyCheck_(journeyIdValid_(sourceId) && typeof sourceRevision === 'string'
    && /^[a-f0-9]{64}$/.test(sourceRevision)
    && (isPlan ? kind === 'plan' : kind === 'recorded' || kind === 'imported')
    && (['gpx-route', 'geojson-route', 'manual-route'].includes(sourceType)
      || (isPlan && sourceType === 'pin-route')));
  return { kind, sourceType, sourceId, sourceRevision };
}

function normalizeJourney_(data) {
  journeyFields_(data, ['__editToken', 'expectedRevision', 'requestId', 'journey']);
  const input = data.journey;
  journeyFields_(input, ['id', 'name', 'plan', 'actual', 'stops']);
  const revision = data.expectedRevision;
  journeyCheck_(journeyIdValid_(data.requestId) && Number.isSafeInteger(revision) && revision >= 0
    && revision < Number.MAX_SAFE_INTEGER && (revision ? journeyIdValid_(input.id) : input.id == null)
    && journeyNameValid_(input.name)
    && Array.isArray(input.stops) && input.stops.length <= MAX_ROUTE_PINS);
  const plan = journeyRef_(input.plan, true);
  const actual = journeyRef_(input.actual, false);
  journeyCheck_((revision || plan || actual || input.stops.length)
    && !(plan && actual && plan.sourceType === actual.sourceType && plan.sourceId === actual.sourceId));
  const visits = new Map();
  const stops = input.stops.map(stop => {
    journeyFields_(stop, ['pinId', 'occurrence', 'match', 'segmentIndex', 'pointIndex']);
    const { pinId, occurrence, match, segmentIndex, pointIndex } = stop;
    journeyCheck_(journeyIdValid_(pinId) && occurrence === (visits.get(pinId) || 0) + 1);
    visits.set(pinId, occurrence);
    if (match === 'pending') {
      journeyCheck_(segmentIndex === undefined && pointIndex === undefined);
      return { pinId, occurrence, match };
    }
    journeyCheck_(['manual', 'time', 'position'].includes(match)
      && Number.isSafeInteger(segmentIndex) && segmentIndex >= 0
      && Number.isSafeInteger(pointIndex) && pointIndex >= 0);
    return { pinId, occurrence, match, segmentIndex, pointIndex };
  });
  return { id: input.id || '', revision, name: input.name, plan, actual, stops };
}

function journeyPins_() {
  const pins = Object.create(null);
  for (const pin of getMapPinsForShare_()) {
    const id = String(pin.id);
    pins[id] = id in pins ? null : pin;
  }
  return pins;
}

function journeyRoute_(id, pins) {
  validateTrackSheetHeaders_(openRoutesSheet_(), ROUTES_HEADERS);
  validateTrackSheetHeaders_(openRoutePinsSheet_(), ROUTE_PINS_HEADERS);
  const rows = readRouteRows_().filter(entry => entry.group.routeId === id);
  if (rows.length !== 1) return null;
  const { group, row } = rows[0];
  if (!['straight', 'road'].includes(row[3]) || group.pinIds.length < 2
      || group.pinIds.length > MAX_ROUTE_PINS || new Set(group.pinIds).size !== group.pinIds.length) return null;
  const points = [];
  for (const key of group.pinIds) {
    const pin = pins[key];
    if (!pin || !Number.isFinite(pin.lat) || !Number.isFinite(pin.lng)
        || Math.abs(pin.lat) > 90 || Math.abs(pin.lng) > 180) return null;
    points.push({ lat: pin.lat, lng: pin.lng });
  }
  const fields = [id, group.createdAt, group.routeMode, group.closed, group.pinIds, points];
  if (group.profile) fields.push(group.profile);
  const inputs = journeyHash_(fields);
  return { group, points, inputs };
}

// Use the same key and provider as the existing shared road reader. Unlike
// display normalization, a snapshot must not drop malformed vertices.
function journeyRoutePlan_(route, pins) {
  if (!route) return null;
  const { group, inputs, points } = route;
  let line = points.slice();
  const road = group.routeMode === 'road';
  if (road) {
    const provider = SHARED_ROAD_ROUTE_CACHE_PROVIDER;
    const key = buildSharedRoadRouteCacheKey_(group, pins, provider);
    const sheet = openDataSpreadsheet_().getSheetByName(ROUTE_CACHE_SHEET_NAME);
    if (!key || !sheet) return null;
    validateTrackSheetHeaders_(sheet, ROUTE_CACHE_HEADERS);
    const rows = readFixedWidthDataRows_(sheet, ROUTE_CACHE_HEADERS.length).filter(row => row[0] === key && row[1] === group.routeId);
    if (rows.length !== 1 || rows[0][1] !== group.routeId || rows[0][3] !== provider) return null;
    const expiry = rows[0][5];
    if (expiry !== '' && expiry != null && parseRouteCacheTimestamp_(expiry) <= Date.now()) return null;
    let coords;
    try { coords = JSON.parse(rows[0][2]); } catch (_) { return null; }
    if (!Array.isArray(coords) || coords.length < 2 || coords.length > MAX_TRACK_POINTS
        || !coords.every(pair => Array.isArray(pair) && pair.length === 2
          && Number.isFinite(pair[0]) && Number.isFinite(pair[1])
          && Math.abs(pair[0]) <= 90 && Math.abs(pair[1]) <= 180)) return null;
    line = coords.map(pair => ({ lat: pair[0], lng: pair[1] }));
  } else if (group.closed) {
    line.push(points[0]);
  }
  const profile = road ? 'driving' : (group.profile || 'straight');
  return { kind: 'plan', sourceType: 'pin-route', sourceId: group.routeId,
    sourceRevision: journeyHash_([inputs, profile, line]), profile, segments: [line] };
}

function journeyTrack_(id, kind) {
  try {
    return journeyStoredTrack_(id, kind);
  } catch (error) {
    if (error.isTrackStorageError) return null;
    throw error;
  }
}

function journeyStoredTrack_(id, kind) {
  const sheets = openValidatedTrackSheets_();
  const entries = readTrackMetadataEntries_(sheets.tracksSheet).filter(entry => String(entry.row[0]).trim() === id);
  if (entries.length !== 1) return null;
  const meta = trackMetadataFromRow_(entries[0].row, entries[0].rowNumber);
  if (!meta.pointCount) return null;
  const index = prepareSharedTrackSegmentIndex_(sheets.segmentsSheet, [{ metadata: meta }]);
  const rows = readSharedTrackSegmentRows_(sheets.segmentsSheet, index[sharedTrackRevisionKey_(id, meta.revisionId)]);
  const track = trackFromStoredRows_(meta, rows);
  const segments = track.segments.map(segment => segment.points.map(point => {
    const p = { lat: point.lat, lng: point.lng };
    if (point.time) p.time = point.time;
    if (point.elevation != null) p.elevation = point.elevation;
    return p;
  }));
  const sourceType = track.sourceType + '-route';
  return { name: track.name, path: { kind, sourceType, sourceId: id,
    sourceRevision: journeyHash_([id, sourceType, meta.createdAt, meta.revisionId, segments]), segments } };
}

function journeyLegacy_(id, pins) {
  if (id.startsWith('track:')) {
    const track = journeyTrack_(id.slice(6), 'imported');
    return track && { id, name: track.name, revision: 0, actual: track.path, stops: [] };
  }
  const route = journeyRoute_(id.slice(10), pins);
  const plan = journeyRoutePlan_(route, pins);
  return plan && { id, name: route.group.name, revision: 0, plan,
    stops: route.group.pinIds.map(pinId => ({ pinId, occurrence: 1, match: 'pending' })) };
}

function journeySheet_(name, headers, create) {
  const book = openDataSpreadsheet_();
  let sheet = book.getSheetByName(name);
  if (!sheet || sheet.getLastRow() === 0) {
    if (!create) return null;
    sheet = ensureHeaderSheet_(book, name, headers);
    sheet.getRange(1, 1).setNote(translate_({
      journeys: 'server.journey.history', journey_stops: 'server.journey.stops', journey_plans: 'server.journey.plans'
    }[name], {}, sheetLanguage_()));
  }
  validateTrackSheetHeaders_(sheet, headers);
  return sheet;
}

function journeyHistory_() {
  const sheet = journeySheet_('journeys', JOURNEY_HEADERS_, false);
  return sheet ? readFixedWidthDataRows_(sheet, JOURNEY_HEADERS_.length) : [];
}

function journeyLatest_(rows) {
  const latest = new Map();
  for (const row of rows) {
    if (row[9] !== 'committed') continue;
    const previous = latest.get(row[0]);
    journeyCheck_(Number.isSafeInteger(row[1]) && row[1] > 0 && (!previous || previous[1] !== row[1]), 'JOURNEY_STORAGE');
    if (!previous || row[1] > previous[1]) latest.set(row[0], row);
  }
  return latest;
}

function journeyStoredName_(cell) {
  if (typeof cell !== 'string') return null;
  let name;
  try { name = JSON.parse(cell); } catch (_) { return null; }
  return journeyNameValid_(name) ? name : null;
}

function journeyList_() {
  return Array.from(journeyLatest_(journeyHistory_()).values(), row => {
    const [id, revision, cell] = row;
    const name = journeyStoredName_(cell);
    return name === null ? { id, revision, name: '', storageError: true } : { id, revision, name };
  });
}

function journeyDetails_(row) {
  const name = journeyStoredName_(row[2]);
  journeyCheck_(name !== null, 'JOURNEY_STORAGE');
  const sheet = journeySheet_('journey_stops', JOURNEY_STOP_HEADERS_, false);
  journeyCheck_(sheet, 'JOURNEY_STORAGE');
  const details = readFixedWidthDataRows_(sheet, JOURNEY_STOP_HEADERS_.length)
    .filter(stop => stop[8] === row[5]).map(stop => stop.slice(0, JOURNEY_STOP_HEADERS_.length));
  journeyCheck_(journeyHash_([row.slice(0, 8), details]) === row[8], 'JOURNEY_STORAGE');
  const stops = details.map(cells => {
    const stop = { pinId: JSON.parse(cells[3]), occurrence: cells[4], match: cells[7] };
    if (stop.match !== 'pending') Object.assign(stop, { segmentIndex: cells[5], pointIndex: cells[6] });
    return stop;
  });
  return { id: row[0], revision: row[1], name,
    plan: JSON.parse(row[3]), actual: JSON.parse(row[4]), stops };
}

// Snapshot chunks use the track codec but never enter the editable track list
// or its deletion/cleanup paths. A rename reuses the original snapshot.
function journeySnapshot_(id, ref) {
  const sheet = journeySheet_('journey_plans', TRACK_SEGMENTS_HEADERS, false);
  journeyCheck_(sheet, 'JOURNEY_STORAGE');
  const metadata = { trackId: id, revisionId: ref.snapshot, segmentCount: 1, pointCount: ref.pointCount };
  const index = prepareSharedTrackSegmentIndex_(sheet, [{ metadata }]);
  const rows = readSharedTrackSegmentRows_(sheet, index[sharedTrackRevisionKey_(id, ref.snapshot)]);
  const line = reconstructTrackSegments_(metadata, rows)[0].points.map(p => ({ lat: p.lat, lng: p.lng }));
  journeyCheck_(line.length === ref.pointCount && journeyHash_([ref.inputs, ref.profile, line]) === ref.sourceRevision,
    'JOURNEY_STORAGE');
  return { kind: 'plan', sourceType: 'pin-route', sourceId: ref.sourceId,
    sourceRevision: ref.sourceRevision, profile: ref.profile, segments: [line] };
}

function journeySameSource_(a, b) {
  return !!a && !!b && a.sourceId === b.sourceId && a.sourceType === b.sourceType
    && a.sourceRevision === b.sourceRevision;
}

function journeyReadStored_(row, pins) {
  const record = journeyDetails_(row);
  const result = { id: record.id, revision: record.revision, name: record.name };
  for (const slot of ['plan', 'actual']) {
    const ref = record[slot];
    if (!ref) continue;
    if (ref.sourceType === 'pin-route') {
      const route = journeyRoute_(ref.sourceId, pins);
      if (route) result.plan = journeySnapshot_(record.id, ref);
      if (!route || route.inputs !== ref.inputs) result.planChanged = true;
    } else {
      const track = journeyTrack_(ref.sourceId, ref.kind);
      if (track && journeySameSource_(ref, track.path)) result[slot] = track.path;
      else result[slot + 'Changed'] = true;
    }
  }
  const reset = record.actual ? !result.actual : !result.plan;
  result.stops = record.stops.filter(stop => pins[stop.pinId]).map(stop => reset
    ? { pinId: stop.pinId, occurrence: stop.occurrence, match: 'pending' } : stop);
  if (result.stops.length !== record.stops.length) result.stopsChanged = true;
  return result;
}

// Separate capability for ordinary map pages. Never accept audio or share credentials here.
function issueJourneyToken_() {
  try {
    const cache = CacheService.getScriptCache();
    const current = cache.get('journey-current');
    if (current && cache.get('journey-' + current) === '1') return current;
    const token = Utilities.getUuid();
    cache.put('journey-' + token, '1', 21600);
    cache.put('journey-current', token, 1800);
    return token;
  } catch (_) { return ''; }
}

function getJourney(data) {
  if (data && Object.prototype.hasOwnProperty.call(data, '__editToken')) requireAction_('pin.create', data);
  else {
    const token = data && data.journeyToken;
    let valid = false;
    try {
      valid = typeof token === 'string' && /^[a-f0-9-]{36}$/i.test(token)
        && CacheService.getScriptCache().get('journey-' + token) === '1';
    } catch (_) {}
    if (!valid) throw new Error('JOURNEY_ACCESS_DENIED');
  }
  return data.id === undefined ? journeyList_() : readJourney_(data.id, { mode: 'viewer' });
}

function readJourney_(id, allowedTargets) {
  if (!allowedTargets || typeof id !== 'string') return null;
  if ('shareToken' in allowedTargets) {
    try { return journeyShared_(id, allowedTargets.shareToken); } catch (_) { return null; }
  }
  if (allowedTargets.mode !== 'viewer') return null;
  const pins = journeyPins_();
  if (id.startsWith('pin-route:') || id.startsWith('track:')) return journeyLegacy_(id, pins);
  const row = journeyLatest_(journeyHistory_()).get(id);
  return row ? journeyReadStored_(row, pins) : null;
}

function journeyPrepare_(input, previous, attempt) {
  const pins = journeyPins_();
  let snapshot = null;
  let target = null;
  for (const slot of ['plan', 'actual']) {
    const ref = input[slot];
    if (!ref) continue;
    if (ref.sourceType === 'pin-route') {
      const route = journeyRoute_(ref.sourceId, pins);
      journeyCheck_(route, 'JOURNEY_SOURCE_CHANGED');
      if (previous && journeySameSource_(previous.plan, ref)) {
        input.plan = previous.plan;
        target = journeySnapshot_(input.id, previous.plan);
      } else {
        target = journeyRoutePlan_(route, pins);
        journeyCheck_(journeySameSource_(target, ref), 'JOURNEY_SOURCE_CHANGED');
        Object.assign(ref, { inputs: route.inputs, profile: target.profile,
          snapshot: attempt, pointCount: target.segments[0].length });
        snapshot = chunkTrackSegments_({ trackId: input.id, revisionId: attempt,
          segments: [{ points: target.segments[0] }] });
      }
    } else {
      const track = journeyTrack_(ref.sourceId, ref.kind);
      target = track && track.path;
      journeyCheck_(journeySameSource_(target, ref), 'JOURNEY_SOURCE_CHANGED');
    }
  }
  const changed = previous && !journeySameSource_(previous.actual || previous.plan, target);
  for (const stop of input.stops) {
    journeyCheck_(pins[stop.pinId], 'JOURNEY_SOURCE_CHANGED');
    if (stop.match === 'pending') continue;
    journeyCheck_(!changed, 'JOURNEY_SOURCE_CHANGED');
    const segment = target && target.segments[stop.segmentIndex];
    journeyCheck_(segment && segment[stop.pointIndex]);
  }
  return snapshot;
}

function journeyWrite_(input, attempt, requestKey, requestHash, snapshot) {
  const history = journeySheet_('journeys', JOURNEY_HEADERS_, true);
  const stops = journeySheet_('journey_stops', JOURNEY_STOP_HEADERS_, true);
  const plans = snapshot && journeySheet_('journey_plans', TRACK_SEGMENTS_HEADERS, true);
  const revision = input.revision + 1;
  const details = input.stops.map((stop, index) => [input.id, revision, index,
    JSON.stringify(stop.pinId), stop.occurrence, stop.segmentIndex ?? '', stop.pointIndex ?? '', stop.match, attempt]);
  const row = [input.id, revision, JSON.stringify(input.name), JSON.stringify(input.plan),
    JSON.stringify(input.actual), attempt, requestKey, requestHash];
  row.push(journeyHash_([row, details]), 'pending');
  const number = history.getLastRow() + 1;
  writeTrackRows_(history, number, [row]);
  writeTrackRows_(stops, stops.getLastRow() + 1, details);
  if (snapshot) {
    const now = new Date().toISOString();
    writeTrackRows_(plans, plans.getLastRow() + 1, snapshot.map(chunk =>
      [input.id, attempt, chunk.segmentIndex, chunk.chunkIndex, chunk.pointsJson, chunk.pointCount, now, now]));
  }
  SpreadsheetApp.flush();
  const stored = history.getRange(number, 1, 1, JOURNEY_HEADERS_.length).getValues()[0];
  journeyCheck_(JSON.stringify(stored) === JSON.stringify(row), 'JOURNEY_STORAGE');
  const verified = journeyDetails_(stored);
  if (snapshot) journeySnapshot_(input.id, verified.plan);
  const marker = history.getRange(number, JOURNEY_HEADERS_.length);
  marker.setValue('committed');
  SpreadsheetApp.flush();
  journeyCheck_(marker.getValues()[0][0] === 'committed', 'JOURNEY_STORAGE');
  return { ok: true, id: input.id, revision };
}

function saveJourney(data) {
  requireAction_('map.manage', data);
  try {
    const input = normalizeJourney_(data);
    const requestKey = journeyHash_(data.requestId);
    const requestHash = journeyHash_(input);
    return withSpreadsheetMutationLock_(function() {
      requireAction_('map.manage', data);
      const rows = journeyHistory_();
      const retries = rows.filter(row => row[6] === requestKey);
      journeyCheck_(retries.every(row => row[7] === requestHash), 'JOURNEY_REQUEST_MISMATCH');
      const receipt = retries.find(row => row[9] === 'committed');
      if (receipt) {
        journeyDetails_(receipt);
        return { ok: true, id: receipt[0], revision: receipt[1] };
      }
      if (!input.id) input.id = retries.length ? retries[0][0] : 'j-' + Utilities.getUuid();
      const latest = journeyLatest_(rows).get(input.id);
      journeyCheck_((latest ? latest[1] : 0) === input.revision, 'JOURNEY_CONFLICT');
      const attempt = Utilities.getUuid();
      const snapshot = journeyPrepare_(input, latest && journeyDetails_(latest), attempt);
      try {
        return journeyWrite_(input, attempt, requestKey, requestHash, snapshot);
      } catch (error) {
        // Drain deferred stage writes before another writer gets this lock.
        SpreadsheetApp.flush();
        throw error;
      }
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return serverFailure_(error.journeyCode || 'JOURNEY_STORAGE');
  }
}

// Opt in on a NEW link only. The grant is part of its existing v1 JSON cell.
// Binding the link, selection and filters prevents a copied/stale grant widening access.
function journeyGrantHash_(link, id, revision) {
  return journeyHash_([link.token, link.tags, link.tagMode, link.colors, link.routeIds, link.routeTargets, id, revision]);
}

function journeyProject_(selection, link, dto) {
  if (!dto || !dto.ok || link.routeTargetsState !== 'valid') return null;
  const row = journeyLatest_(journeyHistory_()).get(selection.id);
  if (!row || row[1] !== selection.revision) return null;
  const pins = journeyPins_();
  const journey = journeyReadStored_(row, pins);
  if (journey.planChanged || journey.actualChanged || journey.stopsChanged) return null;
  const allowed = new Set(dto.pins.map(pin => String(pin.id)));
  if (!journey.stops.every(stop => allowed.has(stop.pinId))) return null;
  const result = { stops: journey.stops.map(stop => ({ pinId: stop.pinId, occurrence: stop.occurrence })) };
  let coordinates = dto.pins.filter(sharedPinHasCoordinates_).length;
  for (const route of dto.routes) {
    for (const segment of route.segments || []) coordinates += segment.length;
  }
  for (const slot of ['plan', 'actual']) {
    const path = journey[slot];
    if (!path) continue;
    const visible = dto.routes.find(route => route.type === path.sourceType && route.id === path.sourceId);
    if (!visible) return null;
    let segments;
    if (path.sourceType === 'pin-route') {
      if (!isShareRouteIdAllowed_(path.sourceId, link.routeIds)) return null;
      const route = journeyRoute_(path.sourceId, pins);
      if (!route || !route.group.pinIds.every(id => allowed.has(id))
          || !journeySameSource_(path, journeyRoutePlan_(route, pins))) return null;
      segments = path.segments;
    } else {
      // Never add track time, elevation or any vertex the share projection omitted.
      segments = visible.segments;
      const line = path.segments.map(segment => segment.map(p => ({ lat: p.lat, lng: p.lng })));
      if (JSON.stringify(line) !== JSON.stringify(segments)) return null;
    }
    result[slot] = { kind: path.kind, sourceId: path.sourceId, sourceType: path.sourceType, segments };
    for (const segment of segments) coordinates += segment.length;
  }
  const budget = validateSharedPayloadBudget_(Object.assign({}, dto, { journey: result }), {
    pinCount: dto.pins.length, routeCount: dto.routes.length, coordinateCount: coordinates
  });
  return budget.ok ? result : null;
}

function journeyShareTargetsJson_(link, selection) {
  journeyFields_(selection, ['id', 'revision']);
  journeyCheck_(link.enabled === true && !link.revokedAt && journeyIdValid_(selection.id)
    && Number.isSafeInteger(selection.revision) && selection.revision > 0
    && journeyProject_(selection, link, buildSharedViewDataForLink_(link)), 'JOURNEY_NOT_SHARED');
  return JSON.stringify({ v: 1, targets: link.routeTargets, journey: {
    id: selection.id, revision: selection.revision, scope: journeyGrantHash_(link, selection.id, selection.revision)
  } });
}

function journeyShared_(id, token) {
  if (typeof token !== 'string' || !token || token !== token.trim()) return null;
  const rows = openShareLinksSheet_().getDataRange().getValues();
  const headers = rows[0].map(name => String(name).trim());
  if (!SHARE_LINKS_HEADERS.every(name => headers.indexOf(name) >= 0 && headers.indexOf(name) === headers.lastIndexOf(name))) return null;
  const index = shareLinksHeaderIndexMap_(headers);
  const matches = rows.slice(1).filter(row => row[index.token] === token);
  if (matches.length !== 1 || matches[0][index.enabled] !== true || matches[0][index.revokedAt] !== '') return null;
  const access = shareRowAccess_(matches[0], index);
  if (!access || !access.grant || (id && access.grant.id !== id)) return null;
  return journeyProject_(access.grant, access.link, buildSharedViewDataForLink_(access.link));
}
