// ============================================================
//  Track storage
// ============================================================

function trackStorageError_(code, message, retryable) {
  const error = new Error(message);
  error.code = code;
  error.retryable = !!retryable;
  error.isTrackStorageError = true;
  return error;
}

function trackStorageFailureFromError_(error) {
  const known = error && error.isTrackStorageError === true;
  const candidate = known ? String(error.code || '') : '';
  const messages = {
    INVALID_TRACK_PAYLOAD: 'import.track.check',
    TRACK_REVISION_PAYLOAD_CONFLICT: 'server.error.TRACK_REVISION_PAYLOAD_CONFLICT',
    TRACK_LIMIT_EXCEEDED: 'import.track.limit',
    TRACK_STORAGE_BUSY: 'server.error.SPREADSHEET_MUTATION_BUSY',
    TRACK_NOT_FOUND: 'server.error.TRACK_NOT_FOUND',
    TRACK_SHEETS_MISSING: 'server.error.TRACK_SHEETS_MISSING',
    TRACK_STORAGE_CORRUPTED: 'import.track.storage',
    TRACK_METADATA_UPDATE_FAILED: 'server.error.TRACK_METADATA_UPDATE_FAILED',
    TRACK_METADATA_DELETE_FAILED: 'server.error.TRACK_METADATA_DELETE_FAILED',
    TRACK_SEGMENTS_DELETE_FAILED: 'server.error.TRACK_SEGMENTS_DELETE_FAILED',
    TRACK_SHARE_REFERENCES_DELETE_FAILED: 'server.error.TRACK_SHARE_REFERENCES_DELETE_FAILED',
    TRACK_STORAGE_FAILED: 'import.track.failed'
  };
  const code = Object.prototype.hasOwnProperty.call(messages, candidate) ? candidate : 'TRACK_STORAGE_FAILED';
  const retryableCodes = {
    TRACK_STORAGE_BUSY: true,
    TRACK_METADATA_UPDATE_FAILED: true,
    TRACK_METADATA_DELETE_FAILED: true,
    TRACK_SEGMENTS_DELETE_FAILED: true,
    TRACK_SHARE_REFERENCES_DELETE_FAILED: true,
    TRACK_STORAGE_FAILED: true
  };
  const failure = {
    ok: false,
    error: translate_(messages[code]),
    errorCode: code,
    retryable: known && typeof error.retryable === 'boolean'
      ? error.retryable : !!retryableCodes[code]
  };
  if (known && error.serverDeleted === true) failure.serverDeleted = true;
  return failure;
}

function normalizeTrackIdentifier_(value, field, maxLength) {
  if (typeof value !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', field + ' is invalid.', false);
  }
  const raw = value;
  const normalized = raw.trim();
  if (!normalized || normalized.length > maxLength
      || /[\u0000-\u001f\u007f]/.test(normalized)
      || /^[=+\-@\t\r]/.test(raw)
      || /^[=+\-@]/.test(normalized)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', field + ' is invalid.', false);
  }
  return normalized;
}

function normalizeTrackTime_(value) {
  if (value === '') return '';
  if (typeof value !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  const source = value;
  const match = source.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d{1,9}))?(Z|[+\-]\d{2}:\d{2})$/);
  if (!match) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const hour = Number(match[4]);
  const minute = Number(match[5]);
  const second = Number(match[6]);
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const monthDays = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  const offset = match[8];
  const offsetHour = offset === 'Z' ? 0 : Number(offset.slice(1, 3));
  const offsetMinute = offset === 'Z' ? 0 : Number(offset.slice(4, 6));
  if (year < 1 || month < 1 || month > 12 || day < 1 || day > monthDays[month - 1]
      || hour > 23 || minute > 59 || second > 59
      || offsetHour > 14 || offsetMinute > 59 || (offsetHour === 14 && offsetMinute !== 0)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  const milliseconds = ((match[7] || '') + '000').slice(0, 3);
  const canonical = match[1] + '-' + match[2] + '-' + match[3]
    + 'T' + match[4] + ':' + match[5] + ':' + match[6] + '.' + milliseconds + offset;
  const parsed = new Date(canonical);
  if (!Number.isFinite(parsed.getTime())) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  const normalized = parsed.toISOString();
  if (!/^\d{4}-/.test(normalized) || normalized.slice(0, 4) === '0000') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  return normalized;
}

function normalizeTrackPoint_(point) {
  if (!point || typeof point !== 'object' || Array.isArray(point)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point is invalid.', false);
  }
  const lat = point.lat;
  const lng = point.lng;
  if (typeof lat !== 'number' || !Number.isFinite(lat) || lat < -90 || lat > 90
      || typeof lng !== 'number' || !Number.isFinite(lng) || lng < -180 || lng > 180) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point coordinate is invalid.', false);
  }
  let elevation = point.elevation;
  if (elevation !== null && (typeof elevation !== 'number' || !Number.isFinite(elevation))) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point elevation is invalid.', false);
  }
  return {
    lat: lat,
    lng: lng,
    elevation: elevation,
    time: normalizeTrackTime_(point.time)
  };
}

function normalizeTrackSegments_(segments) {
  if (!Array.isArray(segments) || segments.length > MAX_TRACK_SEGMENTS) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track segments are invalid.', false);
  }
  let pointCount = 0;
  return segments.map(function(segment, segmentIndex) {
    if (!segment || typeof segment !== 'object' || Array.isArray(segment)
        || !Array.isArray(segment.points) || segment.points.length === 0) {
      throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track segment is invalid.', false);
    }
    const points = segment.points.map(normalizeTrackPoint_);
    pointCount += points.length;
    if (pointCount > MAX_TRACK_POINTS) {
      throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point limit exceeded.', false);
    }
    return { index: segmentIndex, points: points };
  });
}

function haversineTrackMeters_(a, b) {
  const radius = 6371008.8;
  const toRadians = Math.PI / 180;
  const lat1 = a.lat * toRadians;
  const lat2 = b.lat * toRadians;
  const deltaLat = (b.lat - a.lat) * toRadians;
  const deltaLng = (b.lng - a.lng) * toRadians;
  const sinLat = Math.sin(deltaLat / 2);
  const sinLng = Math.sin(deltaLng / 2);
  const h = sinLat * sinLat + Math.cos(lat1) * Math.cos(lat2) * sinLng * sinLng;
  return radius * 2 * Math.atan2(Math.sqrt(h), Math.sqrt(Math.max(0, 1 - h)));
}

function computeTrackSummary_(segments) {
  let pointCount = 0;
  let distanceMeters = 0;
  let minElevation = null;
  let maxElevation = null;
  let startTime = '';
  let endTime = '';
  let south = null;
  let west = null;
  let north = null;
  let east = null;
  (Array.isArray(segments) ? segments : []).forEach(function(segment) {
    const points = segment && Array.isArray(segment.points) ? segment.points : [];
    points.forEach(function(point, pointIndex) {
      pointCount += 1;
      if (pointIndex > 0) distanceMeters += haversineTrackMeters_(points[pointIndex - 1], point);
      if (point.elevation != null) {
        minElevation = minElevation == null ? point.elevation : Math.min(minElevation, point.elevation);
        maxElevation = maxElevation == null ? point.elevation : Math.max(maxElevation, point.elevation);
      }
      if (point.time) {
        if (!startTime) startTime = point.time;
        endTime = point.time;
      }
      south = south == null ? point.lat : Math.min(south, point.lat);
      north = north == null ? point.lat : Math.max(north, point.lat);
      west = west == null ? point.lng : Math.min(west, point.lng);
      east = east == null ? point.lng : Math.max(east, point.lng);
    });
  });
  return {
    segmentCount: Array.isArray(segments) ? segments.length : 0,
    pointCount: pointCount,
    distanceMeters: distanceMeters,
    minElevation: minElevation,
    maxElevation: maxElevation,
    startTime: startTime,
    endTime: endTime,
    bounds: south == null ? null : { south: south, west: west, north: north, east: east }
  };
}

function isInvalidTrackSourceName_(value) {
  return value.length > TRACK_SOURCE_NAME_MAX_LENGTH
    || /[\u0000-\u001f\u007f]/.test(value)
    || /[\\/]/.test(value)
    || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(value);
}

function normalizeTrackBundle_(data) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track payload is invalid.', false);
  }
  const trackId = normalizeTrackIdentifier_(data.trackId, 'trackId', TRACK_ID_MAX_LENGTH);
  const revisionId = normalizeTrackIdentifier_(data.revisionId, 'revisionId', TRACK_REVISION_ID_MAX_LENGTH);
  const name = typeof data.name === 'string' ? data.name.trim() : '';
  if (!name || name.length > TRACK_NAME_MAX_LENGTH) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track name is invalid.', false);
  }
  if (data.description != null && typeof data.description !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track description is invalid.', false);
  }
  const description = data.description == null ? '' : data.description;
  if (description.length > TRACK_DESCRIPTION_MAX_LENGTH) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track description is invalid.', false);
  }
  if (typeof data.color !== 'string'
      || PinData.COLOR_OPTIONS.indexOf(data.color.trim().toLowerCase()) === -1) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track color is invalid.', false);
  }
  const color = data.color.trim().toLowerCase();
  const sourceType = typeof data.sourceType === 'string' ? data.sourceType.trim().toLowerCase() : '';
  if (['gpx', 'geojson', 'manual'].indexOf(sourceType) === -1) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track sourceType is invalid.', false);
  }
  if (data.sourceName != null && typeof data.sourceName !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track sourceName is invalid.', false);
  }
  const sourceName = data.sourceName == null ? '' : data.sourceName.trim();
  if (isInvalidTrackSourceName_(sourceName)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track sourceName is invalid.', false);
  }
  const visible = data.visible === undefined ? true : data.visible;
  if (typeof visible !== 'boolean') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track visible is invalid.', false);
  }
  const lineStyle = data.lineStyle === undefined ? 'solid'
    : (typeof data.lineStyle === 'string' ? data.lineStyle.trim().toLowerCase() : '');
  if (!ROUTE_LINE_STYLES[lineStyle]) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track lineStyle is invalid.', false);
  }
  let orderIndex = null;
  if (data.orderIndex !== undefined && data.orderIndex !== null && data.orderIndex !== '') {
    if (!Number.isInteger(data.orderIndex) || data.orderIndex < 0) {
      throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track orderIndex is invalid.', false);
    }
    orderIndex = data.orderIndex;
  }
  const segments = normalizeTrackSegments_(data.segments);
  const summary = computeTrackSummary_(segments);
  return {
    id: trackId,
    trackId: trackId,
    revisionId: revisionId,
    name: name,
    description: description,
    color: color,
    sourceType: sourceType,
    sourceName: sourceName,
    segments: segments,
    segmentCount: summary.segmentCount,
    pointCount: summary.pointCount,
    distanceMeters: summary.distanceMeters,
    minElevation: summary.minElevation,
    maxElevation: summary.maxElevation,
    startTime: summary.startTime,
    endTime: summary.endTime,
    bounds: summary.bounds,
    orderIndex: orderIndex,
    visible: visible,
    lineStyle: lineStyle,
    lineWidth: 4
  };
}

function compactTrackPoint_(point) {
  return [point.lat, point.lng, point.elevation == null ? null : point.elevation, point.time || ''];
}

function hashTrackPayload_(normalized) {
  return sha256Hex_(JSON.stringify({
    kind: 'track',
    trackId: normalized.trackId,
    revisionId: normalized.revisionId,
    name: normalized.name,
    description: normalized.description,
    color: normalized.color,
    sourceType: normalized.sourceType,
    sourceName: normalized.sourceName,
    segments: normalized.segments.map(function(segment) {
      return segment.points.map(compactTrackPoint_);
    }),
    visible: normalized.visible,
    lineStyle: normalized.lineStyle,
    lineWidth: normalized.lineWidth
  }));
}

function getTrackStagePropertyKey_(trackId) {
  return TRACK_STAGE_PROPERTY_PREFIX_ + sha256Hex_('track-stage:' + trackId);
}

function getTrackRetiredRevisionPropertyPrefix_(trackId) {
  return TRACK_RETIRED_REVISION_PROPERTY_PREFIX_ + sha256Hex_('track:' + trackId) + '_';
}

function getTrackRetiredRevisionPropertyKey_(trackId, revisionId) {
  return getTrackRetiredRevisionPropertyPrefix_(trackId)
    + sha256Hex_('revision:' + revisionId);
}

function readTrackRetiredRevisionHash_(trackId, revisionId) {
  const value = PropertiesService.getScriptProperties().getProperty(
    getTrackRetiredRevisionPropertyKey_(trackId, revisionId)
  );
  if (!value) return null;
  if (!/^[0-9a-f]{64}$/.test(value)) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'retired track revision is invalid.', false);
  }
  return value;
}

function writeTrackRetiredRevisionHash_(trackId, revisionId, payloadHash) {
  PropertiesService.getScriptProperties().setProperty(
    getTrackRetiredRevisionPropertyKey_(trackId, revisionId),
    payloadHash
  );
}

function clearTrackRetiredRevisionHashes_(trackId) {
  const scriptProperties = PropertiesService.getScriptProperties();
  const prefix = getTrackRetiredRevisionPropertyPrefix_(trackId);
  Object.keys(scriptProperties.getProperties()).forEach(function(key) {
    if (key.indexOf(prefix) === 0) scriptProperties.deleteProperty(key);
  });
}

function readTrackStageJournal_(trackId) {
  const raw = PropertiesService.getScriptProperties().getProperty(getTrackStagePropertyKey_(trackId));
  if (!raw) return null;
  let journal;
  try {
    journal = JSON.parse(raw);
  } catch (_error) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track stage journal is invalid.', false);
  }
  if (!journal || typeof journal !== 'object' || Array.isArray(journal)
      || typeof journal.revisionId !== 'string'
      || typeof journal.payloadHash !== 'string'
      || !/^[0-9a-f]{64}$/.test(journal.payloadHash)) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track stage journal is invalid.', false);
  }
  try {
    journal.revisionId = normalizeTrackIdentifier_(journal.revisionId, 'revisionId', TRACK_REVISION_ID_MAX_LENGTH);
  } catch (_error) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track stage journal is invalid.', false);
  }
  return journal;
}

function writeTrackStageJournal_(trackId, revisionId, payloadHash) {
  PropertiesService.getScriptProperties().setProperty(
    getTrackStagePropertyKey_(trackId),
    JSON.stringify({ revisionId: revisionId, payloadHash: payloadHash })
  );
}

function clearTrackStageJournal_(trackId) {
  PropertiesService.getScriptProperties().deleteProperty(getTrackStagePropertyKey_(trackId));
}

function chunkTrackSegments_(normalized) {
  const chunks = [];
  normalized.segments.forEach(function(segment, segmentIndex) {
    let current = [];
    let chunkIndex = 0;
    function pushCurrent() {
      if (!current.length) return;
      const pointsJson = JSON.stringify(current);
      if (pointsJson.length > TRACK_POINTS_JSON_MAX_LENGTH) {
        throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track chunk is too large.', false);
      }
      chunks.push({
        trackId: normalized.trackId,
        revisionId: normalized.revisionId,
        segmentIndex: segmentIndex,
        chunkIndex: chunkIndex,
        pointsJson: pointsJson,
        pointCount: current.length
      });
      chunkIndex += 1;
      current = [];
    }
    segment.points.forEach(function(point) {
      const compact = compactTrackPoint_(point);
      const singleJson = JSON.stringify([compact]);
      if (singleJson.length > TRACK_POINTS_JSON_MAX_LENGTH) {
        throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point is too large.', false);
      }
      const candidate = current.concat([compact]);
      if (current.length >= TRACK_POINTS_PER_CHUNK
          || JSON.stringify(candidate).length > TRACK_POINTS_JSON_MAX_LENGTH) {
        pushCurrent();
      }
      current.push(compact);
    });
    pushCurrent();
  });
  return chunks;
}

function validateTrackSheetHeaders_(sheet, headers) {
  if (!sheet || sheet.getLastRow() < 1) {
    throw trackStorageError_('TRACK_SHEETS_MISSING', 'track sheet is missing.', false);
  }
  const values = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  if (!headers.every(function(header, index) { return values[index] === header; })) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track headers are invalid.', false);
  }
}

function openValidatedTrackSheets_() {
  const spreadsheet = openDataSpreadsheet_();
  const tracksSheet = spreadsheet.getSheetByName(TRACKS_SHEET_NAME);
  const segmentsSheet = spreadsheet.getSheetByName(TRACK_SEGMENTS_SHEET_NAME);
  if (!tracksSheet || !segmentsSheet) {
    throw trackStorageError_('TRACK_SHEETS_MISSING', 'track sheets are missing.', false);
  }
  validateTrackSheetHeaders_(tracksSheet, TRACKS_HEADERS);
  validateTrackSheetHeaders_(segmentsSheet, TRACK_SEGMENTS_HEADERS);
  return { tracksSheet: tracksSheet, segmentsSheet: segmentsSheet };
}

function trackMetadataToRow_(track, payloadHash) {
  return [
    track.trackId,
    encodeSpreadsheetLiteral_(track.name),
    encodeSpreadsheetLiteral_(track.description),
    track.color,
    track.sourceType,
    encodeSpreadsheetLiteral_(track.sourceName),
    track.revisionId,
    payloadHash,
    track.segmentCount,
    track.pointCount,
    track.distanceMeters,
    track.minElevation == null ? '' : track.minElevation,
    track.maxElevation == null ? '' : track.maxElevation,
    track.startTime,
    track.endTime,
    JSON.stringify(track.bounds),
    track.createdAt,
    track.updatedAt,
    track.orderIndex,
    track.visible,
    track.lineStyle,
    track.lineWidth
  ];
}

function safeTrackWarningId_(value) {
  const raw = String(value == null ? '' : value);
  const trimmed = raw.trim();
  if (!trimmed || trimmed.length > TRACK_ID_MAX_LENGTH || /[\u0000-\u001f\u007f]/.test(trimmed)
      || /^[=+\-@]/.test(trimmed)) return '';
  return trimmed;
}

function trackMetadataFromRow_(row, rowNumber) {
  const trackId = normalizeTrackIdentifier_(String(row[0] == null ? '' : row[0]), 'trackId', TRACK_ID_MAX_LENGTH);
  const revisionId = normalizeTrackIdentifier_(String(row[6] == null ? '' : row[6]), 'revisionId', TRACK_REVISION_ID_MAX_LENGTH);
  const name = decodeSpreadsheetLiteral_(row[1]);
  const description = decodeSpreadsheetLiteral_(row[2]);
  const color = String(row[3] || '').toLowerCase();
  const sourceType = String(row[4] || '');
  const sourceName = decodeSpreadsheetLiteral_(row[5]);
  const segmentCount = Number(row[8]);
  const pointCount = Number(row[9]);
  const distanceMeters = Number(row[10]);
  const orderIndex = Number(row[18]);
  const lineWidth = Number(row[21]);
  if (!Number.isInteger(segmentCount) || segmentCount < 0 || segmentCount > MAX_TRACK_SEGMENTS
      || !Number.isInteger(pointCount) || pointCount < 0 || pointCount > MAX_TRACK_POINTS
      || !Number.isFinite(distanceMeters) || distanceMeters < 0
      || !Number.isInteger(orderIndex) || orderIndex < 0
      || !Number.isInteger(lineWidth) || lineWidth < 1 || lineWidth > 10
      || !/^[0-9a-f]{64}$/.test(String(row[7] || ''))
      || !ROUTE_LINE_STYLES[String(row[20] || '')]
      || !name || name !== name.trim() || name.length > TRACK_NAME_MAX_LENGTH
      || description.length > TRACK_DESCRIPTION_MAX_LENGTH
      || sourceName !== sourceName.trim() || isInvalidTrackSourceName_(sourceName)
      || PinData.COLOR_OPTIONS.indexOf(color) === -1
      || ['gpx', 'geojson', 'manual'].indexOf(sourceType) === -1
      || typeof row[19] !== 'boolean') {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track metadata is invalid.', false);
  }
  let bounds = null;
  try {
    bounds = JSON.parse(String(row[15] || 'null'));
  } catch (_error) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track bounds are invalid.', false);
  }
  if (pointCount > 0 && (!bounds || ['south', 'west', 'north', 'east'].some(function(key) {
    return typeof bounds[key] !== 'number' || !Number.isFinite(bounds[key]);
  }))) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track bounds are invalid.', false);
  }
  const minElevation = row[11] === '' || row[11] == null ? null : Number(row[11]);
  const maxElevation = row[12] === '' || row[12] == null ? null : Number(row[12]);
  if ((minElevation != null && !Number.isFinite(minElevation))
      || (maxElevation != null && !Number.isFinite(maxElevation))) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track elevation summary is invalid.', false);
  }
  const lineStyle = String(row[20] || '');
  return {
    rowNumber: rowNumber,
    id: trackId,
    trackId: trackId,
    revisionId: revisionId,
    name: name,
    description: description,
    color: color,
    sourceType: sourceType,
    sourceName: sourceName,
    payloadHash: String(row[7] || ''),
    segmentCount: segmentCount,
    pointCount: pointCount,
    distanceMeters: distanceMeters,
    minElevation: minElevation,
    maxElevation: maxElevation,
    startTime: String(row[13] || ''),
    endTime: String(row[14] || ''),
    bounds: bounds,
    createdAt: String(row[16] || ''),
    updatedAt: String(row[17] || ''),
    orderIndex: orderIndex,
    visible: row[19],
    lineStyle: lineStyle,
    lineWidth: 4
  };
}

function readTrackMetadataEntries_(sheet) {
  const rows = readFixedWidthDataRows_(sheet, TRACKS_HEADERS.length);
  return rows.map(function(row, index) {
    return { row: row, rowNumber: index + 2 };
  }).filter(function(entry) { return String(entry.row[0] || '').trim() !== ''; });
}

function maxTrackOrderIndex_(entries) {
  let max = -1;
  entries.forEach(function(entry) {
    const value = Number(entry.row[18]);
    if (Number.isInteger(value) && value >= 0) max = Math.max(max, value);
  });
  return max;
}

function writeTrackRows_(sheet, startRow, rows) {
  if (!rows.length) return;
  const lastRow = startRow + rows.length - 1;
  const capacity = sheet.getMaxRows();
  if (lastRow > capacity) sheet.insertRowsAfter(capacity, lastRow - capacity);
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
}

function writeTrackSegmentsRevision_(sheet, normalized, chunks, now) {
  // Check retries and legacy rows too. A normal append needs no existing coordinate JSON.
  const lastRow = sheet.getLastRow();
  const keys = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 2).getValues() : [];
  let hasSameRevision = false;
  let hasOtherRevision = false;
  keys.forEach(function(row) {
    if (String(row[0] || '').trim() !== normalized.trackId) return;
    if (String(row[1] || '').trim() === normalized.revisionId) hasSameRevision = true;
    else hasOtherRevision = true;
  });
  const replacement = chunks.map(function(chunk) {
    return [
      normalized.trackId, normalized.revisionId, chunk.segmentIndex, chunk.chunkIndex,
      chunk.pointsJson, chunk.pointCount, now, now
    ];
  });
  if (hasSameRevision) {
    // Replace only the uncommitted revision. Keep the active revision until its summary is saved.
    const snapshot = readFormulaPreservingDataRows_(sheet, TRACK_SEGMENTS_HEADERS.length);
    const kept = snapshot.outputRows.filter(function(_outputRow, index) {
      const row = snapshot.values[index];
      return !(String(row[0] || '').trim() === normalized.trackId
        && String(row[1] || '').trim() === normalized.revisionId);
    });
    rewriteFixedWidthDataRows_(sheet, TRACK_SEGMENTS_HEADERS.length, snapshot.values.length, kept.concat(replacement));
  } else {
    writeTrackRows_(sheet, lastRow + 1, replacement);
  }
  return hasOtherRevision;
}

function cleanupTrackSegmentRevisions_(sheet, trackId, activeRevision) {
  const result = filterAndRewriteFixedWidthDataRows_(
    sheet,
    TRACK_SEGMENTS_HEADERS.length,
    function(row) {
      return String(row[0] || '').trim() === trackId
        && String(row[1] || '').trim() !== activeRevision;
    }
  );
  return result.removedRows.length;
}

function savedTrackFromNormalized_(normalized, metadata) {
  return {
    id: normalized.trackId,
    trackId: normalized.trackId,
    name: normalized.name,
    description: normalized.description,
    color: normalized.color,
    sourceType: normalized.sourceType,
    sourceName: normalized.sourceName,
    revisionId: normalized.revisionId,
    segments: normalized.segments.map(function(segment) {
      return { index: segment.index, points: segment.points.map(function(point) {
        return { lat: point.lat, lng: point.lng, elevation: point.elevation, time: point.time };
      }) };
    }),
    segmentCount: normalized.segmentCount,
    pointCount: normalized.pointCount,
    distanceMeters: normalized.distanceMeters,
    minElevation: normalized.minElevation,
    maxElevation: normalized.maxElevation,
    startTime: normalized.startTime,
    endTime: normalized.endTime,
    bounds: normalized.bounds,
    createdAt: metadata.createdAt,
    updatedAt: metadata.updatedAt,
    orderIndex: metadata.orderIndex,
    visible: normalized.visible,
    lineStyle: normalized.lineStyle,
    lineWidth: normalized.lineWidth
  };
}

// A transport can omit null object fields. Mark their exact positions only on
// outgoing tracks, after point validation and outside the stored payload/hash.
function trackForResponse_(track) {
  track.segments.forEach(function(segment) {
    const mask = segment.points.map(function(point) {
      return point.elevation === null ? '1' : '0';
    }).join('');
    if (mask.indexOf('1') !== -1) segment.nullElevationMask = mask;
  });
  return track;
}

function withTrackStorageLock_(callback) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    acquired = lock.tryLock(SPREADSHEET_MUTATION_LOCK_TIMEOUT_MS);
    if (!acquired) {
      throw trackStorageError_('TRACK_STORAGE_BUSY', 'track storage is busy.', true);
    }
    return callback();
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function saveTrackBundle(data) {
  requireAction_('map.manage', data);
  try {
    const normalized = normalizeTrackBundle_(data);
    const payloadHash = hashTrackPayload_(normalized);
    const chunks = chunkTrackSegments_(normalized);
    return withTrackStorageLock_(function() {
      requireAction_('map.manage', data);
      const sheets = openValidatedTrackSheets_();
      const entries = readTrackMetadataEntries_(sheets.tracksSheet);
      const matches = entries.filter(function(entry) {
        return String(entry.row[0] || '').trim() === normalized.trackId;
      });
      if (matches.length > 1) {
        throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'duplicate track metadata.', false);
      }
      const existing = matches.length ? trackMetadataFromRow_(matches[0].row, matches[0].rowNumber) : null;
      if (existing && existing.revisionId === normalized.revisionId) {
        if (existing.payloadHash !== payloadHash) {
          throw trackStorageError_('TRACK_REVISION_PAYLOAD_CONFLICT', 'track revision conflict.', false);
        }
        const removed = cleanupTrackSegmentRevisions_(sheets.segmentsSheet, normalized.trackId, normalized.revisionId);
        if (removed > 0) SpreadsheetApp.flush();
        if (readTrackStageJournal_(normalized.trackId)) clearTrackStageJournal_(normalized.trackId);
        return {
          ok: true,
          deduplicated: true,
          track: trackForResponse_(savedTrackFromNormalized_(normalized, existing))
        };
      }
      if (!existing) {
        const uniqueIds = Object.create(null);
        entries.forEach(function(entry) {
          const id = safeTrackWarningId_(entry.row[0]);
          if (id) uniqueIds[id] = true;
        });
        if (Object.keys(uniqueIds).length >= MAX_TRACKS) {
          throw trackStorageError_('TRACK_LIMIT_EXCEEDED', 'track limit exceeded.', false);
        }
      }
      const staged = readTrackStageJournal_(normalized.trackId);
      if (staged && staged.revisionId === normalized.revisionId && staged.payloadHash !== payloadHash) {
        throw trackStorageError_('TRACK_REVISION_PAYLOAD_CONFLICT', 'staged track revision conflict.', false);
      }
      if (readTrackRetiredRevisionHash_(normalized.trackId, normalized.revisionId)) {
        throw trackStorageError_('TRACK_REVISION_PAYLOAD_CONFLICT', 'retired track revision cannot be reused.', false);
      }
      if (existing) {
        writeTrackRetiredRevisionHash_(
          normalized.trackId, existing.revisionId, existing.payloadHash
        );
      }
      const now = currentUpdatedAt_();
      const orderIndex = normalized.orderIndex == null
        ? (existing ? existing.orderIndex : maxTrackOrderIndex_(entries) + 1)
        : normalized.orderIndex;
      const metadata = {
        createdAt: existing ? existing.createdAt : now,
        updatedAt: now,
        orderIndex: orderIndex
      };
      const savedTrack = savedTrackFromNormalized_(normalized, metadata);
      writeTrackStageJournal_(normalized.trackId, normalized.revisionId, payloadHash);
      const needsCleanup = writeTrackSegmentsRevision_(sheets.segmentsSheet, normalized, chunks, now);
      SpreadsheetApp.flush();
      const metadataRow = existing ? matches[0].rowNumber : sheets.tracksSheet.getLastRow() + 1;
      writeTrackRows_(sheets.tracksSheet, metadataRow, [trackMetadataToRow_(savedTrack, payloadHash)]);
      SpreadsheetApp.flush();
      if (needsCleanup) {
        cleanupTrackSegmentRevisions_(sheets.segmentsSheet, normalized.trackId, normalized.revisionId);
        SpreadsheetApp.flush();
      }
      clearTrackStageJournal_(normalized.trackId);
      return { ok: true, deduplicated: false, track: trackForResponse_(savedTrack) };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return trackStorageFailureFromError_(error);
  }
}

function compactStoredTrackPoint_(value) {
  if (!Array.isArray(value) || value.length !== 4) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track point is invalid.', false);
  }
  return normalizeTrackPoint_({ lat: value[0], lng: value[1], elevation: value[2], time: value[3] });
}

function reconstructTrackSegments_(metadata, segmentRows) {
  let reconstructedPointCount = 0;
  const relevant = segmentRows.filter(function(row) {
    return String(row[0] || '').trim() === metadata.trackId
      && String(row[1] || '').trim() === metadata.revisionId;
  }).map(function(row) {
    const segmentIndex = Number(row[2]);
    const chunkIndex = Number(row[3]);
    const pointCount = Number(row[5]);
    const pointsJson = String(row[4] || '');
    if (!Number.isInteger(segmentIndex) || segmentIndex < 0 || segmentIndex >= metadata.segmentCount
        || !Number.isInteger(chunkIndex) || chunkIndex < 0
        || !Number.isInteger(pointCount) || pointCount < 1 || pointCount > TRACK_POINTS_PER_CHUNK
        || pointsJson.length > TRACK_POINTS_JSON_MAX_LENGTH) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track chunk is invalid.', false);
    }
    let compactPoints;
    try {
      compactPoints = JSON.parse(pointsJson);
    } catch (_error) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track JSON is invalid.', false);
    }
    if (!Array.isArray(compactPoints) || compactPoints.length !== pointCount) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track count is invalid.', false);
    }
    reconstructedPointCount += pointCount;
    if (reconstructedPointCount > metadata.pointCount || reconstructedPointCount > MAX_TRACK_POINTS) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track point limit is invalid.', false);
    }
    return {
      segmentIndex: segmentIndex,
      chunkIndex: chunkIndex,
      points: compactPoints.map(compactStoredTrackPoint_)
    };
  }).sort(function(a, b) {
    return a.segmentIndex - b.segmentIndex || a.chunkIndex - b.chunkIndex;
  });
  if (metadata.segmentCount === 0) {
    if (relevant.length !== 0) throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'unexpected track chunks.', false);
    return [];
  }
  const segments = [];
  relevant.forEach(function(chunk) {
    while (segments.length <= chunk.segmentIndex) segments.push(null);
    if (!segments[chunk.segmentIndex]) {
      if (chunk.chunkIndex !== 0) throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track chunk gap.', false);
      segments[chunk.segmentIndex] = { index: chunk.segmentIndex, points: [], nextChunkIndex: 0 };
    }
    const segment = segments[chunk.segmentIndex];
    if (chunk.chunkIndex !== segment.nextChunkIndex) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track chunk order is invalid.', false);
    }
    segment.points = segment.points.concat(chunk.points);
    segment.nextChunkIndex += 1;
  });
  if (segments.length !== metadata.segmentCount || segments.some(function(segment, index) {
    return !segment || segment.index !== index || segment.points.length === 0;
  })) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track segment count is invalid.', false);
  }
  return segments.map(function(segment) { return { index: segment.index, points: segment.points }; });
}

function trackFromStoredRows_(metadata, segmentRows, startupTimings) {
  const restoreStartedAt = startupTimingNow_();
  let segments;
  try {
    segments = reconstructTrackSegments_(metadata, segmentRows);
  } catch (caught) {
    if (startupTimings) startupTimings.jsonRestoreFailed = true;
    throw caught;
  } finally {
    if (startupTimings) {
      startupTimings.jsonRestoreDurationMs += startupTimingNow_() - restoreStartedAt;
    }
  }
  const summaryStartedAt = startupTimingNow_();
  let summary;
  try {
    summary = computeTrackSummary_(segments);
  } catch (caught) {
    if (startupTimings) startupTimings.summaryCalculateFailed = true;
    throw caught;
  } finally {
    if (startupTimings) {
      startupTimings.summaryCalculateDurationMs += startupTimingNow_() - summaryStartedAt;
    }
  }
  if (summary.segmentCount !== metadata.segmentCount || summary.pointCount !== metadata.pointCount) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track summary count is invalid.', false);
  }
  if (PinData.COLOR_OPTIONS.indexOf(metadata.color) === -1
      || ['gpx', 'geojson', 'manual'].indexOf(metadata.sourceType) === -1) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track metadata value is invalid.', false);
  }
  return {
    id: metadata.trackId,
    trackId: metadata.trackId,
    name: metadata.name,
    description: metadata.description,
    color: metadata.color,
    sourceType: metadata.sourceType,
    sourceName: metadata.sourceName,
    revisionId: metadata.revisionId,
    segments: segments,
    segmentCount: summary.segmentCount,
    pointCount: summary.pointCount,
    distanceMeters: summary.distanceMeters,
    minElevation: summary.minElevation,
    maxElevation: summary.maxElevation,
    startTime: summary.startTime,
    endTime: summary.endTime,
    bounds: summary.bounds,
    createdAt: metadata.createdAt,
    updatedAt: metadata.updatedAt,
    orderIndex: metadata.orderIndex,
    visible: metadata.visible,
    lineStyle: metadata.lineStyle,
    lineWidth: metadata.lineWidth
  };
}

function getTracks() {
  const totalStartedAt = startupTimingNow_();
  const startupTimings = {
    jsonRestoreDurationMs: 0,
    jsonRestoreFailed: false,
    summaryCalculateDurationMs: 0,
    summaryCalculateFailed: false
  };
  try {
    const sheets = measureStartupGasStage_('getTracks', 'sheets-read', function() {
      return openValidatedTrackSheets_();
    });
    const metadataEntries = measureStartupGasStage_('getTracks', 'tracks-read', function() {
      return readTrackMetadataEntries_(sheets.tracksSheet);
    });
    const segmentRows = measureStartupGasStage_('getTracks', 'track-segments-read', function() {
      return readFixedWidthDataRows_(sheets.segmentsSheet, TRACK_SEGMENTS_HEADERS.length);
    });
    const segmentsByRevision = Object.create(null);
    segmentRows.forEach(function(row) {
      const key = sharedTrackRevisionKey_(String(row[0] || '').trim(), String(row[1] || '').trim());
      if (!segmentsByRevision[key]) segmentsByRevision[key] = [];
      segmentsByRevision[key].push(row);
    });
    const tracks = [];
    const warnings = [];
    const rawGroups = Object.create(null);
    const rawOrder = [];
    metadataEntries.forEach(function(entry) {
      const warningTrackId = safeTrackWarningId_(entry.row[0]);
      if (!warningTrackId) {
        warnings.push({ code: 'TRACK_METADATA_CORRUPTED', trackId: warningTrackId });
        return;
      }
      if (!rawGroups[warningTrackId]) {
        rawGroups[warningTrackId] = [];
        rawOrder.push(warningTrackId);
      }
      rawGroups[warningTrackId].push(entry);
    });
    rawOrder.forEach(function(trackId) {
      const matches = rawGroups[trackId];
      if (matches.length !== 1) {
        warnings.push({ code: 'TRACK_METADATA_CORRUPTED', trackId: trackId });
        return;
      }
      let metadata;
      try {
        metadata = trackMetadataFromRow_(matches[0].row, matches[0].rowNumber);
      } catch (_error) {
        warnings.push({ code: 'TRACK_METADATA_CORRUPTED', trackId: trackId });
        return;
      }
      try {
        const key = sharedTrackRevisionKey_(metadata.trackId, metadata.revisionId);
        const track = trackFromStoredRows_(metadata, segmentsByRevision[key] || [], startupTimings);
        tracks.push(trackForResponse_(track));
      } catch (_error) {
        warnings.push({ code: 'TRACK_SEGMENTS_CORRUPTED', trackId: trackId });
      }
    });
    logStartupGasStage_(
      'getTracks', 'json-restore', startupTimings.jsonRestoreFailed ? 'failure' : 'success',
      startupTimingNow_() - startupTimings.jsonRestoreDurationMs
    );
    logStartupGasStage_(
      'getTracks', 'summary-calculate', startupTimings.summaryCalculateFailed ? 'failure' : 'success',
      startupTimingNow_() - startupTimings.summaryCalculateDurationMs
    );
    const response = measureStartupGasStage_('getTracks', 'response-build', function() {
      tracks.sort(function(a, b) {
        const orderDifference = a.orderIndex - b.orderIndex;
        if (orderDifference) return orderDifference;
        return a.trackId < b.trackId ? -1 : (a.trackId > b.trackId ? 1 : 0);
      });
      return { ok: true, tracks: tracks, warnings: warnings };
    });
    logStartupGasStage_('getTracks', 'total', 'success', totalStartedAt);
    return response;
  } catch (error) {
    logStartupGasStage_('getTracks', 'total', 'failure', totalStartedAt);
    return trackStorageFailureFromError_(error);
  }
}

function normalizeTrackDisplaySettings_(data) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track settings payload is invalid.', false);
  }
  const trackId = normalizeTrackIdentifier_(data.trackId, 'trackId', TRACK_ID_MAX_LENGTH);
  const name = typeof data.name === 'string' ? data.name.trim() : '';
  if (!name || name.length > TRACK_NAME_MAX_LENGTH) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track name is invalid.', false);
  }
  if (data.description != null && typeof data.description !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track description is invalid.', false);
  }
  const description = data.description == null ? '' : data.description;
  if (description.length > TRACK_DESCRIPTION_MAX_LENGTH) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track description is invalid.', false);
  }
  if (typeof data.color !== 'string'
      || PinData.COLOR_OPTIONS.indexOf(data.color.trim().toLowerCase()) === -1) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track color is invalid.', false);
  }
  if (typeof data.visible !== 'boolean') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track visible is invalid.', false);
  }
  const lineStyle = typeof data.lineStyle === 'string'
    ? data.lineStyle.trim().toLowerCase() : '';
  if (!ROUTE_LINE_STYLES[lineStyle]) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track lineStyle is invalid.', false);
  }
  return {
    trackId: trackId,
    name: name,
    description: description,
    color: data.color.trim().toLowerCase(),
    visible: data.visible,
    lineStyle: lineStyle,
    lineWidth: 4
  };
}

function updateTrackDisplaySettings(data) {
  requireAction_('map.manage', data);
  try {
    const settings = normalizeTrackDisplaySettings_(data);
    return withTrackStorageLock_(function() {
      requireAction_('map.manage', data);
      const sheets = openValidatedTrackSheets_();
      const matches = readTrackMetadataEntries_(sheets.tracksSheet).filter(function(entry) {
        return String(entry.row[0] || '').trim() === settings.trackId;
      });
      if (matches.length > 1) {
        throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'duplicate track metadata.', false);
      }
      if (matches.length === 0) {
        throw trackStorageError_('TRACK_NOT_FOUND', 'track was not found.', false);
      }
      const entry = matches[0];
      trackMetadataFromRow_(entry.row, entry.rowNumber);
      const lastColumn = Math.max(TRACKS_HEADERS.length, sheets.tracksSheet.getLastColumn());
      const range = sheets.tracksSheet.getRange(entry.rowNumber, 1, 1, lastColumn);
      const values = range.getValues()[0];
      const formulas = range.getFormulas()[0];
      const output = values.map(function(value, index) {
        return (formulas && formulas[index]) || value;
      });
      const updatedAt = currentUpdatedAt_();
      output[1] = encodeSpreadsheetLiteral_(settings.name);
      output[2] = encodeSpreadsheetLiteral_(settings.description);
      output[3] = settings.color;
      output[17] = updatedAt;
      output[19] = settings.visible;
      output[20] = settings.lineStyle;
      output[21] = 4;
      try {
        range.setValues([output]);
        SpreadsheetApp.flush();
      } catch (_writeError) {
        throw trackStorageError_(
          'TRACK_METADATA_UPDATE_FAILED', 'track metadata update failed.', true
        );
      }
      return {
        ok: true,
        track: {
          trackId: settings.trackId,
          name: settings.name,
          description: settings.description,
          color: settings.color,
          visible: settings.visible,
          lineStyle: settings.lineStyle,
          lineWidth: 4,
          updatedAt: updatedAt
        }
      };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return trackStorageFailureFromError_(error);
  }
}

function updateTracksOrder(data) {
  requireAction_('map.manage', data);
  try {
    if (!data || !Array.isArray(data.orderedIds)) {
      throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'orderedIds is required.', false);
    }
    const seen = Object.create(null);
    const orderedIds = data.orderedIds.map(function(value) {
      const trackId = normalizeTrackIdentifier_(value, 'trackId', TRACK_ID_MAX_LENGTH);
      if (seen[trackId]) {
        throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'trackId is duplicated.', false);
      }
      seen[trackId] = true;
      return trackId;
    });

    return withTrackStorageLock_(function() {
      requireAction_('map.manage', data);
      const sheets = openValidatedTrackSheets_();
      const metadataEntries = readTrackMetadataEntries_(sheets.tracksSheet);
      const entries = [];
      const byId = Object.create(null);
      metadataEntries.forEach(function(entry) {
        let metadata;
        try {
          metadata = trackMetadataFromRow_(entry.row, entry.rowNumber);
        } catch (_error) {
          throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track metadata is invalid.', false);
        }
        if (byId[metadata.trackId]) {
          throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track metadata is duplicated.', false);
        }
        const orderedEntry = {
          trackId: metadata.trackId,
          orderIndex: metadata.orderIndex,
          rowNumber: entry.rowNumber
        };
        entries.push(orderedEntry);
        byId[metadata.trackId] = orderedEntry;
      });
      orderedIds.forEach(function(trackId) {
        if (!byId[trackId]) {
          throw trackStorageError_('TRACK_NOT_FOUND', 'track was not found.', false);
        }
      });
      if (entries.length === 0) return { ok: true, tracks: [] };

      entries.sort(function(left, right) {
        const orderDifference = left.orderIndex - right.orderIndex;
        if (orderDifference) return orderDifference;
        return left.trackId < right.trackId ? -1 : (left.trackId > right.trackId ? 1 : 0);
      });
      const nextEntries = orderedIds.map(function(trackId) { return byId[trackId]; });
      entries.forEach(function(entry) {
        if (!seen[entry.trackId]) nextEntries.push(entry);
      });

      const dataRowCount = sheets.tracksSheet.getLastRow() - 1;
      const orderRange = sheets.tracksSheet.getRange(2, 19, dataRowCount, 1);
      const orderValues = orderRange.getValues();
      const orderFormulas = orderRange.getFormulas();
      const output = orderValues.map(function(row, index) {
        return [(orderFormulas[index] && orderFormulas[index][0]) || row[0]];
      });
      nextEntries.forEach(function(entry, index) {
        output[entry.rowNumber - 2][0] = index;
      });
      orderRange.setValues(output);

      const result = getTracks();
      if (!result || result.ok !== true || !Array.isArray(result.tracks)) {
        throw trackStorageError_('TRACK_STORAGE_FAILED', 'ordered tracks could not be read.', true);
      }
      return { ok: true, tracks: result.tracks };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return trackStorageFailureFromError_(error);
  }
}

function removeTrackShareRouteTargets_(trackId) {
  const spreadsheet = openDataSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(SHARE_LINKS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 1) {
    return { removedReferences: 0, updatedRows: 0 };
  }
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) return { removedReferences: 0, updatedRows: 0 };
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const targetColumns = [];
  headers.forEach(function(header, index) {
    if (String(header || '').trim() === SHARE_ROUTE_TARGETS_HEADER) targetColumns.push(index + 1);
  });
  if (targetColumns.length === 0) return { removedReferences: 0, updatedRows: 0 };
  if (targetColumns.length !== 1) {
    throw trackStorageError_(
      'TRACK_SHARE_REFERENCES_DELETE_FAILED',
      'duplicate routeTargetsJson headers.',
      true
    );
  }
  const dataRowCount = Math.max(0, sheet.getLastRow() - 1);
  if (dataRowCount === 0) return { removedReferences: 0, updatedRows: 0 };

  const range = sheet.getRange(2, targetColumns[0], dataRowCount, 1);
  const values = range.getValues();
  const formulas = typeof range.getFormulas === 'function' ? range.getFormulas() : [];
  const output = values.map(function(row, index) {
    return [(formulas[index] && formulas[index][0]) || row[0]];
  });
  let removedReferences = 0;
  let updatedRows = 0;
  values.forEach(function(row, index) {
    const raw = String(row[0] == null ? '' : row[0]).trim();
    if (!raw || parseShareRouteTargetsJson_(raw).state !== 'valid') return;
    let parsed;
    try {
      parsed = JSON.parse(raw);
    } catch (_error) {
      return;
    }
    let rowRemoved = 0;
    const keptTargets = parsed.targets.filter(function(target) {
      const type = String(target && target.type || '').trim();
      const id = normalizeShareRouteTargetId_(target && target.id);
      const matches = id === trackId && (type === 'gpx-route' || type === 'geojson-route');
      if (matches) rowRemoved += 1;
      return !matches;
    });
    if (rowRemoved === 0) return;
    parsed.targets = keptTargets;
    output[index][0] = JSON.stringify(parsed);
    removedReferences += rowRemoved;
    updatedRows += 1;
  });
  if (updatedRows > 0) range.setValues(output);
  return { removedReferences: removedReferences, updatedRows: updatedRows };
}

function deleteTrack(data) {
  requireAction_('map.manage', data);
  try {
    const trackId = normalizeTrackIdentifier_(data && data.trackId, 'trackId', TRACK_ID_MAX_LENGTH);
    return withTrackStorageLock_(function() {
      requireAction_('map.manage', data);
      const sheets = openValidatedTrackSheets_();
      let metadataResult;
      try {
        metadataResult = filterAndRewriteFixedWidthDataRows_(
          sheets.tracksSheet,
          TRACKS_HEADERS.length,
          function(row) { return String(row[0] || '').trim() === trackId; }
        );
        if (metadataResult.removedRows.length > 0) SpreadsheetApp.flush();
      } catch (_metadataError) {
        throw trackStorageError_(
          'TRACK_METADATA_DELETE_FAILED', 'track metadata deletion failed.', true
        );
      }
      let segmentResult;
      try {
        segmentResult = filterAndRewriteFixedWidthDataRows_(
          sheets.segmentsSheet,
          TRACK_SEGMENTS_HEADERS.length,
          function(row) { return String(row[0] || '').trim() === trackId; }
        );
        if (segmentResult.removedRows.length > 0) SpreadsheetApp.flush();
      } catch (_segmentError) {
        throw trackStorageError_(
          'TRACK_SEGMENTS_DELETE_FAILED', 'track segment deletion failed.', true
        );
      }
      if (readTrackStageJournal_(trackId)) clearTrackStageJournal_(trackId);
      clearTrackRetiredRevisionHashes_(trackId);
      let shareCleanup;
      try {
        shareCleanup = removeTrackShareRouteTargets_(trackId);
        if (shareCleanup.updatedRows > 0) SpreadsheetApp.flush();
      } catch (_shareError) {
        const error = trackStorageError_(
          'TRACK_SHARE_REFERENCES_DELETE_FAILED', 'track share cleanup failed.', true
        );
        error.serverDeleted = true;
        throw error;
      }
      return {
        ok: true,
        deleted: metadataResult.removedRows.length > 0 || segmentResult.removedRows.length > 0,
        removedShareReferences: shareCleanup.removedReferences
      };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return trackStorageFailureFromError_(error);
  }
}
