function buildSharedViewUrl_(token) {
  return getConfiguredWebAppUrl_() + '?view=shared&token=' + encodeURIComponent(token);
}

function utf8JsonByteLength_(value) {
  const text = String(value == null ? '' : value);
  let byteLength = 0;
  for (var i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i);
    if (code <= 0x7f) {
      byteLength += 1;
    } else if (code <= 0x7ff) {
      byteLength += 2;
    } else if (code >= 0xd800 && code <= 0xdbff
        && i + 1 < text.length
        && text.charCodeAt(i + 1) >= 0xdc00 && text.charCodeAt(i + 1) <= 0xdfff) {
      byteLength += 4;
      i += 1;
    } else {
      byteLength += 3;
    }
  }
  return byteLength;
}

function sharedPayloadBudgetFailure_() {
  return { ok: false, errorCode: SHARED_PAYLOAD_TOO_LARGE_CODE };
}

function validateSharedPayloadBudget_(dto, metrics) {
  const counts = metrics || {};
  const pinCount = Number(counts.pinCount);
  const routeCount = Number(counts.routeCount);
  const coordinateCount = Number(counts.coordinateCount);
  if (!Number.isSafeInteger(pinCount) || pinCount < 0 || pinCount > SHARED_PAYLOAD_MAX_PINS
      || !Number.isSafeInteger(routeCount) || routeCount < 0 || routeCount > SHARED_PAYLOAD_MAX_ROUTES
      || !Number.isSafeInteger(coordinateCount) || coordinateCount < 0
      || coordinateCount > SHARED_PAYLOAD_MAX_COORDINATE_POINTS) {
    return sharedPayloadBudgetFailure_();
  }
  if (dto == null) return { ok: true, jsonBytes: null };

  let json;
  try {
    json = JSON.stringify(dto);
  } catch (_error) {
    return sharedPayloadBudgetFailure_();
  }
  if (typeof json !== 'string') return sharedPayloadBudgetFailure_();
  const jsonBytes = utf8JsonByteLength_(json);
  if (jsonBytes > SHARED_PAYLOAD_MAX_JSON_BYTES) return sharedPayloadBudgetFailure_();
  return { ok: true, jsonBytes: jsonBytes };
}

function sharedPayloadTooLargeReadResult_() {
  return {
    ok: false,
    error: 'shared_payload_too_large',
    errorCode: SHARED_PAYLOAD_TOO_LARGE_CODE
  };
}

function createShareLink(data) {
  requireAction_('map.manage', data);
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    return createShareLinkLocked_(data);
  });
}

function createShareLinkLocked_(data) {
  const label = normalizeShareLinkLabel_(data && data.label);
  const tags = PinData.normalizeTags(data && data.tags || []);
  const tagMode = String(data && data.tagMode || 'or') === 'and' ? 'and' : 'or';
  const colors = normalizeShareColors_(data && data.colors || []);
  const routeTargets = normalizeShareRouteTargets_(data.routeTargets);
  if (!routeTargets) return serverFailure_('SHARE_ROUTE_TARGETS_INVALID');
  const selectedPinRouteIds = routeTargets.filter(function(target) {
    return target.type === 'pin-route';
  }).map(function(target) { return target.id; });
  const routeIds = selectedPinRouteIds.length ? selectedPinRouteIds : [SHARE_ROUTE_NONE_SENTINEL];
  const token = Utilities.getUuid();
  const createdAt = new Date().toISOString();
  const shareLink = {
    createdAt: createdAt,
    label: label,
    token: token,
    tags: tags,
    tagMode: tagMode,
    colors: colors,
    routeIds: routeIds,
    routeTargets: routeTargets,
    routeTargetsState: 'valid',
    enabled: true,
    revokedAt: ''
  };
  const sharedViewResult = buildSharedViewDataForLink_(shareLink);
  if (!sharedViewResult.ok && sharedViewResult.errorCode === SHARED_PAYLOAD_TOO_LARGE_CODE) {
    return {
      ok: false,
      errorCode: SHARED_PAYLOAD_TOO_LARGE_CODE,
      error: translate_('server.error.SHARED_PAYLOAD_TOO_LARGE')
    };
  }

  let targetsJson = JSON.stringify({ v: 1, targets: routeTargets });
  if (data.journey !== undefined) {
    try { targetsJson = journeyShareTargetsJson_(shareLink, data.journey); }
    catch (_) { return serverFailure_('JOURNEY_NOT_SHARED'); }
  }
  const spreadsheet = openDataSpreadsheet_();
  const sheet = ensureShareLinksSheet_(spreadsheet);
  const currentRows = sheet.getDataRange().getValues();
  const headerRow = currentRows.length ? currentRows[0] : SHARE_LINKS_HEADERS;
  const headerMap = shareLinksHeaderIndexMap_(headerRow);
  const row = new Array(Math.max(headerRow.length, SHARE_LINKS_HEADERS.length)).fill('');
  row[headerMap.createdAt] = createdAt;
  row[headerMap.label] = label;
  row[headerMap.token] = token;
  // Protect signed numbers and date-like text with digits after a prefix too.
  const tagText = PinData.serializeTags(tags);
  row[headerMap.tags] = /\d/.test(tagText) ? "'" + tagText : pinTextCellInput_(tagText);
  row[headerMap.tagMode] = tagMode;
  row[headerMap.enabled] = true;
  row[headerMap.revokedAt] = '';
  row[headerMap.colors] = serializeShareColors_(colors);
  row[headerMap.routeIds] = routeIds.join('|');
  row[headerMap[SHARE_ROUTE_TARGETS_HEADER]] = targetsJson;
  sheet.appendRow(row);

  return {
    ok: true,
    token: token,
    url: buildSharedViewUrl_(token),
    shareLink: shareLink
  };
}

function listShareLinks(data) {
  requireAction_('map.manage', data);
  const rows = openShareLinksSheet_().getDataRange().getValues();
  const headerMap = shareLinksHeaderIndexMap_(rows[0] || SHARE_LINKS_HEADERS);
  const items = rows.slice(1).reverse().map(function(row) {
    let access;
    try { access = shareRowAccess_(row, headerMap); } catch (_) { access = null; }
    if (!access) {
      // Retain management state for disabling/deleting, without suggesting a replacement filter.
      const managementRow = row.slice();
      managementRow[headerMap.tags] = '';
      const item = shareRowToLink_(managementRow, headerMap);
      item.scopeUnverified = true;
      item.url = '';
      return item;
    }
    const item = access.link;
    item.url = buildSharedViewUrl_(item.token);
    return item;
  });
  return { ok: true, items: items };
}

function getShareLinkByToken_(token) {
  var normalizedToken = normalizeShareToken_(token);
  if (!normalizedToken) return null;
  const rows = openShareLinksSheet_().getDataRange().getValues();
  const headerMap = shareLinksHeaderIndexMap_(rows[0] || SHARE_LINKS_HEADERS);
  for (var i = 1; i < rows.length; i += 1) {
    if (String(shareRowValue_(rows[i], headerMap, 'token')) === normalizedToken) {
      const access = shareRowAccess_(rows[i], headerMap);
      return access && access.link;
    }
  }
  return null;
}

function resolveShareLinkMutationTarget_(rows, requiredHeaders, normalizedToken) {
  const headerRow = Array.isArray(rows) && Array.isArray(rows[0]) ? rows[0] : [];
  const headerIndexes = {};
  const headerCounts = {};
  headerRow.forEach(function(header, index) {
    const name = String(header || '').trim();
    if (!name) return;
    headerCounts[name] = (headerCounts[name] || 0) + 1;
    if (headerIndexes[name] == null) headerIndexes[name] = index;
  });
  for (var i = 0; i < requiredHeaders.length; i += 1) {
    const requiredHeader = requiredHeaders[i];
    if (headerCounts[requiredHeader] !== 1) {
      return { ok: false, error: 'share_links header is invalid' };
    }
  }

  const matchingRowNumbers = [];
  for (var rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
    if (normalizeShareToken_(rows[rowIndex][headerIndexes.token]) === normalizedToken) {
      matchingRowNumbers.push(rowIndex + 1);
    }
  }
  if (matchingRowNumbers.length === 0) return { ok: false, error: 'token not found' };
  if (matchingRowNumbers.length > 1) return { ok: false, error: 'duplicate token' };
  return { ok: true, rowNumber: matchingRowNumbers[0], headerIndexes: headerIndexes };
}

function setShareLinkEnabled(data) {
  requireAction_('map.manage', data);
  const normalizedToken = normalizeShareToken_(data.token);
  const enabled = !!data.enabled;
  if (!normalizedToken) return { ok: false, error: 'token not found' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openShareLinksSheet_();
    const rows = sheet.getDataRange().getValues();
    const target = resolveShareLinkMutationTarget_(rows, ['token', 'enabled', 'revokedAt'], normalizedToken);
    if (!target.ok) return target;
    sheet.getRange(target.rowNumber, target.headerIndexes.enabled + 1).setValue(enabled);
    sheet.getRange(target.rowNumber, target.headerIndexes.revokedAt + 1).setValue(enabled ? '' : new Date().toISOString());
    return { ok: true };
  });
}

function deleteShareLink(data) {
  requireAction_('map.manage', data);
  const normalizedToken = normalizeShareToken_(data.token);
  if (!normalizedToken) return { ok: false, error: 'token not found' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openShareLinksSheet_();
    const rows = sheet.getDataRange().getValues();
    const target = resolveShareLinkMutationTarget_(rows, ['token'], normalizedToken);
    if (!target.ok) return target;
    sheet.deleteRow(target.rowNumber);
    return { ok: true };
  });
}

function matchesTagFilter_(pin, tags, mode) {
  if (!tags || !tags.length) return true;
  const pinTags = (pin.tags || []).map(function(tag) {
    return String(tag).toLowerCase();
  });
  if (mode === 'and') {
    return tags.every(function(tag) {
      return pinTags.indexOf(String(tag).toLowerCase()) !== -1;
    });
  }
  return tags.some(function(tag) {
    return pinTags.indexOf(String(tag).toLowerCase()) !== -1;
  });
}

function matchesColorFilter_(pin, colors) {
  if (!colors || !colors.length) return true;
  return colors.indexOf(String(pin.color || '').toLowerCase()) !== -1;
}

function getMapPinsForShare_() {
  const sheet = openMapInfoSheet_();
  if (sheet.getLastRow() === 0) return [];
  return PinData.rowsToPins(sheet.getDataRange().getValues());
}

function filterPinTagsForShare_(pin, allowedTags) {
  if (!allowedTags || !allowedTags.length) {
    return (pin.tags || []).slice();
  }
  var allowed = {};
  allowedTags.forEach(function(tag) {
    allowed[String(tag).toLowerCase()] = true;
  });
  return (pin.tags || []).filter(function(tag) {
    return !!allowed[String(tag).toLowerCase()];
  });
}

function toSharedPin_(pin, allowedTags) {
  const clientPin = toClientPin_(pin);
  return {
    id: pin.id,
    title: pin.title || '',
    description: pin.description || '',
    lat: pin.lat,
    lng: pin.lng,
    color: pin.color || '#e53935',
    icon: PinData.normalizeIcon(pin.icon),
    imageUrl: pin.imageUrl || '',
    timestamp: pin.timestamp || '',
    eventAt: PinData.normalizeEventAt(pin.eventAt),
    links: Array.isArray(pin.links) ? pin.links.slice() : [],
    tags: filterPinTagsForShare_(pin, allowedTags),
    hasAudio: clientPin.hasAudio
  };
}

function toSharedRouteGroup_(group, allowedPinIdSet) {
  var routeId = normalizeRouteId_(group && (group.routeId || group.id));
  if (!routeId) return null;

  var filteredPinIds = [];
  var filteredPinIdSet = {};
  (Array.isArray(group.pinIds) ? group.pinIds : []).forEach(function(pinId) {
    var normalizedPinId = normalizeRoutePinId_(pinId);
    if (!normalizedPinId || !allowedPinIdSet[normalizedPinId] || filteredPinIdSet[normalizedPinId]) return;
    filteredPinIdSet[normalizedPinId] = true;
    filteredPinIds.push(normalizedPinId);
  });
  if (filteredPinIds.length === 0) return null;

  var closed = group && group.closed === true;
  var startPinId = normalizeRoutePinId_(group && group.startPinId);
  var endPinId = normalizeRoutePinId_(group && group.endPinId);
  return {
    id: routeId,
    routeId: routeId,
    name: String(group && group.name || ''),
    color: normalizeRouteColor_(group && group.color, routeId),
    visible: group && group.visible === false ? false : true,
    showNumbers: group && group.showNumbers === false ? false : true,
    showLine: group && group.showLine === false ? false : true,
    lineStyle: normalizeRouteLineStyle_(group && group.lineStyle, routeId),
    ...(group && group.profile ? { profile: group.profile } : {}),
    routeMode: group && group.routeMode === 'road' ? 'road' : 'straight',
    closed: closed,
    startPinId: startPinId && filteredPinIdSet[startPinId] ? startPinId : null,
    endPinId: closed ? null : (endPinId && filteredPinIdSet[endPinId] ? endPinId : null),
    pinIds: filteredPinIds
  };
}

function getSharedRouteGroups_(pins, routeGroups) {
  var allowedPinIdSet = {};
  (Array.isArray(pins) ? pins : []).forEach(function(pin) {
    var pinId = normalizeRoutePinId_(pin && pin.id);
    if (pinId) allowedPinIdSet[pinId] = true;
  });
  if (Object.keys(allowedPinIdSet).length === 0) return [];

  var sourceRouteGroups = Array.isArray(routeGroups) ? routeGroups : getRouteGroups();
  return sourceRouteGroups.map(function(group) {
    return toSharedRouteGroup_(group, allowedPinIdSet);
  }).filter(function(group) {
    return !!group;
  });
}

function toSharedPinRoute_(group) {
  return {
    type: 'pin-route',
    id: group.routeId || group.id,
    routeId: group.routeId || group.id,
    name: group.name,
    color: group.color,
    visible: group.visible,
    showNumbers: group.showNumbers,
    showLine: group.showLine,
    lineStyle: group.lineStyle,
    ...(group.profile ? { profile: group.profile } : {}),
    routeMode: group.routeMode,
    closed: group.closed,
    startPinId: group.startPinId,
    endPinId: group.endPinId,
    pinIds: Array.isArray(group.pinIds) ? group.pinIds.slice() : []
  };
}

function toSharedTrackRoute_(track, type) {
  return {
    type: type,
    id: track.trackId || track.id,
    name: track.name,
    description: track.description,
    color: track.color,
    visible: track.visible !== false,
    lineStyle: track.lineStyle,
    lineWidth: 4,
    distanceMeters: track.distanceMeters,
    bounds: track.bounds,
    segments: (Array.isArray(track.segments) ? track.segments : []).map(function(segment) {
      return (Array.isArray(segment.points) ? segment.points : []).map(function(point) {
        return { lat: Number(point.lat), lng: Number(point.lng) };
      });
    })
  };
}

function prepareSharedTrackRoutes_(targets) {
  const selectedKeySet = {};
  (Array.isArray(targets) ? targets : []).forEach(function(target) {
    if (target.type === 'gpx-route' || target.type === 'geojson-route') {
      selectedKeySet[shareRouteTargetKey_(target.type, target.id)] = true;
    }
  });
  if (Object.keys(selectedKeySet).length === 0) return { entries: [], segmentsSheet: null };

  try {
    const sheets = openValidatedTrackSheets_();
    const metadataEntries = readTrackMetadataEntries_(sheets.tracksSheet);
    const groupedEntries = Object.create(null);
    metadataEntries.forEach(function(entry) {
      const id = safeTrackWarningId_(entry.row[0]);
      if (!id) return;
      if (!groupedEntries[id]) groupedEntries[id] = [];
      groupedEntries[id].push(entry);
    });
    const orderedMetadata = [];
    Object.keys(groupedEntries).forEach(function(id) {
      const entries = groupedEntries[id];
      if (entries.length !== 1) return;
      try {
        const metadata = trackMetadataFromRow_(entries[0].row, entries[0].rowNumber);
        const type = metadata.sourceType === 'gpx' ? 'gpx-route'
          : (metadata.sourceType === 'geojson' ? 'geojson-route' : '');
        const key = shareRouteTargetKey_(type, metadata.trackId);
        if (type) orderedMetadata.push({ key: key, metadata: metadata, type: type });
      } catch (_metadataError) {
        // Invalid storage never becomes public data.
      }
    });
    orderedMetadata.sort(function(left, right) {
      const orderDifference = left.metadata.orderIndex - right.metadata.orderIndex;
      if (orderDifference) return orderDifference;
      return left.metadata.trackId < right.metadata.trackId
        ? -1 : (left.metadata.trackId > right.metadata.trackId ? 1 : 0);
    });
    const selectedMetadata = orderedMetadata.filter(function(entry) {
      return selectedKeySet[entry.key] === true;
    });
    return { entries: selectedMetadata, segmentsSheet: sheets.segmentsSheet };
  } catch (_trackError) {
    // Existing installations without valid track sheets remain pin-route compatible.
    return { entries: [], segmentsSheet: null };
  }
}

function sharedTrackRevisionKey_(trackId, revisionId) {
  return String(trackId || '') + '\0' + String(revisionId || '');
}

function prepareSharedTrackSegmentIndex_(sheet, entries) {
  const groups = Object.create(null);
  const dataRowCount = Math.max(0, sheet.getLastRow() - 1);
  if (dataRowCount === 0 || !entries.length) return groups;

  const selectedKeys = Object.create(null);
  entries.forEach(function(entry) {
    const metadata = entry.metadata;
    selectedKeys[sharedTrackRevisionKey_(metadata.trackId, metadata.revisionId)] = true;
  });
  const identityRows = sheet.getRange(2, 1, dataRowCount, 4).getValues();
  const pointCountRows = sheet.getRange(2, 6, dataRowCount, 1).getValues();
  identityRows.forEach(function(identity, index) {
    const key = sharedTrackRevisionKey_(String(identity[0] || '').trim(), String(identity[1] || '').trim());
    if (!selectedKeys[key]) return;
    if (!groups[key]) groups[key] = [];
    groups[key].push({
      rowNumber: index + 2,
      identity: identity.slice(),
      pointCount: pointCountRows[index][0]
    });
  });
  return groups;
}

function readSharedTrackSegmentRows_(sheet, indexedRows) {
  const rows = [];
  const source = Array.isArray(indexedRows) ? indexedRows : [];
  for (var index = 0; index < source.length;) {
    const runStart = index;
    while (index + 1 < source.length
        && source[index + 1].rowNumber === source[index].rowNumber + 1) {
      index += 1;
    }
    const runLength = index - runStart + 1;
    const jsonValues = sheet.getRange(source[runStart].rowNumber, 5, runLength, 1).getValues();
    for (var offset = 0; offset < runLength; offset += 1) {
      const indexed = source[runStart + offset];
      rows.push(indexed.identity.concat([jsonValues[offset][0], indexed.pointCount]));
    }
    index += 1;
  }
  return rows;
}

function getSharedTrackRouteMap_(prepared, metrics) {
  const result = Object.create(null);
  const entries = prepared && Array.isArray(prepared.entries) ? prepared.entries : [];
  if (entries.length === 0 || !prepared.segmentsSheet) {
    return { ok: true, routesByKey: result, coordinateCount: metrics.coordinateCount };
  }

  let segmentIndex;
  try {
    segmentIndex = prepareSharedTrackSegmentIndex_(prepared.segmentsSheet, entries);
  } catch (_trackError) {
    return { ok: true, routesByKey: result, coordinateCount: metrics.coordinateCount };
  }
  let coordinateCount = metrics.coordinateCount;
  for (var i = 0; i < entries.length; i += 1) {
    const entry = entries[i];
    const nextCoordinateCount = coordinateCount + entry.metadata.pointCount;
    const nextBudget = validateSharedPayloadBudget_(null, {
      pinCount: metrics.pinCount,
      routeCount: metrics.routeCount,
      coordinateCount: nextCoordinateCount
    });
    if (!nextBudget.ok) return { ok: false };
    try {
      const revisionKey = sharedTrackRevisionKey_(entry.metadata.trackId, entry.metadata.revisionId);
      const segmentRows = readSharedTrackSegmentRows_(prepared.segmentsSheet, segmentIndex[revisionKey]);
      const track = trackFromStoredRows_(entry.metadata, segmentRows);
      result[entry.key] = toSharedTrackRoute_(track, entry.type);
      coordinateCount = nextCoordinateCount;
    } catch (_segmentError) {
      // An incomplete selected track is omitted instead of leaking partial storage.
    }
  }
  return { ok: true, routesByKey: result, coordinateCount: coordinateCount };
}

function getSharedPinRouteMap_(routeGroups) {
  const pinRouteMap = Object.create(null);
  (Array.isArray(routeGroups) ? routeGroups : []).forEach(function(group) {
    const route = toSharedPinRoute_(group);
    pinRouteMap[shareRouteTargetKey_('pin-route', route.id)] = route;
  });
  return pinRouteMap;
}

function buildSharedTypedRoutes_(shareLink, pinRouteMap, trackRouteMap) {
  if (!shareLink || shareLink.routeTargetsState !== 'valid') return [];
  const selectedKeySet = Object.create(null);
  shareLink.routeTargets.forEach(function(target) {
    selectedKeySet[shareRouteTargetKey_(target.type, target.id)] = true;
  });
  const pinRoutes = Object.keys(pinRouteMap).filter(function(key) {
    return selectedKeySet[key] === true;
  }).map(function(key) { return pinRouteMap[key]; });
  const trackRoutes = Object.keys(trackRouteMap).filter(function(key) {
    return selectedKeySet[key] === true;
  }).map(function(key) { return trackRouteMap[key]; });
  return pinRoutes.concat(trackRoutes);
}

function sharedPinHasCoordinates_(pin) {
  return !!pin && pin.lat != null && pin.lng != null
    && Number.isFinite(Number(pin.lat)) && Number.isFinite(Number(pin.lng));
}

function buildSharedViewDataForLink_(shareLink) {
  var allRouteGroups = getRouteGroups();
  var pins = getSharedPinsForShareLink_(shareLink, allRouteGroups);
  var coordinateCount = pins.reduce(function(count, pin) {
    return count + (sharedPinHasCoordinates_(pin) ? 1 : 0);
  }, 0);
  var metrics = { pinCount: pins.length, routeCount: 0, coordinateCount: coordinateCount };
  if (!validateSharedPayloadBudget_(null, metrics).ok) return sharedPayloadTooLargeReadResult_();

  var routeGroups = filterSharedRouteGroupsForShareLink_(getSharedRouteGroups_(pins, allRouteGroups), shareLink);
  var pinRouteMap = getSharedPinRouteMap_(routeGroups);
  var preparedTracks = shareLink && shareLink.routeTargetsState === 'valid'
    ? prepareSharedTrackRoutes_(shareLink.routeTargets)
    : { entries: [], segmentsSheet: null };
  metrics.routeCount = Object.keys(pinRouteMap).length + preparedTracks.entries.length;
  if (!validateSharedPayloadBudget_(null, metrics).ok) return sharedPayloadTooLargeReadResult_();

  var trackResult = getSharedTrackRouteMap_(preparedTracks, metrics);
  if (!trackResult.ok) return sharedPayloadTooLargeReadResult_();
  metrics.coordinateCount = trackResult.coordinateCount;
  var routes = buildSharedTypedRoutes_(shareLink, pinRouteMap, trackResult.routesByKey);
  metrics.routeCount = routes.length;

  var noRoutes = shareLink.routeTargetsState !== 'valid' || shareLink.routeTargets.length === 0;
  var allowedPinRouteIds = getSharePinRouteIds_(shareLink);
  var dto = {
    ok: true,
    noRoutes: noRoutes,
    shareLink: {
      label: shareLink.label,
      token: shareLink.token,
      tags: shareLink.tags,
      tagMode: shareLink.tagMode,
      colors: shareLink.colors.slice(),
      routeIds: allowedPinRouteIds.length ? allowedPinRouteIds.slice() : [SHARE_ROUTE_NONE_SENTINEL],
      routeTargets: shareLink.routeTargetsState === 'valid' ? shareLink.routeTargets.slice() : null
    },
    allowedTags: shareLink.tags.slice(),
    allowedColors: shareLink.colors.slice(),
    allowedRouteIds: allowedPinRouteIds,
    pins: pins,
    routeGroups: routeGroups,
    routes: routes
  };
  if (!validateSharedPayloadBudget_(dto, metrics).ok) return sharedPayloadTooLargeReadResult_();
  return dto;
}

function resolveSharedProjection_(shareToken) {
  var shareLink = getShareLinkByToken_(shareToken);
  if (!shareLink) {
    return { ok: false, result: { ok: false, error: 'invalid_share_link' } };
  }
  if (!shareLink.enabled || shareLink.revokedAt) {
    return { ok: false, result: { ok: false, error: 'revoked_share_link' } };
  }
  var data = buildSharedViewDataForLink_(shareLink);
  if (!data || data.ok !== true) {
    return { ok: false, result: data || { ok: false, error: 'invalid_share_link' } };
  }
  var pinIds = new Set();
  data.pins.forEach(function(pin) {
    var pinId = String(pin && pin.id || '').trim();
    if (pinId) pinIds.add(pinId);
  });
  return { ok: true, data: data, pinIds: pinIds };
}

function createSafeSharedAudioError_() {
  return importItemError_(
    'SHARED_PIN_AUDIO_UNAVAILABLE',
    'shared pin audio is unavailable.',
    false
  );
}

function getSharedPinAudioData(payload) {
  try {
    if (!payload || typeof payload !== 'object') throw new Error('invalid payload');
    var projection = resolveSharedProjection_(payload.shareToken);
    if (!projection.ok) throw new Error('invalid projection');
    var pinId = normalizeImportIdentifier_(
      payload.pinId,
      'pinId',
      IMPORT_ITEM_ID_MAX_LENGTH
    );
    if (!projection.pinIds.has(pinId)) throw new Error('pin is outside projection');
    var sharedPin = projection.data.pins.find(function(pin) {
      return String(pin && pin.id || '') === pinId;
    });
    if (!sharedPin || sharedPin.hasAudio !== true) throw new Error('pin audio is unavailable');
    return pinAudioDataFromBlob_(readPinAudioBlobByPinId_(pinId));
  } catch (_error) {
    throw createSafeSharedAudioError_();
  }
}

function getSharedViewData(token) {
  var projection = resolveSharedProjection_(token);
  if (!projection.ok) return projection.result;
  const journey = readJourney_('', { shareToken: token });
  if (journey) projection.data.journey = journey;
  return projection.data;
}
