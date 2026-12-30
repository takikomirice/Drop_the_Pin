function normalizeRouteId_(value) {
  return String(value || '').trim();
}

function logRouteNormalize_(reason, routeId) {
  const suffix = routeId ? ' for routeId=' + routeId : '';
  Logger.log('route_normalize: ' + reason + suffix);
}

function normalizeRouteName_(value, routeId) {
  const trimmed = String(value || '').trim();
  if (!trimmed) return { ok: false, error: 'route_name_required' };
  if (trimmed.length > 100) {
    logRouteNormalize_('name truncated to 100 chars', routeId);
    return { ok: true, value: trimmed.slice(0, 100) };
  }
  return { ok: true, value: trimmed };
}

function normalizeRouteColor_(value, routeId) {
  const color = String(value || '').trim();
  if (SAFE_COLOR_RE.test(color)) return color.toLowerCase();
  logRouteNormalize_('color "' + color + '" -> ' + DEFAULT_ROUTE_COLOR, routeId);
  return DEFAULT_ROUTE_COLOR;
}

function normalizeRouteMode_(value, routeId) {
  const mode = String(value || 'straight').trim();
  if (mode === 'straight' || mode === 'road') return mode;
  logRouteNormalize_('routeMode "' + mode + '" -> straight', routeId);
  return 'straight';
}

function normalizeRouteLineStyle_(value, routeId) {
  const style = String(value || '').trim().toLowerCase();
  if (ROUTE_LINE_STYLES[style]) return style;
  if (style) logRouteNormalize_('lineStyle "' + style + '" -> solid', routeId);
  return 'solid';
}

function normalizeRouteClosed_(value) {
  return value === true || String(value || '').trim().toLowerCase() === 'true';
}

function normalizeRouteDisplayEnabled_(value) {
  if (value === '' || value == null) return true;
  if (value === false) return false;
  return String(value).trim().toLowerCase() !== 'false';
}

function normalizeRoutePinId_(value) {
  const id = String(value || '').trim();
  return id || null;
}

function routeRowToGroup_(row, pinIds, hasProfile) {
  const routeId = normalizeRouteId_(row[0]);
  const closed = normalizeRouteClosed_(row[4]);
  const orderIndex = Number(row[9]);
  return {
    id: routeId,
    routeId: routeId,
    name: String(row[1] || ''),
    color: normalizeRouteColor_(row[2], routeId),
    routeMode: normalizeRouteMode_(row[3], routeId),
    ...(hasProfile && row[14] !== '' && row[14] != null ? { profile: String(row[14]) } : {}),
    closed: closed,
    startPinId: normalizeRoutePinId_(row[5]),
    endPinId: closed ? null : normalizeRoutePinId_(row[6]),
    createdAt: row[7] ? String(row[7]) : '',
    updatedAt: row[8] ? String(row[8]) : '',
    orderIndex: Number.isFinite(orderIndex) ? orderIndex : 0,
    visible: normalizeRouteDisplayEnabled_(row[10]),
    showNumbers: normalizeRouteDisplayEnabled_(row[11]),
    showLine: normalizeRouteDisplayEnabled_(row[12]),
    lineStyle: normalizeRouteLineStyle_(row[13], routeId),
    pinIds: Array.isArray(pinIds) ? pinIds.slice() : []
  };
}

function readRoutePinIdsByRoute_() {
  const sheet = openRoutePinsSheet_();
  if (sheet.getLastRow() < 2) return {};

  const rows = sheet.getDataRange().getValues().slice(1);
  const byRoute = {};
  rows.forEach(function(row, index) {
    const routeId = normalizeRouteId_(row[0]);
    const pinId = normalizeRoutePinId_(row[1]);
    if (!routeId || !pinId) return;
    const pinOrder = Number(row[2]);
    if (!byRoute[routeId]) byRoute[routeId] = [];
    byRoute[routeId].push({
      pinId: pinId,
      pinOrder: Number.isFinite(pinOrder) ? pinOrder : index
    });
  });
  Object.keys(byRoute).forEach(function(routeId) {
    byRoute[routeId].sort(function(a, b) {
      return a.pinOrder - b.pinOrder;
    });
    byRoute[routeId] = byRoute[routeId].map(function(item) {
      return item.pinId;
    });
  });
  return byRoute;
}

function readRouteRows_() {
  const sheet = openRoutesSheet_();
  if (sheet.getLastRow() < 2) return [];

  const pinIdsByRoute = readRoutePinIdsByRoute_();
  const rows = sheet.getDataRange().getValues();
  return rows.slice(1).map(function(row, index) {
    const routeId = normalizeRouteId_(row[0]);
    return {
      rowNumber: index + 2,
      row: row,
      group: routeRowToGroup_(row, pinIdsByRoute[routeId] || [], rows[0][14] === 'profile')
    };
  }).filter(function(entry) {
    return entry.group.routeId;
  });
}

function findRouteRow_(routeId) {
  const normalizedRouteId = normalizeRouteId_(routeId);
  const rows = readRouteRows_();
  for (var i = 0; i < rows.length; i += 1) {
    if (rows[i].group.routeId === normalizedRouteId) return rows[i];
  }
  return null;
}

function findRouteSheetRow_(routeId) {
  const normalizedRouteId = normalizeRouteId_(routeId);
  if (!normalizedRouteId) return null;
  const sheet = openRoutesSheet_();
  const rows = readFixedWidthDataRows_(sheet, ROUTES_HEADERS.length);
  for (var i = 0; i < rows.length; i += 1) {
    if (normalizeRouteId_(rows[i][0]) === normalizedRouteId) {
      return { rowNumber: i + 2, row: rows[i] };
    }
  }
  return null;
}

function getRouteGroups() {
  const startedAt = startupTimingNow_();
  try {
    const response = readRouteRows_().map(function(entry, index) {
      const group = entry.group;
      group.orderIndex = Number.isFinite(Number(entry.row[9])) ? Number(entry.row[9]) : index;
      return group;
    }).sort(function(a, b) {
      return a.orderIndex - b.orderIndex;
    });
    logStartupGasStage_('getRouteGroups', 'total', 'success', startedAt);
    return response;
  } catch (caught) {
    logStartupGasStage_('getRouteGroups', 'total', 'failure', startedAt);
    throw caught;
  }
}

function routeGroupToRow_(group) {
  return [
    group.routeId,
    group.name,
    group.color,
    group.routeMode,
    group.closed,
    group.startPinId || '',
    group.closed ? '' : (group.endPinId || ''),
    group.createdAt,
    group.updatedAt,
    group.orderIndex,
    group.visible !== false,
    group.showNumbers !== false,
    group.showLine !== false,
    normalizeRouteLineStyle_(group.lineStyle, group.routeId)
  ];
}

function saveRouteGroup(payload) {
  requireAction_('map.manage', payload);
  const data = payload || {};
  const requestedRouteId = normalizeRouteId_(data.routeId || data.id);
  if (data.routeId !== undefined && data.routeId !== null && !requestedRouteId) {
    return { ok: false, error: 'missing_route_id' };
  }

  const routeId = requestedRouteId || Utilities.getUuid();
  const nameResult = normalizeRouteName_(data.name, routeId);
  if (!nameResult.ok) return { ok: false, error: nameResult.error };
  const closed = normalizeRouteClosed_(data.closed);
  const rawStartPinId = normalizeRoutePinId_(data.startPinId);
  const rawEndPinId = normalizeRoutePinId_(data.endPinId);
  if (closed && rawEndPinId) {
    logRouteNormalize_('closed route endPinId cleared', routeId);
  }
  const endPinId = closed ? null : rawEndPinId;
  const orderIndex = Number(data.orderIndex);

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const existing = requestedRouteId ? findRouteRow_(routeId) : null;

    const existingPinIds = existing ? existing.group.pinIds : [];
    const pinIdSet = {};
    existingPinIds.forEach(function(pinId) { pinIdSet[pinId] = true; });
    if (rawStartPinId && !pinIdSet[rawStartPinId]) {
      return { ok: false, error: 'invalid_start_pin', pinId: rawStartPinId };
    }
    if (endPinId && !pinIdSet[endPinId]) {
      return { ok: false, error: 'invalid_end_pin', pinId: endPinId };
    }

    const sheet = openRoutesSheet_();
    const now = currentUpdatedAt_();
    const existingOrderIndex = existing ? Number(existing.row[9]) : NaN;
    const group = {
      routeId: routeId,
      name: nameResult.value,
      color: normalizeRouteColor_(data.color, routeId),
      routeMode: normalizeRouteMode_(data.routeMode, routeId),
      closed: closed,
      startPinId: rawStartPinId,
      endPinId: endPinId,
      createdAt: existing ? String(existing.row[7] || now) : now,
      updatedAt: now,
      orderIndex: Number.isFinite(orderIndex)
        ? orderIndex
        : (Number.isFinite(existingOrderIndex) ? existingOrderIndex : readRouteRows_().length),
      visible: normalizeRouteDisplayEnabled_(data.visible),
      showNumbers: normalizeRouteDisplayEnabled_(data.showNumbers),
      showLine: normalizeRouteDisplayEnabled_(data.showLine),
      lineStyle: normalizeRouteLineStyle_(data.lineStyle, routeId)
    };

    const profile = data.profile === undefined ? existing && existing.group.profile : data.profile;
    const values = routeGroupToRow_(group);
    if (profile != null) {
      if (!['driving', 'walking', 'cycling'].includes(profile)
          || (group.routeMode === 'road' && profile !== 'driving')) {
        return { ok: false, error: 'invalid_profile' };
      }
      if (sheet.getMaxColumns && sheet.getMaxColumns() < 15) sheet.insertColumnAfter(14);
      const header = sheet.getRange(1, 15);
      const key = header.getValues()[0][0];
      if (!key && sheet.getLastColumn() < 15) {
        header.setValue('profile');
        header.setNote(translate_('server.journey.profile', {}, sheetLanguage_()));
      } else if (key !== 'profile') return { ok: false, error: 'profile_column_in_use' };
      values.push(profile);
    } else if (existing && existing.group.profile) return { ok: false, error: 'invalid_profile' };
    if (existing) sheet.getRange(existing.rowNumber, 1, 1, values.length).setValues([values]);
    else sheet.appendRow(values);

    const saved = routeRowToGroup_(values, existingPinIds, true);
    return { ok: true, routeGroup: saved };
  });
}

function validateRoutePinIds_(pinIds) {
  if (!Array.isArray(pinIds)) return { ok: false, error: 'pin_ids_invalid' };
  if (pinIds.length > MAX_ROUTE_PINS) return { ok: false, error: 'too_many_pins' };

  const sheet = openMapInfoSheet_();
  const pinsById = Object.create(null);
  if (sheet.getLastRow() >= 2) {
    PinData.rowsToPins(sheet.getDataRange().getValues()).forEach(function(pin) {
      if (pin.id) pinsById[String(pin.id)] = pin;
    });
  }
  const seen = Object.create(null);
  const normalizedPinIds = [];
  for (var i = 0; i < pinIds.length; i += 1) {
    const pinId = normalizeRoutePinId_(pinIds[i]);
    if (!pinId || !Object.prototype.hasOwnProperty.call(pinsById, pinId)) {
      return { ok: false, error: 'pin_not_found', pinId: pinId || '' };
    }
    if (seen[pinId]) {
      return { ok: false, error: 'pin_ids_duplicated', pinId: pinId };
    }
    const pin = pinsById[pinId];
    const lat = pin && pin.lat;
    const lng = pin && pin.lng;
    if (lat == null || lng == null
        || typeof lat !== 'number' || !Number.isFinite(lat) || lat < -90 || lat > 90
        || typeof lng !== 'number' || !Number.isFinite(lng) || lng < -180 || lng > 180) {
      return { ok: false, error: 'pin_unplaced', pinId: pinId };
    }
    seen[pinId] = true;
    normalizedPinIds.push(pinId);
  }
  return { ok: true, pinIds: normalizedPinIds };
}

function setRoutePins(data) {
  requireAction_('map.manage', data);
  const routeId = normalizeRouteId_(data && data.routeId);
  if (!routeId) return { ok: false, error: 'missing_route_id' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    if (!findRouteSheetRow_(routeId)) return { ok: false, error: 'route_not_found' };

    const validation = validateRoutePinIds_(data && data.pinIds);
    if (!validation.ok) return validation;

    const sheet = openRoutePinsSheet_();
    const snapshot = readFormulaPreservingDataRows_(sheet, ROUTE_PINS_HEADERS.length);
    const keptRows = snapshot.outputRows.filter(function(_row, index) {
      const row = snapshot.values[index];
      return normalizeRouteId_(row[0]) !== routeId;
    });
    const now = currentUpdatedAt_();
    const replacementRows = validation.pinIds.map(function(pinId, index) {
      return [routeId, pinId, index, now, now];
    });
    rewriteFixedWidthDataRows_(
      sheet,
      ROUTE_PINS_HEADERS.length,
      snapshot.values.length,
      keptRows.concat(replacementRows)
    );
    return { ok: true, routeId: routeId, pinIds: validation.pinIds };
  });
}

function deleteRoutePinsForRoute_(routeId) {
  const normalizedRouteId = normalizeRouteId_(routeId);
  if (!normalizedRouteId) return [];

  const sheet = openRoutePinsSheet_();
  const result = filterAndRewriteFixedWidthDataRows_(
    sheet,
    ROUTE_PINS_HEADERS.length,
    function(row) { return normalizeRouteId_(row[0]) === normalizedRouteId; }
  );
  return result.removedRows.length > 0 ? [normalizedRouteId] : [];
}

function prepareRoutePinDeletionForPinIdSet_(pinIdSet) {
  const affectedRouteIds = Object.create(null);
  const sheet = openRoutePinsSheet_();
  const snapshot = readFormulaPreservingDataRows_(sheet, ROUTE_PINS_HEADERS.length);
  const keptRows = [];
  let removedCount = 0;
  snapshot.values.forEach(function(row, index) {
    const routeId = normalizeRouteId_(row[0]);
    const pinId = normalizeRoutePinId_(row[1]);
    if (pinId && pinIdSet[pinId]) {
      removedCount += 1;
      if (routeId) affectedRouteIds[routeId] = true;
    } else {
      keptRows.push(snapshot.outputRows[index]);
    }
  });
  return {
    sheet: sheet,
    previousRowCount: snapshot.values.length,
    keptRows: keptRows,
    removedCount: removedCount,
    affectedRouteIds: Object.keys(affectedRouteIds)
  };
}

function commitPreparedRoutePinDeletion_(prepared) {
  if (!prepared || prepared.removedCount === 0) return;
  rewriteFixedWidthDataRows_(
    prepared.sheet,
    ROUTE_PINS_HEADERS.length,
    prepared.previousRowCount,
    prepared.keptRows
  );
}

function deletePinRelationsAndCaches_(pinIds) {
  if (!Array.isArray(pinIds) || pinIds.length === 0) return [];
  const pinIdSet = Object.create(null);
  pinIds.forEach(function(pinId) {
    const normalizedPinId = normalizeRoutePinId_(pinId);
    if (normalizedPinId) pinIdSet[normalizedPinId] = true;
  });
  if (Object.keys(pinIdSet).length === 0) return [];

  const prepared = prepareRoutePinDeletionForPinIdSet_(pinIdSet);
  // Old clients can request cleanup of arbitrary missing IDs without a
  // deletion receipt. Keep endpoint changes limited to verified member work.
  const routes = pinOperation_?.locked ? openRoutesSheet_() : null;
  const endpoints = [];
  const affected = new Set(prepared.affectedRouteIds);
  if (routes) readFixedWidthDataRows_(routes, ROUTES_HEADERS.length).forEach(function(row, index) {
    for (const column of [5, 6]) {
      const id = normalizeRoutePinId_(row[column]);
      if (!id || !pinIdSet[id]) continue;
      endpoints.push({ row: index + 2, column: column + 1 });
      const routeId = normalizeRouteId_(row[0]);
      if (routeId) affected.add(routeId);
    }
  });
  prepared.affectedRouteIds = Array.from(affected);
  // Clear caches while both endpoint-only and membership references are still discoverable.
  invalidateRouteCacheForRoutes_(prepared.affectedRouteIds);
  if (pinOperation_?.locked && affected.size && readFixedWidthDataRows_(openRouteCacheSheet_(), ROUTE_CACHE_HEADERS.length)
      .some(row => affected.has(normalizeRouteId_(row[1])))) throw new Error('PIN_DELETE_CONFLICT');
  for (const cell of endpoints) {
    const range = routes.getRange(cell.row, cell.column);
    range.setValue('');
    if (range.getValue() !== '') throw new Error('PIN_DELETE_CONFLICT');
  }
  commitPreparedRoutePinDeletion_(prepared);
  if (pinOperation_?.locked && prepared.removedCount && readFixedWidthDataRows_(prepared.sheet, ROUTE_PINS_HEADERS.length)
      .some(row => row[1] && pinIdSet[normalizeRoutePinId_(row[1])])) throw new Error('PIN_DELETE_CONFLICT');
  return prepared.affectedRouteIds;
}

function findRouteIdsByPinIds_(pinIds) {
  if (!Array.isArray(pinIds) || pinIds.length === 0) return [];

  const pinIdSet = Object.create(null);
  pinIds.forEach(function(pinId) {
    const normalizedPinId = normalizeRoutePinId_(pinId);
    if (normalizedPinId) pinIdSet[normalizedPinId] = true;
  });
  if (Object.keys(pinIdSet).length === 0) return [];

  const sheet = openRoutePinsSheet_();
  if (sheet.getLastRow() < 2) return [];

  const routeIds = Object.create(null);
  const rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i += 1) {
    const pinId = normalizeRoutePinId_(rows[i][1]);
    const routeId = normalizeRouteId_(rows[i][0]);
    if (pinId && pinIdSet[pinId] && routeId) {
      routeIds[routeId] = true;
    }
  }
  return Object.keys(routeIds);
}

function normalizeRouteCacheKey_(value) {
  return String(value || '').trim();
}

function normalizeRouteCacheProvider_(value) {
  return String(value || '').trim() || 'unknown';
}

function normalizeRouteCacheCoords_(coords) {
  if (!Array.isArray(coords) || !coords.every(pair => Array.isArray(pair) && pair.length === 2
      && Number.isFinite(pair[0]) && Math.abs(pair[0]) <= 90
      && Number.isFinite(pair[1]) && Math.abs(pair[1]) <= 180)) return [];
  return coords;
}

function routeCacheRowToEntry_(row) {
  if (!row || row[3] !== SHARED_ROAD_ROUTE_CACHE_PROVIDER
      || (row[5] !== '' && row[5] != null && parseRouteCacheTimestamp_(row[5]) <= Date.now())) return null;
  let coords;
  try {
    coords = JSON.parse(String(row[2] || '[]'));
  } catch (_error) {
    return null;
  }
  const normalizedCoords = normalizeRouteCacheCoords_(coords);
  if (normalizedCoords.length < 2) return null;
  return {
    cacheKey: normalizeRouteCacheKey_(row[0]),
    routeId: normalizeRouteId_(row[1]),
    coords: normalizedCoords,
    provider: normalizeRouteCacheProvider_(row[3]),
    createdAt: row[4] ? String(row[4]) : ''
  };
}

function getRouteCache(data) {
  const cacheKey = normalizeRouteCacheKey_(data && data.cacheKey);
  if (!cacheKey) return { ok: false, error: 'missing_cache_key' };

  const entry = readLatestRouteCacheEntryByCacheKey_(cacheKey, normalizeRouteId_(data.routeId));
  return entry ? Object.assign({ ok: true }, entry) : { ok: false, miss: true };
}

function putRouteCache(data) {
  requireAction_('map.manage', data);
  const cacheKey = normalizeRouteCacheKey_(data && data.cacheKey);
  const routeId = normalizeRouteId_(data && data.routeId);
  const provider = normalizeRouteCacheProvider_(data && data.provider);
  const coords = normalizeRouteCacheCoords_(data && data.coords);
  if (!cacheKey) return { ok: false, error: 'missing_cache_key' };
  if (!routeId) return { ok: false, error: 'missing_route_id' };
  if (coords.length < 2) return { ok: false, error: 'invalid_coords' };

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const group = findRouteRow_(routeId)?.group;
    if (provider !== SHARED_ROAD_ROUTE_CACHE_PROVIDER || !group
        || cacheKey !== buildSharedRoadRouteCacheKey_(group, indexSharedPinsById_(getMapPinsForShare_()), provider)) {
      return { ok: false, error: 'stale_route' };
    }
    const sheet = openRouteCacheSheet_();
    const createdAt = currentUpdatedAt_();
    const row = [cacheKey, routeId, JSON.stringify(coords), provider, createdAt, ''];
    const rows = sheet.getLastRow() > 0 ? sheet.getDataRange().getValues() : [];
    for (var i = 1; i < rows.length; i += 1) {
      if (normalizeRouteCacheKey_(rows[i][0]) === cacheKey && rows[i][1] === routeId) {
        sheet.getRange(i + 1, 1, 1, ROUTE_CACHE_HEADERS.length).setValues([row]);
        return { ok: true, cacheKey: cacheKey, routeId: routeId, provider: provider, createdAt: createdAt };
      }
    }
    sheet.appendRow(row);
    return { ok: true, cacheKey: cacheKey, routeId: routeId, provider: provider, createdAt: createdAt };
  });
}

function deleteRouteCacheRowsForRouteIds_(routeIds) {
  if (!Array.isArray(routeIds) || routeIds.length === 0) return 0;

  const routeIdSet = Object.create(null);
  routeIds.forEach(function(routeId) {
    const normalizedRouteId = normalizeRouteId_(routeId);
    if (normalizedRouteId) routeIdSet[normalizedRouteId] = true;
  });
  if (Object.keys(routeIdSet).length === 0) return 0;

  const sheet = openRouteCacheSheet_();
  const result = filterAndRewriteFixedWidthDataRows_(
    sheet,
    ROUTE_CACHE_HEADERS.length,
    function(row) { return Boolean(routeIdSet[normalizeRouteId_(row[1])]); }
  );
  return result.removedRows.length;
}

function invalidateRouteCacheForRoutes_(routeIds) {
  return deleteRouteCacheRowsForRouteIds_(routeIds);
}

function invalidateRouteCacheForPins_(pinIds) {
  return invalidateRouteCacheForRoutes_(findRouteIdsByPinIds_(pinIds));
}

function invalidateRouteCacheForPin(data) {
  requireAction_('map.manage', data);
  const pinId = normalizeRoutePinId_(data && data.pinId);
  if (!pinId) return { ok: false, error: 'missing_pin_id' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    return { ok: true, deleted: invalidateRouteCacheForPins_([pinId]) };
  });
}

function invalidateRouteCacheForRoute(data) {
  requireAction_('map.manage', data);
  const routeId = normalizeRouteId_(data && data.routeId);
  if (!routeId) return { ok: false, error: 'missing_route_id' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    return { ok: true, deleted: invalidateRouteCacheForRoutes_([routeId]) };
  });
}

function getRouteCacheSheetForRead_() {
  return getRequiredSheet_(ROUTE_CACHE_SHEET_NAME);
}

function parseRouteCacheTimestamp_(value) {
  if (value instanceof Date && Number.isFinite(value.getTime())) return value.getTime();
  const parsed = Date.parse(String(value || ''));
  return Number.isFinite(parsed) ? parsed : 0;
}

function readLatestRouteCacheEntryByCacheKey_(cacheKey, routeId) {
  const normalizedCacheKey = normalizeRouteCacheKey_(cacheKey);
  if (!normalizedCacheKey) return null;

  const sheet = getRouteCacheSheetForRead_();
  if (!sheet || sheet.getLastRow() < 2) return null;

  const rows = sheet.getDataRange().getValues();
  let latestRow = null;
  let latestTimestamp = -1;
  let latestIndex = -1;
  for (var i = 1; i < rows.length; i += 1) {
    if (normalizeRouteCacheKey_(rows[i][0]) !== normalizedCacheKey) continue;
    if (routeId && rows[i][1] !== routeId) continue;
    if (!routeId && latestRow && latestRow[1] !== rows[i][1]) return null;
    const timestamp = parseRouteCacheTimestamp_(rows[i][4]);
    if (!latestRow || timestamp > latestTimestamp || (timestamp === latestTimestamp && i > latestIndex)) {
      latestRow = rows[i];
      latestTimestamp = timestamp;
      latestIndex = i;
    }
  }
  return latestRow ? routeCacheRowToEntry_(latestRow) : null;
}

function logSharedRoadRouteCache_(routeId, group, expectedCacheKey, hit, reason) {
  if (typeof Logger === 'undefined' || !Logger.log) return;
  Logger.log('shared_road_route_cache:'
    + ' cache ' + (hit ? 'hit' : 'miss')
    + (reason ? ' miss reason=' + reason : ''));
}

function getSharedRoutePinIdsForDisplay_(group) {
  if (!group || !Array.isArray(group.pinIds)) return [];
  const basePinIds = group.pinIds.map(function(pinId) {
    return normalizeRoutePinId_(pinId);
  }).filter(Boolean);

  const seen = {};
  return basePinIds.filter(function(pinId) {
    if (seen[pinId]) return false;
    seen[pinId] = true;
    return true;
  });
}

function roundSharedRouteCacheCoord_(value) {
  const num = Number(value);
  if (!Number.isFinite(num)) return '';
  const rounded = Math.round(num * 100000) / 100000;
  return (Object.is(rounded, -0) ? 0 : rounded).toFixed(5);
}

function buildSharedRoadRouteCacheKey_(group, pinById, provider, legacy) {
  if (provider !== SHARED_ROAD_ROUTE_CACHE_PROVIDER || (group?.profile != null && group.profile !== 'driving')) return '';
  if (!group || group.routeMode !== 'road') return '';
  const entries = getSharedRoutePinIdsForDisplay_(group).map(function(pinId) {
    const pin = pinById[pinId];
    if (!pin) return null;
    const { lat, lng } = pin;
    if (!Number.isFinite(lat) || !Number.isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) return null;
    return { pinId: pinId, latLng: [lat, lng] };
  }).filter(Boolean);
  if (entries.length < 2 || entries.length !== getSharedRoutePinIdsForDisplay_(group).length
      || entries.length + Number(!!group.closed) > 25) return '';

  const waypointKey = entries.map(function(entry) {
    return encodeURIComponent(entry.pinId) + ':'
      + (legacy ? entry.latLng.map(roundSharedRouteCacheCoord_) : entry.latLng).join(',');
  }).join('>');
  return [
    legacy ? provider : provider + '|driving',
    'road',
    group.closed === true ? 'true' : 'false',
    waypointKey
  ].join('|');
}

function getSharedPinsForShareLink_(shareLink, routeGroups) {
  return getMapPinsForShare_().filter(function(pin) {
    return matchesTagFilter_(pin, shareLink.tags, shareLink.tagMode)
      && matchesColorFilter_(pin, shareLink.colors);
  }).map(function(pin) {
    return toSharedPin_(pin, shareLink.tags);
  });
}

function isShareRouteIdAllowed_(routeId, routeIds) {
  routeId = normalizeRouteId_(routeId);
  return !!routeId && Array.isArray(routeIds) && !isShareRouteSelectionNone_(routeIds)
    && routeIds.indexOf(routeId) !== -1;
}

function getSharePinRouteIds_(shareLink) {
  if (!shareLink || shareLink.routeTargetsState !== 'valid') return [];
  return shareLink.routeTargets.filter(function(target) {
    return target.type === 'pin-route';
  }).map(function(target) { return target.id; });
}

function isSharePinRouteAllowedForLink_(routeId, shareLink) {
  return isShareRouteIdAllowed_(routeId, getSharePinRouteIds_(shareLink));
}

function filterSharedRouteGroupsForShareLink_(routeGroups, shareLink) {
  const routeIds = getSharePinRouteIds_(shareLink);
  if (!routeIds.length) return [];
  return routeGroups.filter(function(group) {
    return isShareRouteIdAllowed_(group && (group.routeId || group.id), routeIds);
  });
}

function buildSharedAllowedPinIdSet_(pins) {
  const allowedPinIdSet = {};
  (Array.isArray(pins) ? pins : []).forEach(function(pin) {
    const pinId = normalizeRoutePinId_(pin && pin.id);
    if (pinId) allowedPinIdSet[pinId] = true;
  });
  return allowedPinIdSet;
}

function indexSharedPinsById_(pins) {
  const pinById = {};
  (Array.isArray(pins) ? pins : []).forEach(function(pin) {
    const pinId = normalizeRoutePinId_(pin && pin.id);
    if (pinId) pinById[pinId] = pin;
  });
  return pinById;
}

function isRouteClosedToAllowedPins_(group, allowedPinIdSet) {
  const pinIds = getSharedRoutePinIdsForDisplay_(group);
  if (pinIds.length < 2) return false;
  for (var i = 0; i < pinIds.length; i += 1) {
    if (!allowedPinIdSet[pinIds[i]]) return false;
  }
  return true;
}

function getSharedRoadRouteCache_(token, routeId) {
  const shareLink = getShareLinkByToken_(token);
  if (!shareLink) return { ok: false };
  if (!shareLink.enabled || shareLink.revokedAt) return { ok: false };

  routeId = normalizeRouteId_(routeId);
  if (!routeId) return { ok: false };
  if (!isShareRouteIdAllowed_(routeId, shareLink.routeIds)) return { ok: false };
  if (!isSharePinRouteAllowedForLink_(routeId, shareLink)) return { ok: false };
  function miss(reason, group, expectedCacheKey) {
    logSharedRoadRouteCache_(routeId, group, expectedCacheKey, false, reason);
    return { ok: false };
  }

  const allRouteGroups = getRouteGroups();
  const sharedPins = getSharedPinsForShareLink_(shareLink, allRouteGroups);
  const allowedPinIdSet = buildSharedAllowedPinIdSet_(sharedPins);
  let rawGroup = null;
  for (var rawIndex = 0; rawIndex < allRouteGroups.length; rawIndex += 1) {
    if (normalizeRouteId_(allRouteGroups[rawIndex].routeId) === routeId) {
      rawGroup = allRouteGroups[rawIndex];
      break;
    }
  }
  if (!rawGroup || !isRouteClosedToAllowedPins_(rawGroup, allowedPinIdSet)) return miss('no_group', rawGroup, '');

  const sharedRouteGroups = getSharedRouteGroups_(sharedPins, allRouteGroups);
  let group = null;
  for (var i = 0; i < sharedRouteGroups.length; i += 1) {
    if (normalizeRouteId_(sharedRouteGroups[i].routeId) === routeId) {
      group = sharedRouteGroups[i];
      break;
    }
  }
  if (!group) return miss('no_group', null, '');
  if (group.routeMode !== 'road') return miss('not_road', group, '');
  if (!isRouteClosedToAllowedPins_(group, allowedPinIdSet)) return miss('no_group', group, '');

  const pinById = indexSharedPinsById_(sharedPins);
  const expectedCacheKey = buildSharedRoadRouteCacheKey_(group, pinById, SHARED_ROAD_ROUTE_CACHE_PROVIDER);
  if (!expectedCacheKey) return miss('no_expected_key', group, expectedCacheKey);

  let entry = readLatestRouteCacheEntryByCacheKey_(expectedCacheKey, routeId);
  if (!entry && rawGroup.profile == null) {
    const legacy = buildSharedRoadRouteCacheKey_(group, pinById, SHARED_ROAD_ROUTE_CACHE_PROVIDER, true);
    entry = readLatestRouteCacheEntryByCacheKey_(legacy, routeId);
  }
  if (!entry) return miss('no_cache', group, expectedCacheKey);
  if (entry.routeId !== routeId) return miss('route_id_mismatch', group, expectedCacheKey);
  if (!Array.isArray(entry.coords) || entry.coords.length < 2) return miss('invalid_coords', group, expectedCacheKey);

  logSharedRoadRouteCache_(routeId, group, expectedCacheKey, true, '');
  return { ok: true, routeId: routeId, coords: entry.coords };
}

function getSharedRoadRouteCache(data) {
  if (!data || typeof data.token !== 'string' || !data.token.trim()
      || typeof data.routeId !== 'string') return { ok: false };
  try {
    return getSharedRoadRouteCache_(data.token, data.routeId);
  } catch (error) {
    if (typeof Logger !== 'undefined' && Logger.log) {
      Logger.log('shared_road_route_cache_failed: unavailable');
    }
    return { ok: false };
  }
}

function deleteRouteGroup(data) {
  requireAction_('map.manage', data);
  const routeId = typeof data.routeId === 'string' ? normalizeRouteId_(data.routeId) : '';
  if (!routeId) return { ok: false, error: 'missing_route_id' };

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openRoutesSheet_();
    const existing = findRouteSheetRow_(routeId);
    if (!existing) {
      invalidateRouteCacheForRoutes_([routeId]);
      deleteRoutePinsForRoute_(routeId);
      return { ok: false, error: 'route_not_found' };
    }

    sheet.deleteRow(existing.rowNumber);
    invalidateRouteCacheForRoutes_([routeId]);
    deleteRoutePinsForRoute_(routeId);
    return { ok: true };
  });
}

function updateRoutesOrder(data) {
  requireAction_('map.manage', data);
  if (!data || !Array.isArray(data.orderedIds)) {
    return { ok: false, error: 'ordered_ids_required' };
  }

  const seen = {};
  const orderedIds = [];
  for (var i = 0; i < data.orderedIds.length; i += 1) {
    const routeId = normalizeRouteId_(data.orderedIds[i]);
    if (!routeId) return { ok: false, error: 'missing_route_id' };
    if (seen[routeId]) return { ok: false, error: 'duplicate_route_id', routeId: routeId };
    seen[routeId] = true;
    orderedIds.push(routeId);
  }

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openRoutesSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      if (orderedIds.length > 0) {
        return { ok: false, error: 'route_not_found', routeId: orderedIds[0] };
      }
      return { ok: true, routeGroups: getRouteGroups() };
    }

    const routeValues = sheet.getRange(2, 1, lastRow - 1, ROUTES_HEADERS.length).getValues();
    const entries = [];
    const byId = {};
    routeValues.forEach(function(row, index) {
      const routeId = normalizeRouteId_(row[0]);
      if (!routeId) return;
      const entry = { routeId: routeId, rowOffset: index };
      entries.push(entry);
      byId[routeId] = entry;
    });
    for (var j = 0; j < orderedIds.length; j += 1) {
      if (!byId[orderedIds[j]]) {
        return { ok: false, error: 'route_not_found', routeId: orderedIds[j] };
      }
    }
    if (entries.length === 0) {
      return { ok: true, routeGroups: getRouteGroups() };
    }

    const orderedEntries = orderedIds.map(function(routeId) {
      return byId[routeId];
    });
    entries.forEach(function(entry) {
      if (!seen[entry.routeId]) orderedEntries.push(entry);
    });

    const orderRange = sheet.getRange(2, 10, lastRow - 1, 1);
    const orderValues = orderRange.getValues();
    const orderFormulas = orderRange.getFormulas();
    const output = orderValues.map(function(row, index) {
      return [orderFormulas[index][0] || row[0]];
    });
    orderedEntries.forEach(function(entry, index) {
      output[entry.rowOffset][0] = index;
    });
    orderRange.setValues(output);

    return { ok: true, routeGroups: getRouteGroups() };
  });
}
