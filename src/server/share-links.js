function ensureShareLinksSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(SHARE_LINKS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHARE_LINKS_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, SHARE_LINKS_HEADERS.length).setValues([SHARE_LINKS_HEADERS]);
  } else {
    const columnCount = Math.max(
      SHARE_LINKS_LEGACY_HEADERS.length,
      typeof sheet.getLastColumn === 'function' ? sheet.getLastColumn() : SHARE_LINKS_LEGACY_HEADERS.length
    );
    const headerValues = sheet.getRange(1, 1, 1, columnCount).getValues()[0];
    SHARE_LINKS_LEGACY_HEADERS.forEach(function(header, index) {
      if (headerValues[index] === '' || headerValues[index] == null) {
        sheet.getRange(1, index + 1).setValue(header);
        headerValues[index] = header;
      }
    });
    if (headerValues.indexOf(SHARE_ROUTE_TARGETS_HEADER) === -1) {
      const targetColumn = columnCount + 1;
      sheet.getRange(1, targetColumn).setValue(SHARE_ROUTE_TARGETS_HEADER);
    }
  }
  const styleColumnCount = Math.max(
    SHARE_LINKS_HEADERS.length,
    typeof sheet.getLastColumn === 'function' ? sheet.getLastColumn() : SHARE_LINKS_HEADERS.length
  );
  sheet.getRange(1, 1, 1, styleColumnCount)
    .setBackground('#1565c0')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  if (typeof sheet.setFrozenRows === 'function') sheet.setFrozenRows(1);
  return sheet;
}

function ensureHeaderSheet_(spreadsheet, sheetName, headers) {
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1565c0')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else {
    const headerValues = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    headers.forEach(function(header, index) {
      if (headerValues[index] === '' || headerValues[index] == null) {
        sheet.getRange(1, index + 1).setValue(header);
      }
    });
  }
  return sheet;
}

function normalizeShareLinkLabel_(value) {
  var label = String(value || '').trim();
  return label || DEFAULT_SHARE_LINK_LABEL;
}

function normalizeShareToken_(value) {
  if (value && typeof value === 'object' && value.token != null) {
    value = value.token;
  }
  return String(value || '').trim();
}

function normalizeShareColors_(values) {
  if (!Array.isArray(values)) return [];
  var seen = {};
  var result = [];
  values.forEach(function(value) {
    var color = String(value || '').trim();
    if (!SAFE_COLOR_RE.test(color)) return;
    color = color.toLowerCase();
    var key = color.toLowerCase();
    if (seen[key]) return;
    seen[key] = true;
    result.push(color);
  });
  return result;
}

function serializeShareColors_(values) {
  return normalizeShareColors_(values).join('|');
}

function deserializeShareColors_(value) {
  return normalizeShareColors_(String(value || '').split('|'));
}

function normalizeShareRouteIdsWithSet_(values) {
  if (!Array.isArray(values)) return [];
  for (var i = 0; i < values.length; i += 1) {
    if (isShareRouteNoneSentinel_(values[i])) return [SHARE_ROUTE_NONE_SENTINEL];
  }
  var seen = {};
  var result = [];
  values.forEach(function(value) {
    var routeId = normalizeRouteId_(value);
    if (!routeId || seen[routeId]) return;
    seen[routeId] = true;
    result.push(routeId);
  });
  return result;
}

function isShareRouteNoneSentinel_(value) {
  return String(value || '').trim() === SHARE_ROUTE_NONE_SENTINEL;
}

function isShareRouteSelectionNone_(routeIds) {
  return Array.isArray(routeIds) && routeIds.length === 1 && isShareRouteNoneSentinel_(routeIds[0]);
}

function deserializeShareRouteIds_(value) {
  return normalizeShareRouteIdsWithSet_(String(value || '').split('|'));
}

function isShareLinkEnabled_(value) {
  if (value === '' || value == null) return true;
  if (value === false) return false;
  return String(value).trim().toLowerCase() === 'true';
}

function shareLinksHeaderIndexMap_(headerRow) {
  const map = {};
  (Array.isArray(headerRow) ? headerRow : []).forEach(function(header, index) {
    const name = String(header || '').trim();
    if (name && map[name] == null) map[name] = index;
  });
  SHARE_LINKS_LEGACY_HEADERS.forEach(function(header, index) {
    if (map[header] == null) map[header] = index;
  });
  return map;
}

function shareRowValue_(row, headerMap, name) {
  const index = headerMap && headerMap[name];
  return index == null ? '' : row[index];
}

function normalizeShareRouteTargetId_(value) {
  const id = String(value == null ? '' : value).trim();
  if (!id || id.length > TRACK_ID_MAX_LENGTH || /[\u0000-\u001f\u007f]/.test(id)
      || /^[=+\-@]/.test(id)) return '';
  return id;
}

function shareRouteTargetKey_(type, id) {
  return String(type || '') + '\0' + String(id || '');
}

function normalizeShareRouteTargetsWithSet_(values, allowedKeySet) {
  if (!Array.isArray(values)) return null;
  const seen = {};
  const targets = [];
  for (const value of values) {
    if (!value || typeof value.type !== 'string' || typeof value.id !== 'string') return null;
    const type = value.type.trim();
    const id = normalizeShareRouteTargetId_(value.id);
    if (SHARE_ROUTE_TARGET_TYPES[type] !== true || !id) return null;
    const key = shareRouteTargetKey_(type, id);
    if (allowedKeySet && !allowedKeySet[key]) return null;
    if (seen[key]) continue;
    seen[key] = true;
    targets.push({ type: type, id: id });
  }
  return targets;
}

function getExistingShareRouteTargetKeySet_() {
  const allowed = {};
  try {
    getRouteGroups().forEach(function(group) {
      const id = normalizeShareRouteTargetId_(group && (group.routeId || group.id));
      if (id) allowed[shareRouteTargetKey_('pin-route', id)] = true;
    });
  } catch (_routeError) {
    // A missing route sheet must not broaden the selection.
  }
  try {
    const sheets = openValidatedTrackSheets_();
    readTrackMetadataEntries_(sheets.tracksSheet).forEach(function(entry) {
      try {
        const metadata = trackMetadataFromRow_(entry.row, entry.rowNumber);
        const type = metadata.sourceType === 'gpx' ? 'gpx-route'
          : (metadata.sourceType === 'geojson' ? 'geojson-route' : '');
        if (type) allowed[shareRouteTargetKey_(type, metadata.trackId)] = true;
      } catch (_metadataError) {
        // Corrupted tracks are never selectable for sharing.
      }
    });
  } catch (_trackError) {
    // Track storage is optional for legacy installations.
  }
  return allowed;
}

function normalizeShareRouteTargets_(values) {
  const allowed = Array.isArray(values) && values.length ? getExistingShareRouteTargetKeySet_() : null;
  return normalizeShareRouteTargetsWithSet_(values, allowed);
}

function parseShareRouteTargetsJson_(value) {
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return { state: 'invalid', targets: [] };
  try {
    const parsed = JSON.parse(raw);
    const targets = parsed && parsed.v === 1 && normalizeShareRouteTargetsWithSet_(parsed.targets, null);
    const selection = targets ? { state: 'valid', targets: targets } : { state: 'invalid', targets: [] };
    if (parsed && parsed.journey !== undefined) selection.journey = parsed.journey;
    return selection;
  } catch (_error) {
    return { state: 'invalid', targets: [] };
  }
}

function shareRowToLink_(row, headerMap, targetSelection) {
  headerMap = headerMap || shareLinksHeaderIndexMap_(SHARE_LINKS_HEADERS);
  targetSelection = targetSelection || parseShareRouteTargetsJson_(shareRowValue_(row, headerMap, SHARE_ROUTE_TARGETS_HEADER));
  const tags = shareRowValue_(row, headerMap, 'tags');
  return {
    createdAt: shareRowValue_(row, headerMap, 'createdAt') ? String(shareRowValue_(row, headerMap, 'createdAt')) : '',
    label: normalizeShareLinkLabel_(shareRowValue_(row, headerMap, 'label')),
    token: shareRowValue_(row, headerMap, 'token') ? String(shareRowValue_(row, headerMap, 'token')) : '',
    // A numeric zero must never mean "no tag filter".
    tags: PinData.deserializeTags(tags === 0 ? '0' : tags),
    tagMode: String(shareRowValue_(row, headerMap, 'tagMode') || 'or') === 'and' ? 'and' : 'or',
    enabled: isShareLinkEnabled_(shareRowValue_(row, headerMap, 'enabled')),
    revokedAt: shareRowValue_(row, headerMap, 'revokedAt') ? String(shareRowValue_(row, headerMap, 'revokedAt')) : '',
    colors: deserializeShareColors_(shareRowValue_(row, headerMap, 'colors') || ''),
    routeIds: deserializeShareRouteIds_(shareRowValue_(row, headerMap, 'routeIds') || ''),
    routeTargetsState: targetSelection.state,
    routeTargets: targetSelection.targets
  };
}

// Check a journey link before projecting even its pins. A lost leading zero
// could otherwise select a different set of pins, including photos and audio.
function shareRowAccess_(row, index) {
  const selection = parseShareRouteTargetsJson_(shareRowValue_(row, index, SHARE_ROUTE_TARGETS_HEADER));
  const grant = selection.journey;
  const tags = row[index.tags];
  // Without an issued scope even 2026 could have been "02026". Never guess.
  if (grant === undefined && typeof tags !== 'string') return null;
  const link = shareRowToLink_(row, index, selection);
  if (grant === undefined) return { link };
  const tagText = Number.isSafeInteger(tags) && tags >= 0 && !Object.is(tags, -0) ? String(tags) : tags;
  if (!grant || selection.state !== 'valid'
      || grant.scope !== journeyGrantHash_(link, grant.id, grant.revision)
      || tagText !== PinData.serializeTags(link.tags)
      || row[index.tagMode] !== link.tagMode || row[index.colors] !== serializeShareColors_(link.colors)
      || row[index.routeIds] !== link.routeIds.join('|')) return null;
  return { link, grant };
}
