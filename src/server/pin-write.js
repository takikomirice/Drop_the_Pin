// @dtp row
function findPinRowIndex_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow === 0) return -1;
  const ids = sheet.getRange(1, MAP_ID_INDEX + 1, lastRow, 1).getValues();
  const index = ids.findIndex(function(row, i) {
    return i > 0 && row[0] === id;
  });
  return index < 0 && ids[0][0] === id ? 0 : index;
}

function currentUpdatedAt_(previous) {
  const now = new Date();
  // Advance the version even for same-millisecond saves. Compare legacy rows as stored strings.
  const prior = typeof previous === 'string' && /^\d{4}-\d\d-\d\dT/.test(previous)
    ? Date.parse(previous) : NaN;
  return prior >= now.getTime() ? new Date(prior + 1).toISOString() : now.toISOString();
}

function pinVersionConflict_(data, current) {
  if (Object.prototype.hasOwnProperty.call(data, 'expectedUpdatedAt')
      && data.expectedUpdatedAt === String(current || '')) return null;
  return { ok: false, errorCode: 'PIN_UPDATE_CONFLICT', error: translate_('edit.concurrentUpdate') };
}
// @dtp write

function validPinRequestId_(requestId) {
  return typeof requestId === 'string'
    && /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/.test(requestId);
}

function saveMapData(data) {
  const access = requireActionContext_('pin.create', data);
  if (!data || !String(data.title || '').trim()) {
    return { ok: false, error: 'title is required' };
  }

  if (data.base64 != null) {
    return serverFailure_('PIN_PHOTO_RESELECT');
  }

  const normalized = normalizeNewPinPayload_(data, {
    strict: false,
    defaultMissingStatus: 'pending'
  });
  // Only photo-free drafts have retry keys. The server issues a separate pin ID.
  const requestId = data.requestId;
  if (requestId && !validPinRequestId_(requestId)) {
    return { ok: false, error: 'invalid request id' };
  }
  const id = Utilities.getUuid();
  const created = new Date();
  const now = formatMapTimestamp_(created);

  const row = buildMapInfoRow_(normalized, { timestamp: now, pinId: id });
  const result = {
    ok: true,
    id: id,
    imageUrl: '',
    fileId: '',
    folderUrl: '',
    links: normalized.links
  };
  if (access.mode !== 'legacy' && (!requestId || data.targetFolderId
      || typeof normalized.color !== 'string' || !SAFE_COLOR_RE.test(normalized.color))) denyPinAccess_();
  if (!requestId) {
    return withSpreadsheetMutationLock_(function() {
      requireAction_('pin.create', data);
      appendMapInfoRow_(openMapInfoSheet_(), row);
      return result;
    });
  }
  try {
    return withSpreadsheetMutationLock_(function() {
      const context = requireActionContext_('pin.create', data);
      return saveMapDraft_(context, ensureImportReceiptSchemaForSave_(true), openMapInfoSheet_(), requestId, created, row, result);
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    if (error && (error.code === 'IMPORT_RECEIPT_CORRUPTED' || error.code === 'IMPORT_RECEIPT_SHEET_MISSING')) {
      return { ok: false, errorCode: error.code, error: translate_('server.history') };
    }
    return serverFailure_('PIN_HISTORY_UNAVAILABLE');
  }
}

// Under lock, prefix the key with NUL (invalid in external input) to separate photo and audio imports.
function saveMapDraft_(context, receipts, sheet, requestId, created, row, result, sourceId) {
  const domain = (sourceId ? 'duplicate-pin:' : 'save-map-pin:') + requestId;
  const key = sha256Hex_('\u0000' + domain);
  const states = IMPORT_RECEIPT_STATES;
  const uncertain = { ok: false, errorCode: 'PIN_SAVE_UNCERTAIN', error: translate_('edit.previousSaveUncertain') };
  let receipt = findImportReceipt_(receipts, key);
  if (context.mode !== 'legacy') {
    if (!receipt && findMapInfoRowByPinId_(sheet, requestId)) return uncertain;
    row[8] = result.id = reservePinOwner_(context, key, receipt, sheet);
  }
  function complete(response, savedRow) {
    if (context.mode !== 'legacy') {
      finishPinOwner_(context, key, response.id);
      response.pin = mapInfoRowToPinResult_(savedRow, '');
      projectSavedPin_(context, response);
      response.permissions = response.pin.permissions;
    }
    return response;
  }
  // Titles and locations can change. Match the creation time and server-issued ID instead.
  function identityHash(pinId, timestamp) {
    const identity = [key, pinId, timestamp];
    if (sourceId) identity.push(sourceId);
    return sha256Hex_(JSON.stringify(identity));
  }
  function setState(state) {
    receipts.getRange(receipt.rowNumber, IMPORT_RECEIPT_HEADERS.indexOf('state') + 1).setValue(state);
    SpreadsheetApp.flush();
  }
  if (receipt) {
    assertImportPinReceiptStorage_(receipt);
    if (receipt.jobId !== 'map-draft' || receipt.itemId !== requestId || receipt.operationMode !== 'save-map-pin'
        || receipt.mediaKind !== 'photo' || !receipt.pinId || !receipt.createdAt
        || receipt.targetPinId || receipt.cleanupFileId) return uncertain;
    const saved = findMapInfoRowByPinId_(sheet, receipt.pinId);
    if (saved) {
      const timestamp = saved.row[0] instanceof Date
        ? Utilities.formatDate(saved.row[0], openDataSpreadsheet_().getSpreadsheetTimeZone(), 'yyyy/MM/dd HH:mm:ss')
        : String(saved.row[0]);
      if ((receipt.state !== states.COMPLETED && receipt.state !== states.RESERVED)
          || receipt.payloadHash !== identityHash(receipt.pinId, timestamp)) return uncertain;
      if (receipt.state === states.RESERVED) setState(states.COMPLETED);
      return complete({ ok: true, id: receipt.pinId, deduplicated: true, pin: mapInfoRowToPinResult_(saved.row, '') }, saved.row);
    }
    // A reservation can outlive a pin deleted in another tab. Only resume a confirmed failure.
    if (receipt.state !== states.FAILED) return uncertain;
    row[0] = formatMapTimestamp_(new Date(receipt.createdAt));
    row[8] = result.id = receipt.pinId;
    if (receipt.payloadHash !== identityHash(receipt.pinId, row[0])) return uncertain;
    setState(states.RESERVED);
  } else {
    // An old client ID or an unrelated pin is never proof that this draft was saved.
    if (findMapInfoRowByPinId_(sheet, requestId) || findMapInfoRowByPinId_(sheet, result.id)) return uncertain;
    receipt = writeImportReceipt_(receipts, {
      idempotencyKey: key, jobId: 'map-draft', itemId: requestId,
      payloadHash: identityHash(result.id, row[0]),
      state: states.RESERVED, pinId: result.id, createdAt: created.toISOString(), updatedAt: created.toISOString(),
      mediaKind: 'photo', operationMode: 'save-map-pin'
    });
    SpreadsheetApp.flush();
  }
  const reservation = findImportReceipt_(receipts, key);
  if (!reservation || reservation.rowNumber !== receipt.rowNumber || reservation.state !== states.RESERVED
      || reservation.pinId !== result.id || reservation.payloadHash !== receipt.payloadHash
      || reservation.operationMode !== 'save-map-pin' || reservation.itemId !== requestId) return uncertain;
  let stored;
  try {
    stored = appendMapInfoRow_(sheet, row);
  } catch (_error) {
    SpreadsheetApp.flush();
    if (findMapInfoRowByPinId_(sheet, result.id)) return uncertain;
    setState(states.FAILED);
    return serverFailure_('PIN_ADD_FAILED');
  }
  SpreadsheetApp.flush();
  setState(states.COMPLETED);
  return complete(result, stored);
}

function buildDuplicatePinTitle_(title) {
  const suffix = ' (copy)';
  const base = String(title || '').trim() || 'Untitled';
  const maxBaseLength = Math.max(0, PIN_TITLE_MAX_LENGTH - suffix.length);
  return base.slice(0, maxBaseLength) + suffix;
}

function normalizeDuplicateLocation_(mode, sourcePin, data) {
  if (mode === 'unplaced') {
    return { ok: true, lat: null, lng: null };
  }
  if (mode === 'same') {
    return {
      ok: true,
      lat: sourcePin.lat == null || sourcePin.lng == null ? null : sourcePin.lat,
      lng: sourcePin.lat == null || sourcePin.lng == null ? null : sourcePin.lng
    };
  }
  if (mode === 'point') {
    const lat = Number(data && data.lat);
    const lng = Number(data && data.lng);
    if (!Number.isFinite(lat) || !Number.isFinite(lng) || lat < -90 || lat > 90 || lng < -180 || lng > 180) {
      return { ok: false, error: 'invalid_location' };
    }
    return { ok: true, lat: lat, lng: lng };
  }
  return { ok: false, error: 'invalid_location' };
}

function duplicatePin(data) {
  requireAction_('pin.create', data);
  return withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('pin.create', data);
    return duplicatePinLocked_(context, data);
  });
}

function duplicatePinLocked_(context, data) {
  const sourcePinId = String(data && data.sourcePinId || '').trim();
  const mode = String(data && data.mode || 'unplaced').trim();
  const sheet = openMapInfoSheet_();
  const rows = readMapSnapshot_(sheet);
  requirePinTargets_(context, [sourcePinId], rows, 'canDuplicate');
  const rowIndex = rows.findIndex(function(row, index) {
    return index > 0 && row && String(row[MAP_ID_INDEX] || '') === sourcePinId;
  });
  if (rowIndex === -1) return { ok: false, error: 'pin_not_found' };

  if (context.mode !== 'legacy') {
    if (!validPinRequestId_(data.requestId)) denyPinAccess_();
    const conflict = pinVersionConflict_(data, rows[rowIndex][13]);
    if (conflict) return conflict;
  }
  const sourcePin = PinData.rowToPin(rows[rowIndex]);
  const location = normalizeDuplicateLocation_(mode, sourcePin, data);
  if (!location.ok) return { ok: false, error: location.error };

  const title = buildDuplicatePinTitle_(sourcePin.title);
  const description = String(sourcePin.description || '');
  const color = SAFE_COLOR_RE.test(String(sourcePin.color || '')) ? sourcePin.color : DEFAULT_COLOR;
  const icon = PinData.normalizeIcon(sourcePin.icon);
  const eventAt = PinData.normalizeEventAt(sourcePin.eventAt);
  const links = PinData.normalizeLinks(sourcePin.links || []);
  const status = sourcePin.status ? PinData.normalizeStatus(String(sourcePin.status)) : '';
  const tags = PinData.normalizeTags(sourcePin.tags || []);
  const id = Utilities.getUuid();
  const created = new Date();
  const now = formatMapTimestamp_(created);

  const row = [
    now,
    title,
    description,
    location.lat != null ? location.lat : '',
    location.lng != null ? location.lng : '',
    color,
    '',
    '',
    id,
    PinData.serializeLinks(links),
    status,
    PinData.serializeTags(tags),
    eventAt,
    currentUpdatedAt_(),
    icon,
    ''
  ];
  if (context.mode !== 'legacy') {
    return saveMapDraft_(context, ensureImportReceiptSchemaForSave_(true), sheet, data.requestId,
      created, row, { ok: true, id }, sourcePinId);
  }
  const storageRow = appendMapInfoRow_(sheet, row);

  const pin = toClientPin_(PinData.rowToPin(storageRow));
  pin.folderUrl = '';
  return projectSavedPin_(context, { ok: true, pin }, rows.concat([storageRow]));
}

function updatePinDetails(data) {
  requireAction_('pin.create', data);
  if (!data || !data.id) return { ok: false, error: 'missing id' };
  if (!String(data.title || '').trim()) return { ok: false, error: 'title is required' };

  const title = String(data.title).trim();
  let renameFileId = '';
  const result = withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('pin.create', data);
    const sheet = openMapInfoSheet_(context.ss);
    requirePinTargets_(context, [data.id]);
    const rowIndex = findPinRowIndex_(sheet, data.id);
    if (rowIndex < 1) return { ok: false, error: 'id not found' };

    const sheetRow = rowIndex + 1;
    const range = sheet.getRange(sheetRow, 1, 1, MAP_INFO_COLUMN_COUNT);
    const row = range.getValues()[0];
    const conflict = pinVersionConflict_(data, row[13]);
    if (conflict) return conflict;
    const formulas = range.getFormulas()[0];
    const output = row.map(function(value, index) {
      return formulas[index] || value;
    });
    let links = PinData.normalizeLinks(row[9] || '');

    output[1] = spreadsheetLiteral_(title);
    if (Object.prototype.hasOwnProperty.call(data, 'description')) {
      output[2] = spreadsheetLiteral_(String(data.description || ''));
    }
    if (Object.prototype.hasOwnProperty.call(data, 'color')) {
      if (context.mode !== 'legacy' && data.color && (typeof data.color !== 'string'
          || !SAFE_COLOR_RE.test(data.color))) denyPinAccess_();
      output[5] = data.color || row[5] || DEFAULT_COLOR;
    }
    if (
      Object.prototype.hasOwnProperty.call(data, 'links') ||
      Object.prototype.hasOwnProperty.call(data, 'referenceUrls')
    ) {
      links = PinData.normalizeLinks(data.links || data.referenceUrls || []);
      output[9] = PinData.serializeLinks(links);
    }
    output[14] = PinData.normalizeIcon(data.icon != null ? data.icon : row[14]);
    if (Object.prototype.hasOwnProperty.call(data, 'eventAt') && data.eventAt != null) {
      output[12] = PinData.normalizeEventAt(data.eventAt);
    }
    if (Object.prototype.hasOwnProperty.call(data, 'status') && data.status != null) {
      output[MAP_STATUS_INDEX] = PinData.normalizeStatus(String(data.status));
    }
    if (Object.prototype.hasOwnProperty.call(data, 'tags') && data.tags != null) {
      output[11] = spreadsheetLiteral_(PinData.serializeTags(data.tags));
    }
    const updatedAt = currentUpdatedAt_(row[13]);
    output[13] = updatedAt;
    range.setValues([pinRowInput_(output, formulas)]);
    if (SpreadsheetApp.flush) SpreadsheetApp.flush();

    renameFileId = String(row[6] || '');
    return {
      ok: true,
      updatedAt: updatedAt,
      links: links,
      folderUrl: ''
    };
  });

  if (!result.ok || !renameFileId) return result;
  // The pin is committed. Only an explicit rename success confirms the
  // secondary operation (lock contention returns a failure object).
  try {
    if (!getRenameFileWithTitle_()) return result;
    const context = requireActionContext_('pin.create', data);
    const synced = context.mode === 'legacy' ? syncTitle_(false) : withSpreadsheetMutationLock_(function() {
      const current = requireActionContext_('pin.create', data);
      const index = requirePinTargets_(current, [data.id]);
      const row = index.pins.get(String(data.id));
      if (row[6] !== renameFileId || row[13] !== result.updatedAt || index.shared.has(renameFileId)) return false;
      return syncTitle_(true);
    });
    if (synced === true) return result;
  } catch (error) {
    if (error?.message === 'EDIT_ACCESS_DENIED') {
      return { ok: true, updatedAt: result.updatedAt, photoNameSyncIncomplete: true, accessExpired: true };
    }
  }
  result.photoNameSyncIncomplete = true;
  return result;

  function syncTitle_(managedOnly) {
    const sourceProtection = inspectDriveImportSourceProtection_([{
      pinId: String(data.id),
      fileId: renameFileId
    }]);
    if (pinDriveFileIsProtectedSource_(
      { pinId: String(data.id), fileId: renameFileId },
      sourceProtection
    )) return false;
    if (managedOnly && !photoIsManagedForPin_(data.id, renameFileId)) return false;
    requireAction_('pin.create', data);
    renameDriveFileForTitle_(renameFileId, title);
    return true;
  }
}

function writePinPosition_(sheet, sheetRow, data, coordinates) {
  const version = sheet.getRange(sheetRow, MAP_INFO_UPDATED_AT_COLUMN);
  const current = version.getValue();
  const conflict = pinVersionConflict_(data, current);
  if (conflict) return conflict;
  const updatedAt = currentUpdatedAt_(current);
  sheet.getRange(sheetRow, 4, 1, 2).setValues([coordinates]);
  version.setValue(updatedAt);
  invalidateRouteCacheForPins_([data.id]);
  SpreadsheetApp.flush();
  return { ok: true, updatedAt: updatedAt };
}

function movePin(data) {
  requireAction_('pin.create', data);
  if (!data || !data.id) return { ok: false, error: 'missing id' };
  if (data.lat == null || data.lng == null) return { ok: false, error: 'missing lat/lng' };

  return withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('pin.create', data);
    const sheet = openMapInfoSheet_(context.ss);
    requirePinTargets_(context, [data.id]);
    const rowIndex = findPinRowIndex_(sheet, data.id);
    if (rowIndex < 1) return { ok: false, error: 'id not found' };

    return writePinPosition_(sheet, rowIndex + 1, data, [Number(data.lat), Number(data.lng)]);
  });
}

function unplacePin(data) {
  requireAction_('pin.create', data);
  if (!data || !data.id) return { ok: false, error: 'missing id' };

  return withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('pin.create', data);
    const sheet = openMapInfoSheet_(context.ss);
    requirePinTargets_(context, [data.id]);
    const rowIndex = findPinRowIndex_(sheet, data.id);
    if (rowIndex < 1) return { ok: false, error: 'id not found' };

    return writePinPosition_(sheet, rowIndex + 1, data, ['', '']);
  });
}

function bulkUnplacePins(data) {
  requireAction_('pin.create', data);
  const pins = data.pins;
  const requested = new Map();
  if (!Array.isArray(pins) || !pins.length) return { ok: false, error: 'missing pins' };
  for (const pin of pins) {
    const id = pin && pin.id;
    if (!id || (typeof id === 'string' ? !id.trim() : !Number.isFinite(id))
        || !Object.prototype.hasOwnProperty.call(pin, 'id') || requested.has(id)
        || !Object.prototype.hasOwnProperty.call(pin, 'expectedUpdatedAt')
        || typeof pin.expectedUpdatedAt !== 'string') {
      return { ok: false, error: 'invalid pin or version' };
    }
    requested.set(id, pin);
  }

  return withSpreadsheetMutationLock_(function() {
    const sheet = openMapInfoSheet_();
    const context = requireActionContext_('pin.create', data);
    requirePinTargets_(context, Array.from(requested.keys()));
    const count = sheet.getLastRow() - 1;
    const rows = count > 0 ? sheet.getRange(2, 9, count, MAP_INFO_UPDATED_AT_COLUMN - 8).getValues() : [];
    const targets = new Map();
    rows.forEach(function(row, index) {
      const id = row[0];
      if (!requested.has(id)) return;
      const current = row[MAP_INFO_UPDATED_AT_COLUMN - 9];
      // Do not touch any rows for a duplicate ID.
      if (targets.has(id) || pinVersionConflict_(requested.get(id), current)) {
        targets.set(id, null);
        return;
      }
      targets.set(id, { id: id, rowNumber: index + 2, updatedAt: currentUpdatedAt_(current) });
    });

    if (context.mode !== 'legacy' && (targets.size !== requested.size || Array.from(targets.values()).includes(null))) {
      return serverFailure_('PIN_SELECTION_INVALID');
    }
    const saved = new Map();
    const uncertainIds = [];
    const runs = groupContiguousPinDeleteRows_(Array.from(targets.values()).filter(Boolean));
    runs.forEach(function(run) {
      const entries = run.entries;
      let coordinates;
      try {
        // Advance the version before coordinates to prevent stale overwrites. Preserve intervening formulas.
        sheet.getRange(run.startRow, MAP_INFO_UPDATED_AT_COLUMN, entries.length, 1)
          .setValues(entries.map(function(entry) { return [entry.updatedAt]; }));
        coordinates = sheet.getRange(run.startRow, 4, entries.length, 2);
        coordinates.setValues(entries.map(function() { return ['', '']; }));
        entries.forEach(function(entry) { saved.set(entry.id, entry.updatedAt); });
      } catch (_error) {
        if (!coordinates) return; // A version-only change cannot affect the route.
        // A write may succeed without a response. Confirm the ID, coordinates and version together.
        let actual;
        try {
          actual = sheet.getRange(run.startRow, 4, entries.length, MAP_INFO_UPDATED_AT_COLUMN - 3).getValues();
        } catch (_readError) {
          // The result is unknown. Invalidate this range along with previously confirmed changes.
          actual = [];
        }
        entries.forEach(function(entry, i) {
          const row = actual[i];
          if (row && row[5] === entry.id && row[0] === '' && row[1] === ''
              && row[MAP_INFO_UPDATED_AT_COLUMN - 4] === entry.updatedAt) {
            saved.set(entry.id, entry.updatedAt);
          } else if (!row || row[5] !== entry.id || row[0] === '' || row[1] === '') {
            uncertainIds.push(entry.id);
          }
        });
      }
    });
    try {
      if (saved.size || uncertainIds.length) invalidateRouteCacheForPins_(Array.from(saved.keys()).concat(uncertainIds));
    } finally {
      if (runs.length) SpreadsheetApp.flush();
    }
    const updated = [];
    const failedIds = [];
    pins.forEach(function(pin) {
      if (saved.has(pin.id)) updated.push({ id: pin.id, updatedAt: saved.get(pin.id) });
      else failedIds.push(pin.id);
    });
    return { ok: true, updated: updated, failedIds: failedIds };
  });
}

function normalizeBulkPinMetadataIds_(ids) {
  const seen = Object.create(null);
  const result = [];
  (Array.isArray(ids) ? ids : []).forEach(function(id) {
    const pinId = String(id == null ? '' : id);
    if (!pinId || seen[pinId]) return;
    seen[pinId] = true;
    result.push(pinId);
  });
  return result;
}

function writeBulkPinMetadataColumnRuns_(sheet, rows, rowIndexes, columnIndex) {
  if (!rowIndexes.length) return;
  const sortedRowIndexes = rowIndexes.slice().sort(function(a, b) { return a - b; });
  let runStart = sortedRowIndexes[0];
  let previous = runStart;

  function writeRun(start, end) {
    const values = [];
    for (var rowIndex = start; rowIndex <= end; rowIndex += 1) {
      const value = rows[rowIndex][columnIndex];
      values.push([columnIndex === 11 ? pinTextCellInput_(value) : value]);
    }
    sheet.getRange(start + 1, columnIndex + 1, values.length, 1).setValues(values);
  }

  for (var index = 1; index < sortedRowIndexes.length; index += 1) {
    const current = sortedRowIndexes[index];
    if (current === previous + 1) {
      previous = current;
      continue;
    }
    writeRun(runStart, previous);
    runStart = current;
    previous = current;
  }
  writeRun(runStart, previous);
}

function bulkUpdatePinMetadata(data) {
  requireAction_('pin.create', data);
  return updateBulkPinMetadata_(data);
}

function updateBulkPinMetadata_(data) {
  if (!data || !Array.isArray(data.ids) || data.ids.length === 0) {
    return { ok: false, error: 'ids must be a non-empty array' };
  }

  const tagMode = String(data && data.tagMode || 'none').trim().toLowerCase();
  if (['none', 'add', 'remove', 'replace'].indexOf(tagMode) === -1) {
    return { ok: false, error: 'invalid tagMode' };
  }

  let requestedTags = [];
  if (tagMode !== 'none') {
    try {
      requestedTags = PinData.normalizeTags(data && data.tags);
    } catch (error) {
      return { ok: false, error: 'tags must be 5 or fewer' };
    }
    if ((tagMode === 'add' || tagMode === 'remove') && requestedTags.length === 0) {
      return { ok: false, error: tagMode + ' requires at least one tag' };
    }
  }

  const hasIcon = !!(data && Object.prototype.hasOwnProperty.call(data, 'icon') && data.icon != null);
  let requestedIcon = null;
  if (hasIcon) {
    const rawIcon = String(data.icon || '').trim().toLowerCase();
    if (PinData.ICON_OPTIONS.indexOf(rawIcon) === -1) {
      return { ok: false, error: 'invalid icon' };
    }
    requestedIcon = PinData.normalizeIcon(rawIcon);
  }

  const hasStatus = !!(data && Object.prototype.hasOwnProperty.call(data, 'status') && data.status != null);
  let requestedStatus = null;
  if (hasStatus) {
    try {
      requestedStatus = PinData.normalizeStatus(String(data.status));
    } catch (_error) {
      return { ok: false, error: 'invalid status' };
    }
    if (!requestedStatus) return { ok: false, error: 'status is required' };
  }
  if (tagMode === 'none' && !hasIcon && !hasStatus) {
    return { ok: false, error: 'no metadata changes requested' };
  }

  return withSpreadsheetMutationLock_(function() {
    const targetIds = normalizeBulkPinMetadataIds_(data.ids);
    if (targetIds.length === 0) {
      return { ok: false, error: 'ids must be a non-empty array' };
    }
    const sheet = openMapInfoSheet_();
    const lastRow = sheet.getLastRow();
    const rows = lastRow > 0
      ? sheet.getRange(1, 1, lastRow, MAP_INFO_COLUMN_COUNT).getValues()
      : [];
    const context = requireActionContext_('pin.create', data);
    if (context.mode !== 'legacy' && data.ids.length !== targetIds.length) denyPinAccess_();
    requirePinTargets_(context, targetIds, rows);
    const requestedSet = new Set(targetIds);
    const rowIndexById = Object.create(null);
    const invalidSelection = serverFailure_('PIN_SELECTION_INVALID');

    for (var rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
      const pinId = String(rows[rowIndex][8] == null ? '' : rows[rowIndex][8]);
      if (!requestedSet.has(pinId)) continue;
      if (rowIndexById[pinId]) return invalidSelection;
      rowIndexById[pinId] = rowIndex;
    }

    if (!Object.prototype.hasOwnProperty.call(data, 'versions')
        || !Array.isArray(data.versions) || data.versions.length !== targetIds.length) return invalidSelection;
    for (const version of data.versions) {
      if (!version || !Object.prototype.hasOwnProperty.call(version, 'id')
          || (typeof version.id !== 'string' && !Number.isFinite(version.id))
          || typeof version.expectedUpdatedAt !== 'string'
          || !Object.prototype.hasOwnProperty.call(version, 'expectedUpdatedAt')
          || !requestedSet.delete(String(version.id)) || !rowIndexById[version.id]) return invalidSelection;
      const conflict = pinVersionConflict_(version, rows[rowIndexById[version.id]][13]);
      if (conflict) return conflict;
    }

    const changedTagRows = [];
    const changedIconRows = [];
    const changedStatusRows = [];
    const changedRowIndexes = [];
    const changedRowSet = {};
    const normalizedTagsById = Object.create(null);
    let validationError = null;

    targetIds.forEach(function(pinId) {
      if (validationError) return;
      const currentRowIndex = rowIndexById[pinId];
      const row = rows[currentRowIndex];
      let currentTags;
      try {
        currentTags = PinData.normalizeTags(PinData.deserializeTags(decodeSpreadsheetLiteral_(row[11])));
      } catch (error) {
        validationError = 'tags must be 5 or fewer';
        return;
      }
      normalizedTagsById[pinId] = currentTags;

      if (tagMode !== 'none') {
        let nextTags;
        try {
          if (tagMode === 'replace') {
            nextTags = requestedTags.slice();
          } else if (tagMode === 'add') {
            nextTags = PinData.normalizeTags(currentTags.concat(requestedTags));
          } else {
            const removeSet = {};
            requestedTags.forEach(function(tag) { removeSet[tag.toLowerCase()] = true; });
            nextTags = PinData.normalizeTags(currentTags.filter(function(tag) {
              return !removeSet[tag.toLowerCase()];
            }));
          }
        } catch (error) {
          validationError = 'tags must be 5 or fewer';
          return;
        }
        normalizedTagsById[pinId] = nextTags;
        const serializedTags = spreadsheetLiteral_(PinData.serializeTags(nextTags));
        if (String(row[11] || '') !== serializedTags) {
          row[11] = serializedTags;
          changedTagRows.push(currentRowIndex);
          changedRowSet[currentRowIndex] = true;
        }
      }

      if (hasIcon && String(row[14] || '').trim().toLowerCase() !== requestedIcon) {
        row[14] = requestedIcon;
        changedIconRows.push(currentRowIndex);
        changedRowSet[currentRowIndex] = true;
      }

      if (hasStatus && PinData.readStatus(row[MAP_STATUS_INDEX]) !== requestedStatus) {
        row[MAP_STATUS_INDEX] = requestedStatus;
        changedStatusRows.push(currentRowIndex);
        changedRowSet[currentRowIndex] = true;
      }
    });

    if (validationError) return { ok: false, error: validationError };

    Object.keys(changedRowSet).map(Number).sort(function(a, b) { return a - b; }).forEach(function(rowIndex) {
      rows[rowIndex][13] = currentUpdatedAt_(rows[rowIndex][13]);
      changedRowIndexes.push(rowIndex);
    });

    // Advance versions first so a partial failure cannot allow a stale overwrite.
    try {
      writeBulkPinMetadataColumnRuns_(sheet, rows, changedRowIndexes, 13);
      writeBulkPinMetadataColumnRuns_(sheet, rows, changedStatusRows, MAP_STATUS_INDEX);
      writeBulkPinMetadataColumnRuns_(sheet, rows, changedTagRows, 11);
      writeBulkPinMetadataColumnRuns_(sheet, rows, changedIconRows, 14);
    } finally {
      if (changedRowIndexes.length && SpreadsheetApp.flush) SpreadsheetApp.flush();
    }

    const updates = targetIds.map(function(pinId) {
      const row = rows[rowIndexById[pinId]];
      return {
        id: pinId,
        tags: normalizedTagsById[pinId].slice(),
        icon: PinData.normalizeIcon(row[14]),
        status: PinData.readStatus(row[MAP_STATUS_INDEX]),
        updatedAt: row[13] ? String(row[13]) : ''
      };
    });
    return {
      ok: true,
      updatedCount: changedRowIndexes.length,
      unchangedCount: targetIds.length - changedRowIndexes.length,
      updates: updates
    };
  });
}

function bulkUpdatePinStatus(data) {
  requireAction_('pin.create', data);
  return updateBulkPinMetadata_({
    __editToken: data.__editToken, ids: data.ids, status: data.status || '',
    versions: Object.prototype.hasOwnProperty.call(data, 'versions') ? data.versions : null
  });
}
