function logPinDeleteStage_(pinId, stage) {
  if (typeof Logger === 'undefined' || !Logger.log) return;
  const safePinId = String(pinId || '').replace(/[\r\n]/g, ' ');
  Logger.log('pin_delete: stage=' + String(stage || '') + ' pinId=' + safePinId);
}

function normalizePinDeleteRequestIds_(requestedIds) {
  const seen = Object.create(null);
  const result = [];
  (Array.isArray(requestedIds) ? requestedIds : []).forEach(function(id) {
    const pinId = String(id == null ? '' : id);
    if (!pinId || seen[pinId]) return;
    seen[pinId] = true;
    result.push(pinId);
  });
  return result;
}

function buildPinDeleteSnapshots_(rows, requestedIds) {
  const targetIds = new Set(normalizePinDeleteRequestIds_(requestedIds));
  const seen = Object.create(null);
  const snapshots = [];
  for (var rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] || [];
    const pinId = String(row[MAP_ID_INDEX] == null ? '' : row[MAP_ID_INDEX]);
    if (!targetIds.has(pinId) || seen[pinId]) continue;
    seen[pinId] = true;
    snapshots.push({
      pinId: pinId,
      fileId: String(row[MAP_PHOTO_INDEX] || ''),
      audioId: String(row[MAP_AUDIO_INDEX] || ''),
      originalRowNumber: rowIndex + 1
    });
  }
  return snapshots.sort(function(a, b) {
    return b.originalRowNumber - a.originalRowNumber;
  });
}

function inspectDriveImportSourceProtection_(pinFiles) {
  const protection = {
    protectAll: false,
    fileIds: Object.create(null),
    uncertainFileIds: Object.create(null),
    managedFileIds: Object.create(null)
  };
  const requestedFileIds = Object.create(null);
  (pinFiles || []).forEach(function(pinFile) {
    if (!pinFile || !pinFile.fileId) return;
    requestedFileIds[String(pinFile.fileId)] = true;
  });
  if (Object.keys(requestedFileIds).length === 0) return protection;

  const sheet = openDataSpreadsheet_().getSheetByName(IMPORT_RECEIPTS_SHEET_NAME);
  if (!sheet) {
    logDrivePhotoImportFailure_(
      'source-ownership-check',
      new Error('import receipt ownership sheet is unavailable')
    );
    protection.protectAll = true;
    return protection;
  }
  try {
    const headers = sheet.getRange(1, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).getValues()[0];
    const validHeaders = IMPORT_RECEIPT_HEADERS.every(function(header, index) {
      return headers[index] === header;
    });
    if (!validHeaders) throw new Error('import receipt ownership schema is unavailable');
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return protection;

    sheet.getRange(2, 5, lastRow - 1, 14).getValues().forEach(function(row) {
      const targetFolderId = String(row[4] || '');
      const fileId = String(row[6] || '');
      const sourceDriveFileId = String(row[12] || '');
      const fileIdValid = isValidDrivePhotoImportId_(fileId);
      const sourceDriveFileIdValid = isValidDrivePhotoImportId_(sourceDriveFileId);
      const targetFolderIdValid = isValidDrivePhotoImportId_(targetFolderId);
      if (requestedFileIds[sourceDriveFileId.trim()]) {
        protection.fileIds[sourceDriveFileId.trim()] = true;
      }
      const managedFileConfirmed = fileIdValid && (sourceDriveFileId
        ? (sourceDriveFileIdValid
          && fileId !== sourceDriveFileId
          && (!targetFolderId || targetFolderIdValid))
        : targetFolderIdValid);
      if (fileId && requestedFileIds[fileId]) {
        if (managedFileConfirmed && row[0] === IMPORT_RECEIPT_STATES.COMPLETED
            && (!row[13] || row[13] === 'photo')) {
          protection.managedFileIds[fileId] = true;
        } else {
          // Conflicting records cannot establish that a file is managed.
          protection.uncertainFileIds[fileId] = true;
        }
      }
    });
  } catch (error) {
    logDrivePhotoImportFailure_('source-ownership-check', error);
    protection.protectAll = true;
  }
  return protection;
}

function pinDriveFileIsProtectedSource_(pinFile, protection) {
  if (!pinFile || !pinFile.fileId || !protection) return false;
  const fileId = String(pinFile.fileId);
  return protection.protectAll === true
    || protection.fileIds[fileId] === true
    || protection.uncertainFileIds[fileId] === true
    || protection.managedFileIds[fileId] !== true;
}

function requirePinPhotoProtection_(entries) {
  const protection = inspectDriveImportSourceProtection_(entries);
  if (protection.protectAll) {
    throw importItemError_('PIN_PHOTO_PROTECTION_UNAVAILABLE', 'photo protection read failed.', true);
  }
  return protection;
}

function preparePinDelete_(snapshots, ids) {
  try {
    const receipts = ensureImportReceiptSchemaForSave_();
    return {
      ok: true,
      protection: requirePinPhotoProtection_(snapshots),
      audio: preparePinDeleteAudioCleanup_(snapshots, ids, receipts)
    };
  } catch (error) {
    return pinDeletePrecheckFailure_(error);
  }
}

function pinDeletePrecheckFailure_(error) {
  if (isImportItemError_(error)) return importItemFailureFromError_(error);
  return importItemFailure_('PIN_DELETE_PRECHECK_FAILED', translate_('server.error.PIN_DELETE_PRECHECK_FAILED'), true);
}

function indexCurrentPinDeleteRows_(rows) {
  const byId = Object.create(null);
  for (var rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] || [];
    const pinId = String(row[MAP_ID_INDEX] == null ? '' : row[MAP_ID_INDEX]);
    if (!pinId) continue;
    if (byId[pinId]) {
      byId[pinId].duplicate = true;
      continue;
    }
    byId[pinId] = {
      pinId: pinId,
      fileId: String(row[MAP_PHOTO_INDEX] || ''),
      audioId: String(row[MAP_AUDIO_INDEX] || ''),
      rowNumber: rowIndex + 1
    };
  }
  return byId;
}

function groupContiguousPinDeleteRows_(entries) {
  const sorted = entries.slice().sort(function(a, b) {
    return a.rowNumber - b.rowNumber;
  });
  const runs = [];
  sorted.forEach(function(entry) {
    const current = runs[runs.length - 1];
    if (current && entry.rowNumber === current.startRow + current.entries.length) {
      current.entries.push(entry);
      return;
    }
    runs.push({ startRow: entry.rowNumber, entries: [entry] });
  });
  return runs.reverse();
}

function readPinDeleteReferences_(sheet, firstRow, count) {
  // Check photos (G) and pin IDs (I) even in legacy sheets without audio.
  const width = Math.min(sheet.getMaxColumns(), MAP_INFO_COLUMN_COUNT) - MAP_PHOTO_INDEX;
  return sheet.getRange(firstRow, MAP_PHOTO_INDEX + 1, count, width).getValues().map(function(row) {
    return {
      fileId: String(row[0] || ''),
      pinId: String(row[MAP_ID_INDEX - MAP_PHOTO_INDEX] || ''),
      audioId: String(row[MAP_AUDIO_INDEX - MAP_PHOTO_INDEX] || '')
    };
  });
}

// Recheck row identity after recording cleanup in case of concurrent direct sheet edits.
function pinDeleteRowsStillMatch_(sheet, entries) {
  checkedPinHeaders_(sheet, SHEET_NAME);
  const rows = readPinDeleteReferences_(sheet, entries[0].rowNumber, entries.length);
  return entries.every(function(entry, index) {
    const row = rows[index];
    return row && row.pinId === entry.pinId && row.fileId === entry.fileId && row.audioId === entry.audioId;
  });
}

// Reuse audio cleanup columns without changing imports. External keys cannot contain NUL.
function pinPhotoCleanupKey_(pinId, fileId, generation) {
  return sha256Hex_('\u0000delete-pin-photo:' + JSON.stringify([pinId, fileId, generation]));
}

function readPinPhotoCleanup_(pinIds) {
  const receiptSheet = ensureImportReceiptSchemaForSave_();
  const ids = new Set(pinIds);
  const pending = new Map();
  const completed = new Set();
  if (ids.size) {
    readFixedWidthDataRows_(receiptSheet, IMPORT_RECEIPT_COLUMN_COUNT).forEach(function(row, index) {
      if (row[18] !== 'delete-pin-photo' || !ids.has(String(row[19]))) return;
      const receipt = importReceiptFromRow_(row, index + 2);
      const pinId = String(receipt.targetPinId);
      const fileId = String(receipt.cleanupFileId);
      const key = pinPhotoCleanupKey_(pinId, fileId, receipt.itemId);
      if (receipt.idempotencyKey !== key || receipt.payloadHash !== sha256Hex_(key)
          || receipt.mediaKind !== 'photo' || receipt.jobId !== 'photo-cleanup'
          || String(receipt.pinId) !== pinId || !receipt.itemId || !isValidDrivePhotoImportId_(fileId)
          || receipt.fileId || receipt.sourceDriveFileId || receipt.imageUrl) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo cleanup journal changed.', false);
      }
      if (receipt.state === IMPORT_RECEIPT_STATES.COMPLETED) {
        completed.add(pinId);
      } else if (receipt.state === IMPORT_RECEIPT_STATES.CLEANUP_PENDING && !pending.has(pinId)) {
        pending.set(pinId, receipt);
      } else {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'invalid photo cleanup state.', false);
      }
    });
  }
  return { sheet: receiptSheet, pending: pending, completed: completed };
}

// Require an explicit blank for no photo, even when the row is gone and only cleanup remains.
function hasPinDeletePhotoSelection_(data, ids) {
  const expected = data.expectedFileIds;
  return Object.prototype.hasOwnProperty.call(data, 'expectedFileIds')
    && expected && typeof expected === 'object' && !Array.isArray(expected)
    && ids.every(function(id) {
      return Object.prototype.hasOwnProperty.call(expected, id) && typeof expected[id] === 'string';
    });
}

// Under lock, verify current references and original file protection before recording cleanup and deleting rows.
function reservePinPhotoCleanup_(journals, entries, initialProtection) {
  const photos = entries.filter(function(entry) { return entry.fileId; });
  const protection = requirePinPhotoProtection_(photos);
  const sheet = journals.sheet;
  // Keep the previous photo when the user confirms deletion of a newer one.
  const superseded = entries.map(function(entry) {
    const previous = journals.pending.get(entry.pinId);
    return previous && previous.cleanupFileId !== entry.fileId ? previous : null;
  }).filter(Boolean);
  if (superseded.length) {
    markPinCleanupCompleted_(sheet, superseded);
    SpreadsheetApp.flush();
    superseded.forEach(function(receipt) { journals.pending.delete(receipt.pinId); });
    journals.retainedPhotoCount = superseded.length;
  }
  const additions = [];
  photos.forEach(function(entry) {
    if (journals.pending.has(entry.pinId)
        || pinDriveFileIsProtectedSource_(entry, initialProtection)
        || pinDriveFileIsProtectedSource_(entry, protection)) return;
    const pinId = normalizeImportIdentifier_(entry.pinId, 'pinId', IMPORT_ITEM_ID_MAX_LENGTH);
    if (pinId !== entry.pinId) throw new Error('PIN_DELETE_CONFLICT');
    const generation = Utilities.getUuid();
    const key = pinPhotoCleanupKey_(pinId, entry.fileId, generation);
    const now = getImportNow_().toISOString();
    additions.push(importReceiptToRow_({
      idempotencyKey: key, jobId: 'photo-cleanup', itemId: generation, payloadHash: sha256Hex_(key),
      state: IMPORT_RECEIPT_STATES.CLEANUP_PENDING, pinId: pinId, createdAt: now, updatedAt: now,
      mediaKind: 'photo', operationMode: 'delete-pin-photo', targetPinId: pinId, cleanupFileId: entry.fileId
    }));
  });
  if (!additions.length) return;
  appendPinCleanupRows_(sheet, additions);
  const saved = readPinPhotoCleanup_(additions.map(function(row) { return row[19]; }));
  additions.forEach(function(row) {
    const receipt = saved.pending.get(row[19]);
    if (!receipt || receipt.idempotencyKey !== row[0]) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'missing photo cleanup journal.', false);
    }
    journals.pending.set(receipt.pinId, receipt);
  });
}

function appendPinCleanupRows_(sheet, additions) {
  const first = sheet.getLastRow() + 1;
  const max = sheet.getMaxRows();
  const extra = first + additions.length - 1 - max;
  if (extra > 0) sheet.insertRowsAfter(max, extra);
  sheet.getRange(first, 1, additions.length, IMPORT_RECEIPT_COLUMN_COUNT).setValues(additions);
  SpreadsheetApp.flush();
}

// A deletion has work even without media. Keep only a digest of the
// authorized selection, never a session or a client-supplied owner.
function pinDeleteSelectionHash_(context, data, ids, bulk) {
  const versions = bulk ? data.versions : [data];
  if (!Array.isArray(versions) || versions.length !== ids.length || (bulk && data.ids.length !== ids.length)
      || versions.some(v => typeof v?.id !== 'string' || typeof v.expectedUpdatedAt !== 'string')) return '';
  const { memberId, role, scope, groupId } = context.actor;
  return sha256Hex_(JSON.stringify([memberId, role, scope, groupId, bulk, ids,
    versions.map(v => [v.id, v.expectedUpdatedAt, data.expectedFileIds[v.id]])]));
}

function pinRelationKey_(id) {
  return sha256Hex_('\u0000delete-pin-relations:' + id);
}

function pinRelationHash_(id, digest, owner) {
  // Retiring an owner changes only its state. A missing record must have
  // been absent at reservation time too (a manager deleting an old pin).
  return sha256Hex_(JSON.stringify([id, digest,
    owner ? [owner.creatorId, owner.groupId, owner.requestHash] : null]));
}

function readPinRelationCleanup_(context, sheet, ids) {
  const owners = readPinOwners_(context.ss).byId;
  const selected = new Set(ids);
  const records = new Map();
  readFixedWidthDataRows_(sheet, IMPORT_RECEIPT_COLUMN_COUNT).forEach(function(row, index) {
    if (row[18] !== 'delete-pin-relations' || !selected.has(row[19])) return;
    const receipt = importReceiptFromRow_(row, index + 2);
    const id = receipt.targetPinId;
    const owner = owners.get(id);
    if (records.has(id) || receipt.pinId !== id || receipt.jobId !== 'pin-cleanup'
        || receipt.mediaKind !== 'pin' || receipt.idempotencyKey !== pinRelationKey_(id)
        || !/^[a-f0-9]{64}$/.test(receipt.itemId)
        || receipt.payloadHash !== pinRelationHash_(id, receipt.itemId, owner)
        || receipt.fileId || receipt.sourceDriveFileId || receipt.cleanupFileId
        || ![IMPORT_RECEIPT_STATES.CLEANUP_PENDING, IMPORT_RECEIPT_STATES.COMPLETED].includes(receipt.state)
        || (receipt.state === IMPORT_RECEIPT_STATES.COMPLETED && owner && owner.state !== 'deleted')) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'invalid pin cleanup journal.', false);
    }
    records.set(id, receipt);
  });
  return { records, owners };
}

function reservePinRelations_(context, sheet, ids, data, bulk) {
  if (context.mode === 'legacy' || !ids.length) return;
  const digest = pinDeleteSelectionHash_(context, data, ids, bulk);
  if (!digest) denyPinAccess_();
  const { records, owners } = readPinRelationCleanup_(context, sheet, ids);
  const additions = [];
  const now = getImportNow_().toISOString();
  for (const id of ids) {
    const previous = records.get(id);
    const owner = owners.get(id);
    if (previous?.state === IMPORT_RECEIPT_STATES.COMPLETED || owner?.state === 'deleted'
        || normalizeImportIdentifier_(id, 'pinId', IMPORT_ITEM_ID_MAX_LENGTH) !== id) denyPinAccess_();
    if (previous?.itemId === digest) continue;
    const receipt = {
      idempotencyKey: pinRelationKey_(id), jobId: 'pin-cleanup', itemId: digest,
      payloadHash: pinRelationHash_(id, digest, owner), state: IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
      pinId: id, createdAt: now, updatedAt: now, mediaKind: 'pin',
      operationMode: 'delete-pin-relations', targetPinId: id
    };
    // A failed row deletion can be retried after a fresh selection.
    if (previous) writeImportReceipt_(sheet, { ...receipt, rowNumber: previous.rowNumber });
    else additions.push(importReceiptToRow_(receipt));
  }
  if (additions.length) appendPinCleanupRows_(sheet, additions);
  else SpreadsheetApp.flush();
  const saved = readPinRelationCleanup_(context, sheet, ids).records;
  if (ids.some(id => saved.get(id)?.itemId !== digest || saved.get(id).state !== IMPORT_RECEIPT_STATES.CLEANUP_PENDING)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'missing pin cleanup journal.', false);
  }
}

function finishPinRelations_(context, sheet, ids) {
  if (!ids.length) return;
  if (context.mode === 'legacy') {
    deletePinRelationsAndCaches_(ids);
    SpreadsheetApp.flush();
    return;
  }
  const { records, owners } = readPinRelationCleanup_(context, sheet, ids);
  const pending = ids.filter(id => records.get(id)?.state === IMPORT_RECEIPT_STATES.CLEANUP_PENDING);
  // Existing media journals may predate the relation journal. Do not
  // infer permission to retire a live owner from a media file alone.
  if (ids.some(id => !records.has(id) && owners.has(id) && owners.get(id).state !== 'deleted')) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'missing owner evidence.', false);
  }
  const live = new Set(readMapSnapshot_(openMapInfoSheet_()).slice(1).map(row => String(row[MAP_ID_INDEX] || '').trim()));
  if (ids.some(id => live.has(id))) throw new Error('PIN_DELETE_CONFLICT');
  retirePinOwners_(context, pending);
  SpreadsheetApp.flush();
  const retired = readPinOwners_(context.ss).byId;
  if (pending.some(id => owners.has(id) && retired.get(id)?.state !== 'deleted')) throw new Error('PIN_DELETE_CONFLICT');
  deletePinRelationsAndCaches_(ids.filter(id => records.get(id)?.state !== IMPORT_RECEIPT_STATES.COMPLETED));
  if (!pending.length) return;
  markPinCleanupCompleted_(sheet, pending.map(id => records.get(id)));
  SpreadsheetApp.flush();
  const completed = readPinRelationCleanup_(context, sheet, pending).records;
  if (pending.some(id => completed.get(id)?.state !== IMPORT_RECEIPT_STATES.COMPLETED)) throw new Error('PIN_DELETE_CONFLICT');
}

function markPinCleanupCompleted_(sheet, receipts) {
  groupContiguousPinDeleteRows_(receipts).forEach(function(run) {
    sheet.getRange(run.startRow, 5, run.entries.length, 1).setValues(
      run.entries.map(function() { return [IMPORT_RECEIPT_STATES.COMPLETED]; })
    );
  });
}

function completePinPhotoCleanup_(receipts) {
  if (!receipts.length) return;
  withImportReceiptLock_(function() {
    const ids = receipts.map(function(receipt) { return receipt.pinId; });
    const current = readPinPhotoCleanup_(ids);
    // Resolve the row again and update only the state of the matching generation.
    const matches = [];
    receipts.forEach(function(receipt) {
      const found = current.pending.get(receipt.pinId);
      if (found && found.idempotencyKey === receipt.idempotencyKey) {
        matches.push(found);
      } else if (found || !current.completed.has(receipt.pinId)) {
        throw new Error('PIN_DELETE_CONFLICT');
      }
    });
    markPinCleanupCompleted_(current.sheet, matches);
  });
}

// Recheck later if the ID reappears or the read fails.
function pinDeleteFileStillReferenced_(receipt) {
  const fileId = receipt.cleanupFileId;
  const sheet = getRequiredSheet_(SHEET_NAME);
  const headers = checkedPinHeaders_(sheet, SHEET_NAME);
  const rows = readPinDeleteReferences_(sheet, 1, sheet.getLastRow());
  if (!rows.length || rows[0].fileId !== headers[MAP_PHOTO_INDEX] || rows[0].pinId !== headers[MAP_ID_INDEX]
      || rows[0].audioId !== (headers[MAP_AUDIO_INDEX] || '')) {
    throw new Error('PIN_DELETE_CONFLICT');
  }
  let referenced = false;
  for (var i = 1; i < rows.length; i += 1) {
    const row = rows[i];
    if (row.pinId.trim() === receipt.pinId || /^#/.test(row.fileId) || /^#/.test(row.audioId)) {
      throw new Error('PIN_DELETE_CONFLICT');
    }
    if (row.fileId.trim() === fileId || row.audioId.trim() === fileId) referenced = true;
  }
  return referenced;
}

// Outside the lock, recheck protection for each file as references can change during Drive operations.
function cleanupDeletedPinPhoto_(receiptSheet, receipt) {
  const fileId = receipt.cleanupFileId;
  const protection = inspectDriveImportSourceProtection_([{ fileId: fileId }]);
  if (protection.protectAll) return false;
  if (protection.fileIds[fileId]) return true;
  if (protection.uncertainFileIds[fileId] || !protection.managedFileIds[fileId]) return false;
  // Respect protection from other deletions and wait for a fresh read if the row moved.
  const row = receiptSheet.getRange(receipt.rowNumber, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).getValues()[0];
  if (row[0] !== receipt.idempotencyKey || row[3] !== receipt.payloadHash
      || row[18] !== 'delete-pin-photo' || row[19] !== receipt.pinId || row[20] !== fileId) return false;
  if (row[4] === IMPORT_RECEIPT_STATES.COMPLETED) return true;
  if (row[4] !== IMPORT_RECEIPT_STATES.CLEANUP_PENDING) return false;
  if (pinDeleteFileStillReferenced_(receipt)) return true;
  const file = DriveApp.getFileById(fileId);
  if (!file.isTrashed()) {
    if (pinOperation_?.locked) {
      const root = DriveApp.getFolderById(getMediaDriveRootId_());
      const photos = mediaDriveInspectFolder_(root, MEDIA_DRIVE_NAMES.photos);
      if (!photos || !mediaDriveIsExactDirectChild_(file, photos.getId())) return false;
    }
    pinOperation_?.recheck();
    file.setTrashed(true);
  }
  return true;
}

function drainPinPhotoCleanup_(journals, deletedIds) {
  const receipts = deletedIds.map(function(id) { return journals.pending.get(id); }).filter(Boolean);
  if (!receipts.length) return [];
  const results = new Map();
  const done = receipts.filter(function(receipt) {
    const fileId = receipt.cleanupFileId;
    if (!results.has(fileId)) {
      try {
        results.set(fileId, cleanupDeletedPinPhoto_(journals.sheet, receipt));
      } catch (_error) {
        logPinDeleteStage_(receipt.pinId, 'photo_cleanup_failed');
        results.set(fileId, false);
      }
    }
    return results.get(fileId);
  });
  try {
    completePinPhotoCleanup_(done);
  } catch (_error) {
    // If recording completion failed, check trash again before resuming.
    return receipts.map(function(receipt) { return receipt.pinId; });
  }
  return receipts.filter(function(receipt) { return !results.get(receipt.cleanupFileId); })
    .map(function(receipt) { return receipt.pinId; });
}

function finishPinDelete_(result, mutationError, audio, photos, cleanupIds) {
  // Do not change rows or cleanup records before verifying history and protection.
  if (mutationError && (!photos || mutationError.code === 'PIN_PHOTO_PROTECTION_UNAVAILABLE')) {
    return pinDeletePrecheckFailure_(mutationError);
  }
  if (!mutationError && (!result || !result.ok)) return result;
  // Member recovery must recheck the deletion evidence before touching media.
  if (mutationError && pinOperation_?.locked) throw mutationError;
  // A related write might fail after deletion. Recheck each audio record against the remaining pins.
  const audioDrain = drainPreparedPinDeleteAudioCleanup_(audio, mutationError ? null : cleanupIds);
  if (mutationError) throw mutationError;
  const pendingIds = new Set(drainPinPhotoCleanup_(photos, cleanupIds));
  if (photos.retainedPhotoCount) result.retainedPhotoCount = photos.retainedPhotoCount;
  (audioDrain.pendingIds || []).forEach(function(id) { pendingIds.add(id); });
  if (audio && audio.entries.some(function(entry) { return entry.hadJournal; })) {
    result.cleanupRequired = audioDrain.cleanupRequired;
  }
  if (pendingIds.size) {
    result.cleanupRequired = true;
    result.cleanupPendingIds = cleanupIds.filter(function(id) { return pendingIds.has(id); });
  }
  return result;
}

// Use a separate cleanup entry point so older servers can never interpret a retry as deletion.
function resumePinCleanup(data) {
  const context = requireActionContext_('map.manage', data);
  return withPinOperation_(context, data, 'map.manage', resumePinCleanupRequest_);
}

function resumePinCleanupRequest_(data) {
  const ids = normalizePinDeleteRequestIds_(data.ids);
  if (data.allPending === true ? data.ids !== undefined : !ids.length) {
    return serverFailure_('PIN_CLEANUP_TARGET_INVALID');
  }
  return resumePinCleanup_(data.allPending === true ? null : ids, data);
}

function withPinDeleteLock_(callback) {
  return pinOperation_?.locked ? callback() : withSpreadsheetMutationLock_(callback);
}

function resumePinCleanup_(requestedIds, data) {
  if (pinOperation_?.locked && requestedIds && (!requestedIds.length
      || data.ids.some(id => typeof id !== 'string' || !id || id.trim() !== id))) {
    return serverFailure_('PIN_CLEANUP_TARGET_INVALID');
  }
  let photos;
  let audio;
  let cleanupIds = [];
  let result;
  try {
    result = withPinDeleteLock_(function() {
      const context = requireActionContext_('map.manage', data);
      const receiptSheet = ensureImportReceiptSchemaForSave_();
      const selected = requestedIds && new Set(requestedIds);
      const pending = new Set();
      const unknown = new Set(context.mode === 'members' ? requestedIds : []);
      readFixedWidthDataRows_(receiptSheet, IMPORT_RECEIPT_COLUMN_COUNT).forEach(function(row) {
        if (row[18] !== 'delete-pin-photo' && row[18] !== 'delete-pin-audio'
            && !(context.mode === 'members' && row[18] === 'delete-pin-relations')) return;
        const id = String(row[19] || '');
        if (selected && !selected.has(id)) return;
        unknown.delete(id);
        if (row[4] === IMPORT_RECEIPT_STATES.COMPLETED) return;
        if (!id || id !== id.trim() || String(row[7]) !== id) {
          throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'invalid cleanup target.', false);
        }
        pending.add(id);
      });
      const rows = readMapSnapshot_(openMapInfoSheet_());
      const liveIds = new Set(rows.slice(1).map(function(row) { return String(row[MAP_ID_INDEX] || '').trim(); }));
      cleanupIds = Array.from(pending).filter(function(id) { return !liveIds.has(id); });
      if (cleanupIds.length) {
        // Resume an interrupted audio reservation only if its pin row is gone.
        photos = readPinPhotoCleanup_(cleanupIds);
        audio = preparePinDeleteAudioCleanup_([], cleanupIds, receiptSheet);
        finishPinRelations_(context, receiptSheet, cleanupIds);
      }
      const failedIds = (requestedIds || Array.from(pending)).filter(id => liveIds.has(id) || unknown.has(id));
      return {
        ok: true, deletedCount: 0, cleanupRequired: false,
        failedIds: failedIds,
        skippedCount: context.mode === 'members' ? failedIds.length : pending.size - cleanupIds.length
      };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return importItemFailureFromError_(error);
  }
  if (!result.ok) return result;
  if (cleanupIds.length) finishPinDelete_(result, null, audio, photos, cleanupIds);
  result.pendingCount = (result.cleanupPendingIds || []).length;
  result.completedCount = cleanupIds.length - result.pendingCount;
  return result;
}

function deletePin(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', deletePinRequest_);
}

function deletePinRequest_(data) {
  if (!data || !data.id) return { ok: false, error: 'missing id' };
  if (pinOperation_?.locked && (data.cleanupOnly !== undefined || data.allPending !== undefined)) {
    return serverFailure_('PIN_CLEANUP_TARGET_INVALID');
  }

  if (!hasPinDeletePhotoSelection_(data, [data.id])) return serverFailure_('PIN_DELETE_CONFLICT');
  const sheet = openMapInfoSheet_();
  const rows = readMapSnapshot_(sheet);
  const snapshots = buildPinDeleteSnapshots_(rows, [data.id]);
  const snapshot = snapshots[0];
  const pinId = String(data.id);
  const prepared = preparePinDelete_(snapshots, [pinId]);
  if (!prepared.ok) return prepared;
  const audio = prepared.audio;

  let result;
  let mutationError = null;
  let photos;
  try {
    result = withPinDeleteLock_(function() {
      checkedPinHeaders_(sheet, SHEET_NAME);
      const context = requireActionContext_('pin.create', data);
      const currentRows = readMapSnapshot_(sheet);
      const conflict = checkDeleteSelection_(context, data, [pinId], currentRows, false);
      if (conflict) return conflict;
      const current = indexCurrentPinDeleteRows_(currentRows)[pinId];
      photos = readPinPhotoCleanup_([pinId]);
      if (current && (!snapshot || current.duplicate || current.fileId !== snapshot.fileId
          || data.expectedFileIds[current.pinId] !== current.fileId)) {
        logPinDeleteStage_(pinId, snapshot ? 'file_id_conflict' : 'appeared_after_snapshot');
        return serverFailure_('PIN_DELETE_PHOTO_CONFLICT');
      }
      if (current) {
        reservePinRelations_(context, photos.sheet, [pinId], data, false);
        reservePinPhotoCleanup_(photos, [current], prepared.protection);
        const journal = current.audioId && claimPinDeleteAudioCleanup_(audio, pinId, current.audioId);
        if (journal) SpreadsheetApp.flush();
        if (!pinDeleteRowsStillMatch_(sheet, [current])) {
          return serverFailure_('PIN_DELETE_CONFLICT');
        }
        sheet.deleteRow(current.rowNumber);
        SpreadsheetApp.flush();
        if (findMapInfoRowByPinId_(sheet, pinId)) {
          return serverFailure_('PIN_DELETE_CONFLICT');
        }
        if (journal) stagePinDeleteAudioCleanup_(audio, journal);
      }
      finishPinRelations_(context, photos.sheet, [pinId]);
      if (!snapshot && !photos.pending.has(pinId) && !photos.completed.has(pinId)
          && !(audio && audio.entries.some(function(entry) { return entry.hadJournal; }))) {
        return { ok: false, error: 'id not found' };
      }
      return { ok: true };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    mutationError = error;
  }
  return finishPinDelete_(result, mutationError, audio, photos, [pinId]);
}

function bulkDeletePins(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', bulkDeletePinsRequest_);
}

function bulkDeletePinsRequest_(data) {
  if (!data || !Array.isArray(data.ids) || data.ids.length === 0) {
    return { ok: false, error: 'ids must be a non-empty array' };
  }

  const requestedPinIds = normalizePinDeleteRequestIds_(data.ids);
  if (pinOperation_?.locked && (data.allPending !== undefined
      || (data.cleanupOnly !== undefined && typeof data.cleanupOnly !== 'boolean'))) {
    return serverFailure_('PIN_CLEANUP_TARGET_INVALID');
  }
  if (data.cleanupOnly === true) {
    requireAction_('map.manage', data);
    return resumePinCleanup_(requestedPinIds, data);
  }
  if (!hasPinDeletePhotoSelection_(data, requestedPinIds)) return serverFailure_('PIN_DELETE_CONFLICT');
  const sheet = openMapInfoSheet_();
  const rows = readMapSnapshot_(sheet);
  const snapshots = buildPinDeleteSnapshots_(rows, data.ids);
  const prepared = preparePinDelete_(snapshots, requestedPinIds);
  if (!prepared.ok) return prepared;
  const audio = prepared.audio;

  const failedIdSet = Object.create(null);
  let result;
  let mutationError = null;
  let photos;
  let cleanupIds = [];
  try {
    result = withPinDeleteLock_(function() {
      checkedPinHeaders_(sheet, SHEET_NAME);
      const context = requireActionContext_('pin.create', data);
      const currentRows = readMapSnapshot_(sheet);
      const conflict = checkDeleteSelection_(context, data, requestedPinIds, currentRows, true);
      if (conflict) return conflict;
      const currentById = indexCurrentPinDeleteRows_(currentRows);
      photos = readPinPhotoCleanup_(requestedPinIds);
      const currentEntries = [];
      snapshots.forEach(function(snapshot) {
        const current = currentById[snapshot.pinId];
        if (!current) return;
        if (current.duplicate || current.fileId !== snapshot.fileId
            || data.expectedFileIds[current.pinId] !== current.fileId) {
          failedIdSet[snapshot.pinId] = true;
          logPinDeleteStage_(snapshot.pinId, 'file_id_conflict');
          return;
        }
        currentEntries.push(current);
      });
      reservePinRelations_(context, photos.sheet, requestedPinIds, data, true);
      reservePinPhotoCleanup_(photos, currentEntries, prepared.protection);
      currentEntries.forEach(function(entry) {
        if (entry.audioId) entry.audioJournal = claimPinDeleteAudioCleanup_(audio, entry.pinId, entry.audioId);
      });
      if (currentEntries.some(function(entry) { return entry.audioJournal; })) SpreadsheetApp.flush();
      groupContiguousPinDeleteRows_(currentEntries).forEach(function(run) {
        try {
          if (!pinDeleteRowsStillMatch_(sheet, run.entries)) {
            run.entries.forEach(function(entry) { failedIdSet[entry.pinId] = true; });
            return;
          }
          sheet.deleteRows(run.startRow, run.entries.length);
        } catch (_error) {
          run.entries.forEach(function(entry) {
            logPinDeleteStage_(entry.pinId, 'spreadsheet_delete_failed');
          });
        }
      });

      // Some deletions may have succeeded. Keep related rows for all remaining pins.
      SpreadsheetApp.flush();
      const remaining = currentEntries.length
        ? indexCurrentPinDeleteRows_(readMapSnapshot_(sheet)) : currentById;
      const deleted = currentEntries.filter(function(entry) {
        if (failedIdSet[entry.pinId] || remaining[entry.pinId]) return false;
        if (entry.audioJournal) stagePinDeleteAudioCleanup_(audio, entry.audioJournal);
        return true;
      });
      cleanupIds = requestedPinIds.filter(function(id) { return !failedIdSet[id] && !remaining[id]; });
      finishPinRelations_(context, photos.sheet, cleanupIds);
      const failedIds = snapshots.map(function(snapshot) { return snapshot.pinId; })
        .filter(function(id) { return failedIdSet[id] || remaining[id]; });
      const snapshotIds = new Set(snapshots.map(function(snapshot) { return snapshot.pinId; }));
      requestedPinIds.forEach(function(id) {
        if (!snapshotIds.has(id) && remaining[id]) failedIds.push(id);
      });
      return { ok: true, deletedCount: deleted.length, failedIds: failedIds };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    mutationError = error;
  }
  return finishPinDelete_(result, mutationError, audio, photos, cleanupIds);
}
