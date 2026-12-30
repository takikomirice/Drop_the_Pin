// map_info stays at 16 columns. Keep reservations across interrupted writes and
// deletions: a retry may finish the same creation, never adopt an existing pin.
const PIN_OWNER_HEADERS_ = ['pinId', 'creatorId', 'groupId', 'requestHash', 'state'];

function denyPinAccess_() {
  throw new Error('EDIT_ACCESS_DENIED');
}

function canEditPin_(actor, ownership) {
  if (!actor) return false;
  if (actor.role === 'owner' || actor.role === 'admin') return true;
  if (actor.role !== 'editor' || !validContainerId_(actor.memberId)
      || !ownership || !validContainerId_(ownership.creatorId)
      || (ownership.groupId !== '' && !validContainerId_(ownership.groupId))) return false;
  return actor.memberId === ownership.creatorId || actor.scope === 'all'
    || (actor.scope === 'group' && !!actor.groupId && actor.groupId === ownership.groupId);
}

function readPinOwners_(ss) {
  const sheet = ss.getSheetByName('pin_owners');
  const byId = new Map();
  const byRequest = new Map();
  if (sheet && sheet.getLastRow()) {
    const range = sheet.getDataRange();
    const rows = range.getValues();
    if (JSON.stringify(rows[0]) !== JSON.stringify(PIN_OWNER_HEADERS_)
        || range.getFormulas().some(row => row.some(Boolean))) denyPinAccess_();
    rows.slice(1).forEach(function([pinId, creatorId, groupId, requestHash, state], i) {
      if (!validContainerId_(pinId) || !validContainerId_(creatorId)
          || (groupId !== '' && !validContainerId_(groupId))
          || typeof requestHash !== 'string' || !/^[a-f0-9]{64}$/.test(requestHash)
          || !['pending', 'active', 'deleted'].includes(state)) denyPinAccess_();
      const record = { pinId, creatorId, groupId, requestHash, state, row: i + 2 };
      if (byId.has(pinId) || byRequest.has(requestHash)) denyPinAccess_();
      byId.set(pinId, record);
      byRequest.set(requestHash, record);
    });
  }
  return { sheet, byId, byRequest };
}

function pinAccessIndex_(context, rows) {
  const editor = context.actor.role === 'editor';
  let owners;
  if (editor) {
    try { owners = readPinOwners_(context.ss).byId; }
    catch (_) { owners = new Map(); } // Uncertain authorship grants no student rights.
  }
  const pins = new Map();
  const files = new Set();
  const shared = new Set();
  const linked = new Set();
  for (const row of rows.slice(1)) {
    const id = String(row[8] || '').trim();
    pins.set(id, pins.has(id) || String(row[8]) !== id ? null : row);
    for (const value of [row[6], row[15]]) {
      const file = String(value || '').trim();
      if (!file) continue;
      if (files.has(file)) shared.add(file);
      files.add(file);
    }
  }
  if (editor) {
    for (const [name, columns] of [['route_pins', [1]], ['routes', [5, 6]], ['journey_stops', [3]]]) {
      const sheet = context.ss.getSheetByName(name);
      if (!sheet) continue;
      for (const row of sheet.getDataRange().getValues().slice(1)) {
        for (const column of columns) {
          if (!row[column]) continue;
          if (name === 'journey_stops') {
            try { linked.add(String(JSON.parse(row[column])).trim()); }
            catch (_) { denyPinAccess_(); }
          } else linked.add(String(row[column]).trim());
        }
      }
    }
  }
  function permissions(id) {
    const key = String(id);
    const row = pins.get(key);
    const record = owners && owners.get(key);
    const canEdit = !!key && !!row && (context.mode === 'legacy'
      || canEditPin_(context.actor, record && record.state === 'active' ? record : null));
    const canDelete = canEdit && (!editor || (!linked.has(key)
      && ![row[6], row[15]].some(file => shared.has(String(file || '').trim()))));
    return { canEdit, canDelete, canDuplicate: canEdit };
  }
  return { permissions, pins, shared };
}

function requirePinTargets_(context, ids, rows, action = 'canEdit') {
  if (context.mode === 'legacy') return;
  const index = pinAccessIndex_(context, rows || readMapSnapshot_(openMapInfoSheet_(context.ss)));
  if (!ids.length || ids.some(id => !index.permissions(id)[action])) denyPinAccess_();
  return index;
}

function reservePinOwner_(context, key, receipt, sheet, beforeReserve) {
  const owners = readPinOwners_(context.ss);
  const record = owners.byRequest.get(key);
  if (record) {
    if (record.state === 'deleted' || record.creatorId !== context.actor.memberId || (receipt && receipt.pinId !== record.pinId)
        || (!receipt && record.state === 'active')) denyPinAccess_();
    const current = findMapInfoRowByPinId_(sheet, record.pinId);
    if ((!receipt && current) || (!current && record.state === 'active')) denyPinAccess_();
    if (beforeReserve) beforeReserve(record.pinId);
    return record.pinId;
  }
  if (receipt) denyPinAccess_();
  const id = Utilities.getUuid();
  if (owners.byId.has(id) || findMapInfoRowByPinId_(sheet, id)) denyPinAccess_();
  if (beforeReserve) beforeReserve(id);
  const target = owners.sheet || context.ss.insertSheet('pin_owners');
  const row = [id, context.actor.memberId, context.actor.groupId, key, 'pending'];
  const lastRow = target.getLastRow();
  const values = lastRow ? [row] : [PIN_OWNER_HEADERS_, row];
  const maxRows = target.getMaxRows();
  if (lastRow + values.length > maxRows) target.insertRowsAfter(maxRows, lastRow + values.length - maxRows);
  const range = target.getRange(lastRow + 1, 1, values.length, row.length);
  range.setNumberFormat('@');
  range.setValues(values);
  SpreadsheetApp.flush();
  if (JSON.stringify(range.getValues()) !== JSON.stringify(values)) throw new Error('PIN_HISTORY_UNAVAILABLE');
  return id;
}

function finishPinOwner_(context, key, id) {
  const receipt = findImportReceipt_(ensureImportReceiptSchemaForSave_(true), key);
  if (!receipt || receipt.pinId !== id || ![IMPORT_RECEIPT_STATES.COMPLETED,
      IMPORT_RECEIPT_STATES.CLEANUP_PENDING].includes(receipt.state)) throw new Error('PIN_HISTORY_UNAVAILABLE');
  const owners = readPinOwners_(context.ss);
  const record = owners.byRequest.get(key);
  if (!record || record.state === 'deleted' || record.pinId !== id || record.creatorId !== context.actor.memberId
      || !findMapInfoRowByPinId_(openMapInfoSheet_(context.ss), id)) denyPinAccess_();
  if (record.state === 'pending') {
    owners.sheet.getRange(record.row, 5).setValue('active');
    SpreadsheetApp.flush();
    const saved = readPinOwners_(context.ss).byRequest.get(key);
    if (!saved || saved.pinId !== id || saved.state !== 'active'
        || saved.creatorId !== record.creatorId || saved.groupId !== record.groupId) {
      throw new Error('PIN_HISTORY_UNAVAILABLE');
    }
  }
}

function projectSavedPin_(context, result, rows) {
  if (!result.pin) return result;
  const pin = result.pin;
  if (context.mode === 'legacy') {
    const snapshot = rows || readMapSnapshot_(openMapInfoSheet_(context.ss));
    const index = pinAccessIndex_(context, snapshot);
    const row = index.pins.get(pin.id);
    if (row && String(row[13] || '') === pin.updatedAt) pin.permissions = index.permissions(pin.id);
    return result;
  }
  const index = requirePinTargets_(context, [pin.id]);
  pin.permissions = index.permissions(pin.id);
  if (context.actor.role !== 'owner') pin.folderUrl = '';
  return result;
}

// GAS globals last for one synchronous execution. Member media operations
// keep one ScriptLock from target validation through Drive and receipt commit.
// Nested receipt callbacks still flush, but never acquire or release this lock.
let pinOperation_ = null;

function withPinOperation_(context, data, action, run) {
  const recheck = () => requireAction_(action, data);
  if (pinOperation_) denyPinAccess_();
  if (context.mode === 'legacy') {
    pinOperation_ = { locked: false, recheck };
    try {
      const result = run(data, context);
      if (!result.ok || !result.pin) return result;
      // Legacy media work releases its locks before returning the saved pin.
      const current = requireActionContext_(action, data);
      if (current.mode !== 'legacy') denyPinAccess_();
      return projectSavedPin_(current, result);
    } finally { pinOperation_ = null; }
  }
  return withSpreadsheetMutationLock_(function() {
    const current = requireActionContext_(action, data);
    if (current.mode !== 'members' || pinOperation_) denyPinAccess_();
    pinOperation_ = { locked: true, recheck };
    try {
      const result = run(data, current);
      if (result.ok && pinOperation_.creation) {
        const { key, id } = pinOperation_.creation;
        if (result.pin?.id !== id) denyPinAccess_();
        finishPinOwner_(current, key, id);
      }
      return projectSavedPin_(current, result);
    } finally {
      pinOperation_ = null;
      SpreadsheetApp.flush();
    }
  });
}

function checkMediaRequest_(context, data, removing) {
  if (context.mode === 'legacy') return;
  if ((data.operationMode != null && typeof data.operationMode !== 'string')
      || data.fileId || data.folderId || data.audioId || data.targetFolderId
      || ((data.sourceDriveFileId || data.sourceKind === 'drive') && context.actor.role !== 'owner')) denyPinAccess_();
  if (!removing && data.operationMode !== 'attach-existing-pin' && data.operationMode !== 'replace-existing-audio') {
    requireAction_('map.manage', data);
    return;
  }
  const id = removing ? data.pinId : data.targetPinId;
  if (typeof id !== 'string' || !id || id.trim() !== id) denyPinAccess_();
  const index = requirePinTargets_(context, [id]);
  const audio = String(index.pins.get(id)[15] || '');
  if (context.actor.role === 'editor' && audio && (removing || data.operationMode === 'replace-existing-audio')) {
    if (index.shared.has(audio.trim())) denyPinAccess_();
    if (removing) checkPinFiles_([index.pins.get(id)]);
  }
}

// Keep the original keys. Attachments bind the installer and target version
// in memberMediaHash_ below. Creations use a separate owner reservation.
function resumeMemberDrivePhoto_(context, normalized, pending, receiptSheet, mapSheet) {
  const owners = readPinOwners_(context.ss);
  const fresh = normalized.idempotencyKeyHash !== pending.idempotencyKey;
  const originalKey = pending.jobId + ':' + pending.itemId;
  if (context.actor.role !== 'owner' || pending.operationMode !== normalized.operationMode
      || pending.mediaKind !== 'photo' || pending.sourceDriveFileId !== normalized.sourceDriveFileId
      || pending.targetPinId !== normalized.targetPinId || pending.cleanupFileId
      || pending.fileId === normalized.sourceDriveFileId
      || !pending.jobId || !pending.itemId || sha256Hex_(originalKey) !== pending.idempotencyKey
      || (fresh && owners.byRequest.has(normalized.idempotencyKeyHash))
      || (!fresh && (normalized.jobId !== pending.jobId || normalized.itemId !== pending.itemId))
      || (!!pending.leaseOwner !== !!pending.leaseUntil)
      || (pending.leaseUntil && !Number.isFinite(Date.parse(pending.leaseUntil)))) denyPinAccess_();
  if (importLeaseIsActive_(pending, getImportNow_())) {
    throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'Drive source is in progress.', true);
  }
  // importReceiptFromRow_ defaults an old blank media kind to photo. Recovery
  // requires the actual member-era record, including explicit copy metadata.
  const range = receiptSheet.getRange(pending.rowNumber, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT);
  if (!recoverableDriveReceipt_(pending) || range.getFormulas()[0].some(Boolean)
      || JSON.stringify(range.getValues()[0]) !== JSON.stringify(importReceiptToRow_(pending))
      || pending.imageUrl !== (pending.fileId ? importPhotoImageUrl_(pending.fileId) : '')
      || pending.folderUrl !== (pending.fileId ? getDriveFolderUrl_(pending.targetFolderId) : '')) denyPinAccess_();
  if (fresh && findImportReceipt_(receiptSheet, pending.idempotencyKey)?.rowNumber !== pending.rowNumber) denyPinAccess_();
  Object.assign(normalized, { jobId: pending.jobId, itemId: pending.itemId,
    idempotencyKey: originalKey, idempotencyKeyHash: pending.idempotencyKey });
  const owner = owners.byRequest.get(pending.idempotencyKey);
  const hash = hashImportPayload_(normalized);
  if (normalized.targetPinId) {
    if (owner || pending.pinId !== normalized.targetPinId
        || pending.targetFolderId !== normalized.targetFolderId
        || pending.tempFileName !== importPhotoAttachTempFileName_(pending.idempotencyKey)
        || typeof pending.payloadHash !== 'string' || !/^[a-f0-9]{64}$/.test(pending.payloadHash)) denyPinAccess_();
    // A single digest binds the actor, target version and photo. A mismatch
    // cannot establish which changed and never authorizes a takeover.
    if (fresh && pending.payloadHash !== memberMediaHash_(context, normalized, hash)) {
      throw importItemError_('DRIVE_PHOTO_RECOVERY_REQUIRED', 'attachment could not be verified.', false);
    }
    return hash;
  }
  if (!owner || owner.creatorId !== context.actor.memberId || owner.state !== 'pending'
      || owner.pinId !== pending.pinId) denyPinAccess_();
  if (hash !== pending.payloadHash) {
    throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
  }
  const current = findMapInfoRowByPinId_(mapSheet, owner.pinId);
  if (!current) return hash;
  if (!pending.fileId || current.row[6] !== pending.fileId) denyPinAccess_();
  const expected = mapInfoStorageRow_(buildMapInfoRow_(normalized, {
    pinId: owner.pinId, fileId: pending.fileId, imageUrl: pending.imageUrl
  }));
  // Sheets may store the validated event text as a Date. Only compare that
  // cell in sheet time, keeping string cells and every other field exact.
  const event = current.row[12];
  if (expected[12] && event instanceof Date && Number.isFinite(event.getTime())) {
    if (expected[12].length === 16) expected[12] += ':00';
    current.row[12] = readStoredPinEventAt_(event);
  }
  // Column A is generated at creation time and is not part of the request.
  if (!current.row[0] || current.row.slice(1).some((value, i) => value !== expected[i + 1])
      || mapSheet.getRange(current.rowNumber, 1, 1, MAP_INFO_COLUMN_COUNT).getFormulas()[0].some(Boolean)) {
    throw importItemError_('DRIVE_PHOTO_RECOVERY_REQUIRED', 'pending pin changed.', false);
  }
  return hash;
}

function prepareMemberImport_(context, normalized, receipt, sheet, folderId) {
  if (context.mode === 'legacy') return;
  const key = normalized.idempotencyKeyHash;
  function checkUpload(id) {
    if (folderId) checkMemberUpload_(normalized, receipt, folderId, id);
  }
  if (normalized.targetPinId) return checkUpload(normalized.targetPinId);
  const id = reservePinOwner_(context, key, receipt, sheet, checkUpload);
  pinOperation_.creation = { key, id };
  normalized.newPinId = id;
}

function checkPinMediaRead_(context, payload) {
  if (context.mode === 'legacy') return;
  if (typeof payload.pinId !== 'string' || payload.pinId.trim() !== payload.pinId
      || Object.keys(payload).some(key => key !== '__editToken' && key !== 'pinId')) denyPinAccess_();
}

function checkDeleteSelection_(context, data, ids, rows, bulk) {
  if (context.mode === 'legacy') return null;
  if (bulk && data.ids.some(id => typeof id !== 'string')) denyPinAccess_();
  const live = new Set(rows.slice(1).map(row => String(row[MAP_ID_INDEX] || '').trim()));
  if (ids.length && ids.every(id => !live.has(id))) {
    // Only an exact replay by the same still-authorized actor gets reload
    // guidance. Unknown and foreign IDs take the same denial path.
    const digest = pinDeleteSelectionHash_(context, data, ids, bulk);
    const receipts = readPinRelationCleanup_(context, ensureImportReceiptSchemaForSave_(), ids).records;
    if (digest && ids.every(id => receipts.get(id)?.itemId === digest)) {
      return serverFailure_('PIN_DELETE_CONFLICT');
    }
    denyPinAccess_();
  }
  const index = requirePinTargets_(context, ids, rows, 'canDelete');
  // Check the ownership table before any destructive operation, including
  // one by a manager who does not otherwise need it to edit an old pin.
  if (context.actor.role !== 'editor') readPinOwners_(context.ss);
  else checkPinFiles_(ids.map(id => index.pins.get(id)));
  const versions = bulk ? data.versions : [data];
  const selected = new Set(ids);
  if (!Array.isArray(versions) || versions.length !== ids.length || (bulk && data.ids.length !== ids.length)) {
    return serverFailure_('PIN_DELETE_CONFLICT');
  }
  for (const version of versions) {
    if (!version || !selected.delete(version.id)) return serverFailure_('PIN_DELETE_CONFLICT');
    const row = index.pins.get(version.id);
    if (pinVersionConflict_(version, row[13]) || data.expectedFileIds[version.id] !== String(row[6] || '')) {
      return serverFailure_('PIN_DELETE_CONFLICT');
    }
  }
  return null;
}

function retirePinOwners_(context, ids) {
  if (context.mode === 'legacy' || !ids.length) return;
  const owners = readPinOwners_(context.ss);
  const entries = ids.map(id => owners.byId.get(id)).filter(record => record && record.state !== 'deleted')
    .map(record => ({ rowNumber: record.row }));
  for (const run of groupContiguousPinDeleteRows_(entries)) {
    owners.sheet.getRange(run.startRow, 5, run.entries.length, 1)
      .setValues(run.entries.map(() => ['deleted']));
  }
}

function memberMediaHash_(context, normalized, hash, receipt) {
  if (context.mode === 'legacy' || !normalized.targetPinId) return hash;
  const bound = sha256Hex_(JSON.stringify([context.actor.memberId, hash]));
  if (receipt && (receipt.payloadHash !== bound || receipt.pinId !== normalized.targetPinId
      || receipt.targetPinId !== normalized.targetPinId || receipt.operationMode !== normalized.operationMode)) {
    denyPinAccess_();
  }
  return bound;
}

// A temporary filename alone never establishes ownership. Reuse only the
// verified managed copy for this receipt or an unlinked matching upload.
function checkMemberUpload_(normalized, receipt, folderId, pinId) {
  const audio = !!normalized.audioBytes;
  const key = normalized.idempotencyKeyHash;
  const name = audio ? importAudioTempFileName_(key) : normalized.targetPinId
    ? importPhotoAttachTempFileName_(key) : importTempFileName_(pinId);
  function checkPhotoSource(fileId) {
    if (audio || !normalized.sourceDriveFileId) return;
    const rows = readFixedWidthDataRows_(ensureImportReceiptSchemaForSave_(), IMPORT_RECEIPT_COLUMN_COUNT);
    if (rows.some(row => String(row[16]).trim() === fileId
        || (String(row[10]).trim() === fileId && row[0] !== key))) denyPinAccess_();
  }
  if (receipt && (receipt.tempFileName !== name || receipt.targetFolderId !== folderId
      || receipt.mediaKind !== (audio ? 'audio' : 'photo'))) denyPinAccess_();
  if (receipt && receipt.fileId) {
    const linked = readMapSnapshot_(openMapInfoSheet_()).slice(1).filter(row =>
      String(row[6] || '').trim() === receipt.fileId || String(row[15] || '').trim() === receipt.fileId);
    if (linked.length > 1 || linked.some(row => row[8] !== receipt.pinId
        || row[audio ? 15 : 6] !== receipt.fileId)) denyPinAccess_();
    const saved = DriveApp.getFileById(receipt.fileId);
    if (!mediaDriveIsActive_(saved) || !mediaDriveIsExactDirectChild_(saved, folderId)
        || saved.getMimeType() !== (audio ? 'audio/mpeg' : 'image/jpeg')) denyPinAccess_();
    if (!audio && normalized.sourceDriveFileId && receipt.state !== IMPORT_RECEIPT_STATES.COMPLETED) {
      checkPhotoSource(receipt.fileId);
      if (saved.getId() !== receipt.fileId || saved.getSize() !== normalized.jpegBytes.length
          || Utilities.base64Encode(saved.getBlob().getBytes()) !== normalized.base64.split(',')[1]) denyPinAccess_();
    }
    return;
  }
  const iterator = DriveApp.getFolderById(folderId).getFilesByName(name);
  if (!iterator.hasNext()) return;
  const file = iterator.next();
  if (!receipt || iterator.hasNext() || !mediaDriveIsExactDirectChild_(file, folderId)) denyPinAccess_();
  checkPhotoSource(file.getId());
  const expected = audio ? normalized.audioBase64 : normalized.base64.split(',')[1];
  if (file.getMimeType() !== (audio ? 'audio/mpeg' : 'image/jpeg')
      || file.getSize() !== (audio ? normalized.audioBytes : normalized.jpegBytes).length
      || Utilities.base64Encode(file.getBlob().getBytes()) !== expected
      || readMapSnapshot_(openMapInfoSheet_()).slice(1).some(row =>
        row[6] === file.getId() || row[15] === file.getId())) denyPinAccess_();
}

function photoIsManagedForPin_(pinId, fileId) {
  const receipts = ensureImportReceiptSchemaForSave_();
  const rows = readFixedWidthDataRows_(receipts, IMPORT_RECEIPT_COLUMN_COUNT);
  const matching = rows.filter(row => row[10] === fileId);
  if (matching.length !== 1 || matching[0][7] !== pinId || matching[0][17] !== 'photo') return false;
  const root = DriveApp.getFolderById(getMediaDriveRootId_());
  const folder = mediaDriveInspectFolder_(root, MEDIA_DRIVE_NAMES.photos);
  if (!folder || matching[0][8] !== folder.getId()) return false;
  const file = DriveApp.getFileById(fileId);
  return !file.isTrashed() && file.getMimeType() === 'image/jpeg'
    && mediaDriveIsExactDirectChild_(file, folder.getId());
}

// Cleanup after replacement/removal must still refer to the old managed
// audio of this very pin, even after its map cell has already changed.
function checkPreviousAudio_(pinId, fileId) {
  if (!fileId) denyPinAccess_();
  const selected = new Map([[fileId, { pin: pinId, kind: 'audio' }]]);
  checkFileReceipts_(selected);
}

function checkPinFiles_(rows) {
  const selected = new Map();
  for (const row of rows) {
    for (const column of [6, 15]) {
      if (row[column]) selected.set(row[column], { pin: row[8], kind: column === 6 ? 'photo' : 'audio' });
    }
  }
  if (selected.size) checkFileReceipts_(selected);
}

function checkFileReceipts_(selected) {
  const matches = new Set();
  for (const receipt of readFixedWidthDataRows_(ensureImportReceiptSchemaForSave_(), IMPORT_RECEIPT_COLUMN_COUNT)) {
    if (selected.has(receipt[16])) denyPinAccess_();
    const file = receipt[10];
    const target = selected.get(file);
    if (!target) continue;
    if (matches.has(file) || target.pin !== receipt[7] || target.kind !== receipt[17]
        || receipt[4] !== IMPORT_RECEIPT_STATES.COMPLETED) denyPinAccess_();
    matches.add(file);
  }
  if (matches.size !== selected.size) denyPinAccess_();
}
