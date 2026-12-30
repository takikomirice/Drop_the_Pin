function normalizeImportAudioPayload_(data) {
  const source = data || {};
  if (!source || typeof source !== 'object' || Array.isArray(source)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audio payload is invalid.', false);
  }
  const jobId = normalizeImportIdentifier_(source.jobId, 'jobId', IMPORT_ITEM_ID_MAX_LENGTH);
  const itemId = normalizeImportIdentifier_(source.itemId, 'itemId', IMPORT_ITEM_ID_MAX_LENGTH);
  const idempotencyKey = normalizeImportIdentifier_(
    source.idempotencyKey,
    'idempotencyKey',
    IMPORT_IDEMPOTENCY_KEY_MAX_LENGTH
  );
  if (idempotencyKey !== jobId + ':' + itemId) {
    throw importItemError_('INVALID_IDEMPOTENCY_KEY', 'idempotency key mismatch.', false);
  }
  const operationMode = String(source.operationMode || '');
  if (['create-pin', 'attach-existing-pin', 'replace-existing-audio'].indexOf(operationMode) === -1) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'operationMode is invalid.', false);
  }
  const sourceKind = String(source.sourceKind || '');
  if (sourceKind !== 'local' && sourceKind !== 'drive') {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'sourceKind is invalid.', false);
  }
  if (source.audioMimeType !== 'audio/mpeg') {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audioMimeType is invalid.', false);
  }
  const audioBase64 = String(source.audioBase64 || '');
  if (!audioBase64 || audioBase64.length % 4 !== 0
      || !/^[A-Za-z0-9+/]*={0,2}$/.test(audioBase64)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audioBase64 is invalid.', false);
  }
  let audioBytes;
  try {
    audioBytes = Utilities.base64Decode(audioBase64);
    if (Utilities.base64Encode(audioBytes) !== audioBase64) throw new Error('non-canonical base64');
  } catch (_error) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audioBase64 is invalid.', false);
  }
  const byteLength = audioBytes && Number.isSafeInteger(audioBytes.length) ? audioBytes.length : -1;
  const first = byteLength > 0 ? ((Number(audioBytes[0]) + 256) % 256) : -1;
  const second = byteLength > 1 ? ((Number(audioBytes[1]) + 256) % 256) : -1;
  const third = byteLength > 2 ? ((Number(audioBytes[2]) + 256) % 256) : -1;
  const hasId3 = first === 0x49 && second === 0x44 && third === 0x33;
  const hasMpegFrameSync = first === 0xff && (second & 0xe0) === 0xe0;
  if (byteLength < IMPORT_AUDIO_MIN_BYTES || byteLength > IMPORT_AUDIO_MAX_BYTES
      || (!hasId3 && !hasMpegFrameSync)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'MP3 bytes are invalid.', false);
  }
  const sourceFileName = String(source.sourceFileName == null ? '' : source.sourceFileName).trim();
  if (!sourceFileName || sourceFileName.length > 255
      || /[\u0000-\u001f\u007f]/.test(sourceFileName)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'sourceFileName is invalid.', false);
  }
  const sourceDriveFileId = String(source.sourceDriveFileId || '').trim();
  if ((sourceKind === 'local' && sourceDriveFileId)
      || (sourceKind === 'drive' && !isValidDrivePhotoImportId_(sourceDriveFileId))) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'sourceDriveFileId is invalid.', false);
  }

  let targetPinId = '';
  let expectedUpdatedAt = '';
  let pin;
  if (operationMode === 'create-pin') {
    if (!source.pin || typeof source.pin !== 'object' || Array.isArray(source.pin)) {
      throw importItemError_('INVALID_AUDIO_PAYLOAD', 'pin is invalid.', false);
    }
    const pinSource = Object.assign({}, source.pin);
    if (pinSource.lat === '') pinSource.lat = null;
    if (pinSource.lng === '') pinSource.lng = null;
    pinSource.eventAt = pinSource.eventTime == null ? '' : pinSource.eventTime;
    try {
      pin = normalizeNewPinPayload_(pinSource, {
        strict: true,
        normalizeColor: true,
        defaultMissingStatus: ''
      });
    } catch (_error) {
      throw importItemError_('INVALID_AUDIO_PAYLOAD', 'pin is invalid.', false);
    }
  } else {
    targetPinId = normalizeImportIdentifier_(
      source.targetPinId,
      'targetPinId',
      IMPORT_ITEM_ID_MAX_LENGTH
    );
    if (typeof source.expectedUpdatedAt !== 'string'
        || source.expectedUpdatedAt.length > 64
        || /[\u0000-\u001f\u007f]/.test(source.expectedUpdatedAt)) {
      throw importItemError_('INVALID_AUDIO_PAYLOAD', 'expectedUpdatedAt is invalid.', false);
    }
    expectedUpdatedAt = source.expectedUpdatedAt;
    pin = {
      title: '', description: '', lat: null, lng: null, color: DEFAULT_COLOR,
      icon: 'default', status: '', tags: [], links: [], eventAt: ''
    };
  }
  return Object.assign({}, pin, {
    jobId: jobId,
    itemId: itemId,
    idempotencyKey: idempotencyKey,
    idempotencyKeyHash: sha256Hex_(idempotencyKey),
    operationMode: operationMode,
    targetPinId: targetPinId,
    expectedUpdatedAt: expectedUpdatedAt,
    sourceKind: sourceKind,
    sourceDriveFileId: sourceDriveFileId,
    sourceFileName: sourceFileName,
    audioMimeType: 'audio/mpeg',
    audioBase64: audioBase64,
    audioBytes: audioBytes
  });
}

function hashImportAudioPayload_(normalized) {
  const hashPayload = {
    mediaKind: 'audio',
    jobId: normalized.jobId,
    itemId: normalized.itemId,
    operationMode: normalized.operationMode,
    targetPinId: normalized.targetPinId,
    expectedUpdatedAt: normalized.expectedUpdatedAt,
    sourceKind: normalized.sourceKind,
    sourceDriveFileId: normalized.sourceDriveFileId,
    sourceFileName: normalized.sourceFileName,
    audioMimeType: normalized.audioMimeType,
    audioBase64: normalized.audioBase64
  };
  if (normalized.operationMode === 'create-pin') {
    hashPayload.pin = {
      title: normalized.title,
      description: normalized.description,
      lat: normalized.lat,
      lng: normalized.lng,
      color: normalized.color,
      icon: normalized.icon,
      status: PinData.receiptStatus(normalized.status),
      tags: normalized.tags.slice(),
      links: normalized.links.slice(),
      eventAt: normalized.eventAt
    };
  }
  return sha256Hex_(JSON.stringify(hashPayload));
}

function preflightImportAudioTarget_(mapSheet, normalized, preflightReceipt, payloadHash) {
  if (preflightReceipt) {
    if (String(preflightReceipt.payloadHash || '') !== payloadHash) {
      throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'audio payload conflict.', false);
    }
    if (String(preflightReceipt.mediaKind || '') !== 'audio') {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt media kind changed.', false);
    }
  }
  if (normalized.operationMode === 'create-pin') return;
  audioReceiptMapTarget_(mapSheet, normalized, preflightReceipt || null);
}

function importAudioTempFileName_(idempotencyKeyHash) {
  const digest = String(idempotencyKeyHash || '').toLowerCase();
  if (!/^[0-9a-f]{64}$/.test(digest)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt key is invalid.', false);
  }
  return '__drop_pin_audio_' + digest.slice(0, 32) + '.mp3';
}

function audioReceiptMapTarget_(mapSheet, normalized, receipt) {
  const pinId = normalized.operationMode === 'create-pin'
    ? String(receipt && receipt.pinId || '') : normalized.targetPinId;
  const target = pinId ? findMapInfoRowByPinId_(mapSheet, pinId) : null;
  const receiptFileId = String(receipt && receipt.fileId || '');
  if (target && receiptFileId && String(target.row[15] || '') === receiptFileId) {
    return { target: target, linked: true, cleanupFileId: String(receipt.cleanupFileId || '') };
  }
  if (normalized.operationMode === 'create-pin') {
    if (target) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio create pin already exists.', false);
    }
    return { target: null, linked: false, cleanupFileId: '' };
  }
  if (!target) {
    throw importItemError_('PIN_AUDIO_TARGET_NOT_FOUND', 'audio target is missing.', false);
  }
  const currentAudioId = String(target.row[15] || '');
  if (String(target.row[13] || '') !== normalized.expectedUpdatedAt) {
    throw importItemError_('PIN_AUDIO_CONFLICT', 'audio target was updated.', false);
  }
  if (normalized.operationMode === 'attach-existing-pin' && currentAudioId) {
    throw importItemError_('PIN_AUDIO_ALREADY_ATTACHED', 'audio target already has audio.', false);
  }
  if (normalized.operationMode === 'replace-existing-audio' && !currentAudioId) {
    throw importItemError_('PIN_AUDIO_MISSING', 'audio target has no audio.', false);
  }
  return {
    target: target,
    linked: false,
    cleanupFileId: normalized.operationMode === 'replace-existing-audio' ? currentAudioId : ''
  };
}

function assertAudioReceiptMetadata_(receipt, normalized, targetFolderId) {
  if (!receipt
      || String(receipt.mediaKind || '') !== 'audio'
      || String(receipt.operationMode || '') !== normalized.operationMode
      || String(receipt.targetPinId || '') !== normalized.targetPinId
      || String(receipt.targetFolderId || '') !== String(targetFolderId || '')
      || String(receipt.tempFileName || '') !== importAudioTempFileName_(normalized.idempotencyKeyHash)
      || String(receipt.sourceDriveFileId || '') !== normalized.sourceDriveFileId
      || String(receipt.imageUrl || '') !== '') {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt metadata changed.', false);
  }
}

function assertAudioSourceReceiptAvailable_(receiptSheet, normalized) {
  if (!normalized.sourceDriveFileId || receiptSheet.getLastRow() < 2) return;
  const rows = receiptSheet.getRange(
    2, 1, receiptSheet.getLastRow() - 1, IMPORT_RECEIPT_COLUMN_COUNT
  ).getValues();
  rows.forEach(function(row, index) {
    const receipt = importReceiptFromRow_(row, index + 2);
    if (String(receipt.idempotencyKey || '') === normalized.idempotencyKeyHash
        || String(receipt.sourceDriveFileId || '') !== normalized.sourceDriveFileId) return;
    if (String(receipt.state || '') !== IMPORT_RECEIPT_STATES.FAILED) {
      throw importItemError_('DRIVE_SOURCE_ALREADY_LINKED', 'audio source is already owned.', false);
    }
  });
}

function claimImportAudioReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner, targetFolderId) {
  return withImportReceiptLock_(function() {
    const now = getImportNow_();
    assertAudioSourceReceiptAvailable_(receiptSheet, normalized);
    let receipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    if (receipt) {
      if (String(receipt.jobId || '') !== normalized.jobId
          || String(receipt.itemId || '') !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt ids changed.', false);
      }
      if (String(receipt.payloadHash || '') !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'audio payload conflict.', false);
      }
      if (!String(receipt.pinId || '')) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt pin is missing.', false);
      }
      assertAudioReceiptMetadata_(receipt, normalized, targetFolderId);
      if (importLeaseIsActive_(receipt, now) && String(receipt.leaseOwner || '') !== leaseOwner) {
        throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'audio item is in progress.', true);
      }
    } else {
      const targetState = audioReceiptMapTarget_(mapSheet, normalized, null);
      receipt = {
        rowNumber: 0,
        idempotencyKey: normalized.idempotencyKeyHash,
        jobId: normalized.jobId,
        itemId: normalized.itemId,
        payloadHash: payloadHash,
        state: IMPORT_RECEIPT_STATES.RESERVED,
        leaseOwner: '', leaseUntil: '',
        pinId: normalized.operationMode === 'create-pin' ? (normalized.newPinId || Utilities.getUuid()) : normalized.targetPinId,
        targetFolderId: String(targetFolderId || ''),
        tempFileName: importAudioTempFileName_(normalized.idempotencyKeyHash),
        fileId: '', imageUrl: '', folderUrl: '',
        createdAt: now.toISOString(), updatedAt: now.toISOString(), lastErrorCode: '',
        sourceDriveFileId: normalized.sourceDriveFileId,
        mediaKind: 'audio', operationMode: normalized.operationMode,
        targetPinId: normalized.targetPinId,
        cleanupFileId: targetState.cleanupFileId
      };
    }
    const targetState = audioReceiptMapTarget_(mapSheet, normalized, receipt);
    const currentState = String(receipt.state || '');
    if (targetState.linked) {
      if (normalized.operationMode !== 'create-pin'
          && String(targetState.target.row[13] || '') === normalized.expectedUpdatedAt) {
        const repairedUpdatedAt = currentUpdatedAt_();
        try {
          mapSheet.getRange(targetState.target.rowNumber, 14, 1, 1).setValue(repairedUpdatedAt);
          targetState.target.row[13] = repairedUpdatedAt;
        } catch (_error) {
          throw importItemError_(
            'IMPORT_AUDIO_MAP_UPDATE_FAILED',
            'audio timestamp repair failed.',
            true
          );
        }
      }
      if (currentState === IMPORT_RECEIPT_STATES.COMPLETED) {
        return {
          completed: true,
          cleanup: false,
          receipt: receipt,
          pin: mapInfoRowToPinResult_(targetState.target.row, ''),
          deduplicated: true
        };
      }
      if ([
        IMPORT_RECEIPT_STATES.FILE_SAVED,
        IMPORT_RECEIPT_STATES.LINKED,
        IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
        IMPORT_RECEIPT_STATES.FAILED
      ].indexOf(currentState) === -1) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio linked receipt state is invalid.', false);
      }
      receipt.state = IMPORT_RECEIPT_STATES.LINKED;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = now.toISOString();
      receipt.lastErrorCode = '';
      writeImportReceipt_(receiptSheet, receipt);
      return {
        completed: false,
        cleanup: true,
        receipt: receipt,
        pin: mapInfoRowToPinResult_(targetState.target.row, ''),
        deduplicated: true
      };
    }
    if (currentState === IMPORT_RECEIPT_STATES.COMPLETED
        || currentState === IMPORT_RECEIPT_STATES.LINKED
        || currentState === IMPORT_RECEIPT_STATES.CLEANUP_PENDING) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt linkage is missing.', false);
    }
    if (String(receipt.cleanupFileId || '') !== targetState.cleanupFileId) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup owner changed.', false);
    }
    receipt.state = receipt.fileId ? IMPORT_RECEIPT_STATES.FILE_SAVED : IMPORT_RECEIPT_STATES.RESERVED;
    receipt.leaseOwner = leaseOwner;
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.updatedAt = now.toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return {
      completed: false,
      cleanup: false,
      receipt: receipt,
      target: targetState.target,
      deduplicated: false
    };
  });
}

function assertAudioReceiptOwner_(receipt, expected) {
  if (!receipt
      || String(receipt.payloadHash || '') !== expected.payloadHash
      || String(receipt.pinId || '') !== expected.pinId
      || String(receipt.leaseOwner || '') !== expected.leaseOwner
      || String(receipt.mediaKind || '') !== 'audio') {
    throw importItemError_('IMPORT_ITEM_LEASE_LOST', 'audio receipt ownership changed.', true);
  }
}

function persistImportAudioFile_(receiptSheet, expected, driveResult) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertAudioReceiptOwner_(receipt, expected);
    receipt.state = IMPORT_RECEIPT_STATES.FILE_SAVED;
    receipt.fileId = String(driveResult.fileId || '');
    receipt.imageUrl = '';
    receipt.folderUrl = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.leaseUntil = new Date(getImportNow_().getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return receipt;
  });
}

function finalizeImportAudioLink_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertAudioReceiptOwner_(receipt, expected);
    const targetState = audioReceiptMapTarget_(mapSheet, normalized, receipt);
    let mapResult = targetState.target;
    if (!targetState.linked) {
      if (normalized.operationMode === 'create-pin') {
        const row = buildMapInfoRow_(normalized, {
          timestamp: formatMapTimestamp_(getImportNow_()),
          pinId: expected.pinId,
          fileId: '', imageUrl: '', updatedAt: ''
        });
        row[15] = String(receipt.fileId || '');
        try {
          appendMapInfoRow_(mapSheet, row);
        } catch (_error) {
          throw importItemError_('IMPORT_AUDIO_MAP_UPDATE_FAILED', 'audio pin append failed.', true);
        }
        mapResult = { rowNumber: mapSheet.getLastRow(), row: row };
      } else {
        const target = targetState.target;
        const updatedAt = currentUpdatedAt_();
        try {
          mapSheet.getRange(target.rowNumber, 16, 1, 1).setValue(String(receipt.fileId || ''));
          target.row[15] = String(receipt.fileId || '');
          mapSheet.getRange(target.rowNumber, 14, 1, 1).setValue(updatedAt);
          target.row[13] = updatedAt;
        } catch (_error) {
          throw importItemError_('IMPORT_AUDIO_MAP_UPDATE_FAILED', 'audio map update failed.', true);
        }
        mapResult = target;
      }
    }
    receipt.state = IMPORT_RECEIPT_STATES.LINKED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return { pin: mapInfoRowToPinResult_(mapResult.row, ''), receipt: receipt };
  });
}

function completeImportAudioReceipt_(receiptSheet, expected) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    if (!receipt
        || String(receipt.payloadHash || '') !== expected.payloadHash
        || String(receipt.pinId || '') !== expected.pinId
        || String(receipt.mediaKind || '') !== 'audio') {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio completion owner changed.', false);
    }
    receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return receipt;
  });
}

function markImportAudioCleanupPending_(receiptSheet, expected, errorCode) {
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash || '') !== expected.payloadHash
          || String(receipt.pinId || '') !== expected.pinId
          || String(receipt.mediaKind || '') !== 'audio') return;
      receipt.state = IMPORT_RECEIPT_STATES.CLEANUP_PENDING;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_AUDIO_CLEANUP_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    // The linked map row remains authoritative if cleanup journaling is unavailable.
  }
}

function runImportAudioCleanup_(receipt, structure) {
  if (String(receipt.sourceDriveFileId || '')) {
    archiveAudioDriveSourceIfPending_(String(receipt.sourceDriveFileId), structure);
  }
  if (String(receipt.cleanupFileId || '')) {
    trashManagedAudioFileIfOwned_(String(receipt.cleanupFileId), structure);
  }
}

function audioReceiptFileIsReferenced_(mapSheet, fileId) {
  const targetId = String(fileId || '');
  if (!targetId || mapSheet.getLastRow() < 2) return false;
  return mapSheet.getRange(2, 16, mapSheet.getLastRow() - 1, 1).getValues().some(function(row) {
    return String(row[0] || '') === targetId;
  });
}

function compensateUnlinkedImportAudioFile_(receiptSheet, mapSheet, expected, driveResult, structure, errorCode) {
  if (!driveResult || !driveResult.created || !driveResult.fileId) return false;
  let owned = false;
  try {
    owned = withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash || '') !== expected.payloadHash
          || String(receipt.pinId || '') !== expected.pinId
          || String(receipt.fileId || '') !== String(driveResult.fileId)
          || String(receipt.mediaKind || '') !== 'audio'
          || audioReceiptFileIsReferenced_(mapSheet, driveResult.fileId)) return false;
      return true;
    });
  } catch (_error) {
    return false;
  }
  if (!owned) return false;
  try {
    trashManagedAudioFileIfOwned_(String(driveResult.fileId), structure);
  } catch (_error) {
    return false;
  }
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt || String(receipt.fileId || '') !== String(driveResult.fileId)
          || audioReceiptFileIsReferenced_(mapSheet, driveResult.fileId)) return;
      receipt.state = IMPORT_RECEIPT_STATES.FAILED;
      receipt.fileId = '';
      receipt.imageUrl = '';
      receipt.folderUrl = '';
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_AUDIO_MAP_UPDATE_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    return false;
  }
  return true;
}

function markImportAudioFailedIfUnlinked_(receiptSheet, mapSheet, expected, errorCode) {
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash || '') !== expected.payloadHash
          || String(receipt.pinId || '') !== expected.pinId
          || String(receipt.mediaKind || '') !== 'audio') return;
      if (receipt.fileId && audioReceiptFileIsReferenced_(mapSheet, receipt.fileId)) {
        receipt.state = IMPORT_RECEIPT_STATES.CLEANUP_PENDING;
      } else {
        receipt.state = IMPORT_RECEIPT_STATES.FAILED;
      }
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_ITEM_SAVE_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    // Preserve the original safe failure if receipt journaling is unavailable.
  }
}

function saveImportAudioItem(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', saveImportAudioItemRequest_);
}

function saveImportAudioItemRequest_(data, context) {
  checkMediaRequest_(context, data, false);
  let normalized;
  let receiptSheet;
  let mapSheet;
  let expected = null;
  let driveResult = null;
  let structure = null;
  let currentPin = null;
  try {
    normalized = normalizeImportAudioPayload_(data);
    const preflightReceipt = inspectExistingImportReceiptForSave_(normalized.idempotencyKeyHash);
    const payloadHash = memberMediaHash_(context, normalized, hashImportAudioPayload_(normalized), preflightReceipt);
    mapSheet = openMapInfoSheet_();
    preflightImportAudioTarget_(mapSheet, normalized, preflightReceipt, payloadHash);
    if (context.actor.role === 'editor' && normalized.operationMode === 'replace-existing-audio') {
      const target = audioReceiptMapTarget_(mapSheet, normalized, preflightReceipt);
      checkPreviousAudio_(normalized.targetPinId, target.cleanupFileId);
    }
    structure = audioStorageStructureForImport_();
    if (normalized.sourceKind === 'drive'
        && (!preflightReceipt || !String(preflightReceipt.fileId || ''))) {
      validateAudioDriveSourceForImport_(normalized.sourceDriveFileId, structure);
    }
    receiptSheet = ensureImportReceiptSchemaForSave_();
    const leaseOwner = Utilities.getUuid();
    prepareMemberImport_(context, normalized, preflightReceipt, mapSheet, structure.audio);
    const claim = claimImportAudioReceipt_(
      receiptSheet,
      mapSheet,
      normalized,
      payloadHash,
      leaseOwner,
      String(structure.audio || '')
    );
    currentPin = claim.target ? mapInfoRowToPinResult_(claim.target.row, '') : claim.pin;
    expected = {
      idempotencyKeyHash: normalized.idempotencyKeyHash,
      payloadHash: payloadHash,
      pinId: String(claim.receipt.pinId || ''),
      leaseOwner: leaseOwner
    };
    if (claim.completed) {
      return {
        ok: true,
        deduplicated: true,
        cleanupRequired: false,
        pin: claim.pin
      };
    }
    let linkedPin = claim.pin || null;
    let cleanupReceipt = claim.receipt;
    if (!claim.cleanup) {
      driveResult = resolveManagedAudioFile_(claim.receipt, normalized, structure);
      persistImportAudioFile_(receiptSheet, expected, driveResult);
      const linked = finalizeImportAudioLink_(receiptSheet, mapSheet, expected, normalized);
      linkedPin = linked.pin;
      cleanupReceipt = linked.receipt;
    }
    try {
      runImportAudioCleanup_(cleanupReceipt, structure);
      completeImportAudioReceipt_(receiptSheet, expected);
      return {
        ok: true,
        deduplicated: claim.deduplicated === true,
        cleanupRequired: false,
        pin: linkedPin
      };
    } catch (cleanupError) {
      if (cleanupError.message === 'EDIT_ACCESS_DENIED') throw cleanupError;
      const cleanupCode = isImportItemError_(cleanupError)
        ? String(cleanupError.code) : 'IMPORT_AUDIO_CLEANUP_FAILED';
      markImportAudioCleanupPending_(receiptSheet, expected, cleanupCode);
      return {
        ok: true,
        deduplicated: claim.deduplicated === true,
        cleanupRequired: true,
        pin: linkedPin
      };
    }
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    const code = isImportItemError_(error) ? String(error.code) : 'IMPORT_ITEM_SAVE_FAILED';
    if (receiptSheet && mapSheet && expected && driveResult && structure) {
      compensateUnlinkedImportAudioFile_(
        receiptSheet, mapSheet, expected, driveResult, structure, code
      );
    }
    if (receiptSheet && mapSheet && expected && code !== 'IMPORT_ITEM_LEASE_LOST') {
      markImportAudioFailedIfUnlinked_(receiptSheet, mapSheet, expected, code);
    }
    const failure = importItemFailureFromError_(error);
    if (normalized && normalized.operationMode === 'replace-existing-audio' && currentPin) {
      failure.pin = currentPin;
    }
    return failure;
  }
}
