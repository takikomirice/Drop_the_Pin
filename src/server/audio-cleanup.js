function normalizePinAudioMutationPayload_(data) {
  const source = data || {};
  if (!source || typeof source !== 'object' || Array.isArray(source)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audio mutation payload is invalid.', false);
  }
  const pinId = normalizeImportIdentifier_(source.pinId, 'pinId', IMPORT_ITEM_ID_MAX_LENGTH);
  if (typeof source.expectedUpdatedAt !== 'string'
      || source.expectedUpdatedAt.length > 64
      || /[\u0000-\u001f\u007f]/.test(source.expectedUpdatedAt)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'expectedUpdatedAt is invalid.', false);
  }
  return { pinId: pinId, expectedUpdatedAt: source.expectedUpdatedAt };
}

function audioCleanupOwnerDigest_(domain, value) {
  return sha256Hex_(
    '\u0000audio-cleanup-owner:' + String(domain || '') + ':' + String(value || '')
  );
}

function audioCleanupFileDigest_(fileId) {
  return audioCleanupOwnerDigest_('file', String(fileId || ''));
}

function audioCleanupJournalIdentity_(operationMode, pinId, ownerValue) {
  const payload = {
    kind: 'audio-cleanup',
    operationMode: String(operationMode || ''),
    pinId: String(pinId || ''),
    ownerValue: String(ownerValue || '')
  };
  const payloadHash = sha256Hex_(JSON.stringify(payload));
  return {
    operationMode: payload.operationMode,
    pinId: payload.pinId,
    ownerValue: payload.ownerValue,
    receiptJobId: 'audio-cleanup',
    receiptItemId: payload.ownerValue,
    payloadHash: payloadHash,
    // External import identifiers reject NUL, so a client cannot generate this hash preimage.
    idempotencyKeyHash: sha256Hex_('\u0000audio-cleanup-key:' + JSON.stringify(payload))
  };
}

function newPinDeleteAudioCleanupIdentity_(pinId, cleanupFileId) {
  const identity = audioCleanupJournalIdentity_(
    'delete-pin-audio',
    pinId,
    audioCleanupOwnerDigest_('delete-attempt', Utilities.getUuid())
  );
  identity.receiptJobId = 'audio-cleanup-delete:' + audioCleanupFileDigest_(cleanupFileId);
  return identity;
}

function pinDeleteAudioCleanupIdentityFromReceipt_(receipt) {
  const pinId = String(receipt && receipt.targetPinId || '');
  const cleanupFileId = String(receipt && receipt.cleanupFileId || '');
  const ownerValue = String(receipt && receipt.itemId || '');
  if (!pinId || !cleanupFileId || !/^[0-9a-f]{64}$/.test(ownerValue)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup generation is invalid.', false);
  }
  const identity = audioCleanupJournalIdentity_('delete-pin-audio', pinId, ownerValue);
  identity.receiptJobId = 'audio-cleanup-delete:' + audioCleanupFileDigest_(cleanupFileId);
  return identity;
}

function assertAudioCleanupJournal_(receipt, identity) {
  if (!receipt
      || receipt.idempotencyKey !== identity.idempotencyKeyHash
      || (identity.operationMode === 'delete-pin-audio'
        && (identity.receiptJobId !== 'audio-cleanup-delete:' + audioCleanupFileDigest_(receipt.cleanupFileId)
          || ![IMPORT_RECEIPT_STATES.RESERVED, IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
            IMPORT_RECEIPT_STATES.COMPLETED].includes(receipt.state)))
      || String(receipt.payloadHash || '') !== identity.payloadHash
      || String(receipt.mediaKind || '') !== 'audio'
      || String(receipt.operationMode || '') !== identity.operationMode
      || String(receipt.pinId || '') !== identity.pinId
      || String(receipt.targetPinId || '') !== identity.pinId
      || String(receipt.jobId || '') !== identity.receiptJobId
      || String(receipt.itemId || '') !== identity.receiptItemId
      || String(receipt.fileId || '') !== ''
      || String(receipt.imageUrl || '') !== ''
      || String(receipt.sourceDriveFileId || '') !== '') {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup journal changed.', false);
  }
  return receipt;
}

function findAudioCleanupJournal_(receiptSheet, identity) {
  const receipt = findImportReceipt_(receiptSheet, identity.idempotencyKeyHash);
  return receipt ? assertAudioCleanupJournal_(receipt, identity) : null;
}

function claimAudioCleanupJournal_(receiptSheet, identity, cleanupFileId) {
  let receipt = findAudioCleanupJournal_(receiptSheet, identity);
  const normalizedCleanupFileId = String(cleanupFileId || '');
  if (receipt) {
    if (normalizedCleanupFileId
        && String(receipt.cleanupFileId || '') !== normalizedCleanupFileId) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup target changed.', false);
    }
    return receipt;
  }
  if (!normalizedCleanupFileId) {
    throw importItemError_('PIN_AUDIO_MISSING', 'audio cleanup target is missing.', false);
  }
  const now = getImportNow_().toISOString();
  receipt = {
    rowNumber: 0,
    idempotencyKey: identity.idempotencyKeyHash,
    jobId: identity.receiptJobId,
    itemId: identity.receiptItemId,
    payloadHash: identity.payloadHash,
    state: IMPORT_RECEIPT_STATES.RESERVED,
    leaseOwner: '', leaseUntil: '',
    pinId: identity.pinId,
    targetFolderId: '', tempFileName: '', fileId: '', imageUrl: '', folderUrl: '',
    createdAt: now, updatedAt: now, lastErrorCode: '', sourceDriveFileId: '',
    mediaKind: 'audio', operationMode: identity.operationMode,
    targetPinId: identity.pinId, cleanupFileId: normalizedCleanupFileId
  };
  writeImportReceipt_(receiptSheet, receipt);
  return receipt;
}

function markAudioCleanupJournalState_(receiptSheet, identity, state, errorCode) {
  const receipt = findAudioCleanupJournal_(receiptSheet, identity);
  if (!receipt) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup journal is missing.', false);
  }
  receipt.state = state;
  if (identity.operationMode === 'delete-pin-audio') {
    // Deletion records have no lease. Leave unrelated cells and formulas untouched on resume.
    receiptSheet.getRange(receipt.rowNumber, 5).setValue(state);
    return receipt;
  }
  receipt.leaseOwner = '';
  receipt.leaseUntil = '';
  receipt.updatedAt = getImportNow_().toISOString();
  receipt.lastErrorCode = String(errorCode || '');
  writeImportReceipt_(receiptSheet, receipt);
  return receipt;
}

function commitRemovePinAudio_(receiptSheet, mapSheet, normalized, identity) {
  return withImportReceiptLock_(function() {
    const target = findMapInfoRowByPinId_(mapSheet, normalized.pinId);
    if (!target) {
      throw importItemError_('PIN_AUDIO_TARGET_NOT_FOUND', 'audio target is missing.', false);
    }
    const currentAudioId = String(target.row[15] || '');
    let journal = findAudioCleanupJournal_(receiptSheet, identity);
    if (journal && currentAudioId
        && currentAudioId !== String(journal.cleanupFileId || '')) {
      if (String(journal.state || '') !== IMPORT_RECEIPT_STATES.COMPLETED) {
        journal = markAudioCleanupJournalState_(
          receiptSheet,
          identity,
          IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
          ''
        );
      }
      return { journal: journal, pin: mapInfoRowToPinResult_(target.row, '') };
    }
    if (currentAudioId) {
      if (String(target.row[13] || '') !== normalized.expectedUpdatedAt) {
        throw importItemError_('PIN_AUDIO_CONFLICT', 'audio target was updated.', false);
      }
      journal = claimAudioCleanupJournal_(receiptSheet, identity, currentAudioId);
      mapSheet.getRange(target.rowNumber, 16, 1, 1).setValue('');
      target.row[15] = '';
    } else if (!journal) {
      throw importItemError_('PIN_AUDIO_MISSING', 'audio target has no audio.', false);
    }
    if (String(target.row[13] || '') === normalized.expectedUpdatedAt) {
      const updatedAt = currentUpdatedAt_();
      mapSheet.getRange(target.rowNumber, 14, 1, 1).setValue(updatedAt);
      target.row[13] = updatedAt;
    }
    if (String(journal.state || '') !== IMPORT_RECEIPT_STATES.COMPLETED) {
      journal = markAudioCleanupJournalState_(
        receiptSheet,
        identity,
        IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
        ''
      );
    }
    return { journal: journal, pin: mapInfoRowToPinResult_(target.row, '') };
  });
}

function drainAudioCleanupJournal_(receiptSheet, identity, structure) {
  let receipt = findAudioCleanupJournal_(receiptSheet, identity);
  if (!receipt || String(receipt.state || '') === IMPORT_RECEIPT_STATES.COMPLETED) {
    return { cleanupRequired: false, receipt: receipt };
  }
  try {
    const fileId = String(receipt.cleanupFileId || '');
    if (identity.operationMode === 'delete-pin-audio') {
      const protection = inspectDriveImportSourceProtection_([{ fileId: fileId }]);
      if (protection.protectAll) return { cleanupRequired: true, receipt: receipt };
      if (!protection.fileIds[fileId] && !pinDeleteFileStillReferenced_(receipt)) {
        const removed = trashManagedAudioFileIfOwned_(fileId, structure);
        if (pinOperation_?.locked && !removed) return { cleanupRequired: true, receipt: receipt };
      }
    } else {
      trashManagedAudioFileIfOwned_(fileId, structure);
    }
  } catch (_error) {
    try {
      withImportReceiptLock_(function() {
        markAudioCleanupJournalState_(
          receiptSheet,
          identity,
          IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
          'IMPORT_AUDIO_CLEANUP_FAILED'
        );
      });
    } catch (_journalError) {
      // The existing cleanup journal remains authoritative for replay.
    }
    return { cleanupRequired: true, receipt: receipt };
  }
  receipt = withImportReceiptLock_(function() {
    return markAudioCleanupJournalState_(
      receiptSheet,
      identity,
      IMPORT_RECEIPT_STATES.COMPLETED,
      ''
    );
  });
  return { cleanupRequired: false, receipt: receipt };
}

function preparePinDeleteAudioCleanup_(snapshots, requestedPinIds, receiptSheet) {
  if (typeof audioStorageStructureForRead_ !== 'function'
      || typeof trashManagedAudioFileIfOwned_ !== 'function') return null;
  const audioByPinId = Object.create(null);
  (snapshots || []).forEach(function(snapshot) {
    if (snapshot && snapshot.pinId) {
      audioByPinId[String(snapshot.pinId)] = String(snapshot.audioId || '');
    }
  });
  const requestedIds = normalizePinDeleteRequestIds_(requestedPinIds);
  const requestedIdSet = Object.create(null);
  requestedIds.forEach(function(pinId) { requestedIdSet[pinId] = true; });
  const entries = requestedIds.map(function(pinId) {
    return {
      pinId: pinId,
      pendingJournals: [],
      completedJournals: [],
      hadJournal: false
    };
  });
  const byPinId = Object.create(null);
  entries.forEach(function(entry) { byPinId[entry.pinId] = entry; });
  let hasWork = requestedIds.some(function(pinId) { return !!audioByPinId[pinId]; });
  if (receiptSheet.getLastRow() >= 2) {
    receiptSheet.getRange(
      2, 1, receiptSheet.getLastRow() - 1, IMPORT_RECEIPT_COLUMN_COUNT
    ).getValues().forEach(function(row, index) {
      const receipt = importReceiptFromRow_(row, index + 2);
      if (String(receipt.operationMode || '') !== 'delete-pin-audio'
          || !requestedIdSet[String(receipt.targetPinId || '')]) return;
      const identity = pinDeleteAudioCleanupIdentityFromReceipt_(receipt);
      assertAudioCleanupJournal_(receipt, identity);
      const entry = byPinId[identity.pinId];
      const journal = { identity: identity, receipt: receipt };
      if (String(receipt.state || '') === IMPORT_RECEIPT_STATES.COMPLETED) {
        entry.completedJournals.push(journal);
        if (!Object.prototype.hasOwnProperty.call(audioByPinId, identity.pinId)) {
          entry.hadJournal = true;
        }
      } else {
        entry.pendingJournals.push(journal);
        entry.hadJournal = true;
        hasWork = true;
      }
    });
  }
  const hasReplayEvidence = entries.some(function(entry) {
    return entry.completedJournals.length > 0
      && !Object.prototype.hasOwnProperty.call(audioByPinId, entry.pinId);
  });
  const canDiscoverCurrentAudio = (snapshots || []).length > 0;
  if (!hasWork && !hasReplayEvidence && !canDiscoverCurrentAudio) return null;
  // Only check folders during cleanup after row deletion, outside the lock.
  return {
    structure: null,
    receiptSheet: receiptSheet,
    entries: entries,
    byPinId: byPinId
  };
}

function claimPinDeleteAudioCleanup_(preparation, pinId, cleanupFileId) {
  if (!preparation || !preparation.receiptSheet) return null;
  const entry = preparation.byPinId[String(pinId || '')];
  if (!entry) return null;
  const cleanupDigest = audioCleanupFileDigest_(cleanupFileId);
  let journal = entry.pendingJournals.find(function(candidate) {
    return candidate.identity.receiptJobId === 'audio-cleanup-delete:' + cleanupDigest;
  }) || null;
  const identity = journal
    ? journal.identity
    : newPinDeleteAudioCleanupIdentity_(String(pinId || ''), cleanupFileId);
  const receipt = claimAudioCleanupJournal_(
    preparation.receiptSheet,
    identity,
    cleanupFileId
  );
  journal = { identity: identity, receipt: receipt };
  if (!entry.pendingJournals.some(function(candidate) {
    return candidate.identity.idempotencyKeyHash === identity.idempotencyKeyHash;
  })) {
    entry.pendingJournals.push(journal);
  }
  entry.hadJournal = true;
  return journal;
}

function stagePinDeleteAudioCleanup_(preparation, journal) {
  if (!preparation || !journal) return null;
  journal.receipt = markAudioCleanupJournalState_(
    preparation.receiptSheet,
    journal.identity,
    IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
    ''
  );
  return journal;
}

function reconcilePinDeleteAudioCleanup_(preparation, identity) {
  if (!preparation || !identity) return false;
  return withImportReceiptLock_(function() {
    const receipt = findAudioCleanupJournal_(preparation.receiptSheet, identity);
    if (!receipt || String(receipt.state || '') === IMPORT_RECEIPT_STATES.COMPLETED) return !!receipt;
    const target = findMapInfoRowByPinId_(openMapInfoSheet_(), identity.pinId);
    if (target) return false;
    markAudioCleanupJournalState_(
      preparation.receiptSheet,
      identity,
      IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
      ''
    );
    return true;
  });
}

function drainPreparedPinDeleteAudioCleanup_(preparation, cleanupIds) {
  if (!preparation) return { cleanupRequired: false };
  const eligible = cleanupIds && new Set(cleanupIds);
  const queue = new Map();
  preparation.entries.forEach(function(entry) {
    if (eligible && !eligible.has(entry.pinId)) return;
    entry.pendingJournals.forEach(function(journal) {
      queue.set(journal.identity.idempotencyKeyHash, journal.identity);
    });
  });
  const pendingIds = new Set();
  queue.forEach(function(identity) {
    try {
      if (!reconcilePinDeleteAudioCleanup_(preparation, identity)) {
        pendingIds.add(identity.pinId);
        return;
      }
      if (!preparation.structure) preparation.structure = audioStorageStructureForRead_();
      const result = drainAudioCleanupJournal_(
        preparation.receiptSheet,
        identity,
        preparation.structure
      );
      if (result.cleanupRequired) pendingIds.add(identity.pinId);
    } catch (_error) {
      pendingIds.add(identity.pinId);
    }
  });
  return { cleanupRequired: pendingIds.size > 0, pendingIds: Array.from(pendingIds) };
}

function preflightPinAudioMutation_(mapSheet, normalized) {
  const target = findMapInfoRowByPinId_(mapSheet, normalized.pinId);
  if (!target) {
    throw importItemError_('PIN_AUDIO_TARGET_NOT_FOUND', 'audio target is missing.', false);
  }
  if (String(target.row[13] || '') !== normalized.expectedUpdatedAt) {
    throw importItemError_('PIN_AUDIO_CONFLICT', 'audio target was updated.', false);
  }
  if (!String(target.row[15] || '')) {
    throw importItemError_('PIN_AUDIO_MISSING', 'audio target has no audio.', false);
  }
  return target;
}

function removePinAudio(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', removePinAudioRequest_);
}

function removePinAudioRequest_(data, context) {
  checkMediaRequest_(context, data, true);
  try {
    const normalized = normalizePinAudioMutationPayload_(data);
    const mapSheet = openMapInfoSheet_();
    const identity = audioCleanupJournalIdentity_(
      'remove-pin-audio',
      normalized.pinId,
      audioCleanupOwnerDigest_('remove-request', normalized.expectedUpdatedAt)
    );
    const preflightReceipt = inspectExistingImportReceiptForSave_(identity.idempotencyKeyHash);
    if (preflightReceipt) {
      assertAudioCleanupJournal_(preflightReceipt, identity);
      if (context.actor.role === 'editor') checkPreviousAudio_(normalized.pinId, preflightReceipt.cleanupFileId);
    } else {
      preflightPinAudioMutation_(mapSheet, normalized);
    }
    const structure = audioStorageStructureForImport_();
    const receiptSheet = ensureImportReceiptSchemaForSave_();
    let mutation;
    try {
      mutation = commitRemovePinAudio_(receiptSheet, mapSheet, normalized, identity);
    } catch (error) {
      if (!findAudioCleanupJournal_(receiptSheet, identity)) throw error;
      mutation = commitRemovePinAudio_(receiptSheet, mapSheet, normalized, identity);
    }
    const cleanup = drainAudioCleanupJournal_(receiptSheet, identity, structure);
    return { ok: true, cleanupRequired: cleanup.cleanupRequired, pin: mutation.pin };
  } catch (error) {
    return importItemFailureFromError_(error);
  }
}
