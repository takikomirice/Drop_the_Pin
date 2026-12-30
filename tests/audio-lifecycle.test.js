const assert = require('node:assert/strict');
const test = require('node:test');
const {
  makeHarness, audioPayload, pinRow, MAP_HEADERS, RECEIPT_HEADERS
} = require('./audio-storage-harness');

function plain(value) { return JSON.parse(JSON.stringify(value)); }
function sheetsWithPin(row) {
  return {
    map_info: [MAP_HEADERS, row],
    import_receipts: [RECEIPT_HEADERS],
    config: [
      ['設定項目', '値', '説明'],
      ['IMAGE_DRIVE_URL', 'https://drive.google.com/drive/folders/root_media_1234567890', ''],
      ['EDIT_KEY', 'key', '']
    ]
  };
}
function existingRequest(mode, overrides = {}) {
  return audioPayload({
    jobId: `${mode}-job`, itemId: 'item', idempotencyKey: `${mode}-job:item`,
    operationMode: mode, targetPinId: 'pin-existing-0001',
    expectedUpdatedAt: '2026/07/22 11:59:00',
    pin: { title: 'ignored', lat: -10, lng: -20 }, ...overrides
  });
}

function photoOwnershipReceipt(pinId, photoId, targetFolderId) {
  const row = Array(RECEIPT_HEADERS.length).fill('');
  row[RECEIPT_HEADERS.indexOf('idempotencyKey')] = `photo-owner-${pinId}`;
  row[RECEIPT_HEADERS.indexOf('payloadHash')] = `photo-hash-${pinId}`;
  row[RECEIPT_HEADERS.indexOf('state')] = 'completed';
  row[RECEIPT_HEADERS.indexOf('pinId')] = pinId;
  row[RECEIPT_HEADERS.indexOf('targetFolderId')] = targetFolderId;
  row[RECEIPT_HEADERS.indexOf('fileId')] = photoId;
  row[RECEIPT_HEADERS.indexOf('mediaKind')] = 'photo';
  return row;
}

function audioCleanupRows(harness, operationMode, pinId) {
  return harness.sheets.get('import_receipts').rows.slice(1).filter((row) =>
    row[RECEIPT_HEADERS.indexOf('operationMode')] === operationMode
      && row[RECEIPT_HEADERS.indexOf('targetPinId')] === pinId);
}

for (const width of [16, 17, 21]) {
  for (const spare of [0, 5]) {
    for (const bulk of [false, true]) {
      test(`first ${bulk ? 'bulk' : 'single'} delete checks history, ${width} headers + ${spare} spare columns`, () => {
        for (const audioId of ['', 'managed_audio_123']) {
          const fileId = 'managed_photo_123';
          const sheets = sheetsWithPin(pinRow({ id: 'a', fileId, audioId }));
          const owner = photoOwnershipReceipt('a', fileId, 'managed_photos_12345').slice(0, width);
          if (width >= 17) owner[16] = 'original_photo_123';
          sheets.import_receipts = [RECEIPT_HEADERS.slice(0, width), owner];
          const h = makeHarness({ sheets });
          const receipts = h.sheets.get('import_receipts');
          let columns = width + spare;
          receipts.getMaxColumns = () => columns;
          receipts.insertColumnsAfter = (after, count) => {
            assert.equal(h.audit.locks.held, true);
            assert.equal(after, columns);
            columns += count;
          };
          const getRange = receipts.getRange;
          receipts.getRange = (row, col, rows, count = 1) => {
            assert.ok(col + count - 1 <= columns);
            return getRange(row, col, rows, count);
          };
          h.addFile(fileId, 'a.jpg', 'image/jpeg', [255, 216, 255], [h.photosFolder.id]);
          h.addFile('original_photo_123', 'original.jpg', 'image/jpeg', [255], [h.originalPhotosFolder.id]);
          if (audioId) h.addFile(audioId, 'a.mp3', 'audio/mpeg', [73, 68, 51], [h.audioFolder.id]);
          const result = bulk
            ? h.api.bulkDeletePins({ __editToken: 'valid-token', ids: ['a'], expectedFileIds: { 'a': fileId } })
            : h.api.deletePin({ __editToken: 'valid-token', id: 'a', expectedFileIds: { 'a': fileId } });
          if (width < 21) {
            assert.equal(result.errorCode, 'IMPORT_RECEIPT_CORRUPTED', JSON.stringify(result));
            assert.equal(columns, width + spare);
            assert.equal(h.mapRow('a')[6], fileId);
            assert.equal(h.fileExists(fileId), true);
            assert.equal(h.fileExists('original_photo_123'), true);
            if (audioId) assert.equal(h.fileExists(audioId), true);
            assert.deepEqual(receipts.rows, [RECEIPT_HEADERS.slice(0, width), owner]);
            assert.equal(h.audit.sheetWrites, 0);
            assert.equal(h.audit.locks.held, false);
            continue;
          }
          assert.equal(result.ok, true, JSON.stringify(result));
          assert.equal(h.mapRow('a'), undefined);
          assert.equal(h.fileExists(fileId), false);
          assert.equal(h.fileExists('original_photo_123'), true);
          if (audioId) assert.equal(h.fileExists(audioId), false);
          assert.deepEqual(receipts.rows[0], RECEIPT_HEADERS);
          assert.deepEqual(receipts.rows[1], owner);
          assert.equal(receipts.rows.find(row => row[18] === 'delete-pin-photo')[4], 'completed');
          assert.equal(h.audit.drive.callsWhileLocked, 0);
          assert.equal(h.audit.locks.held, false);
          assert.equal(h.audit.locks.nestedAttempts, 0);
        }
      });
    }
  }
}

for (const mode of ['create-pin', 'attach-existing-pin', 'replace-existing-audio', 'remove']) {
  test('audio operations preserve missing or damaged history before Drive access: ' + mode, () => {
    for (const rows of [null, [], [['wrong']], [RECEIPT_HEADERS.slice(0, 16)], [RECEIPT_HEADERS.slice(0, 17)]]) {
      const audioId = mode === 'attach-existing-pin' ? '' : 'managed_audio_123';
      const h = makeHarness({ sheets: sheetsWithPin(pinRow({ audioId })) });
      if (rows) h.sheets.get('import_receipts').rows.splice(0, 1, ...rows);
      else h.sheets.delete('import_receipts');
      const result = mode === 'remove'
        ? h.api.removePinAudio({ __editToken: 'valid-token', pinId: 'pin-existing-0001', expectedUpdatedAt: '2026/07/22 11:59:00' })
        : h.api.saveImportAudioItem(mode === 'create-pin' ? audioPayload() : existingRequest(mode));
      assert.equal(result.errorCode, rows ? 'IMPORT_RECEIPT_CORRUPTED' : 'IMPORT_RECEIPT_SHEET_MISSING', JSON.stringify(result));
      assert.match(result.error, /Copy your input.*administrator.*Restore/);
      assert.equal(h.sheets.has('import_receipts'), !!rows);
      assert.equal(h.audit.sheetWrites, 0);
      assert.equal(h.audit.drive.creates + h.audit.drive.trashes + h.audit.drive.moves + h.audit.drive.shares, 0);
      assert.equal(h.audit.locks.held, false);
    }
  });
}

test('client import cannot preempt the internal audio cleanup receipt namespace', () => {
  const targetPinId = 'pin-cleanup-namespace';
  const targetAudioId = 'managed_cleanup_namespace_1';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ id: targetPinId, audioId: targetAudioId }))
  });
  harness.addFile(
    targetAudioId, 'target.mp3', 'audio/mpeg', [0x49, 0x44, 0x33],
    [harness.audioFolder.id]
  );
  const legacyCleanupPayload = JSON.stringify({
    kind: 'audio-cleanup', operationMode: 'delete-pin-audio',
    pinId: targetPinId, ownerValue: ''
  });
  const clientRequest = audioPayload({
    jobId: 'audio-cleanup-key',
    itemId: legacyCleanupPayload,
    idempotencyKey: `audio-cleanup-key:${legacyCleanupPayload}`
  });
  const clientReceipt = plain(harness.api.saveImportAudioItem(clientRequest));
  assert.equal(clientReceipt.ok, true);

  const result = plain(harness.api.deletePin({
    __editToken: 'valid-token', id: targetPinId, expectedFileIds: { [targetPinId]: '' }
  }));
  assert.equal(result.ok, true);
  assert.equal(harness.mapRow(targetPinId), undefined);
  assert.equal(harness.fileExists(targetAudioId), false);
  const cleanupRows = audioCleanupRows(harness, 'delete-pin-audio', targetPinId);
  assert.equal(cleanupRows.length, 1);
  const identityMetadata = JSON.stringify([
    cleanupRows[0][RECEIPT_HEADERS.indexOf('idempotencyKey')],
    cleanupRows[0][RECEIPT_HEADERS.indexOf('jobId')],
    cleanupRows[0][RECEIPT_HEADERS.indexOf('itemId')],
    cleanupRows[0][RECEIPT_HEADERS.indexOf('payloadHash')]
  ]);
  [targetAudioId, clientRequest.__editToken, clientRequest.audioBase64].forEach((secret) => {
    assert.equal(identityMetadata.includes(secret), false);
    assert.equal(JSON.stringify({ result, errors: harness.audit.errors }).includes(secret), false);
  });
});

test('attach-existing-pin preserves all metadata and rejects CAS or existing audio before Drive writes', () => {
  const original = pinRow();
  const harness = makeHarness({ sheets: sheetsWithPin(original) });
  const result = plain(harness.api.saveImportAudioItem(existingRequest('attach-existing-pin')));
  assert.equal(result.ok, true);
  assert.equal(result.pin.lat, 35.1);
  assert.equal(result.pin.lng, 139.2);
  assert.equal(result.pin.title, '既存ピン');
  assert.equal(result.pin.description, '維持する説明');
  assert.equal(result.pin.hasAudio, true);
  assert.deepEqual(result.pin.permissions, { canEdit: true, canDelete: true, canDuplicate: true });
  assert.equal(Object.hasOwn(result.pin, 'audioId'), false);

  const stale = makeHarness({ sheets: sheetsWithPin(pinRow()) });
  const staleResult = plain(stale.api.saveImportAudioItem(existingRequest('attach-existing-pin', {
    expectedUpdatedAt: 'stale timestamp'
  })));
  assert.equal(staleResult.ok, false);
  assert.equal(staleResult.errorCode, 'PIN_AUDIO_CONFLICT');
  assert.equal(stale.audit.drive.creates, 0);
  assert.equal(stale.audit.locks.attempts, 0);

  const occupied = makeHarness({ sheets: sheetsWithPin(pinRow({ audioId: 'old_audio_123456789' })) });
  const occupiedResult = plain(occupied.api.saveImportAudioItem(existingRequest('attach-existing-pin')));
  assert.equal(occupiedResult.ok, false);
  assert.equal(occupiedResult.errorCode, 'PIN_AUDIO_ALREADY_ATTACHED');
  assert.equal(occupied.audit.drive.creates, 0);
});

test('replace requires existing audio and keeps the old MP3 until the new ID is durably linked', () => {
  const oldAudioId = 'old_managed_audio_1234';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ audioId: oldAudioId })),
    failMapAudioWriteOnce: true
  });
  harness.addFile(oldAudioId, 'old.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const failure = plain(harness.api.saveImportAudioItem(existingRequest('replace-existing-audio')));
  assert.equal(failure.ok, false);
  assert.equal(failure.pin && failure.pin.hasAudio, true);
  assert.equal(harness.fileExists(oldAudioId), true);
  const trashEvent = harness.audit.events.find((event) => event.type === 'drive-trash' && event.id === oldAudioId);
  assert.equal(trashEvent, undefined);

  const missing = makeHarness({ sheets: sheetsWithPin(pinRow()) });
  const missingResult = plain(missing.api.saveImportAudioItem(existingRequest('replace-existing-audio')));
  assert.equal(missingResult.ok, false);
  assert.equal(missingResult.errorCode, 'PIN_AUDIO_MISSING');
  assert.equal(missing.audit.drive.creates, 0);
});

test('stale existing-pin audio requests report CAS conflict before attachment-state errors', () => {
  const staleAttach = makeHarness({
    sheets: sheetsWithPin(pinRow({ audioId: 'old_audio_123456789' }))
  });
  const staleAttachResult = plain(staleAttach.api.saveImportAudioItem(existingRequest(
    'attach-existing-pin',
    { expectedUpdatedAt: 'stale timestamp' }
  )));
  assert.equal(staleAttachResult.ok, false);
  assert.equal(staleAttachResult.errorCode, 'PIN_AUDIO_CONFLICT');
  assert.equal(staleAttach.audit.drive.creates, 0);

  const staleReplace = makeHarness({ sheets: sheetsWithPin(pinRow()) });
  const staleReplaceResult = plain(staleReplace.api.saveImportAudioItem(existingRequest(
    'replace-existing-audio',
    { expectedUpdatedAt: 'stale timestamp' }
  )));
  assert.equal(staleReplaceResult.ok, false);
  assert.equal(staleReplaceResult.errorCode, 'PIN_AUDIO_CONFLICT');
  assert.equal(staleReplace.audit.drive.creates, 0);
});

test('replace cleanup failure returns linked success and replay removes only the old managed MP3', () => {
  const oldAudioId = 'old_managed_audio_1234';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ audioId: oldAudioId })),
    failTrashOnceId: oldAudioId
  });
  harness.addFile(oldAudioId, 'old.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = existingRequest('replace-existing-audio');
  const first = plain(harness.api.saveImportAudioItem(request));
  assert.equal(first.ok, true);
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.fileExists(oldAudioId), true);
  assert.equal(harness.receipt()[RECEIPT_HEADERS.indexOf('state')], 'cleanup_pending');
  const linkedEventIndex = harness.audit.events.findIndex((event) =>
    event.type === 'sheet-write' && event.sheet === 'map_info' && event.column === 16);
  const trashEventIndex = harness.audit.events.findIndex((event) => event.type === 'drive-trash' && event.id === oldAudioId);
  assert.equal(linkedEventIndex >= 0 && trashEventIndex > linkedEventIndex, true);

  const replay = plain(harness.api.saveImportAudioItem(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(oldAudioId), false);
  assert.equal(harness.audit.drive.creates, 1);
});

test('existing-pin replay repairs an audio link whose updatedAt write lost its response', () => {
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow()),
    failMapAudioTimestampOnce: true
  });
  const request = existingRequest('attach-existing-pin');
  const first = plain(harness.api.saveImportAudioItem(request));
  assert.equal(first.ok, false);
  assert.notEqual(harness.mapRow('pin-existing-0001')[15], '');
  assert.equal(harness.mapRow('pin-existing-0001')[13], '2026/07/22 11:59:00');

  const replay = plain(harness.api.saveImportAudioItem(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.deduplicated, true);
  assert.notEqual(replay.pin.updatedAt, '2026/07/22 11:59:00');
  assert.equal(harness.audit.drive.creates, 1);
});

test('removePinAudio clears the sheet first, preserves metadata, and deletes only managed audio', () => {
  const managedId = 'managed_remove_audio_123';
  const harness = makeHarness({ sheets: sheetsWithPin(pinRow({ audioId: managedId })) });
  harness.addFile(managedId, 'remove.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const result = plain(harness.api.removePinAudio({
    __editToken: 'valid-token', pinId: 'pin-existing-0001',
    expectedUpdatedAt: '2026/07/22 11:59:00'
  }));
  assert.equal(result.ok, true);
  assert.equal(result.pin.hasAudio, false);
  assert.deepEqual(result.pin.permissions, { canEdit: true, canDelete: true, canDuplicate: true });
  assert.equal(result.pin.title, '既存ピン');
  assert.equal(Object.hasOwn(result.pin, 'audioId'), false);
  assert.equal(harness.mapRow('pin-existing-0001')[15], '');
  assert.equal(harness.fileExists(managedId), false);
  const clearIndex = harness.audit.events.findIndex((event) =>
    event.type === 'sheet-write' && event.sheet === 'map_info' && event.column === 16);
  const trashIndex = harness.audit.events.findIndex((event) => event.type === 'drive-trash' && event.id === managedId);
  assert.equal(clearIndex >= 0 && trashIndex > clearIndex, true);

  const originalId = 'original_audio_file_123';
  const original = makeHarness({ sheets: sheetsWithPin(pinRow({ audioId: originalId })) });
  original.addFile(originalId, 'source.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [original.originalAudioFolder.id]);
  const originalResult = plain(original.api.removePinAudio({
    __editToken: 'valid-token', pinId: 'pin-existing-0001',
    expectedUpdatedAt: '2026/07/22 11:59:00'
  }));
  assert.equal(originalResult.ok, true);
  assert.equal(original.fileExists(originalId), true);
});

test('removePinAudio rejects stale CAS before Drive mutation', () => {
  const audioId = 'managed_remove_audio_123';
  const harness = makeHarness({ sheets: sheetsWithPin(pinRow({ audioId })) });
  harness.addFile(audioId, 'remove.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const result = plain(harness.api.removePinAudio({
    __editToken: 'valid-token', pinId: 'pin-existing-0001', expectedUpdatedAt: 'stale'
  }));
  assert.equal(result.ok, false);
  assert.equal(result.errorCode, 'PIN_AUDIO_CONFLICT');
  assert.equal(harness.fileExists(audioId), true);
  assert.equal(harness.audit.drive.trashes, 0);
  assert.equal(harness.audit.locks.attempts, 0);
});

test('removePinAudio reconciles a cleared audio ID after timestamp response loss and replays', () => {
  const audioId = 'managed_remove_response_12';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ audioId })),
    failMapAudioTimestampOnce: true
  });
  harness.addFile(audioId, 'remove.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = {
    __editToken: 'valid-token', pinId: 'pin-existing-0001',
    expectedUpdatedAt: '2026/07/22 11:59:00'
  };

  const first = plain(harness.api.removePinAudio(request));
  assert.equal(first.ok, true);
  assert.equal(first.cleanupRequired, false);
  assert.equal(first.pin.hasAudio, false);
  assert.notEqual(first.pin.updatedAt, request.expectedUpdatedAt);
  assert.equal(harness.fileExists(audioId), false);

  const replay = plain(harness.api.removePinAudio(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(replay.pin.hasAudio, false);
  assert.equal(harness.audit.drive.trashes, 1);
  const cleanupRows = harness.sheets.get('import_receipts').rows.slice(1).filter((row) =>
    row[RECEIPT_HEADERS.indexOf('operationMode')] === 'remove-pin-audio');
  assert.equal(cleanupRows.length, 1);
  assert.equal(cleanupRows[0][RECEIPT_HEADERS.indexOf('state')], 'completed');
});

test('removePinAudio journals trash-once cleanup and converges on the same request', () => {
  const audioId = 'managed_remove_trash_once';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ audioId })), failTrashOnceId: audioId
  });
  harness.addFile(audioId, 'remove.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = {
    __editToken: 'valid-token', pinId: 'pin-existing-0001',
    expectedUpdatedAt: '2026/07/22 11:59:00'
  };
  const first = plain(harness.api.removePinAudio(request));
  assert.equal(first.ok, true);
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.fileExists(audioId), true);
  assert.equal(audioCleanupRows(harness, 'remove-pin-audio', 'pin-existing-0001')[0][4], 'cleanup_pending');

  const replay = plain(harness.api.removePinAudio(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(audioId), false);
  assert.equal(audioCleanupRows(harness, 'remove-pin-audio', 'pin-existing-0001')[0][4], 'completed');
});

test('removePinAudio old replay drains A without unlinking reattached B and a new CAS removes B', () => {
  const audioA = 'managed_remove_pending_AA';
  const audioB = 'managed_remove_reattached_B';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ audioId: audioA })), failTrashOnceId: audioA
  });
  harness.addFile(audioA, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  harness.addFile(audioB, 'b.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const oldRequest = {
    __editToken: 'valid-token', pinId: 'pin-existing-0001',
    expectedUpdatedAt: '2026/07/22 11:59:00'
  };
  const first = plain(harness.api.removePinAudio(oldRequest));
  assert.equal(first.ok, true);
  assert.equal(first.cleanupRequired, true);
  harness.mapRow('pin-existing-0001')[15] = audioB;
  harness.mapRow('pin-existing-0001')[13] = '2026/07/22 12:30:00';

  const oldReplay = plain(harness.api.removePinAudio(oldRequest));
  assert.equal(oldReplay.ok, true);
  assert.equal(oldReplay.cleanupRequired, false);
  assert.equal(oldReplay.pin.hasAudio, true);
  assert.equal(Object.hasOwn(oldReplay.pin, 'audioId'), false);
  assert.equal(harness.mapRow('pin-existing-0001')[15], audioB);
  assert.equal(harness.fileExists(audioA), false);
  assert.equal(harness.fileExists(audioB), true);

  const newRequest = {
    __editToken: 'valid-token', pinId: 'pin-existing-0001',
    expectedUpdatedAt: '2026/07/22 12:30:00'
  };
  const freshRemove = plain(harness.api.removePinAudio(newRequest));
  assert.equal(freshRemove.ok, true);
  assert.equal(freshRemove.pin.hasAudio, false);
  assert.equal(harness.fileExists(audioB), false);
  const journals = audioCleanupRows(harness, 'remove-pin-audio', 'pin-existing-0001');
  assert.equal(journals.length, 2);
  assert.equal(journals.every((row) => row[RECEIPT_HEADERS.indexOf('state')] === 'completed'), true);
});

test('removePinAudio old replay preserves A when another pin references it and preserves B', () => {
  const audioA = 'managed_remove_shared_AAA';
  const audioB = 'managed_remove_shared_BBB';
  const sheets = sheetsWithPin(pinRow({ id: 'pin-remove-shared-target', audioId: audioA }));
  sheets.map_info.push(pinRow({ id: 'pin-remove-shared-keeper', audioId: '' }));
  const harness = makeHarness({ sheets, failTrashOnceId: audioA });
  harness.addFile(audioA, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  harness.addFile(audioB, 'b.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const oldRequest = {
    __editToken: 'valid-token', pinId: 'pin-remove-shared-target',
    expectedUpdatedAt: '2026/07/22 11:59:00'
  };
  const first = plain(harness.api.removePinAudio(oldRequest));
  assert.equal(first.ok, true);
  assert.equal(first.cleanupRequired, true);
  harness.mapRow('pin-remove-shared-target')[15] = audioB;
  harness.mapRow('pin-remove-shared-target')[13] = '2026/07/22 12:31:00';
  harness.mapRow('pin-remove-shared-keeper')[15] = audioA;

  const replay = plain(harness.api.removePinAudio(oldRequest));
  assert.equal(replay.ok, true);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(replay.pin.hasAudio, true);
  assert.equal(harness.mapRow('pin-remove-shared-target')[15], audioB);
  assert.equal(harness.fileExists(audioA), true);
  assert.equal(harness.fileExists(audioB), true);
  assert.equal(
    audioCleanupRows(harness, 'remove-pin-audio', 'pin-remove-shared-target')[0][4],
    'completed'
  );
});

test('deletePin removes the sheet row before managed audio cleanup', () => {
  const audioId = 'managed_delete_audio_123';
  const harness = makeHarness({ sheets: sheetsWithPin(pinRow({ audioId })) });
  harness.addFile(audioId, 'delete.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const result = plain(harness.api.deletePin({ __editToken: 'valid-token', id: 'pin-existing-0001', expectedFileIds: { 'pin-existing-0001': '' } }));
  assert.equal(result.ok, true);
  assert.equal(harness.sheets.get('map_info').rows.length, 1);
  assert.equal(harness.fileExists(audioId), false);
  const deleteIndex = harness.audit.events.findIndex((event) => event.type === 'sheet-delete');
  const trashIndex = harness.audit.events.findIndex((event) => event.type === 'drive-trash' && event.id === audioId);
  assert.equal(deleteIndex >= 0 && trashIndex > deleteIndex, true);
});

test('bulkDeletePins removes rows before cleaning each managed audio attachment', () => {
  const firstAudioId = 'managed_bulk_audio_1234';
  const secondAudioId = 'managed_bulk_audio_5678';
  const sheets = sheetsWithPin(pinRow({ id: 'pin-audio-a', audioId: firstAudioId }));
  sheets.map_info.push(pinRow({ id: 'pin-audio-b', audioId: secondAudioId }));
  const harness = makeHarness({ sheets });
  harness.addFile(firstAudioId, 'first.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  harness.addFile(secondAudioId, 'second.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const result = plain(harness.api.bulkDeletePins({
    __editToken: 'valid-token', ids: ['pin-audio-a', 'pin-audio-b'], expectedFileIds: { 'pin-audio-a': '', 'pin-audio-b': '' }
  }));
  assert.equal(result.ok, true);
  assert.equal(result.deletedCount, 2);
  assert.equal(harness.fileExists(firstAudioId), false);
  assert.equal(harness.fileExists(secondAudioId), false);
  const deleteIndex = harness.audit.events.findIndex((event) => event.type === 'sheet-delete');
  const trashIndexes = harness.audit.events
    .map((event, index) => ({ event, index }))
    .filter(({ event }) => event.type === 'drive-trash')
    .map(({ index }) => index);
  assert.equal(trashIndexes.length, 2);
  assert.equal(trashIndexes.every((index) => index > deleteIndex), true);
});

// The unlocked read sees the old audio. Another editor saves before our commit lock.
function changeAudioAfterSnapshot(harness, pinId, nextId) {
  const sheet = harness.sheets.get('map_info');
  const getDataRange = sheet.getDataRange;
  sheet.getDataRange = function() {
    sheet.getDataRange = getDataRange;
    const rows = sheet.getDataRange().getValues();
    assert.equal(harness.audit.locks.held, false);
    harness.mapRow(pinId)[15] = nextId;
    return { getValues: () => rows };
  };
}

test('deletePin uses the locked current audio after the initial snapshot when only audio changed', () => {
  const photoId = 'managed_photo_concurrent_1';
  const oldAudioId = 'managed_audio_concurrent_old';
  const currentAudioId = 'managed_audio_concurrent_new';
  const sheets = sheetsWithPin(pinRow({ fileId: photoId, audioId: oldAudioId }));
  sheets.import_receipts.push(photoOwnershipReceipt(
    'pin-existing-0001', photoId, 'managed_photos_12345'
  ));
  const harness = makeHarness({ sheets });
  changeAudioAfterSnapshot(harness, 'pin-existing-0001', currentAudioId);
  harness.addFile(photoId, 'photo.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [harness.photosFolder.id]);
  harness.addFile(oldAudioId, 'old.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  harness.addFile(currentAudioId, 'new.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);

  const result = plain(harness.api.deletePin({
    __editToken: 'valid-token', id: 'pin-existing-0001', expectedFileIds: { 'pin-existing-0001': photoId }
  }));
  assert.equal(result.ok, true);
  assert.equal(harness.mapRow('pin-existing-0001'), undefined);
  assert.equal(harness.fileExists(photoId), false);
  assert.equal(harness.fileExists(currentAudioId), false);
  assert.equal(harness.fileExists(oldAudioId), true);
});

test('bulkDeletePins uses each locked current audio after the initial snapshot when only audio changed', () => {
  const photoId = 'managed_photo_concurrent_2';
  const oldAudioId = 'managed_audio_bulk_old_12';
  const currentAudioId = 'managed_audio_bulk_new_12';
  const sheets = sheetsWithPin(pinRow({
    id: 'pin-bulk-concurrent', fileId: photoId, audioId: oldAudioId
  }));
  sheets.import_receipts.push(photoOwnershipReceipt(
    'pin-bulk-concurrent', photoId, 'managed_photos_12345'
  ));
  const harness = makeHarness({ sheets });
  changeAudioAfterSnapshot(harness, 'pin-bulk-concurrent', currentAudioId);
  harness.addFile(photoId, 'photo.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [harness.photosFolder.id]);
  harness.addFile(oldAudioId, 'old.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  harness.addFile(currentAudioId, 'new.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);

  const result = plain(harness.api.bulkDeletePins({
    __editToken: 'valid-token', ids: ['pin-bulk-concurrent'], expectedFileIds: { 'pin-bulk-concurrent': photoId }
  }));
  assert.equal(result.ok, true);
  assert.equal(result.deletedCount, 1);
  assert.equal(harness.mapRow('pin-bulk-concurrent'), undefined);
  assert.equal(harness.fileExists(photoId), false);
  assert.equal(harness.fileExists(currentAudioId), false);
  assert.equal(harness.fileExists(oldAudioId), true);
});

test('deletePin creates a new cleanup generation after an A delete failure and B replacement', () => {
  const audioA = 'managed_delete_generation_A';
  const audioB = 'managed_delete_generation_B';
  const sheets = sheetsWithPin(pinRow({ id: 'pin-generation-single', audioId: audioA }));
  sheets.map_info.push(pinRow({ id: 'pin-generation-keeper', audioId: audioA }));
  const harness = makeHarness({ sheets, failMapDeleteOnce: true });
  harness.addFile(audioA, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  harness.addFile(audioB, 'b.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', id: 'pin-generation-single', expectedFileIds: { 'pin-generation-single': '' } };

  assert.throws(() => harness.api.deletePin(request), /private map delete failure/);
  assert.notEqual(harness.mapRow('pin-generation-single'), undefined);
  harness.mapRow('pin-generation-single')[15] = audioB;

  let replay;
  assert.doesNotThrow(() => { replay = plain(harness.api.deletePin(request)); });
  assert.equal(replay.ok, true);
  assert.equal(harness.mapRow('pin-generation-single'), undefined);
  assert.equal(harness.fileExists(audioA), true);
  assert.equal(harness.fileExists(audioB), false);
  const journals = audioCleanupRows(harness, 'delete-pin-audio', 'pin-generation-single');
  assert.equal(journals.length, 2);
  assert.equal(journals.every((row) => row[RECEIPT_HEADERS.indexOf('state')] === 'completed'), true);
});

test('bulkDeletePins creates a new cleanup generation after an A delete failure and B replacement', () => {
  const audioA = 'managed_bulk_generation_AA';
  const audioB = 'managed_bulk_generation_BB';
  const sheets = sheetsWithPin(pinRow({ id: 'pin-generation-bulk', audioId: audioA }));
  sheets.map_info.push(pinRow({ id: 'pin-generation-bulk-keeper', audioId: audioA }));
  const harness = makeHarness({ sheets, failMapDeleteRowsOnce: true });
  harness.addFile(audioA, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  harness.addFile(audioB, 'b.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', ids: ['pin-generation-bulk'], expectedFileIds: { 'pin-generation-bulk': '' } };

  const first = plain(harness.api.bulkDeletePins(request));
  assert.equal(first.ok, true);
  assert.equal(first.deletedCount, 0);
  assert.notEqual(harness.mapRow('pin-generation-bulk'), undefined);
  harness.mapRow('pin-generation-bulk')[15] = audioB;

  let replay;
  assert.doesNotThrow(() => { replay = plain(harness.api.bulkDeletePins(request)); });
  assert.equal(replay.ok, true);
  assert.equal(replay.deletedCount, 1);
  assert.equal(harness.mapRow('pin-generation-bulk'), undefined);
  assert.equal(harness.fileExists(audioA), true);
  assert.equal(harness.fileExists(audioB), false);
  const journals = audioCleanupRows(harness, 'delete-pin-audio', 'pin-generation-bulk');
  assert.equal(journals.length, 2);
  assert.equal(journals.every((row) => row[RECEIPT_HEADERS.indexOf('state')] === 'completed'), true);
});

test('deletePin does not adopt a completed old cleanup generation for a new photo-only row', () => {
  const pinId = 'pin-completed-generation-reuse';
  const audioA = 'managed_completed_generation_A';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ id: pinId, audioId: audioA }))
  });
  harness.addFile(audioA, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', id: pinId, expectedFileIds: { [pinId]: '' } };
  const first = plain(harness.api.deletePin(request));
  assert.equal(first.ok, true);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', pinId).length, 1);
  assert.equal(harness.audit.locks.nestedAttempts, 0);
  assert.equal(
    harness.audit.events.find((event) => event.type === 'drive-trash' && event.id === audioA).lockHeld,
    false
  );

  harness.sheets.get('map_info').rows.push(pinRow({ id: pinId, audioId: '' }));
  const newDelete = plain(harness.api.deletePin(request));
  assert.equal(newDelete.ok, true);
  assert.equal(Object.hasOwn(newDelete, 'cleanupRequired'), false);
  assert.equal(harness.mapRow(pinId), undefined);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', pinId).length, 1);
  assert.equal(harness.audit.locks.nestedAttempts, 0);
});

test('deletePin journals audio attached after the initial snapshot and replays a transient trash failure', () => {
  const pinId = 'pin-none-audio-single-trash';
  const photoId = 'managed_photo_none_single_trash';
  const audioB = 'managed_audio_none_single_trash';
  const sheets = sheetsWithPin(pinRow({ id: pinId, fileId: photoId, audioId: '' }));
  sheets.import_receipts.push(photoOwnershipReceipt(pinId, photoId, 'managed_photos_12345'));
  const harness = makeHarness({ sheets, failTrashOnceId: audioB });
  changeAudioAfterSnapshot(harness, pinId, audioB);
  harness.addFile(photoId, 'photo.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [harness.photosFolder.id]);
  harness.addFile(audioB, 'b.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', id: pinId, expectedFileIds: { [pinId]: photoId } };

  const first = plain(harness.api.deletePin(request));
  assert.equal(first.ok, true);
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.mapRow(pinId), undefined);
  assert.equal(harness.fileExists(audioB), true);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', pinId).length, 1);

  const replay = plain(harness.api.deletePin(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(audioB), false);
});

test('bulkDeletePins journals audio attached after the initial snapshot and replays a transient trash failure', () => {
  const pinId = 'pin-none-audio-bulk-trash';
  const photoId = 'managed_photo_none_bulk_trash';
  const audioB = 'managed_audio_none_bulk_trash';
  const sheets = sheetsWithPin(pinRow({ id: pinId, fileId: photoId, audioId: '' }));
  sheets.import_receipts.push(photoOwnershipReceipt(pinId, photoId, 'managed_photos_12345'));
  const harness = makeHarness({ sheets, failTrashOnceId: audioB });
  changeAudioAfterSnapshot(harness, pinId, audioB);
  harness.addFile(photoId, 'photo.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [harness.photosFolder.id]);
  harness.addFile(audioB, 'b.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', ids: [pinId], expectedFileIds: { [pinId]: photoId } };

  const first = plain(harness.api.bulkDeletePins(request));
  assert.equal(first.ok, true);
  assert.equal(first.deletedCount, 1);
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.mapRow(pinId), undefined);
  assert.equal(harness.fileExists(audioB), true);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', pinId).length, 1);

  const replay = plain(harness.api.bulkDeletePins(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.deletedCount, 0);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(audioB), false);
});

test('deletePin journals audio attached after the initial snapshot before a transient structure failure', () => {
  const pinId = 'pin-none-audio-single-structure';
  const photoId = 'managed_photo_none_single_structure';
  const audioB = 'managed_audio_none_single_structure';
  const sheets = sheetsWithPin(pinRow({ id: pinId, fileId: photoId, audioId: '' }));
  sheets.import_receipts.push(photoOwnershipReceipt(pinId, photoId, 'managed_photos_12345'));
  const harness = makeHarness({ sheets, failStructureOnce: true });
  changeAudioAfterSnapshot(harness, pinId, audioB);
  harness.addFile(photoId, 'photo.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [harness.photosFolder.id]);
  harness.addFile(audioB, 'b.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', id: pinId, expectedFileIds: { [pinId]: photoId } };

  const first = plain(harness.api.deletePin(request));
  assert.equal(first.ok, true);
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.mapRow(pinId), undefined);
  assert.equal(harness.fileExists(audioB), true);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', pinId).length, 1);

  const replay = plain(harness.api.deletePin(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(audioB), false);
});

test('bulkDeletePins journals audio attached after the initial snapshot before a transient structure failure', () => {
  const pinId = 'pin-none-audio-bulk-structure';
  const photoId = 'managed_photo_none_bulk_structure';
  const audioB = 'managed_audio_none_bulk_structure';
  const sheets = sheetsWithPin(pinRow({ id: pinId, fileId: photoId, audioId: '' }));
  sheets.import_receipts.push(photoOwnershipReceipt(pinId, photoId, 'managed_photos_12345'));
  const harness = makeHarness({ sheets, failStructureOnce: true });
  changeAudioAfterSnapshot(harness, pinId, audioB);
  harness.addFile(photoId, 'photo.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [harness.photosFolder.id]);
  harness.addFile(audioB, 'b.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', ids: [pinId], expectedFileIds: { [pinId]: photoId } };

  const first = plain(harness.api.bulkDeletePins(request));
  assert.equal(first.ok, true);
  assert.equal(first.deletedCount, 1);
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.mapRow(pinId), undefined);
  assert.equal(harness.fileExists(audioB), true);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', pinId).length, 1);

  const replay = plain(harness.api.bulkDeletePins(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.deletedCount, 0);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(audioB), false);
});

test('deletePin journals trash-once cleanup and replay converges after the row is gone', () => {
  const audioId = 'managed_delete_trash_once';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ audioId })), failTrashOnceId: audioId
  });
  harness.addFile(audioId, 'delete.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', id: 'pin-existing-0001', expectedFileIds: { 'pin-existing-0001': '' } };
  const first = plain(harness.api.deletePin(request));
  assert.equal(first.ok, true);
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.mapRow('pin-existing-0001'), undefined);
  assert.equal(harness.fileExists(audioId), true);
  const journal = audioCleanupRows(harness, 'delete-pin-audio', 'pin-existing-0001');
  assert.equal(journal.length, 1);
  assert.equal(journal[0][4], 'cleanup_pending');

  const replay = plain(harness.api.deletePin(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(audioId), false);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', 'pin-existing-0001')[0][4], 'completed');
});

test('bulkDeletePins journals trash-once cleanup and replay converges after the row is gone', () => {
  const audioId = 'managed_bulk_trash_once_1';
  const sheets = sheetsWithPin(pinRow({ id: 'pin-bulk-trash', audioId }));
  const harness = makeHarness({ sheets, failTrashOnceId: audioId });
  harness.addFile(audioId, 'delete.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', ids: ['pin-bulk-trash'], expectedFileIds: { 'pin-bulk-trash': '' } };
  const first = plain(harness.api.bulkDeletePins(request));
  assert.equal(first.ok, true);
  assert.equal(first.deletedCount, 1);
  assert.equal(first.cleanupRequired, true);
  assert.equal(harness.fileExists(audioId), true);
  const journal = audioCleanupRows(harness, 'delete-pin-audio', 'pin-bulk-trash');
  assert.equal(journal.length, 1);
  assert.equal(journal[0][4], 'cleanup_pending');

  const replay = plain(harness.api.bulkDeletePins(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(audioId), false);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', 'pin-bulk-trash')[0][4], 'completed');
});

test('deletePin defers audio folder failure until after row deletion and retry succeeds', () => {
  const audioId = 'managed_delete_structure_1';
  const harness = makeHarness({
    sheets: sheetsWithPin(pinRow({ audioId })), failStructureOnce: true
  });
  harness.addFile(audioId, 'delete.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', id: 'pin-existing-0001', expectedFileIds: { 'pin-existing-0001': '' } };
  const first = plain(harness.api.deletePin(request));
  assert.equal(first.ok, true);
  assert.deepEqual(first.cleanupPendingIds, [request.id]);
  assert.equal(harness.mapRow(request.id), undefined);
  assert.equal(harness.fileExists(audioId), true);

  const replay = plain(harness.api.deletePin(request));
  assert.equal(replay.ok, true);
  assert.equal(harness.mapRow('pin-existing-0001'), undefined);
  assert.equal(harness.fileExists(audioId), false);
});

test('bulkDeletePins defers folder failure without blocking another pin and retry succeeds', () => {
  const audioId = 'managed_bulk_structure_12';
  const sheets = sheetsWithPin(pinRow({ id: 'pin-bulk-structure', audioId }));
  sheets.map_info.push(pinRow({ id: 'plain-pin' }));
  const harness = makeHarness({ sheets, failStructureOnce: true });
  harness.addFile(audioId, 'delete.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', ids: ['pin-bulk-structure', 'plain-pin'], expectedFileIds: { 'pin-bulk-structure': '', 'plain-pin': '' } };
  const first = plain(harness.api.bulkDeletePins(request));
  assert.equal(first.ok, true);
  assert.equal(first.deletedCount, 2);
  assert.deepEqual(first.cleanupPendingIds, ['pin-bulk-structure']);
  assert.equal(harness.sheets.get('map_info').getLastRow(), 1);
  assert.equal(harness.fileExists(audioId), true);

  const replay = plain(harness.api.bulkDeletePins(request));
  assert.equal(replay.ok, true);
  assert.equal(replay.deletedCount, 0);
  assert.equal(harness.mapRow('pin-bulk-structure'), undefined);
  assert.equal(harness.fileExists(audioId), false);
});

for (const mode of ['managed', 'original', 'source', 'photo', 'audio', 'restored']) {
  test('trashed audio folder leaves a replayable record and protects ' + mode, () => {
    const audioId = 'managed_delete_folder_audio';
    const sheets = sheetsWithPin(pinRow({ id: 'a', audioId }));
    const harness = makeHarness({ sheets });
    const parent = mode === 'original' ? harness.originalAudioFolder.id : harness.audioFolder.id;
    harness.addFile(audioId, 'delete.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [parent]);
    harness.audioFolder.trashed = true;
    const request = { __editToken: 'valid-token', ids: ['a'], cleanupOnly: true };
    const result = plain(harness.api.deletePin({ __editToken: 'valid-token', id: 'a', expectedFileIds: { 'a': '' } }));
    assert.deepEqual(result.cleanupPendingIds, ['a']);
    assert.equal(harness.mapRow('a'), undefined);
    assert.deepEqual(plain(harness.api.bulkDeletePins(request)).cleanupPendingIds, ['a']);
    const journal = audioCleanupRows(harness, 'delete-pin-audio', 'a')[0];
    assert.equal(journal[4], 'cleanup_pending');
    assert.equal(harness.audit.drive.trashes, 0);
    harness.audioFolder.trashed = false;
    if (mode === 'source') {
      const source = photoOwnershipReceipt('other', 'other-file', '');
      source[16] = audioId;
      harness.sheets.get('import_receipts').appendRow(source);
    }
    if (mode === 'photo' || mode === 'audio' || mode === 'restored') {
      harness.sheets.get('map_info').appendRow(pinRow({
        id: mode === 'restored' ? 'a' : 'b', fileId: mode === 'photo' ? audioId : '',
        audioId: mode === 'audio' ? audioId : ''
      }));
    }
    const replay = plain(harness.api.bulkDeletePins(request));
    assert.equal(replay.deletedCount, 0);
    assert.equal(harness.fileExists(audioId), mode !== 'managed');
    assert.equal(journal[4], mode === 'restored' ? 'cleanup_pending' : 'completed');
    assert.equal(harness.audit.drive.callsWhileLocked, 0);
    assert.equal(harness.audit.drive.moves + harness.audit.drive.shares, 0);
    assert.equal(harness.audit.locks.held, false);
  });
}

test('corrupt audio journal blocks deletion before any folder or row mutation', () => {
  const harness = makeHarness({ sheets: sheetsWithPin(pinRow({ id: 'a', audioId: 'managed_audio_123' })) });
  harness.audioFolder.trashed = true;
  const request = { __editToken: 'valid-token', id: 'a', expectedFileIds: { 'a': '' } };
  assert.equal(harness.api.deletePin(request).ok, true);
  audioCleanupRows(harness, 'delete-pin-audio', 'a')[0][0] = 'bad-key';
  harness.sheets.get('map_info').appendRow(pinRow({ id: 'a' }));
  assert.equal(harness.api.deletePin(request).ok, false);
  assert.ok(harness.mapRow('a'));
  assert.equal(harness.audit.drive.trashes, 0);
});

test('a pin returning before audio reconciliation is pending, never counted as completed', () => {
  const audioId = 'managed_audio_returned';
  const harness = makeHarness({ sheets: sheetsWithPin(pinRow({ id: 'a', audioId })), failStructureOnce: true });
  harness.addFile(audioId, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  assert.equal(harness.api.deletePin({ __editToken: 'valid-token', id: 'a', expectedFileIds: { 'a': '' } }).cleanupRequired, true);
  const map = harness.sheets.get('map_info');
  const before = harness.audit.locks.releases;
  const lastRow = map.getLastRow;
  map.getLastRow = () => {
    if (harness.audit.locks.releases > before && !harness.mapRow('a')) {
      map.appendRow(pinRow({ id: 'a', fileId: 'new-photo-id' }));
    }
    return lastRow();
  };
  const replay = harness.api.bulkDeletePins({ __editToken: 'valid-token', ids: ['a'], cleanupOnly: true });
  assert.equal(harness.mapRow('a')[6], 'new-photo-id');
  assert.equal(harness.fileExists(audioId), true);
  assert.equal(replay.completedCount, 0);
  assert.equal(replay.pendingCount, 1);
  assert.equal(harness.audit.locks.held, false);
});

test('recovery resumes reserved audio after interruption and counts audio and photo for one pin once', () => {
  const audioId = 'managed_audio_interrupted';
  const fileId = 'managed_photo_interrupted';
  const sheets = sheetsWithPin(pinRow({ id: 'a', audioId, fileId }));
  sheets.import_receipts.push(photoOwnershipReceipt('a', fileId, 'managed_photos_12345'));
  const first = makeHarness({ sheets, failMapDeleteOnce: true });
  assert.throws(() => first.api.deletePin({ __editToken: 'valid-token', id: 'a', expectedFileIds: { 'a': fileId } }), /map delete failure/);
  const receipts = first.sheets.get('import_receipts').rows;
  assert.equal(audioCleanupRows(first, 'delete-pin-audio', 'a')[0][4], 'reserved');
  // Simulate a new session after row deletion but before the state update.
  const retry = makeHarness({ sheets: { import_receipts: receipts } });
  retry.addFile(audioId, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [retry.audioFolder.id]);
  retry.addFile(fileId, 'p.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [retry.photosFolder.id]);
  const replay = retry.api.bulkDeletePins({ __editToken: 'valid-token', ids: ['a'], cleanupOnly: true });
  assert.equal(replay.completedCount, 1);
  assert.equal(replay.pendingCount, 0);
  assert.equal(retry.fileExists(audioId), false);
  assert.equal(retry.fileExists(fileId), false);
  assert.equal(retry.audit.drive.callsWhileLocked, 0);
  assert.equal(retry.audit.locks.held, false);
});

test('deletePin reaches journaled audio cleanup after post-map relation failure', () => {
  const audioId = 'managed_delete_relation_12';
  const sheets = sheetsWithPin(pinRow({ audioId }));
  sheets.route_pins = [
    ['routeId', 'pinId', 'pinOrder', 'createdAt', 'updatedAt'],
    ['route-1', 'pin-existing-0001', 1, '', '']
  ];
  const harness = makeHarness({ sheets, failRelationWriteOnce: true });
  harness.addFile(audioId, 'delete.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', id: 'pin-existing-0001', expectedFileIds: { 'pin-existing-0001': '' } };
  assert.throws(() => harness.api.deletePin(request), /private relation write failure/);
  assert.equal(harness.mapRow('pin-existing-0001'), undefined);
  assert.equal(harness.fileExists(audioId), false);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', 'pin-existing-0001')[0][4], 'completed');

  const replay = plain(harness.api.deletePin(request));
  assert.equal(replay.ok, true);
  assert.equal(harness.sheets.get('route_pins').getLastRow(), 1);
});

test('bulkDeletePins reaches every journaled audio cleanup after post-map relation failure', () => {
  const audioId = 'managed_bulk_relation_123';
  const sheets = sheetsWithPin(pinRow({ id: 'pin-bulk-relation', audioId }));
  sheets.route_pins = [
    ['routeId', 'pinId', 'pinOrder', 'createdAt', 'updatedAt'],
    ['route-1', 'pin-bulk-relation', 1, '', '']
  ];
  const harness = makeHarness({ sheets, failRelationWriteOnce: true });
  harness.addFile(audioId, 'delete.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', ids: ['pin-bulk-relation'], expectedFileIds: { 'pin-bulk-relation': '' } };
  assert.throws(() => harness.api.bulkDeletePins(request), /private relation write failure/);
  assert.equal(harness.mapRow('pin-bulk-relation'), undefined);
  assert.equal(harness.fileExists(audioId), false);
  assert.equal(audioCleanupRows(harness, 'delete-pin-audio', 'pin-bulk-relation')[0][4], 'completed');

  const replay = plain(harness.api.bulkDeletePins(request));
  assert.equal(replay.ok, true);
  assert.equal(harness.sheets.get('route_pins').getLastRow(), 1);
});

test('bulk delete reports pending audio and photo IDs independently and replays both without deleting more pins', () => {
  const photoId = 'managed_photo_replay';
  const audioId = 'managed_audio_replay';
  const sheets = sheetsWithPin(pinRow({ id: 'photo-pin', fileId: photoId }));
  sheets.import_receipts.push(photoOwnershipReceipt('photo-pin', photoId, 'managed_photos_12345'));
  sheets.map_info.push(pinRow({ id: 'audio-pin', audioId }), pinRow({ id: 'keep' }));
  const harness = makeHarness({ sheets, failTrashOnceId: audioId });
  harness.addFile(audioId, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  const request = { __editToken: 'valid-token', ids: ['photo-pin', 'audio-pin'], expectedFileIds: { 'photo-pin': photoId, 'audio-pin': '' } };
  const first = plain(harness.api.bulkDeletePins(request));
  assert.deepEqual(first.failedIds, []);
  assert.equal(first.deletedCount, 2);
  assert.equal(first.cleanupRequired, true);
  assert.deepEqual(first.cleanupPendingIds.sort(), ['audio-pin', 'photo-pin']);
  harness.addFile(photoId, 'p.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [harness.photosFolder.id]);
  const replay = plain(harness.api.bulkDeletePins({ ...request, cleanupOnly: true }));
  assert.equal(replay.deletedCount, 0);
  assert.equal(replay.cleanupRequired, false);
  assert.equal(harness.fileExists(audioId), false);
  assert.equal(harness.fileExists(photoId), false);
  assert.ok(harness.mapRow('keep'));
  assert.equal(harness.audit.drive.callsWhileLocked, 0);
  assert.equal(harness.audit.locks.held, false);
});

test('pin delete audio preflight does not migrate a directly linked Drive source under a structure lock', () => {
  const photoId = 'source_drive_photo_123';
  const audioId = 'managed_audio_source_123';
  const sheets = sheetsWithPin(pinRow({ fileId: photoId, audioId }));
  const source = photoOwnershipReceipt('pin-existing-0001', photoId, '');
  source[16] = photoId;
  sheets.import_receipts.push(source);
  const harness = makeHarness({ sheets });
  harness.addFile(photoId, 'source.jpg', 'image/jpeg', [0xff, 0xd8, 0xff], [harness.rootId]);
  harness.addFile(audioId, 'a.mp3', 'audio/mpeg', [0x49, 0x44, 0x33], [harness.audioFolder.id]);
  assert.equal(harness.api.deletePin({ __editToken: 'valid-token', id: 'pin-existing-0001', expectedFileIds: { 'pin-existing-0001': photoId } }).ok, true);
  assert.deepEqual(harness.files.get(photoId).parentIds, [harness.rootId]);
  assert.equal(harness.fileExists(photoId), true);
  assert.equal(harness.fileExists(audioId), false);
  assert.equal(harness.audit.drive.callsWhileLocked, 0);
});
