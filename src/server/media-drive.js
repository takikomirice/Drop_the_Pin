var MEDIA_DRIVE_NAMES = Object.freeze({
  photos: 'photos',
  audio: 'audio',
  original: 'original',
  guide: 'Place files directly here.txt'
});
const MEDIA_GUIDE_NAMES_ = [MEDIA_DRIVE_NAMES.guide, 'ここに直接ファイルを入れてください.txt'];
var DRIVE_AUDIO_MAX_BYTES = 15 * 1024 * 1024;
var MANAGED_AUDIO_MIN_BYTES = 1024;
var MANAGED_AUDIO_MAX_BYTES = 4 * 1024 * 1024;

var DRIVE_MEDIA_ERROR_MESSAGES = Object.freeze({
  DRIVE_MEDIA_ACCESS_DENIED: 'server.error.DRIVE_MEDIA_ACCESS_DENIED',
  DRIVE_MEDIA_ROOT_MISSING: 'server.error.DRIVE_MEDIA_ROOT_MISSING',
  DRIVE_MEDIA_KIND_INVALID: 'server.error.DRIVE_MEDIA_KIND_INVALID',
  DRIVE_MEDIA_STRUCTURE_AMBIGUOUS: 'server.error.DRIVE_MEDIA_STRUCTURE_AMBIGUOUS',
  DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT: 'server.error.DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT',
  DRIVE_MEDIA_STRUCTURE_PARENT_INVALID: 'server.error.DRIVE_MEDIA_STRUCTURE_PARENT_INVALID',
  DRIVE_MEDIA_STRUCTURE_FAILED: 'server.error.DRIVE_MEDIA_STRUCTURE_FAILED',
  DRIVE_MEDIA_INBOX_READ_FAILED: 'server.error.DRIVE_MEDIA_INBOX_READ_FAILED',
  DRIVE_MEDIA_INBOX_TOO_LARGE: 'server.error.DRIVE_MEDIA_INBOX_TOO_LARGE',
  DRIVE_AUDIO_FILE_ID_INVALID: 'server.error.DRIVE_AUDIO_FILE_ID_INVALID',
  DRIVE_AUDIO_FILE_NOT_FOUND: 'server.error.DRIVE_AUDIO_FILE_NOT_FOUND',
  DRIVE_AUDIO_FILE_OUTSIDE_INBOX: 'server.error.DRIVE_AUDIO_FILE_OUTSIDE_INBOX',
  DRIVE_AUDIO_FILE_TYPE_UNSUPPORTED: 'server.error.DRIVE_AUDIO_FILE_TYPE_UNSUPPORTED',
  DRIVE_AUDIO_FILE_EMPTY: 'server.error.DRIVE_AUDIO_FILE_EMPTY',
  DRIVE_AUDIO_FILE_TOO_LARGE: 'server.error.DRIVE_AUDIO_FILE_TOO_LARGE',
  DRIVE_AUDIO_FILE_READ_FAILED: 'server.error.DRIVE_AUDIO_FILE_READ_FAILED'
});

function mediaDriveHasOwn_(value, key) {
  return !!value && Object.prototype.hasOwnProperty.call(value, key);
}

function mediaDriveError_(code) {
  var error = new Error(code);
  error.code = code;
  return error;
}

function mediaDriveFailure_(code) {
  var safeCode = mediaDriveHasOwn_(DRIVE_MEDIA_ERROR_MESSAGES, code)
    ? code : 'DRIVE_MEDIA_STRUCTURE_FAILED';
  return {
    ok: false,
    errorCode: safeCode,
    error: translate_(DRIVE_MEDIA_ERROR_MESSAGES[safeCode])
  };
}

function mediaDriveFailureFromError_(error, fallbackCode) {
  var code = fallbackCode;
  try {
    if (error && mediaDriveHasOwn_(error, 'code')
        && mediaDriveHasOwn_(DRIVE_MEDIA_ERROR_MESSAGES, error.code)) {
      code = error.code;
    }
  } catch (_error) {
    code = fallbackCode;
  }
  return mediaDriveFailure_(code);
}

function assertMediaDriveEditToken_(payload) {
  try {
    assertEditToken_(payload);
  } catch (_error) {
    throw mediaDriveError_('DRIVE_MEDIA_ACCESS_DENIED');
  }
}

function getMediaDriveRootId_() {
  var rootFolderId = getRootFolderId_();
  if (!isValidDrivePhotoImportId_(rootFolderId)) {
    throw mediaDriveError_('DRIVE_MEDIA_ROOT_MISSING');
  }
  return String(rootFolderId);
}

function mediaDriveDirectParentIds_(item) {
  var ids = [];
  var parents = item.getParents();
  while (parents.hasNext()) ids.push(String(parents.next().getId()));
  return ids;
}

function mediaDriveIsExactDirectChild_(item, parentId) {
  var ids = mediaDriveDirectParentIds_(item);
  return ids.length === 1 && ids[0] === String(parentId);
}

function mediaDriveIsActive_(item) {
  return !!item && typeof item.isTrashed === 'function' && !item.isTrashed();
}

function mediaDriveInspectFolder_(parent, name) {
  var parentId = String(parent.getId());
  var fileMatches = [];
  var files = parent.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    if (!mediaDriveIsActive_(file) || String(file.getName()) !== name) continue;
    if (!mediaDriveIsExactDirectChild_(file, parentId)) {
      throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
    }
    fileMatches.push(file);
  }
  if (fileMatches.length) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT');

  var matches = [];
  var folders = parent.getFolders();
  while (folders.hasNext()) {
    var folder = folders.next();
    if (!mediaDriveIsActive_(folder) || String(folder.getName()) !== name) continue;
    if (!mediaDriveIsExactDirectChild_(folder, parentId)) {
      throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
    }
    matches.push(folder);
    if (matches.length > 1) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_AMBIGUOUS');
  }
  return matches.length === 1 ? matches[0] : null;
}

function mediaDriveCreateFolder_(parent, name) {
  var parentId = String(parent.getId());
  var created = parent.createFolder(name);
  if (!mediaDriveIsActive_(created)
      || String(created.getName()) !== name
      || !isValidDrivePhotoImportId_(String(created.getId()))
      || !mediaDriveIsExactDirectChild_(created, parentId)) {
    throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
  }
  return created;
}

function mediaDriveInspectGuide_(rootFolder) {
  var rootId = String(rootFolder.getId());
  var folderMatches = [];
  var folders = rootFolder.getFolders();
  while (folders.hasNext()) {
    var folder = folders.next();
    if (mediaDriveIsActive_(folder) && MEDIA_GUIDE_NAMES_.includes(String(folder.getName()))) {
      folderMatches.push(folder);
    }
  }
  if (folderMatches.length) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT');

  var matches = [];
  for (const name of MEDIA_GUIDE_NAMES_) {
    var files = rootFolder.getFilesByName(name);
    while (files.hasNext()) {
      var file = files.next();
      if (!mediaDriveIsActive_(file)) continue;
      if (!mediaDriveIsExactDirectChild_(file, rootId)) {
        throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
      }
      matches.push(file);
      if (matches.length > 1) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_AMBIGUOUS');
    }
  }
  return matches.length === 1 ? matches[0] : null;
}

function mediaDriveCreateGuide_(rootFolder) {
  var rootId = String(rootFolder.getId());
  var blob = Utilities.newBlob([], 'text/plain', MEDIA_DRIVE_NAMES.guide);
  var created = rootFolder.createFile(blob);
  if (!mediaDriveIsActive_(created)
      || String(created.getName()) !== MEDIA_DRIVE_NAMES.guide
      || !mediaDriveIsExactDirectChild_(created, rootId)) {
    throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
  }
  return created;
}

function mediaDriveInspectStructure_(rootFolder) {
  var photosFolder = mediaDriveInspectFolder_(rootFolder, MEDIA_DRIVE_NAMES.photos);
  var audioFolder = mediaDriveInspectFolder_(rootFolder, MEDIA_DRIVE_NAMES.audio);
  var originalFolder = mediaDriveInspectFolder_(rootFolder, MEDIA_DRIVE_NAMES.original);
  var guideFile = mediaDriveInspectGuide_(rootFolder);
  var originalPhotosFolder = null;
  var originalAudioFolder = null;
  if (originalFolder) {
    originalPhotosFolder = mediaDriveInspectFolder_(originalFolder, MEDIA_DRIVE_NAMES.photos);
    originalAudioFolder = mediaDriveInspectFolder_(originalFolder, MEDIA_DRIVE_NAMES.audio);
  }
  return {
    photosFolder: photosFolder,
    audioFolder: audioFolder,
    originalFolder: originalFolder,
    originalPhotosFolder: originalPhotosFolder,
    originalAudioFolder: originalAudioFolder,
    guideFile: guideFile
  };
}

function mediaDriveCreateMissingStructure_(rootFolder, inspected) {
  var photosFolder = inspected.photosFolder
    || mediaDriveCreateFolder_(rootFolder, MEDIA_DRIVE_NAMES.photos);
  var audioFolder = inspected.audioFolder
    || mediaDriveCreateFolder_(rootFolder, MEDIA_DRIVE_NAMES.audio);
  var originalFolder = inspected.originalFolder
    || mediaDriveCreateFolder_(rootFolder, MEDIA_DRIVE_NAMES.original);
  var originalPhotosFolder = inspected.originalPhotosFolder
    || mediaDriveCreateFolder_(originalFolder, MEDIA_DRIVE_NAMES.photos);
  var originalAudioFolder = inspected.originalAudioFolder
    || mediaDriveCreateFolder_(originalFolder, MEDIA_DRIVE_NAMES.audio);
  var guideFile = inspected.guideFile || mediaDriveCreateGuide_(rootFolder);
  return {
    photosFolder: photosFolder,
    audioFolder: audioFolder,
    originalFolder: originalFolder,
    originalPhotosFolder: originalPhotosFolder,
    originalAudioFolder: originalAudioFolder,
    guideFile: guideFile
  };
}

function mediaDriveStructureIds_(rootId, inspected) {
  if (!inspected.photosFolder || !inspected.audioFolder || !inspected.originalFolder
      || !inspected.originalPhotosFolder || !inspected.originalAudioFolder
      || !inspected.guideFile) {
    throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
  }
  return {
    root: rootId,
    photos: String(inspected.photosFolder.getId()),
    audio: String(inspected.audioFolder.getId()),
    original: String(inspected.originalFolder.getId()),
    originalPhotos: String(inspected.originalPhotosFolder.getId()),
    originalAudio: String(inspected.originalAudioFolder.getId())
  };
}

function withMediaDriveStructureLock_(callback) {
  var lock = LockService.getScriptLock();
  var acquired = false;
  try {
    acquired = lock.tryLock(SPREADSHEET_MUTATION_LOCK_TIMEOUT_MS);
    if (!acquired) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_FAILED');
    return callback();
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function mediaDriveAddOwner_(owners, fileId, pinId) {
  var normalizedFileId = String(fileId || '');
  var normalizedPinId = String(pinId || '');
  if (!isValidDrivePhotoImportId_(normalizedFileId) || !normalizedPinId) return;
  if (!mediaDriveHasOwn_(owners, normalizedFileId)) owners[normalizedFileId] = Object.create(null);
  owners[normalizedFileId][normalizedPinId] = true;
}

function getMediaDriveAssociations_() {
  var result = {
    managedPhotoIds: new Set(),
    managedAudioIds: new Set(),
    completedSourceIds: new Set(),
    photoOwners: Object.create(null)
  };
  try {
    var spreadsheet = openDataSpreadsheet_();
    var mapRows = readMapSnapshot_(openMapInfoSheet_(spreadsheet));
    mapRows.slice(1).forEach(function(row) {
      var pinId = String(row[MAP_ID_INDEX] || '');
      var photoId = String(row[MAP_PHOTO_INDEX] || '');
      var audioId = String(row[MAP_AUDIO_INDEX] || '');
      if (isValidDrivePhotoImportId_(photoId)) {
        result.managedPhotoIds.add(photoId);
        mediaDriveAddOwner_(result.photoOwners, photoId, pinId);
      }
      if (isValidDrivePhotoImportId_(audioId)) result.managedAudioIds.add(audioId);
    });

    var receiptSheet = spreadsheet.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME);
    if (receiptSheet) {
      var receiptRows = receiptSheet.getDataRange().getValues();
      if (receiptRows.length) {
        var receiptHeaders = receiptRows[0].map(String);
        var stateColumn = receiptHeaders.indexOf('state');
        var pinIdColumn = receiptHeaders.indexOf('pinId');
        var fileIdColumn = receiptHeaders.indexOf('fileId');
        var sourceIdColumn = receiptHeaders.indexOf('sourceDriveFileId');
        var kindColumn = receiptHeaders.indexOf('mediaKind');
        receiptRows.slice(1).forEach(function(row) {
          if (stateColumn < 0 || String(row[stateColumn] || '') !== 'completed') return;
          var kind = kindColumn >= 0 ? String(row[kindColumn] || '') : '';
          var fileId = fileIdColumn >= 0 ? String(row[fileIdColumn] || '') : '';
          var sourceId = sourceIdColumn >= 0 ? String(row[sourceIdColumn] || '') : '';
          var pinId = pinIdColumn >= 0 ? String(row[pinIdColumn] || '') : '';
          if (isValidDrivePhotoImportId_(sourceId)) result.completedSourceIds.add(sourceId);
          if (kind === 'audio') {
            if (isValidDrivePhotoImportId_(fileId)) result.managedAudioIds.add(fileId);
          } else if (isValidDrivePhotoImportId_(fileId)) {
            result.managedPhotoIds.add(fileId);
            mediaDriveAddOwner_(result.photoOwners, fileId, pinId);
          }
        });
      }
    }
    return result;
  } catch (_error) {
    throw mediaDriveError_('DRIVE_MEDIA_INBOX_READ_FAILED');
  }
}

function migrateLegacyManagedPhotos_(rootFolder, photosFolder, associations) {
  var rootId = String(rootFolder.getId());
  var files = rootFolder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    if (!mediaDriveIsActive_(file)) continue;
    var fileId = String(file.getId());
    var owners = associations.photoOwners[fileId];
    if (!owners || Object.keys(owners).length !== 1) continue;
    if (!mediaDriveIsExactDirectChild_(file, rootId)) continue;
    var classification = classifyDrivePhotoImportFile_({
      name: String(file.getName()),
      type: String(file.getMimeType())
    });
    if (!classification.supported || classification.kind !== 'jpeg') continue;
    file.moveTo(photosFolder);
    if (!mediaDriveIsExactDirectChild_(file, String(photosFolder.getId()))) {
      throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
    }
  }
}

function ensureMediaDriveStructure_(payload) {
  var rootId = getMediaDriveRootId_();
  try {
    if (pinOperation_?.locked) {
      pinOperation_.recheck();
      const root = DriveApp.getFolderById(rootId);
      if (!mediaDriveIsActive_(root) || String(root.getId()) !== rootId) throw mediaDriveError_('DRIVE_MEDIA_ROOT_MISSING');
      return mediaDriveStructureIds_(rootId, mediaDriveInspectStructure_(root));
    }
    return withMediaDriveStructureLock_(function() {
      if (payload) assertMediaDriveEditToken_(payload);
      pinOperation_?.recheck();
      var rootFolder = DriveApp.getFolderById(rootId);
      if (!mediaDriveIsActive_(rootFolder) || String(rootFolder.getId()) !== rootId) {
        throw mediaDriveError_('DRIVE_MEDIA_ROOT_MISSING');
      }
      var inspected = mediaDriveInspectStructure_(rootFolder);
      var associations = getMediaDriveAssociations_();
      mediaDriveCreateMissingStructure_(rootFolder, inspected);
      var verified = mediaDriveInspectStructure_(rootFolder);
      var structure = mediaDriveStructureIds_(rootId, verified);
      migrateLegacyManagedPhotos_(rootFolder, verified.photosFolder, associations);
      return structure;
    });
  } catch (error) {
    if (error && mediaDriveHasOwn_(DRIVE_MEDIA_ERROR_MESSAGES, error.code)) throw error;
    throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_FAILED');
  }
}

function ensureMediaDriveStructure(payload) {
  try {
    assertMediaDriveEditToken_(payload);
    ensureMediaDriveStructure_(payload);
    return { ok: true };
  } catch (error) {
    return mediaDriveFailureFromError_(error, 'DRIVE_MEDIA_STRUCTURE_FAILED');
  }
}

function classifyDriveAudioImportFile_(value) {
  var name = value && typeof value.name === 'string' ? value.name : '';
  var type = value && typeof value.type === 'string' ? value.type.trim().toLowerCase() : '';
  var extension = drivePhotoImportExtensionOf_(name);
  var expected = {
    m4a: { kind: 'm4a', mimeType: 'audio/mp4' },
    mp3: { kind: 'mp3', mimeType: 'audio/mpeg' },
    wav: { kind: 'wav', mimeType: 'audio/wav' }
  }[extension];
  if (!expected || type !== expected.mimeType) {
    return { supported: false, kind: '', normalizedMimeType: '' };
  }
  return { supported: true, kind: expected.kind, normalizedMimeType: expected.mimeType };
}

function classifyDriveMediaImportFile_(mediaKind, value) {
  return mediaKind === 'audio'
    ? classifyDriveAudioImportFile_(value)
    : classifyDrivePhotoImportFile_(value);
}

function resolveDriveMediaKind_(payload) {
  if (!payload || typeof payload !== 'object' || Array.isArray(payload)
      || !mediaDriveHasOwn_(payload, 'mediaKind')
      || (payload.mediaKind !== 'photo' && payload.mediaKind !== 'audio')) {
    throw mediaDriveError_('DRIVE_MEDIA_KIND_INVALID');
  }
  return payload.mediaKind;
}

function listDriveMediaInbox(payload) {
  try {
    assertMediaDriveEditToken_(payload);
    var mediaKind = resolveDriveMediaKind_(payload);
    var structure = requireActionContext_('settings', payload).mode === 'legacy'
      ? ensureMediaDriveStructure_(payload) : { root: getMediaDriveRootId_() };
    var rootFolder = DriveApp.getFolderById(structure.root);
    var associations = getMediaDriveAssociations_();
    var excludedManagedIds = mediaKind === 'audio'
      ? associations.managedAudioIds : associations.managedPhotoIds;
    var items = [];
    var scannedEntries = 0;
    var files = rootFolder.getFiles();
    while (files.hasNext()) {
      var file = files.next();
      if (MEDIA_GUIDE_NAMES_.includes(String(file.getName()))) continue;
      scannedEntries += 1;
      if (scannedEntries > DRIVE_PHOTO_IMPORT_MAX_FOLDER_ENTRIES) {
        throw mediaDriveError_('DRIVE_MEDIA_INBOX_TOO_LARGE');
      }
      if (!mediaDriveIsActive_(file) || !mediaDriveIsExactDirectChild_(file, structure.root)) continue;
      var id = String(file.getId());
      var name = String(file.getName());
      var mimeType = String(file.getMimeType());
      var sizeBytes = Number(file.getSize());
      if (excludedManagedIds.has(id) || associations.completedSourceIds.has(id)
          || mimeType === DRIVE_PHOTO_IMPORT_SHORTCUT_MIME) continue;
      var classification = classifyDriveMediaImportFile_(mediaKind, { name: name, type: mimeType });
      var modifiedAt = drivePhotoImportModifiedAt_(file);
      if (!isValidDrivePhotoImportId_(id)
          || !isValidDrivePhotoImportFileName_(name)
          || !classification.supported
          || !Number.isSafeInteger(sizeBytes)
          || sizeBytes <= 0
          || sizeBytes > DRIVE_AUDIO_MAX_BYTES
          || !modifiedAt) continue;
      items.push({
        id: id,
        name: name,
        mimeType: classification.normalizedMimeType,
        sizeBytes: sizeBytes,
        modifiedAt: modifiedAt,
        kind: classification.kind
      });
    }
    drivePhotoImportSort_(items);
    return { ok: true, items: items };
  } catch (error) {
    return mediaDriveFailureFromError_(error, 'DRIVE_MEDIA_INBOX_READ_FAILED');
  }
}

function driveMediaReadCodes_(mediaKind) {
  return mediaKind === 'audio' ? {
    invalid: 'DRIVE_AUDIO_FILE_ID_INVALID',
    missing: 'DRIVE_AUDIO_FILE_NOT_FOUND',
    outside: 'DRIVE_AUDIO_FILE_OUTSIDE_INBOX',
    unsupported: 'DRIVE_AUDIO_FILE_TYPE_UNSUPPORTED',
    empty: 'DRIVE_AUDIO_FILE_EMPTY',
    large: 'DRIVE_AUDIO_FILE_TOO_LARGE',
    failed: 'DRIVE_AUDIO_FILE_READ_FAILED'
  } : {
    invalid: 'DRIVE_IMPORT_FILE_ID_INVALID',
    missing: 'DRIVE_IMPORT_FILE_NOT_FOUND',
    outside: 'DRIVE_IMPORT_FILE_OUTSIDE_ROOT',
    unsupported: 'DRIVE_IMPORT_FILE_TYPE_UNSUPPORTED',
    empty: 'DRIVE_IMPORT_FILE_READ_FAILED',
    large: 'DRIVE_IMPORT_FILE_TOO_LARGE',
    failed: 'DRIVE_IMPORT_FILE_READ_FAILED'
  };
}

function readDriveMediaImportFile_(payload, mediaKind) {
  var codes = driveMediaReadCodes_(mediaKind);
  try {
    try {
      assertEditToken_(payload);
    } catch (_error) {
      if (mediaKind === 'audio') throw mediaDriveError_('DRIVE_MEDIA_ACCESS_DENIED');
      throw drivePhotoImportError_('DRIVE_IMPORT_ACCESS_DENIED');
    }
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)
        || !mediaDriveHasOwn_(payload, 'fileId')
        || !isValidDrivePhotoImportId_(payload.fileId)) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.invalid) : drivePhotoImportError_(codes.invalid);
    }
    var structure = requireActionContext_('settings', payload).mode === 'legacy'
      ? ensureMediaDriveStructure_(payload) : { root: getMediaDriveRootId_() };
    var associations = getMediaDriveAssociations_();
    var managedIds = mediaKind === 'audio'
      ? associations.managedAudioIds : associations.managedPhotoIds;
    if (managedIds.has(String(payload.fileId))
        || associations.completedSourceIds.has(String(payload.fileId))) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.outside) : drivePhotoImportError_(codes.outside);
    }
    var file;
    try {
      file = DriveApp.getFileById(payload.fileId);
    } catch (_error) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.missing) : drivePhotoImportError_(codes.missing);
    }
    if (!mediaDriveIsActive_(file)) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.missing) : drivePhotoImportError_(codes.missing);
    }
    var id = String(file.getId());
    var name = String(file.getName());
    var mimeType = String(file.getMimeType());
    var classification = classifyDriveMediaImportFile_(mediaKind, { name: name, type: mimeType });
    if (!classification.supported || mimeType === DRIVE_PHOTO_IMPORT_SHORTCUT_MIME) {
      throw mediaKind === 'audio'
        ? mediaDriveError_(codes.unsupported) : drivePhotoImportError_(codes.unsupported);
    }
    if (!mediaDriveIsExactDirectChild_(file, structure.root)) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.outside) : drivePhotoImportError_(codes.outside);
    }
    var modifiedAt = drivePhotoImportModifiedAt_(file);
    if (id !== payload.fileId || !isValidDrivePhotoImportFileName_(name) || !modifiedAt) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.failed) : drivePhotoImportError_(codes.failed);
    }
    var bytes;
    try {
      bytes = file.getBlob().getBytes();
    } catch (_error) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.failed) : drivePhotoImportError_(codes.failed);
    }
    var sizeBytes = bytes && Number.isSafeInteger(bytes.length) ? bytes.length : -1;
    if (sizeBytes <= 0) {
      bytes = null;
      throw mediaKind === 'audio' ? mediaDriveError_(codes.empty) : drivePhotoImportError_(codes.empty);
    }
    if (sizeBytes > DRIVE_AUDIO_MAX_BYTES) {
      bytes = null;
      throw mediaKind === 'audio' ? mediaDriveError_(codes.large) : drivePhotoImportError_(codes.large);
    }
    var base64;
    try {
      base64 = Utilities.base64Encode(bytes);
    } catch (_error) {
      bytes = null;
      throw mediaKind === 'audio' ? mediaDriveError_(codes.failed) : drivePhotoImportError_(codes.failed);
    }
    bytes = null;
    return {
      ok: true,
      file: {
        id: id,
        name: name,
        mimeType: classification.normalizedMimeType,
        sizeBytes: sizeBytes,
        modifiedAt: modifiedAt,
        kind: classification.kind,
        base64: base64
      }
    };
  } catch (error) {
    return mediaKind === 'audio'
      ? mediaDriveFailureFromError_(error, codes.failed)
      : drivePhotoImportFailureFromError_(error, codes.failed);
  }
}

function readDriveAudioImportFile(payload) {
  return readDriveMediaImportFile_(payload, 'audio');
}

function audioStorageImportError_(code, message, retryable) {
  if (typeof importItemError_ === 'function') {
    return importItemError_(code, message, retryable === true);
  }
  var error = new Error(String(message || code || 'Audio storage failed.'));
  error.code = String(code || 'AUDIO_STORAGE_FAILED');
  error.retryable = retryable === true;
  return error;
}

function audioStorageStructureForRead_() {
  var rootId = getMediaDriveRootId_();
  try {
    var rootFolder = DriveApp.getFolderById(rootId);
    if (!mediaDriveIsActive_(rootFolder) || String(rootFolder.getId()) !== rootId) {
      throw new Error('media root is unavailable');
    }
    var audioFolder = mediaDriveInspectFolder_(rootFolder, MEDIA_DRIVE_NAMES.audio);
    if (!audioFolder) throw new Error('managed audio folder is unavailable');
    return { root: rootId, audio: String(audioFolder.getId()) };
  } catch (_error) {
    throw audioStorageImportError_(
      'PIN_AUDIO_NOT_FOUND',
      'pin audio is unavailable.',
      false
    );
  }
}

function audioStorageStructureForImport_() {
  if (getRequiredSheet_(SHEET_NAME).getLastColumn() < MAP_INFO_COLUMN_COUNT) {
    throw audioStorageImportError_('INVALID_IMPORT_PAYLOAD', 'Run setup before importing audio.', false);
  }
  try {
    return ensureMediaDriveStructure_();
  } catch (error) {
    var code = error && typeof error.code === 'string'
      ? String(error.code) : 'DRIVE_MEDIA_STRUCTURE_FAILED';
    throw audioStorageImportError_(code, 'media Drive structure is unavailable.', true);
  }
}

function audioStorageFileIsDirectManaged_(file, structure) {
  return !!file
    && mediaDriveIsActive_(file)
    && String(file.getMimeType()) === 'audio/mpeg'
    && mediaDriveIsExactDirectChild_(file, String(structure && structure.audio || ''));
}

function validateAudioDriveSourceForImport_(sourceDriveFileId, structure) {
  var sourceId = String(sourceDriveFileId || '');
  if (!isValidDrivePhotoImportId_(sourceId)) {
    throw audioStorageImportError_('IMPORT_AUDIO_SOURCE_INVALID', 'audio source is invalid.', false);
  }
  try {
    var associations = getMediaDriveAssociations_();
    if (associations.managedAudioIds.has(sourceId)
        || associations.completedSourceIds.has(sourceId)) {
      throw audioStorageImportError_(
        'DRIVE_SOURCE_ALREADY_LINKED',
        'audio source is already linked.',
        false
      );
    }
    var file = DriveApp.getFileById(sourceId);
    var name = String(file.getName());
    var mimeType = String(file.getMimeType());
    var sizeBytes = Number(file.getSize());
    var classification = classifyDriveAudioImportFile_({ name: name, type: mimeType });
    if (!mediaDriveIsActive_(file)
        || String(file.getId()) !== sourceId
        || !mediaDriveIsExactDirectChild_(file, String(structure && structure.root || ''))
        || !isValidDrivePhotoImportFileName_(name)
        || !classification.supported
        || !Number.isSafeInteger(sizeBytes)
        || sizeBytes <= 0
        || sizeBytes > DRIVE_AUDIO_MAX_BYTES) {
      throw audioStorageImportError_('IMPORT_AUDIO_SOURCE_INVALID', 'audio source is invalid.', false);
    }
    return { file: file, fileId: sourceId };
  } catch (error) {
    if (error && typeof error.code === 'string') throw error;
    throw audioStorageImportError_(
      'IMPORT_AUDIO_SOURCE_CHECK_FAILED',
      'audio source could not be verified.',
      true
    );
  }
}

function resolveManagedAudioFile_(receipt, normalized, structure) {
  var audioFolderId = String(structure && structure.audio || '');
  var audioFolder;
  try {
    audioFolder = DriveApp.getFolderById(audioFolderId);
    var file = null;
    var created = false;
    if (String(receipt.fileId || '')) {
      file = DriveApp.getFileById(String(receipt.fileId));
      if (!audioStorageFileIsDirectManaged_(file, structure)) {
        throw audioStorageImportError_(
          'IMPORT_AUDIO_FILE_INVALID',
          'managed audio file is invalid.',
          false
        );
      }
    } else {
      var matches = [];
      var iterator = audioFolder.getFilesByName(String(receipt.tempFileName || ''));
      while (iterator.hasNext() && matches.length < 2) matches.push(iterator.next());
      if (matches.length > 1) {
        throw audioStorageImportError_(
          'IMPORT_RECEIPT_CORRUPTED',
          'multiple managed audio files exist.',
          false
        );
      }
      if (matches.length === 1) {
        file = matches[0];
      } else {
        pinOperation_?.recheck();
        file = audioFolder.createFile(Utilities.newBlob(
          normalized.audioBytes,
          'audio/mpeg',
          String(receipt.tempFileName || '')
        ));
        created = true;
      }
    }
    if (!audioStorageFileIsDirectManaged_(file, structure)
        || String(file.getId()) === String(normalized.sourceDriveFileId || '')) {
      throw audioStorageImportError_(
        'IMPORT_AUDIO_FILE_INVALID',
        'managed audio file could not be verified.',
        false
      );
    }
    return {
      file: file,
      fileId: String(file.getId()),
      created: created,
      parentFolderId: audioFolderId
    };
  } catch (error) {
    if (error && typeof error.code === 'string') throw error;
    throw audioStorageImportError_(
      'IMPORT_AUDIO_FILE_SAVE_FAILED',
      'managed audio file could not be saved.',
      true
    );
  }
}

function archiveAudioDriveSourceIfPending_(sourceDriveFileId, structure) {
  var sourceId = String(sourceDriveFileId || '');
  if (!sourceId) return { moved: false };
  try {
    var file = DriveApp.getFileById(sourceId);
    if (!file || file.isTrashed() || String(file.getId()) !== sourceId) {
      return { moved: false };
    }
    if (mediaDriveIsExactDirectChild_(file, String(structure.originalAudio || ''))) {
      return { moved: false };
    }
    if (!mediaDriveIsExactDirectChild_(file, String(structure.root || ''))) {
      throw audioStorageImportError_(
        'IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED',
        'audio source archive location is invalid.',
        true
      );
    }
    validateAudioDriveSourceForImport_(sourceId, structure);
    pinOperation_?.recheck();
    file.moveTo(DriveApp.getFolderById(String(structure.originalAudio || '')));
    if (!mediaDriveIsExactDirectChild_(file, String(structure.originalAudio || ''))) {
      throw new Error('audio source archive could not be verified');
    }
    return { moved: true };
  } catch (error) {
    if (error && error.code === 'IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED') throw error;
    throw audioStorageImportError_(
      'IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED',
      'audio source could not be archived.',
      true
    );
  }
}

function managedAudioHasLiveReference_(fileId) {
  var targetId = String(fileId || '');
  var sheet = openMapInfoSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  return sheet.getRange(2, MAP_PHOTO_INDEX + 1, lastRow - 1, MAP_AUDIO_INDEX - MAP_PHOTO_INDEX + 1)
    .getValues().some(function(row) {
      return String(row[0] || '').trim() === targetId
        || String(row[MAP_AUDIO_INDEX - MAP_PHOTO_INDEX] || '').trim() === targetId;
    });
}

function trashManagedAudioFileIfOwned_(fileId, structure) {
  var targetId = String(fileId || '');
  if (!targetId || managedAudioHasLiveReference_(targetId)) return false;
  try {
    var file = DriveApp.getFileById(targetId);
    if (file.isTrashed()) return true;
    if (!audioStorageFileIsDirectManaged_(file, structure)) return false;
    pinOperation_?.recheck();
    file.setTrashed(true);
    return true;
  } catch (error) {
    throw audioStorageImportError_(
      'IMPORT_AUDIO_CLEANUP_FAILED',
      'managed audio cleanup failed.',
      true
    );
  }
}

function isPinPhotoReadMimeType_(mimeType) {
  return mimeType === 'image/jpeg'
    || mimeType === 'image/png'
    || mimeType === 'image/gif'
    || mimeType === 'image/webp';
}

function readPinPhotoFileBlob_(file, photos) {
  if (photos && !mediaDriveIsExactDirectChild_(file, photos.getId())) throw new Error('unmanaged photo');
  var mimeType = String(file.getMimeType() || '').toLowerCase();
  var sizeBytes = Number(file.getSize());
  if (file.isTrashed()
      || !isPinPhotoReadMimeType_(mimeType)
      || !Number.isSafeInteger(sizeBytes)
      || sizeBytes < 1
      || sizeBytes > DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES) {
    throw new Error('pin photo validation failed');
  }
  return file.getBlob();
}

function readPinPhotoBlobByPinId_(pinId, managedOnly) {
  var normalizedPinId = String(pinId || '');
  if (!normalizedPinId) {
    throw importItemError_('PIN_PHOTO_NOT_FOUND', 'pin photo is unavailable.', false);
  }
  var target = findMapInfoRowByPinId_(openMapInfoSheet_(), normalizedPinId);
  var fileId = target ? String(target.row[6] || '') : '';
  if (!fileId || String(target.row[MAP_ID_INDEX]) !== normalizedPinId) {
    throw importItemError_('PIN_PHOTO_NOT_FOUND', 'pin photo is unavailable.', false);
  }
  try {
    var file = DriveApp.getFileById(fileId);
    if (!managedOnly) return readPinPhotoFileBlob_(file);
    const root = DriveApp.getFolderById(getMediaDriveRootId_());
    const photos = mediaDriveInspectFolder_(root, MEDIA_DRIVE_NAMES.photos);
    if (!photos) throw new Error('unmanaged photo');
    return readPinPhotoFileBlob_(file, photos);
  } catch (_error) {
    throw importItemError_('PIN_PHOTO_NOT_FOUND', 'pin photo is unavailable.', false);
  }
}

function readPinAudioBlobByPinId_(pinId) {
  var normalizedPinId = String(pinId || '');
  if (!normalizedPinId) {
    throw audioStorageImportError_('PIN_AUDIO_NOT_FOUND', 'pin audio is unavailable.', false);
  }
  var structure = audioStorageStructureForRead_();
  var target = findMapInfoRowByPinId_(openMapInfoSheet_(), normalizedPinId);
  // A concurrent row deletion may shift another pin into the matched position.
  var audioId = target ? String(target.row[MAP_AUDIO_INDEX] || '') : '';
  if (!audioId || String(target.row[MAP_ID_INDEX]) !== normalizedPinId) {
    throw audioStorageImportError_('PIN_AUDIO_NOT_FOUND', 'pin audio is unavailable.', false);
  }
  try {
    var file = DriveApp.getFileById(audioId);
    if (!audioStorageFileIsDirectManaged_(file, structure)) {
      throw new Error('managed audio ownership check failed');
    }
    var sizeBytes = Number(file.getSize());
    if (!Number.isSafeInteger(sizeBytes)
        || sizeBytes < MANAGED_AUDIO_MIN_BYTES
        || sizeBytes > MANAGED_AUDIO_MAX_BYTES) {
      throw new Error('managed audio size check failed');
    }
    return file.getBlob();
  } catch (_error) {
    throw audioStorageImportError_('PIN_AUDIO_NOT_FOUND', 'pin audio is unavailable.', false);
  }
}
