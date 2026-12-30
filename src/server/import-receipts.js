// Setup only. Never overwrite history that changed during confirmation or preparation.
function ensureImportReceiptsSheet_(spreadsheet, previousState) {
  const schema = inspectImportReceiptSchemaForSave_(spreadsheet.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), true);
  if (schema.state !== previousState || schema.state === 'corrupted') {
    throw new SheetNotice_('server.history');
  }
  const sheet = schema.sheet || spreadsheet.insertSheet(IMPORT_RECEIPTS_SHEET_NAME);
  if (!schema.sheet) {
    const maxColumns = sheet.getMaxColumns();
    if (maxColumns < IMPORT_RECEIPT_COLUMN_COUNT) {
      sheet.insertColumnsAfter(maxColumns, IMPORT_RECEIPT_COLUMN_COUNT - maxColumns);
    }
  }
  const header = sheet.getRange(1, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT);
  if (!schema.sheet) header.setValues([IMPORT_RECEIPT_HEADERS]);
  header
    .setBackground('#1565c0')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function importItemError_(code, message, retryable) {
  const error = new Error(message);
  error.code = code;
  error.retryable = !!retryable;
  error.isImportItemError = true;
  return error;
}

function isImportItemError_(error) {
  return !!(error && error.isImportItemError === true && error.code);
}

function importItemFailure_(code, message, retryable) {
  return { ok: false, error: message, errorCode: code, retryable: !!retryable };
}

function importItemFailureFromError_(error) {
  if (error && error.message === 'EDIT_ACCESS_DENIED') throw error;
  const candidate = isImportItemError_(error) ? String(error.code) : '';
  const messages = {
    INVALID_IMPORT_PAYLOAD: 'server.error.INVALID_IMPORT_PAYLOAD',
    INVALID_AUDIO_PAYLOAD: 'server.error.INVALID_AUDIO_PAYLOAD',
    INVALID_IDEMPOTENCY_KEY: 'server.error.INVALID_IDEMPOTENCY_KEY',
    IDEMPOTENCY_PAYLOAD_CONFLICT: 'server.error.IDEMPOTENCY_PAYLOAD_CONFLICT',
    DRIVE_PHOTO_RECOVERY_REQUIRED: 'import.save.photoRecovery',
    IMPORT_RECEIPT_SHEET_MISSING: 'server.history',
    IMPORT_ITEM_IN_PROGRESS: 'server.error.IMPORT_ITEM_IN_PROGRESS',
    IMPORT_ITEM_LEASE_LOST: 'server.error.IMPORT_ITEM_LEASE_LOST',
    IMPORT_RECEIPT_CORRUPTED: 'server.history',
    PIN_PHOTO_PROTECTION_UNAVAILABLE: 'server.error.PIN_PHOTO_PROTECTION_UNAVAILABLE',
    IMPORT_DRIVE_FILE_FAILED: 'import.save.managed',
    IMPORT_DRIVE_SOURCE_INVALID: 'import.save.select',
    IMPORT_DRIVE_SOURCE_DELETE_FAILED: 'import.save.previous',
    DRIVE_SOURCE_NOT_EDITABLE: 'import.save.display',
    DRIVE_SOURCE_CHECK_FAILED: 'import.save.verify',
    DRIVE_LINK_SHARING_DENIED: 'import.save.sharing',
    DRIVE_LINK_SHARING_FAILED: 'import.save.checkSharing',
    DRIVE_MANAGED_COPY_CREATE_FAILED: 'import.save.copy',
    DRIVE_MANAGED_COPY_FINALIZE_FAILED: 'import.save.finalize',
    DRIVE_MEDIA_ROOT_MISSING: 'server.error.DRIVE_MEDIA_ROOT_MISSING',
    DRIVE_MEDIA_INBOX_READ_FAILED: 'server.error.DRIVE_MEDIA_INBOX_READ_FAILED',
    DRIVE_MEDIA_STRUCTURE_AMBIGUOUS: 'server.error.DRIVE_MEDIA_STRUCTURE_AMBIGUOUS',
    DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT: 'server.error.DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT',
    DRIVE_MEDIA_STRUCTURE_PARENT_INVALID: 'server.error.DRIVE_MEDIA_STRUCTURE_PARENT_INVALID',
    DRIVE_MEDIA_STRUCTURE_FAILED: 'server.error.DRIVE_MEDIA_STRUCTURE_FAILED',
    DRIVE_SOURCE_ALREADY_LINKED: 'import.save.linked',
    DRIVE_SOURCE_MOVE_FAILED: 'import.save.move',
    DRIVE_SOURCE_MOVE_VERIFY_FAILED: 'import.save.moveUnknown',
    IMPORT_MAP_ROW_FAILED_AFTER_SOURCE_MOVE: 'import.save.afterMove',
    PIN_PHOTO_ATTACH_TARGET_NOT_FOUND: 'import.save.target',
    PIN_PHOTO_ATTACH_ALREADY_HAS_PHOTO: 'import.save.attached',
    PIN_PHOTO_ATTACH_CONFLICT: 'import.save.changed',
    PIN_PHOTO_ATTACH_FILE_CREATE_FAILED: 'import.save.displayCopy',
    PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED: 'import.save.attachMove',
    PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED: 'import.save.attach',
    PIN_AUDIO_TARGET_NOT_FOUND: 'server.error.PIN_AUDIO_TARGET_NOT_FOUND',
    PIN_AUDIO_ALREADY_ATTACHED: 'server.error.PIN_AUDIO_ALREADY_ATTACHED',
    PIN_AUDIO_MISSING: 'server.error.PIN_AUDIO_MISSING',
    PIN_AUDIO_CONFLICT: 'import.save.changed',
    IMPORT_AUDIO_SOURCE_INVALID: 'server.error.IMPORT_AUDIO_SOURCE_INVALID',
    IMPORT_AUDIO_SOURCE_CHECK_FAILED: 'server.error.IMPORT_AUDIO_SOURCE_CHECK_FAILED',
    IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED: 'server.error.IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED',
    IMPORT_AUDIO_FILE_INVALID: 'server.error.IMPORT_AUDIO_FILE_INVALID',
    IMPORT_AUDIO_FILE_SAVE_FAILED: 'server.error.IMPORT_AUDIO_FILE_SAVE_FAILED',
    IMPORT_AUDIO_MAP_UPDATE_FAILED: 'server.error.IMPORT_AUDIO_MAP_UPDATE_FAILED',
    IMPORT_AUDIO_CLEANUP_FAILED: 'server.error.IMPORT_AUDIO_CLEANUP_FAILED',
    PIN_AUDIO_NOT_FOUND: 'server.error.PIN_AUDIO_NOT_FOUND',
    IMPORT_MAP_ROW_FAILED: 'import.save.pinRetry',
    IMPORT_ITEM_SAVE_FAILED: 'server.error.IMPORT_ITEM_SAVE_FAILED'
  };
  const code = Object.prototype.hasOwnProperty.call(messages, candidate) ? candidate : 'IMPORT_ITEM_SAVE_FAILED';
  const retryableCodes = {
    IMPORT_ITEM_IN_PROGRESS: true,
    IMPORT_ITEM_LEASE_LOST: true,
    IMPORT_DRIVE_FILE_FAILED: true,
    IMPORT_DRIVE_SOURCE_DELETE_FAILED: true,
    DRIVE_SOURCE_CHECK_FAILED: true,
    DRIVE_LINK_SHARING_FAILED: true,
    DRIVE_MANAGED_COPY_CREATE_FAILED: true,
    DRIVE_MANAGED_COPY_FINALIZE_FAILED: true,
    DRIVE_MEDIA_STRUCTURE_PARENT_INVALID: true,
    DRIVE_MEDIA_STRUCTURE_FAILED: true,
    DRIVE_SOURCE_MOVE_FAILED: true,
    DRIVE_SOURCE_MOVE_VERIFY_FAILED: true,
    IMPORT_MAP_ROW_FAILED_AFTER_SOURCE_MOVE: true,
    PIN_PHOTO_ATTACH_FILE_CREATE_FAILED: true,
    PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED: true,
    PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED: true,
    IMPORT_AUDIO_SOURCE_CHECK_FAILED: true,
    IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED: true,
    IMPORT_AUDIO_FILE_SAVE_FAILED: true,
    IMPORT_AUDIO_MAP_UPDATE_FAILED: true,
    IMPORT_AUDIO_CLEANUP_FAILED: true,
    IMPORT_MAP_ROW_FAILED: true,
    IMPORT_ITEM_SAVE_FAILED: true
  };
  return importItemFailure_(
    code,
    translate_(messages[code]),
    isImportItemError_(error) && typeof error.retryable === 'boolean'
      ? error.retryable : !!retryableCodes[code]
  );
}

function importProviderErrorField_(error, field) {
  try {
    const value = error && error[field];
    return value == null ? '' : String(value);
  } catch (_error) {
    return '';
  }
}

function isDriveProviderPermissionDenied_(error) {
  const detail = (
    importProviderErrorField_(error, 'name') + ' '
    + importProviderErrorField_(error, 'message')
  ).toLowerCase();
  return /access denied|permission denied|insufficient permissions?|do not have permission|not authorized|not permitted|forbidden|polic(?:y|ies)|disabled by (?:your )?administrator|shar(?:e|ing)[^\n]{0,40}(?:disabled|prohibited|not allowed)|organization[^\n]{0,40}(?:restrict|does not allow)|権限|ポリシー|管理者[^\n]{0,20}(?:無効|禁止|制限)|共有[^\n]{0,30}(?:禁止|制限|許可され)|アクセス[^\s。]*(?:拒否|許可され)|許可されていません/i.test(detail);
}

function sanitizeProviderMessage_(value) {
  try {
    const message = String(value == null ? '' : value).toLowerCase();
    if (!message) return '';
    if (/access denied|permission denied|insufficient permissions?|do not have permission|not authorized|not permitted|forbidden|polic(?:y|ies)|disabled by (?:your )?administrator|shar(?:e|ing)[^\n]{0,40}(?:disabled|prohibited|not allowed)|organization[^\n]{0,40}(?:restrict|does not allow)|権限|ポリシー|管理者[^\n]{0,20}(?:無効|禁止|制限)|共有[^\n]{0,30}(?:禁止|制限|許可され)|許可されていません/i.test(message)) {
      return 'permission_or_policy_denied';
    }
    if (/quota|rate limit|too many requests|resource exhausted|容量|上限/i.test(message)) {
      return 'quota_or_rate_limited';
    }
    if (/timeout|timed out|temporar|service unavailable|internal error|再試行/i.test(message)) {
      return 'transient_provider_failure';
    }
    if (/not found|missing|unavailable|見つかりません|利用できません/i.test(message)) {
      return 'resource_unavailable';
    }
    return 'provider_error';
  } catch (_error) {
    return '';
  }
}

function sanitizeProviderErrorName_(value) {
  const name = importProviderErrorField_({ value: value }, 'value');
  if (!name) return '';
  return /^(?:Error|Exception|TypeError|RangeError|ServiceException)$/.test(name)
    ? name : 'ProviderError';
}

function logDrivePhotoImportFailure_(stage, error) {
  try {
    console.error(JSON.stringify({
      operation: 'drive-photo-import',
      stage: String(stage || 'unknown'),
      errorName: sanitizeProviderErrorName_(importProviderErrorField_(error, 'name')),
      errorMessage: sanitizeProviderMessage_(importProviderErrorField_(error, 'message'))
    }));
  } catch (_error) {
    // Diagnostics must never change the import result.
  }
}

function sha256Hex_(value) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(value),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function(byte) {
    return ((Number(byte) + 256) % 256).toString(16).padStart(2, '0');
  }).join('');
}

function normalizeImportIdentifier_(value, field, maxLength) {
  const normalized = String(value == null ? '' : value).trim();
  if (!normalized || normalized.length > maxLength || /[\u0000-\u001f\u007f]/.test(normalized)
      || /^[=+\-@]/.test(normalized)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', field + ' is invalid.', false);
  }
  return normalized;
}

function isValidImportHttpUrl_(value) {
  const source = String(value || '');
  if (!source || /[\u0000-\u001f\u007f-\u009f]/.test(source)
      || !/^https?:\/\/\S+$/i.test(source)) return false;
  if (typeof URL === 'function') {
    try {
      const parsed = new URL(source);
      return (parsed.protocol === 'http:' || parsed.protocol === 'https:') && !!parsed.hostname;
    } catch (_error) {
      return false;
    }
  }
  const match = source.match(/^https?:\/\/([^\s\/?#]+)(?:[\/?#][^\s]*)?$/i);
  if (!match) return false;
  let authority = String(match[1] || '');
  const atIndex = authority.lastIndexOf('@');
  if (atIndex !== -1) {
    if (atIndex === authority.length - 1) return false;
    authority = authority.slice(atIndex + 1);
  }
  let hostname = authority;
  let port = '';
  let bracketedIpv6 = false;
  if (authority.charAt(0) === '[') {
    bracketedIpv6 = true;
    const closing = authority.indexOf(']');
    if (closing <= 1) return false;
    hostname = authority.slice(1, closing);
    const suffix = authority.slice(closing + 1);
    if (suffix) {
      if (suffix.charAt(0) !== ':') return false;
      port = suffix.slice(1);
    }
    let ipv6ForValidation = hostname;
    const embeddedIpv4 = hostname.match(/^(.*:)(\d{1,3}(?:\.\d{1,3}){3})$/);
    if (embeddedIpv4) {
      const ipv4Parts = embeddedIpv4[2].split('.');
      if (ipv4Parts.some(function(part) {
        return !/^(?:0|[1-9]\d{0,2})$/.test(part) || Number(part) > 255;
      })) return false;
      ipv6ForValidation = embeddedIpv4[1] + '0:0';
    }
    if (!ipv6ForValidation.includes(':') || !/^[0-9a-f:]+$/i.test(ipv6ForValidation)) return false;
    const halves = ipv6ForValidation.split('::');
    if (halves.length > 2) return false;
    const groups = halves.reduce(function(result, half) {
      return result.concat(half ? half.split(':') : []);
    }, []);
    if (groups.some(function(group) { return !/^[0-9a-f]{1,4}$/i.test(group); })) return false;
    if (halves.length === 1 ? groups.length !== 8 : groups.length >= 8) return false;
  } else {
    const colon = authority.lastIndexOf(':');
    if (colon !== -1) {
      if (authority.indexOf(':') !== colon) return false;
      hostname = authority.slice(0, colon);
      port = authority.slice(colon + 1);
    }
  }
  if (!hostname) return false;
  if (port && (!/^\d+$/.test(port) || Number(port) > 65535)) return false;
  if (authority.endsWith(':') && !port) return false;
  if (/%(?![0-9a-f]{2})/i.test(hostname)) return false;
  let decodedHostname = hostname;
  if (!bracketedIpv6) {
    try {
      decodedHostname = decodeURIComponent(hostname);
    } catch (_error) {
      return false;
    }
    if (/[\u0000-\u0020\u007f-\u009f<>\\^|]/.test(decodedHostname)
        || /[#\/:?@\[\]]/.test(decodedHostname)) return false;
  }
  if (/^[0-9.]+$/.test(decodedHostname)) {
    const parts = decodedHostname.split('.');
    if (parts.length !== 4 || parts.some(function(part) {
      return !/^\d{1,3}$/.test(part) || Number(part) > 255;
    })) return false;
  }
  if (!bracketedIpv6) {
    const labels = decodedHostname.replace(/\.$/, '').split('.');
    if (labels.some(function(label) { return !label || /[\[\]@:\s]/.test(label); })) return false;
  }
  return true;
}

function normalizeNewPinPayload_(data, options) {
  const source = data || {};
  const config = options || {};
  const title = String(source.title == null ? '' : source.title).trim();
  if (!title || (config.strict && title.length > PIN_TITLE_MAX_LENGTH)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'title is invalid.', false);
  }
  const description = String(source.description == null ? '' : source.description);
  if (config.strict && description.length > 400) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'description is invalid.', false);
  }
  const color = config.strict ? source.color : (source.color || DEFAULT_COLOR);
  if (config.strict && (typeof color !== 'string'
      || !SAFE_COLOR_RE.test(color)
      || PinData.COLOR_OPTIONS.indexOf(color.toLowerCase()) === -1)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'color is invalid.', false);
  }
  const rawIcon = String(source.icon == null ? '' : source.icon).trim().toLowerCase();
  if (config.strict && PinData.ICON_OPTIONS.indexOf(rawIcon) === -1) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'icon is invalid.', false);
  }
  const normalizedColor = config.strict && config.normalizeColor === true
    ? color.toLowerCase() : color;
  const icon = config.strict ? rawIcon : PinData.normalizeIcon(source.icon);
  const hasStatus = Object.prototype.hasOwnProperty.call(source, 'status');
  let status;
  try {
    status = hasStatus
      ? PinData.normalizeStatus(String(source.status == null ? '' : source.status))
      : (config.defaultMissingStatus == null ? '' : String(config.defaultMissingStatus));
  } catch (error) {
    if (!config.strict) throw error;
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'status is invalid.', false);
  }
  const latMissing = source.lat == null;
  const lngMissing = source.lng == null;
  let lat = latMissing ? null : Number(source.lat);
  let lng = lngMissing ? null : Number(source.lng);
  if (config.strict) {
    if (latMissing !== lngMissing
        || (!latMissing && (typeof source.lat !== 'number' || typeof source.lng !== 'number'
          || !Number.isFinite(lat) || !Number.isFinite(lng)
          || lat < -90 || lat > 90 || lng < -180 || lng > 180))) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'coordinates are invalid.', false);
    }
  }
  let tags;
  try {
    if (config.strict && !Array.isArray(source.tags)) {
      throw new Error('tags must be an array');
    }
    tags = PinData.normalizeTags(source.tags || []);
  } catch (error) {
    if (!config.strict) throw error;
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'tags are invalid.', false);
  }
  let links;
  if (config.strict) {
    if (!Array.isArray(source.links)) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'links are invalid.', false);
    }
    const seenLinks = {};
    links = [];
    source.links.forEach(function(value) {
      if (typeof value !== 'string') {
        throw importItemError_('INVALID_IMPORT_PAYLOAD', 'links are invalid.', false);
      }
      const link = value.trim();
      if (!link) return;
      if (!isValidImportHttpUrl_(link)) {
        throw importItemError_('INVALID_IMPORT_PAYLOAD', 'links are invalid.', false);
      }
      if (!seenLinks[link]) {
        seenLinks[link] = true;
        links.push(link);
      }
    });
  } else {
    links = PinData.normalizeLinks(source.links || source.referenceUrls || []);
  }
  const rawEventAt = String(source.eventAt == null ? '' : source.eventAt).trim();
  const eventAt = PinData.normalizeEventAt(rawEventAt);
  if (config.strict && rawEventAt && !eventAt) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'eventAt is invalid.', false);
  }
  return {
    title: title,
    description: description,
    lat: lat,
    lng: lng,
    color: normalizedColor,
    icon: icon,
    status: status,
    tags: tags,
    links: links,
    eventAt: eventAt
  };
}

function buildMapInfoRow_(normalized, resultMeta) {
  const meta = resultMeta || {};
  return [
    meta.timestamp || '',
    normalized.title,
    normalized.description,
    normalized.lat == null ? '' : normalized.lat,
    normalized.lng == null ? '' : normalized.lng,
    normalized.color,
    meta.fileId || '',
    meta.imageUrl || '',
    meta.pinId || '',
    PinData.serializeLinks(normalized.links),
    normalized.status,
    PinData.serializeTags(normalized.tags),
    normalized.eventAt,
    meta.updatedAt || '',
    normalized.icon,
    ''
  ];
}

function spreadsheetLiteral_(value) {
  return encodeSpreadsheetLiteral_(value);
}

// Sheets consumes the leading apostrophe on input. Keep it out of API responses,
// stored-value comparisons and the existing formula escape format.
function pinTextCellInput_(value) {
  return typeof value === 'string' && /^\s*(?:['=\d]|[.,]\d|(?:true|false)\s*$)/i.test(value)
    ? "'" + value : value;
}

function pinRowInput_(row, formulas) {
  const input = row.slice();
  [1, 2, 11].forEach(function(index) {
    if (formulas && formulas[index] && formulas[index] === input[index]) return;
    input[index] = pinTextCellInput_(input[index]);
  });
  return input;
}

function mapInfoStorageRow_(row) {
  const storageRow = row.slice();
  storageRow[1] = spreadsheetLiteral_(storageRow[1]);
  storageRow[2] = spreadsheetLiteral_(storageRow[2]);
  storageRow[11] = spreadsheetLiteral_(storageRow[11]);
  return storageRow;
}

function appendMapInfoRow_(sheet, row) {
  const storageRow = mapInfoStorageRow_(row);
  sheet.appendRow(pinRowInput_(storageRow));
  return storageRow;
}

function mapInfoRowToPinResult_(row, folderUrl) {
  const pin = PinData.rowToPin(row || []);
  pin.folderUrl = String(folderUrl || '');
  return toClientPin_(pin);
}

function normalizeImportPhotoPayload_(data) {
  const source = data || {};
  const operationMode = source.operationMode == null || source.operationMode === ''
    ? 'create-pin' : String(source.operationMode);
  if (operationMode !== 'create-pin' && operationMode !== 'attach-existing-pin') {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'operationMode is invalid.', false);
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
  const base64 = String(source.base64 || '');
  if (!/^data:image\/jpeg;base64,[A-Za-z0-9+/]+={0,2}$/.test(base64)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'base64 must be JPEG.', false);
  }
  let jpegBytes;
  try {
    jpegBytes = Utilities.base64Decode(base64.replace(/^data:image\/jpeg;base64,/, ''));
  } catch (_error) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'base64 must be JPEG.', false);
  }
  const signature = (jpegBytes || []).slice(0, 3).map(function(byte) {
    return (Number(byte) + 256) % 256;
  });
  if (signature.length !== 3 || signature[0] !== 0xff || signature[1] !== 0xd8 || signature[2] !== 0xff) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'base64 must be JPEG.', false);
  }
  const filename = String(source.filename == null ? '' : source.filename).trim();
  if (!filename || filename.length > 255 || /[\u0000-\u001f\u007f]/.test(filename)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'filename is invalid.', false);
  }
  let pin;
  let targetPinId = '';
  let expectedUpdatedAt = '';
  if (operationMode === 'attach-existing-pin') {
    targetPinId = normalizeImportIdentifier_(
      source.targetPinId,
      'targetPinId',
      IMPORT_ITEM_ID_MAX_LENGTH
    );
    if (typeof source.expectedUpdatedAt !== 'string'
        || source.expectedUpdatedAt.length > 64
        || /[\u0000-\u001f\u007f]/.test(source.expectedUpdatedAt)) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'expectedUpdatedAt is invalid.', false);
    }
    expectedUpdatedAt = source.expectedUpdatedAt;
    pin = {
      title: '', description: '', eventAt: '', lat: null, lng: null,
      color: DEFAULT_COLOR, icon: 'default', links: [], status: '', tags: []
    };
  } else {
    pin = normalizeNewPinPayload_(source, { strict: true, defaultMissingStatus: '' });
  }
  let sourceDriveFileId = '';
  let hasSourceDriveFileId = false;
  try {
    hasSourceDriveFileId = Object.prototype.hasOwnProperty.call(source, 'sourceDriveFileId');
    if (!hasSourceDriveFileId && 'sourceDriveFileId' in Object(source)) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'sourceDriveFileId is invalid.', false);
    }
  } catch (error) {
    if (isImportItemError_(error)) throw error;
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'sourceDriveFileId is invalid.', false);
  }
  if (hasSourceDriveFileId) {
    if (typeof source.sourceDriveFileId !== 'string') {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'sourceDriveFileId is invalid.', false);
    }
    sourceDriveFileId = source.sourceDriveFileId.trim();
    if (sourceDriveFileId && !isValidDrivePhotoImportId_(sourceDriveFileId)) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'sourceDriveFileId is invalid.', false);
    }
  }
  return Object.assign({}, pin, {
    jobId: jobId,
    itemId: itemId,
    idempotencyKey: idempotencyKey,
    idempotencyKeyHash: sha256Hex_(idempotencyKey),
    base64: base64,
    jpegBytes: jpegBytes,
    filename: filename,
    targetFolderId: String(source.targetFolderId || '').trim(),
    sourceDriveFileId: sourceDriveFileId,
    operationMode: operationMode,
    targetPinId: targetPinId,
    expectedUpdatedAt: expectedUpdatedAt
  });
}

function hashImportPayload_(normalized) {
  if (normalized.operationMode === 'attach-existing-pin') {
    const attachPayload = {
      operationMode: normalized.operationMode,
      jobId: normalized.jobId,
      itemId: normalized.itemId,
      targetPinId: normalized.targetPinId,
      expectedUpdatedAt: normalized.expectedUpdatedAt,
      base64: normalized.base64,
      filename: normalized.filename,
      targetFolderId: normalized.targetFolderId
    };
    if (normalized.sourceDriveFileId) {
      attachPayload.sourceDriveFileId = normalized.sourceDriveFileId;
    }
    return sha256Hex_(JSON.stringify(attachPayload));
  }
  const hashPayload = {
    jobId: normalized.jobId,
    itemId: normalized.itemId,
    base64: normalized.base64,
    filename: normalized.filename,
    title: normalized.title,
    description: normalized.description,
    eventAt: normalized.eventAt,
    lat: normalized.lat,
    lng: normalized.lng,
    color: normalized.color,
    icon: normalized.icon,
    links: normalized.links.slice(),
    targetFolderId: normalized.targetFolderId,
    status: PinData.receiptStatus(normalized.status),
    tags: normalized.tags.slice()
  };
  if (normalized.sourceDriveFileId) {
    hashPayload.sourceDriveFileId = normalized.sourceDriveFileId;
  }
  return sha256Hex_(JSON.stringify(hashPayload));
}

function normalizeImportPinPayload_(data) {
  const source = data || {};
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
  const pin = normalizeNewPinPayload_(source, {
    strict: true,
    normalizeColor: true,
    defaultMissingStatus: ''
  });
  return Object.assign({}, pin, {
    jobId: jobId,
    itemId: itemId,
    idempotencyKey: idempotencyKey,
    idempotencyKeyHash: sha256Hex_(idempotencyKey)
  });
}

function hashImportPinPayload_(normalized) {
  return sha256Hex_(JSON.stringify({
    kind: 'pin',
    jobId: normalized.jobId,
    itemId: normalized.itemId,
    title: normalized.title,
    description: normalized.description,
    eventAt: normalized.eventAt,
    lat: normalized.lat,
    lng: normalized.lng,
    color: normalized.color,
    icon: normalized.icon,
    links: normalized.links.slice(),
    status: PinData.receiptStatus(normalized.status),
    tags: normalized.tags.slice()
  }));
}

function getImportNow_() {
  return new Date();
}

function formatMapTimestamp_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss');
}

function inspectImportReceiptSchemaForSave_(sheet, allowExtraColumns) {
  if (!sheet) return { state: 'missing', sheet: null };
  const width = sheet.getLastColumn();
  if (width < IMPORT_RECEIPT_COLUMN_COUNT || (!allowExtraColumns && width > IMPORT_RECEIPT_COLUMN_COUNT)) {
    return { state: 'corrupted', sheet: sheet };
  }
  const headers = sheet.getRange(1, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).getValues()[0];
  const current = IMPORT_RECEIPT_HEADERS.every(function(header, index) {
    return headers[index] === header;
  });
  return { state: current ? 'current' : 'corrupted', sheet: sheet };
}

// Normal operations cannot distinguish a new installation from lost history. Never create or repair it here.
function ensureImportReceiptSchemaForSave_(allowExtraColumns) {
  const inspection = inspectImportReceiptSchemaForSave_(
    openDataSpreadsheet_().getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), allowExtraColumns
  );
  if (inspection.state === 'missing') {
    throw importItemError_('IMPORT_RECEIPT_SHEET_MISSING', 'receipt sheet is missing.', false);
  }
  if (inspection.state === 'corrupted') {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt headers are invalid.', false);
  }
  return inspection.sheet;
}

function inspectExistingImportReceiptForSave_(keyHash) {
  return findImportReceipt_(ensureImportReceiptSchemaForSave_(), keyHash);
}

function importReceiptFromRow_(row, rowNumber) {
  const source = row || [];
  const receipt = { rowNumber: rowNumber };
  IMPORT_RECEIPT_HEADERS.forEach(function(header, index) { receipt[header] = source[index] || ''; });
  if (!receipt.mediaKind) receipt.mediaKind = 'photo';
  return receipt;
}

function importReceiptToRow_(receipt) {
  return IMPORT_RECEIPT_HEADERS.map(function(header) {
    return receipt[header] == null ? '' : receipt[header];
  });
}

function findImportReceipt_(sheet, keyHash) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const matchingRows = [];
  keys.forEach(function(row, index) {
    if (String(row[0] || '') === keyHash) matchingRows.push(index + 2);
  });
  if (matchingRows.length > 1) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'duplicate receipts.', false);
  }
  if (matchingRows.length === 0) return null;
  const rowNumber = matchingRows[0];
  const row = sheet.getRange(rowNumber, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).getValues()[0];
  return importReceiptFromRow_(row, rowNumber);
}

function writeImportReceipt_(sheet, receipt) {
  const row = importReceiptToRow_(receipt);
  if (receipt.rowNumber) {
    sheet.getRange(receipt.rowNumber, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).setValues([row]);
  } else {
    sheet.appendRow(row);
    receipt.rowNumber = sheet.getLastRow();
  }
  return receipt;
}

function findMapInfoRowByPinId_(sheet, pinId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const ids = sheet.getRange(2, 9, lastRow - 1, 1).getValues();
  let foundRow = 0;
  ids.forEach(function(row, index) {
    if (String(row[0] || '') === pinId) {
      if (foundRow) throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'duplicate map pin ids.', false);
      foundRow = index + 2;
    }
  });
  return foundRow
    ? { rowNumber: foundRow, row: sheet.getRange(foundRow, 1, 1, MAP_INFO_COLUMN_COUNT).getValues()[0] }
    : null;
}

function importLeaseIsActive_(receipt, now) {
  if (!receipt.leaseOwner || !receipt.leaseUntil) return false;
  const until = new Date(receipt.leaseUntil);
  return Number.isFinite(until.getTime()) && until.getTime() > now.getTime();
}

function withImportReceiptLock_(callback) {
  if (pinOperation_?.locked) {
    pinOperation_.recheck();
    try { return callback(); } finally { SpreadsheetApp.flush(); }
  }
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    acquired = lock.tryLock(SPREADSHEET_MUTATION_LOCK_TIMEOUT_MS);
    if (!acquired) {
      throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'receipt lock is busy.', true);
    }
    pinOperation_?.recheck();
    let result;
    let callbackError = null;
    try {
      result = callback();
    } catch (error) {
      callbackError = error;
    }
    try {
      SpreadsheetApp.flush();
    } catch (flushError) {
      if (!callbackError) callbackError = flushError;
    }
    if (callbackError) throw callbackError;
    return result;
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function importTempFileName_(pinId) {
  return '__drop_pin_import_' + String(pinId) + '.jpg';
}

function importPhotoAttachTempFileName_(idempotencyKeyHash) {
  const digest = String(idempotencyKeyHash || '').toLowerCase();
  if (!/^[0-9a-f]{64}$/.test(digest)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo attach key is invalid.', false);
  }
  return '__drop_pin_attach_' + digest.slice(0, 32) + '.jpg';
}

function isImportPhotoAttachTempFileName_(value) {
  return /^__drop_pin_attach_[0-9a-f]{32}\.jpg$/.test(String(value || ''));
}

function assertImportReceiptStorage_(receipt, expected) {
  if (String(receipt.targetFolderId) !== expected.targetFolderId
      || String(receipt.tempFileName) !== expected.tempFileName
      || String(receipt.sourceDriveFileId || '') !== String(expected.sourceDriveFileId || '')) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt storage metadata changed.', false);
  }
}

function assertImportPinReceiptStorage_(receipt) {
  const storageColumns = [
    'targetFolderId', 'tempFileName', 'fileId', 'imageUrl', 'folderUrl', 'sourceDriveFileId'
  ];
  if (storageColumns.some(function(column) { return String(receipt[column] || '') !== ''; })) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo-less receipt contains storage metadata.', false);
  }
}

function assertImportPinMapRow_(mapResult) {
  if (mapResult && (String(mapResult.row[6] || '') || String(mapResult.row[7] || ''))) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo-less map row contains storage metadata.', false);
  }
}

function assertImportReceiptOwner_(receipt, expected) {
  if (!receipt || !receipt.pinId) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
  }
  if (String(receipt.payloadHash) !== expected.payloadHash) {
    throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
  }
  if (String(receipt.pinId) !== expected.pinId) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin changed.', false);
  }
  assertImportReceiptStorage_(receipt, expected);
  if (String(receipt.leaseOwner) !== expected.leaseOwner) {
    throw importItemError_('IMPORT_ITEM_LEASE_LOST', 'lease owner changed.', true);
  }
}

function recoverableDriveReceipt_(receipt) {
  return receipt.state === IMPORT_RECEIPT_STATES.FAILED || receipt.state === (receipt.fileId
    ? IMPORT_RECEIPT_STATES.FILE_SAVED : IMPORT_RECEIPT_STATES.RESERVED);
}

function assertDriveSourceAvailableForReceipt_(receiptSheet, mapSheet, normalized, now, inspectPending) {
  const sourceDriveFileId = String(normalized.sourceDriveFileId || '');
  if (!sourceDriveFileId) return null;
  const receiptLastRow = receiptSheet.getLastRow();
  const receiptRows = receiptLastRow < 2 ? [] : receiptSheet
    .getRange(2, 1, receiptLastRow - 1, IMPORT_RECEIPT_COLUMN_COUNT)
    .getValues();
  const mapLastRow = mapSheet.getLastRow();
  const livePinIds = new Set();
  if (mapLastRow >= 2) {
    mapSheet.getRange(2, 7, mapLastRow - 1, 3).getValues().forEach(function(row) {
      const pinId = String(row[2] || '');
      if (pinId) livePinIds.add(pinId);
    });
  }
  let recoverableReceipt = null;
  receiptRows.forEach(function(row, index) {
    const receipt = importReceiptFromRow_(row, index + 2);
    if (String(receipt.idempotencyKey || '') === normalized.idempotencyKeyHash
        || String(receipt.sourceDriveFileId || '') !== sourceDriveFileId) return;
    const state = String(receipt.state || '');
    if (state === IMPORT_RECEIPT_STATES.COMPLETED) {
      if (livePinIds.has(String(receipt.pinId || ''))) {
        throw importItemError_(
          'DRIVE_SOURCE_ALREADY_LINKED',
          'Drive source is already linked.',
          false
        );
      }
      return;
    }
    const activeLease = importLeaseIsActive_(receipt, now);
    if (activeLease) {
      throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'Drive source is in progress.', true);
    }
    if (recoverableDriveReceipt_(receipt)) {
      if (pinOperation_?.locked && !inspectPending) denyPinAccess_();
      if (recoverableReceipt) {
        throw importItemError_(
          'IMPORT_RECEIPT_CORRUPTED',
          'multiple stale Drive source owners exist.',
          false
        );
      }
      recoverableReceipt = receipt;
      return;
    }
    if (pinOperation_?.locked || receipt.fileId || state === IMPORT_RECEIPT_STATES.FILE_SAVED) {
      throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'Drive source ownership is unresolved.', true);
    }
  });
  return recoverableReceipt;
}

function claimImportReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner) {
  return withImportReceiptLock_(function() {
    const now = getImportNow_();
    let receipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    let recoverableReceipt = assertDriveSourceAvailableForReceipt_(
      receiptSheet,
      mapSheet,
      normalized,
      now
    );
    if (receipt && recoverableReceipt) {
      if (String(receipt.jobId) !== normalized.jobId
          || String(receipt.itemId) !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt ids mismatch.', false);
      }
      if (String(receipt.payloadHash) !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
      }
      if (!receipt.pinId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
      }
      assertImportReceiptStorage_(receipt, {
        targetFolderId: normalized.targetFolderId,
        tempFileName: importTempFileName_(receipt.pinId),
        sourceDriveFileId: normalized.sourceDriveFileId
      });
      const currentMap = findMapInfoRowByPinId_(mapSheet, String(receipt.pinId));
      if (!currentMap) {
        if (importLeaseIsActive_(receipt, now)) {
          throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'item is in progress.', true);
        }
        const currentState = String(receipt.state || '');
        const recoverableHasFile = !!String(recoverableReceipt.fileId || '');
        if (!recoverableHasFile && String(receipt.fileId || '')) {
          recoverableReceipt = null;
        } else if (!recoverableHasFile) {
          throw importItemError_(
            'IMPORT_RECEIPT_CORRUPTED',
            'multiple unjournaled Drive files may exist.',
            false
          );
        } else if (String(receipt.fileId || '')
            || (currentState !== IMPORT_RECEIPT_STATES.RESERVED
              && currentState !== IMPORT_RECEIPT_STATES.FAILED)) {
          throw importItemError_(
            'IMPORT_RECEIPT_CORRUPTED',
            'multiple Drive source owners cannot be reconciled.',
            false
          );
        } else {
          receiptSheet.getRange(
            receipt.rowNumber,
            1,
            1,
            IMPORT_RECEIPT_COLUMN_COUNT
          ).setValues([new Array(IMPORT_RECEIPT_COLUMN_COUNT).fill('')]);
          receipt = null;
        }
      }
    }
    if (!receipt && recoverableReceipt) {
      receipt = recoverableReceipt;
      const sourceDriveFileId = String(normalized.sourceDriveFileId || '');
      const recoveredFileId = String(receipt.fileId || '');
      if (!receipt.pinId
          || String(receipt.tempFileName || '') !== importTempFileName_(String(receipt.pinId))
          || String(receipt.sourceDriveFileId || '') !== sourceDriveFileId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'stale Drive receipt is invalid.', false);
      }
      const recoveredTargetFolderId = String(receipt.targetFolderId || '');
      if (recoveredFileId === sourceDriveFileId) {
        receipt.fileId = '';
        receipt.imageUrl = '';
        receipt.folderUrl = '';
        receipt.targetFolderId = normalized.targetFolderId;
      } else if (recoveredTargetFolderId) {
        normalized.targetFolderId = recoveredTargetFolderId;
      } else {
        receipt.targetFolderId = normalized.targetFolderId;
      }
      payloadHash = hashImportPayload_(normalized);
      receipt.idempotencyKey = normalized.idempotencyKeyHash;
      receipt.jobId = normalized.jobId;
      receipt.itemId = normalized.itemId;
      receipt.payloadHash = payloadHash;
      receipt.sourceDriveFileId = sourceDriveFileId;
    }
    if (receipt) {
      if (String(receipt.jobId) !== normalized.jobId || String(receipt.itemId) !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt ids mismatch.', false);
      }
      if (String(receipt.payloadHash) !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
      }
      if (!receipt.pinId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
      }
      assertImportReceiptStorage_(receipt, {
        targetFolderId: normalized.targetFolderId,
        tempFileName: importTempFileName_(receipt.pinId),
        sourceDriveFileId: normalized.sourceDriveFileId
      });
      const existingMap = findMapInfoRowByPinId_(mapSheet, String(receipt.pinId));
      // A pending creation may repair its own appended row, never adopt a
      // different photo or replay a completed creation whose row disappeared.
      if (pinOperation_?.locked && normalized.sourceDriveFileId
          && (existingMap ? (!receipt.fileId || existingMap.row[6] !== receipt.fileId)
            : receipt.state === IMPORT_RECEIPT_STATES.COMPLETED)) denyPinAccess_();
      if (existingMap) {
        const mapFileId = existingMap.row[6] || receipt.fileId || '';
        const mapImageUrl = existingMap.row[7] || receipt.imageUrl || '';
        const needsReceiptRepair = receipt.state !== IMPORT_RECEIPT_STATES.COMPLETED
          || String(receipt.leaseOwner || '') !== ''
          || String(receipt.leaseUntil || '') !== ''
          || String(receipt.lastErrorCode || '') !== ''
          || String(receipt.fileId || '') !== String(mapFileId)
          || String(receipt.imageUrl || '') !== String(mapImageUrl);
        if (needsReceiptRepair) {
          receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
          receipt.leaseOwner = '';
          receipt.leaseUntil = '';
          receipt.fileId = mapFileId;
          receipt.imageUrl = mapImageUrl;
          receipt.updatedAt = now.toISOString();
          receipt.lastErrorCode = '';
          writeImportReceipt_(receiptSheet, receipt);
        }
        return {
          completed: true,
          receipt: receipt,
          payloadHash: payloadHash,
          pin: mapInfoRowToPinResult_(existingMap.row, receipt.folderUrl)
        };
      }
      if (importLeaseIsActive_(receipt, now) && String(receipt.leaseOwner) !== leaseOwner) {
        throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'item is in progress.', true);
      }
    } else {
      const pinId = normalized.newPinId || Utilities.getUuid();
      receipt = {
        rowNumber: 0,
        idempotencyKey: normalized.idempotencyKeyHash,
        jobId: normalized.jobId,
        itemId: normalized.itemId,
        payloadHash: payloadHash,
        state: IMPORT_RECEIPT_STATES.RESERVED,
        leaseOwner: '',
        leaseUntil: '',
        pinId: pinId,
        targetFolderId: normalized.targetFolderId,
        tempFileName: importTempFileName_(pinId),
        fileId: '', imageUrl: '', folderUrl: '',
        createdAt: now.toISOString(), updatedAt: now.toISOString(), lastErrorCode: '',
        sourceDriveFileId: normalized.sourceDriveFileId,
        mediaKind: 'photo', operationMode: 'create-pin', targetPinId: '', cleanupFileId: ''
      };
    }
    receipt.state = receipt.fileId ? IMPORT_RECEIPT_STATES.FILE_SAVED : IMPORT_RECEIPT_STATES.RESERVED;
    receipt.leaseOwner = leaseOwner;
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.updatedAt = now.toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return { completed: false, receipt: receipt, payloadHash: payloadHash };
  });
}

function photoAttachTarget_(mapSheet, normalized, receipt) {
  const target = findMapInfoRowByPinId_(mapSheet, String(normalized.targetPinId || ''));
  if (!target) {
    throw importItemError_(
      'PIN_PHOTO_ATTACH_TARGET_NOT_FOUND',
      'photo attach target is missing.',
      false
    );
  }
  const fileId = String(target.row[6] || '');
  const imageUrl = String(target.row[7] || '');
  const receiptMatchesPhoto = !!receipt
    && !!String(receipt.fileId || '')
    && fileId === String(receipt.fileId || '')
    && imageUrl === String(receipt.imageUrl || '');
  if (fileId || imageUrl) {
    if (receiptMatchesPhoto) {
      return { target: target, attachedByReceipt: true };
    }
    throw importItemError_(
      'PIN_PHOTO_ATTACH_ALREADY_HAS_PHOTO',
      'photo attach target already has a photo.',
      false
    );
  }
  if (String(target.row[13] || '') !== String(normalized.expectedUpdatedAt || '')) {
    throw importItemError_(
      'PIN_PHOTO_ATTACH_CONFLICT',
      'photo attach target was updated.',
      false
    );
  }
  return { target: target, attachedByReceipt: false };
}

function claimImportPhotoAttachReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner) {
  return withImportReceiptLock_(function() {
    const now = getImportNow_();
    let receipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    const recoverableReceipt = assertDriveSourceAvailableForReceipt_(
      receiptSheet,
      mapSheet,
      normalized,
      now
    );
    if (!receipt && recoverableReceipt) {
      if (String(recoverableReceipt.pinId || '') !== normalized.targetPinId
          || !isImportPhotoAttachTempFileName_(recoverableReceipt.tempFileName)) {
        throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'Drive source belongs to another item.', true);
      }
      receipt = recoverableReceipt;
      receipt.idempotencyKey = normalized.idempotencyKeyHash;
      receipt.jobId = normalized.jobId;
      receipt.itemId = normalized.itemId;
      receipt.payloadHash = payloadHash;
      receipt.targetFolderId = normalized.targetFolderId;
      receipt.sourceDriveFileId = normalized.sourceDriveFileId;
    } else if (receipt && recoverableReceipt
        && recoverableReceipt.rowNumber !== receipt.rowNumber) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'multiple photo attach receipts exist.', false);
    }
    if (receipt) {
      if (String(receipt.jobId) !== normalized.jobId || String(receipt.itemId) !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt ids mismatch.', false);
      }
      if (String(receipt.payloadHash) !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
      }
      if (String(receipt.pinId || '') !== normalized.targetPinId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo attach target changed.', false);
      }
      assertImportReceiptStorage_(receipt, {
        targetFolderId: normalized.targetFolderId,
        tempFileName: String(receipt.tempFileName || ''),
        sourceDriveFileId: normalized.sourceDriveFileId
      });
      if (!isImportPhotoAttachTempFileName_(receipt.tempFileName)) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo attach temp file is invalid.', false);
      }
    }
    const targetState = photoAttachTarget_(mapSheet, normalized, receipt);
    normalized.title = decodeSpreadsheetLiteral_(targetState.target.row[1]);
    if (targetState.attachedByReceipt) {
      let updatedAt = String(targetState.target.row[13] || '');
      if (updatedAt === normalized.expectedUpdatedAt) {
        updatedAt = currentUpdatedAt_();
        try {
          mapSheet.getRange(targetState.target.rowNumber, 14, 1, 1).setValue(updatedAt);
          targetState.target.row[13] = updatedAt;
        } catch (error) {
          logDrivePhotoImportFailure_('pin-photo-attach-map', error);
          throw importItemError_(
            'PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED',
            'photo attach timestamp repair failed.',
            true
          );
        }
      }
      receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = now.toISOString();
      receipt.lastErrorCode = '';
      writeImportReceipt_(receiptSheet, receipt);
      return {
        completed: true,
        receipt: receipt,
        payloadHash: payloadHash,
        pin: mapInfoRowToPinResult_(targetState.target.row, receipt.folderUrl)
      };
    }
    if (receipt && receipt.state === IMPORT_RECEIPT_STATES.COMPLETED) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'completed attachment is missing.', false);
    }
    if (receipt && importLeaseIsActive_(receipt, now)
        && String(receipt.leaseOwner || '') !== leaseOwner) {
      throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'item is in progress.', true);
    }
    if (!receipt) {
      receipt = {
        rowNumber: 0,
        idempotencyKey: normalized.idempotencyKeyHash,
        jobId: normalized.jobId,
        itemId: normalized.itemId,
        payloadHash: payloadHash,
        state: IMPORT_RECEIPT_STATES.RESERVED,
        leaseOwner: '', leaseUntil: '',
        pinId: normalized.targetPinId,
        targetFolderId: normalized.targetFolderId,
        tempFileName: importPhotoAttachTempFileName_(normalized.idempotencyKeyHash),
        fileId: '', imageUrl: '', folderUrl: '',
        createdAt: now.toISOString(), updatedAt: now.toISOString(), lastErrorCode: '',
        sourceDriveFileId: normalized.sourceDriveFileId,
        mediaKind: 'photo', operationMode: normalized.operationMode,
        targetPinId: normalized.targetPinId, cleanupFileId: ''
      };
    }
    receipt.state = receipt.fileId ? IMPORT_RECEIPT_STATES.FILE_SAVED : IMPORT_RECEIPT_STATES.RESERVED;
    receipt.leaseOwner = leaseOwner;
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.updatedAt = now.toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return {
      completed: false,
      receipt: receipt,
      payloadHash: payloadHash,
      target: targetState.target
    };
  });
}

function assertPhotoAttachTargetReady_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportReceiptOwner_(receipt, expected);
    const targetState = photoAttachTarget_(mapSheet, normalized, null);
    normalized.title = decodeSpreadsheetLiteral_(targetState.target.row[1]);
    return targetState.target;
  });
}

function finalizeImportPhotoAttach_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportReceiptOwner_(receipt, expected);
    const targetState = photoAttachTarget_(mapSheet, normalized, receipt);
    const target = targetState.target;
    let updatedAt = String(target.row[13] || '');
    if (!targetState.attachedByReceipt) {
      updatedAt = currentUpdatedAt_();
      try {
        mapSheet.getRange(target.rowNumber, 7, 1, 2).setValues([[
          String(receipt.fileId || ''),
          String(receipt.imageUrl || '')
        ]]);
        target.row[6] = String(receipt.fileId || '');
        target.row[7] = String(receipt.imageUrl || '');
        mapSheet.getRange(target.rowNumber, 14, 1, 1).setValue(updatedAt);
        target.row[13] = updatedAt;
      } catch (error) {
        logDrivePhotoImportFailure_('pin-photo-attach-map', error);
        throw importItemError_(
          'PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED',
          'photo attach map update failed.',
          true
        );
      }
    } else if (updatedAt === normalized.expectedUpdatedAt) {
      updatedAt = currentUpdatedAt_();
      try {
        mapSheet.getRange(target.rowNumber, 14, 1, 1).setValue(updatedAt);
        target.row[13] = updatedAt;
      } catch (error) {
        logDrivePhotoImportFailure_('pin-photo-attach-map', error);
        throw importItemError_(
          'PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED',
          'photo attach timestamp update failed.',
          true
        );
      }
    }
    receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return mapInfoRowToPinResult_(target.row, receipt.folderUrl);
  });
}

function importPhotoImageUrl_(fileId) {
  return 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1920';
}

function resolveImportDriveFile_(receipt, normalized) {
  let file = null;
  let folder = null;
  let created = false;
  if (receipt.fileId) {
    try {
      file = DriveApp.getFileById(String(receipt.fileId));
      const parents = file.getParents();
      let belongsToTarget = false;
      while (parents.hasNext()) {
        if (String(parents.next().getId()) === String(receipt.targetFolderId)) {
          belongsToTarget = true;
          break;
        }
      }
      if (!belongsToTarget) {
        throw importItemError_(
          'DRIVE_MANAGED_COPY_FINALIZE_FAILED',
          'saved managed file parent changed.',
          true
        );
      }
    } catch (error) {
      if (isImportItemError_(error)) throw error;
      logDrivePhotoImportFailure_('managed-copy-finalize', error);
      throw importItemError_(
        'DRIVE_MANAGED_COPY_FINALIZE_FAILED',
        'saved managed file is unavailable.',
        !isDriveProviderPermissionDenied_(error)
      );
    }
  } else {
    try {
      folder = DriveApp.getFolderById(String(receipt.targetFolderId));
      const iterator = folder.getFilesByName(String(receipt.tempFileName));
      const matches = [];
      while (iterator.hasNext() && matches.length < 2) matches.push(iterator.next());
      if (matches.length > 1) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'multiple temporary files.', false);
      }
      if (matches.length === 1) {
        file = matches[0];
      } else {
        const blob = Utilities.newBlob(
          normalized.jpegBytes,
          'image/jpeg',
          String(receipt.tempFileName)
        );
        pinOperation_?.recheck();
        file = folder.createFile(blob);
        created = true;
      }
    } catch (error) {
      if (isImportItemError_(error)) throw error;
      logDrivePhotoImportFailure_('managed-copy-create', error);
      throw importItemError_(
        'DRIVE_MANAGED_COPY_CREATE_FAILED',
        'managed file operation failed.',
        !isDriveProviderPermissionDenied_(error)
      );
    }
  }
  const fileId = String(file.getId());
  if (normalized.sourceDriveFileId && fileId === String(normalized.sourceDriveFileId)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'managed file matches Drive source.', false);
  }
  return {
    file: file,
    created: created,
    managed: true,
    fileId: fileId,
    imageUrl: importPhotoImageUrl_(fileId),
    folderUrl: getDriveFolderUrl_(receipt.targetFolderId),
    parentFolderId: String(receipt.targetFolderId)
  };
}

function driveSourceProviderError_(stage, error) {
  logDrivePhotoImportFailure_(stage, error);
  const permissionDenied = isDriveProviderPermissionDenied_(error);
  return importItemError_(
    permissionDenied ? 'DRIVE_SOURCE_NOT_EDITABLE' : 'DRIVE_SOURCE_CHECK_FAILED',
    permissionDenied ? 'Drive source access was denied.' : 'Drive source check failed.',
    !permissionDenied
  );
}

function getDriveSourceParentForImport_(file, rootFolderId) {
  try {
    const parents = file.getParents();
    const directParents = [];
    while (parents.hasNext()) {
      const parent = parents.next();
      const parentId = String(parent.getId());
      if (!isValidDrivePhotoImportId_(parentId) || parent.isTrashed()) {
        throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'Drive source parent is invalid.', false);
      }
      directParents.push({ folder: parent, folderId: parentId });
    }
    if (directParents.length === 1 && directParents[0].folderId === String(rootFolderId)) {
      return directParents[0];
    }
  } catch (error) {
    if (isImportItemError_(error)) throw error;
    throw driveSourceProviderError_('source-validation', error);
  }
  throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'Drive source parent is invalid.', false);
}

function validateDriveSourceForImport_(sourceDriveFileId) {
  let rootFolderId;
  let file;
  try {
    rootFolderId = getDrivePhotoImportRootId_();
    file = DriveApp.getFileById(String(sourceDriveFileId));
  } catch (error) {
    if (error && error.code === 'DRIVE_IMPORT_ROOT_MISSING') {
      throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'Drive import root is unavailable.', false);
    }
    throw driveSourceProviderError_('source-validation', error);
  }
  let id;
  let name;
  let mimeType;
  let sizeBytes;
  let parent;
  let trashed;
  try {
    id = String(file.getId());
    name = String(file.getName());
    mimeType = String(file.getMimeType());
    sizeBytes = Number(file.getSize());
    trashed = file.isTrashed();
    parent = getDriveSourceParentForImport_(file, rootFolderId);
  } catch (error) {
    if (isImportItemError_(error)) throw error;
    throw driveSourceProviderError_('source-validation', error);
  }
  const classification = classifyDrivePhotoImportFile_({
    name: name,
    type: mimeType,
    size: sizeBytes
  });
  if (trashed
      || mimeType === DRIVE_PHOTO_IMPORT_SHORTCUT_MIME
      || id !== String(sourceDriveFileId)
      || !isValidDrivePhotoImportFileName_(name)
      || !classification.supported
      || !Number.isSafeInteger(sizeBytes)
      || sizeBytes <= 0
      || sizeBytes > DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES) {
    throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'Drive source metadata is invalid.', false);
  }
  return {
    file: file,
    fileId: id,
    name: name,
    kind: classification.kind,
    parentFolder: parent.folder,
    parentFolderId: parent.folderId,
    rootFolderId: rootFolderId
  };
}

function validateUnownedDriveSourceForImport_(sourceDriveFileId) {
  try {
    const associations = getMediaDriveAssociations_();
    const sourceId = String(sourceDriveFileId || '');
    if (associations.managedPhotoIds.has(sourceId)
        || associations.completedSourceIds.has(sourceId)) {
      throw importItemError_(
        'DRIVE_SOURCE_ALREADY_LINKED',
        'Drive source is already managed or completed.',
        false
      );
    }
  } catch (error) {
    if (isImportItemError_(error)) throw error;
    throw driveSourceProviderError_('source-association', error);
  }
  return validateDriveSourceForImport_(sourceDriveFileId);
}

function driveItemDirectParentIds_(item) {
  const ids = [];
  const seen = Object.create(null);
  const parents = item.getParents();
  while (parents.hasNext()) {
    const id = String(parents.next().getId());
    if (!isValidDrivePhotoImportId_(id) || drivePhotoImportHasOwn_(seen, id)) continue;
    seen[id] = true;
    ids.push(id);
  }
  return ids;
}

function moveDriveSourceToOriginal_(source, originalFolder) {
  if (!source || !source.file || !originalFolder) {
    throw importItemError_('DRIVE_SOURCE_MOVE_FAILED', 'Drive source move input is invalid.', true);
  }
  const sourceFile = source.file;
  const sourceFileId = String(source.fileId || '');
  const originalFolderId = String(originalFolder.getId());
  let parentsBefore;
  try {
    parentsBefore = driveItemDirectParentIds_(sourceFile);
  } catch (error) {
    logDrivePhotoImportFailure_('source-move-check', error);
    throw importItemError_(
      'DRIVE_SOURCE_MOVE_VERIFY_FAILED',
      'Drive source parents could not be checked.',
      true
    );
  }
  if (parentsBefore.indexOf(originalFolderId) === -1) {
    try {
      pinOperation_?.recheck();
      sourceFile.moveTo(originalFolder);
    } catch (error) {
      logDrivePhotoImportFailure_('source-move', error);
      throw importItemError_(
        'DRIVE_SOURCE_MOVE_FAILED',
        'Drive source move failed.',
        true
      );
    }
  }
  try {
    if (sourceFile.isTrashed() || String(sourceFile.getId()) !== sourceFileId
        || driveItemDirectParentIds_(sourceFile).indexOf(originalFolderId) === -1) {
      throw new Error('Drive source parent did not change');
    }
  } catch (error) {
    logDrivePhotoImportFailure_('source-move-verify', error);
    throw importItemError_(
      'DRIVE_SOURCE_MOVE_VERIFY_FAILED',
      'Drive source move verification failed.',
      true
    );
  }
  return { moved: parentsBefore.indexOf(originalFolderId) === -1 };
}

function archiveCompletedDriveSourceIfPending_(sourceDriveFileId, mediaStructure) {
  const sourceId = String(sourceDriveFileId || '');
  const rootFolderId = String(mediaStructure && mediaStructure.root || '');
  const originalPhotosId = String(mediaStructure && mediaStructure.originalPhotos || '');
  if (!isValidDrivePhotoImportId_(sourceId)
      || !isValidDrivePhotoImportId_(rootFolderId)
      || !isValidDrivePhotoImportId_(originalPhotosId)) {
    throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'completed Drive source archive input is invalid.', false);
  }
  let file;
  let parentIds;
  try {
    file = DriveApp.getFileById(sourceId);
    if (!file || file.isTrashed() || String(file.getId()) !== sourceId) return { moved: false };
    parentIds = driveItemDirectParentIds_(file);
  } catch (error) {
    if (sanitizeProviderMessage_(importProviderErrorField_(error, 'message')) === 'resource_unavailable') {
      return { moved: false };
    }
    throw driveSourceProviderError_('source-archive-replay', error);
  }
  if (parentIds.length === 1 && parentIds[0] === originalPhotosId) return { moved: false };
  if (parentIds.length !== 1 || parentIds[0] !== rootFolderId) return { moved: false };
  const source = validateDriveSourceForImport_(sourceId);
  return moveDriveSourceToOriginal_(
    source,
    DriveApp.getFolderById(originalPhotosId)
  );
}

function finalizeImportDisplayFile_(driveResult, normalized) {
  if (!driveResult || !driveResult.managed) return driveResult;
  let sharingWasConfirmedDenied = false;
  try {
    let access = driveResult.file.getSharingAccess();
    let hasAnonymousViewAccess = (
      access === DriveApp.Access.ANYONE || access === DriveApp.Access.ANYONE_WITH_LINK
    ) && driveResult.file.getSharingPermission() === DriveApp.Permission.VIEW;
    if (!hasAnonymousViewAccess) {
      pinOperation_?.recheck();
      driveResult.file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      access = driveResult.file.getSharingAccess();
      hasAnonymousViewAccess = (
        access === DriveApp.Access.ANYONE || access === DriveApp.Access.ANYONE_WITH_LINK
      ) && driveResult.file.getSharingPermission() === DriveApp.Permission.VIEW;
    }
    if (!hasAnonymousViewAccess) {
      sharingWasConfirmedDenied = true;
      throw new Error('anonymous view sharing was not applied');
    }
  } catch (error) {
    logDrivePhotoImportFailure_('sharing', error);
    const sharingWasDenied = sharingWasConfirmedDenied || isDriveProviderPermissionDenied_(error);
    throw importItemError_(
      sharingWasDenied ? 'DRIVE_LINK_SHARING_DENIED' : 'DRIVE_LINK_SHARING_FAILED',
      sharingWasDenied
        ? 'managed JPEG sharing denied.' : 'managed JPEG sharing verification failed.',
      !sharingWasDenied
    );
  }

  return driveResult;
}

function renameManagedImportDisplayFile_(driveResult, normalized) {
  if (!driveResult || !driveResult.managed) return driveResult;
  try {
    const finalName = PinData.buildFileNameForSave(
      normalized.title,
      normalized.filename,
      getRenameFileWithTitle_()
    );
    pinOperation_?.recheck();
    driveResult.file.setName(finalName);
  } catch (error) {
    logDrivePhotoImportFailure_('managed-copy-finalize', error);
    throw importItemError_(
      'DRIVE_MANAGED_COPY_FINALIZE_FAILED',
      'managed JPEG finalize failed.',
      !isDriveProviderPermissionDenied_(error)
    );
  }
  return driveResult;
}

function compensateUnpersistedImportDriveFile_(receiptSheet, expected, driveResult) {
  if (!driveResult || !driveResult.created || !driveResult.file) return false;
  try {
    return withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.leaseOwner) !== expected.leaseOwner
          || String(receipt.state) !== IMPORT_RECEIPT_STATES.RESERVED
          || String(receipt.fileId || '')) return false;
      if (String(receipt.targetFolderId) !== expected.targetFolderId
          || String(receipt.tempFileName) !== expected.tempFileName) return false;

      const file = driveResult.file;
      if (String(file.getId()) !== String(driveResult.fileId)
          || String(file.getName()) !== expected.tempFileName
          || !driveResult.managed) return false;
      const parents = file.getParents();
      let belongsToTarget = false;
      while (parents.hasNext()) {
        if (String(parents.next().getId()) === String(driveResult.parentFolderId || expected.targetFolderId)) {
          belongsToTarget = true;
          break;
        }
      }
      if (!belongsToTarget) return false;
      pinOperation_?.recheck();
      file.setTrashed(true);
      return true;
    });
  } catch (error) {
    logDrivePhotoImportFailure_('managed-copy-compensation', error);
    return false;
  }
}

function compensatePersistedImportDriveFile_(receiptSheet, expected, driveResult, errorCode) {
  if (!driveResult || !driveResult.file || !driveResult.managed) return false;
  let owned = false;
  try {
    owned = withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.leaseOwner) !== expected.leaseOwner
          || String(receipt.state) !== IMPORT_RECEIPT_STATES.FILE_SAVED
          || String(receipt.fileId || '') !== String(driveResult.fileId)) return false;
      return true;
    });
  } catch (_error) {
    return false;
  }
  if (!owned) return false;
  try {
    pinOperation_?.recheck();
    driveResult.file.setTrashed(true);
  } catch (error) {
    logDrivePhotoImportFailure_('managed-copy-compensation', error);
    return false;
  }
  try {
    return withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.leaseOwner) !== expected.leaseOwner
          || String(receipt.state) !== IMPORT_RECEIPT_STATES.FILE_SAVED
          || String(receipt.fileId || '') !== String(driveResult.fileId)) return false;
      receipt.state = IMPORT_RECEIPT_STATES.FAILED;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.fileId = '';
      receipt.imageUrl = '';
      receipt.folderUrl = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_ITEM_SAVE_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
      return true;
    });
  } catch (error) {
    logDrivePhotoImportFailure_('managed-copy-compensation-journal', error);
    return false;
  }
}

function persistImportDriveResult_(receiptSheet, expected, driveResult) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportReceiptOwner_(receipt, expected);
    const now = getImportNow_();
    receipt.state = IMPORT_RECEIPT_STATES.FILE_SAVED;
    receipt.fileId = driveResult.fileId;
    receipt.imageUrl = driveResult.imageUrl;
    receipt.folderUrl = driveResult.folderUrl;
    receipt.updatedAt = now.toISOString();
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return receipt;
  });
}

function finalizeImportItem_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportReceiptOwner_(receipt, expected);
    let existingMap = findMapInfoRowByPinId_(mapSheet, expected.pinId);
    if (!existingMap) {
      const row = buildMapInfoRow_(normalized, {
        timestamp: formatMapTimestamp_(getImportNow_()),
        pinId: expected.pinId,
        fileId: receipt.fileId,
        imageUrl: receipt.imageUrl,
        updatedAt: ''
      });
      try {
        appendMapInfoRow_(mapSheet, row);
      } catch (error) {
        logDrivePhotoImportFailure_('map-row', error);
        throw importItemError_('IMPORT_MAP_ROW_FAILED', 'map row append failed.', true);
      }
      existingMap = { rowNumber: mapSheet.getLastRow(), row: row };
    }
    receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return mapInfoRowToPinResult_(existingMap.row, receipt.folderUrl);
  });
}

function markImportReceiptFailed_(receiptSheet, expected, errorCode) {
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.leaseOwner) !== expected.leaseOwner) return;
      receipt.state = IMPORT_RECEIPT_STATES.FAILED;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_ITEM_SAVE_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    // The original safe error remains the response when failure journaling is unavailable.
  }
}

function isImportSourceMoveFailureCode_(errorCode) {
  return errorCode === 'DRIVE_SOURCE_MOVE_FAILED'
    || errorCode === 'DRIVE_SOURCE_MOVE_VERIFY_FAILED'
    || errorCode === 'PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED';
}

function markCompletedImportSourceMoveFailed_(receiptSheet, expected, errorCode) {
  if (!isImportSourceMoveFailureCode_(errorCode)) return;
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.state) !== IMPORT_RECEIPT_STATES.COMPLETED
          || String(receipt.sourceDriveFileId || '') !== expected.sourceDriveFileId) return;
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode);
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    // The completed pin remains authoritative if cleanup journaling is unavailable.
  }
}

function claimImportPinReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner) {
  return withImportReceiptLock_(function() {
    const now = getImportNow_();
    let receipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    const wasCompleted = !!receipt && receipt.state === IMPORT_RECEIPT_STATES.COMPLETED;
    if (receipt) {
      if (String(receipt.jobId) !== normalized.jobId || String(receipt.itemId) !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt ids mismatch.', false);
      }
      if (String(receipt.payloadHash) !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
      }
      if (!receipt.pinId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
      }
      const validStates = [
        IMPORT_RECEIPT_STATES.RESERVED,
        IMPORT_RECEIPT_STATES.FAILED,
        IMPORT_RECEIPT_STATES.COMPLETED
      ];
      if (validStates.indexOf(String(receipt.state)) === -1) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo-less receipt state is invalid.', false);
      }
      assertImportPinReceiptStorage_(receipt);
      const existingMap = findMapInfoRowByPinId_(mapSheet, String(receipt.pinId));
      if (existingMap) {
        assertImportPinMapRow_(existingMap);
        const needsReceiptRepair = !wasCompleted
          || String(receipt.leaseOwner || '') !== ''
          || String(receipt.leaseUntil || '') !== ''
          || String(receipt.lastErrorCode || '') !== '';
        if (needsReceiptRepair) {
          receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
          receipt.leaseOwner = '';
          receipt.leaseUntil = '';
          receipt.updatedAt = now.toISOString();
          receipt.lastErrorCode = '';
          writeImportReceipt_(receiptSheet, receipt);
        }
        return {
          completed: true,
          deduplicated: true,
          receipt: receipt,
          pin: mapInfoRowToPinResult_(existingMap.row, '')
        };
      }
      if (importLeaseIsActive_(receipt, now) && String(receipt.leaseOwner) !== leaseOwner) {
        throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'item is in progress.', true);
      }
    } else {
      receipt = {
        rowNumber: 0,
        idempotencyKey: normalized.idempotencyKeyHash,
        jobId: normalized.jobId,
        itemId: normalized.itemId,
        payloadHash: payloadHash,
        state: IMPORT_RECEIPT_STATES.RESERVED,
        leaseOwner: '',
        leaseUntil: '',
        pinId: normalized.newPinId || Utilities.getUuid(),
        targetFolderId: '', tempFileName: '', fileId: '', imageUrl: '', folderUrl: '',
        createdAt: now.toISOString(), updatedAt: now.toISOString(), lastErrorCode: '',
        sourceDriveFileId: '',
        mediaKind: 'photo', operationMode: 'create-pin', targetPinId: '', cleanupFileId: ''
      };
    }
    receipt.state = IMPORT_RECEIPT_STATES.RESERVED;
    receipt.leaseOwner = leaseOwner;
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.updatedAt = now.toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return { completed: false, deduplicated: wasCompleted, receipt: receipt };
  });
}

function assertImportPinReceiptOwner_(receipt, expected) {
  if (!receipt || !receipt.pinId) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
  }
  if (String(receipt.payloadHash) !== expected.payloadHash) {
    throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
  }
  if (String(receipt.pinId) !== expected.pinId) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin changed.', false);
  }
  assertImportPinReceiptStorage_(receipt);
  if (String(receipt.leaseOwner) !== expected.leaseOwner) {
    throw importItemError_('IMPORT_ITEM_LEASE_LOST', 'lease owner changed.', true);
  }
}

function finalizeImportPinItem_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportPinReceiptOwner_(receipt, expected);
    let existingMap = findMapInfoRowByPinId_(mapSheet, expected.pinId);
    assertImportPinMapRow_(existingMap);
    if (!existingMap) {
      const row = buildMapInfoRow_(normalized, {
        timestamp: formatMapTimestamp_(getImportNow_()),
        pinId: expected.pinId,
        fileId: '', imageUrl: '', updatedAt: ''
      });
      try {
        appendMapInfoRow_(mapSheet, row);
      } catch (_error) {
        throw importItemError_('IMPORT_MAP_ROW_FAILED', 'map row append failed.', true);
      }
      existingMap = { rowNumber: mapSheet.getLastRow(), row: row };
    }
    receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return mapInfoRowToPinResult_(existingMap.row, '');
  });
}

function saveImportPinItem(data) {
  const context = requireActionContext_('map.manage', data);
  return withPinOperation_(context, data, 'map.manage', saveImportPinItemRequest_);
}

function saveImportPinItemRequest_(data, context) {
  let normalized;
  let receiptSheet;
  let expected = null;
  try {
    normalized = normalizeImportPinPayload_(data);
    const payloadHash = hashImportPinPayload_(normalized);
    // As with CSV and GeoJSON imports, preserve extensions after the 21 standard columns.
    receiptSheet = ensureImportReceiptSchemaForSave_(true);
    const mapSheet = openMapInfoSheet_();
    const leaseOwner = Utilities.getUuid();
    if (context.mode !== 'legacy') {
      prepareMemberImport_(context, normalized, findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash), mapSheet);
    }
    const claim = claimImportPinReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner);
    if (claim.completed) {
      return { ok: true, deduplicated: true, pin: claim.pin };
    }
    expected = {
      idempotencyKeyHash: normalized.idempotencyKeyHash,
      payloadHash: payloadHash,
      pinId: String(claim.receipt.pinId),
      leaseOwner: leaseOwner
    };
    const pin = finalizeImportPinItem_(receiptSheet, mapSheet, expected, normalized);
    return { ok: true, deduplicated: claim.deduplicated === true, pin: pin };
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    const code = isImportItemError_(error) ? String(error.code) : 'IMPORT_ITEM_SAVE_FAILED';
    if (receiptSheet && expected && code !== 'IMPORT_ITEM_LEASE_LOST') {
      markImportReceiptFailed_(receiptSheet, expected, code);
    }
    return importItemFailureFromError_(error);
  }
}

function saveImportPhotoItem(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', saveImportPhotoItemRequest_);
}

function saveImportPhotoItemRequest_(data, context) {
  checkMediaRequest_(context, data, false);
  let normalized;
  let receiptSheet;
  let expected = null;
  let unpersistedDriveResult = null;
  let persistedDriveResult = null;
  let sourceMoveCompleted = false;
  let pinLinked = false;
  let finalized = false;
  try {
    normalized = normalizeImportPhotoPayload_(data);
    const preflightReceipt = inspectExistingImportReceiptForSave_(
      normalized.idempotencyKeyHash
    );
    let preflightDriveSource = null;
    if (normalized.sourceDriveFileId
        && (!preflightReceipt || !String(preflightReceipt.fileId || ''))) {
      preflightDriveSource = validateUnownedDriveSourceForImport_(
        normalized.sourceDriveFileId
      );
    }
    receiptSheet = ensureImportReceiptSchemaForSave_();
    let existingReceipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    let mediaStructure;
    try {
      mediaStructure = ensureMediaDriveStructure_();
    } catch (error) {
      const structureCode = error && typeof error.code === 'string'
        ? String(error.code) : 'DRIVE_MEDIA_STRUCTURE_FAILED';
      const knownStructureCodes = {
        DRIVE_MEDIA_STRUCTURE_AMBIGUOUS: true,
        DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT: true,
        DRIVE_MEDIA_STRUCTURE_PARENT_INVALID: true,
        DRIVE_MEDIA_STRUCTURE_FAILED: true
      };
      throw importItemError_(
        knownStructureCodes[structureCode] ? structureCode : 'DRIVE_MEDIA_STRUCTURE_FAILED',
        'media Drive structure is unavailable.',
        structureCode !== 'DRIVE_MEDIA_STRUCTURE_AMBIGUOUS'
          && structureCode !== 'DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT'
      );
    }
    const managedPhotosFolderId = String(mediaStructure.photos || '');
    normalized.targetFolderId = managedPhotosFolderId;
    if (context.mode !== 'legacy' && existingReceipt && existingReceipt.targetFolderId !== managedPhotosFolderId) denyPinAccess_();
    if (existingReceipt && String(existingReceipt.targetFolderId || '')) {
      const receiptTargetFolderId = String(existingReceipt.targetFolderId);
      if (receiptTargetFolderId !== managedPhotosFolderId) {
        const managedTargetPayloadHash = hashImportPayload_(normalized);
        normalized.targetFolderId = receiptTargetFolderId;
        if (String(existingReceipt.payloadHash || '') === managedTargetPayloadHash) {
          normalized.targetFolderId = managedPhotosFolderId;
        }
      }
    }
    if (!normalized.targetFolderId) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'target folder is missing.', false);
    }
    const mapSheet = openMapInfoSheet_();
    let driveSource = preflightDriveSource;
    if (normalized.sourceDriveFileId && !driveSource
        && (!existingReceipt || !String(existingReceipt.fileId || ''))) {
      driveSource = validateUnownedDriveSourceForImport_(normalized.sourceDriveFileId);
    }
    let resumedHash;
    if (context.mode !== 'legacy' && normalized.sourceDriveFileId) {
      const pending = assertDriveSourceAvailableForReceipt_(receiptSheet, mapSheet, normalized, getImportNow_(), true);
      if (pending && existingReceipt) denyPinAccess_();
      if (pending || (existingReceipt && existingReceipt.state !== IMPORT_RECEIPT_STATES.COMPLETED)) {
        existingReceipt = pending || existingReceipt;
        resumedHash = resumeMemberDrivePhoto_(context, normalized, existingReceipt, receiptSheet, mapSheet);
      }
    }
    let payloadHash = memberMediaHash_(context, normalized, resumedHash || hashImportPayload_(normalized), existingReceipt);
    const leaseOwner = Utilities.getUuid();
    prepareMemberImport_(context, normalized, existingReceipt, mapSheet, managedPhotosFolderId);
    const claim = normalized.operationMode === 'attach-existing-pin'
      ? claimImportPhotoAttachReceipt_(
        receiptSheet, mapSheet, normalized, payloadHash, leaseOwner
      )
      : claimImportReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner);
    payloadHash = String(claim.payloadHash || payloadHash);
    if (claim.completed) {
      if (normalized.sourceDriveFileId) {
        const archiveResult = archiveCompletedDriveSourceIfPending_(
          normalized.sourceDriveFileId,
          mediaStructure
        );
        sourceMoveCompleted = archiveResult.moved === true;
      }
      return { ok: true, deduplicated: true, pin: claim.pin };
    }
    if (normalized.sourceDriveFileId && !driveSource
        && !String(claim.receipt.fileId || '')) {
      driveSource = validateUnownedDriveSourceForImport_(normalized.sourceDriveFileId);
    }
    expected = {
      idempotencyKeyHash: normalized.idempotencyKeyHash,
      payloadHash: payloadHash,
      pinId: String(claim.receipt.pinId),
      leaseOwner: leaseOwner,
      targetFolderId: normalized.targetFolderId,
      tempFileName: String(claim.receipt.tempFileName || ''),
      sourceDriveFileId: normalized.sourceDriveFileId
    };
    const driveResult = resolveImportDriveFile_(claim.receipt, normalized);
    unpersistedDriveResult = driveResult;
    finalizeImportDisplayFile_(driveResult, normalized);
    const receipt = persistImportDriveResult_(receiptSheet, expected, driveResult);
    unpersistedDriveResult = null;
    persistedDriveResult = driveResult;
    renameManagedImportDisplayFile_(driveResult, normalized);
    expected.pinId = String(receipt.pinId);
    if (normalized.operationMode === 'attach-existing-pin') {
      assertPhotoAttachTargetReady_(receiptSheet, mapSheet, expected, normalized);
    }
    let pin;
    pin = normalized.operationMode === 'attach-existing-pin'
      ? finalizeImportPhotoAttach_(receiptSheet, mapSheet, expected, normalized)
      : finalizeImportItem_(receiptSheet, mapSheet, expected, normalized);
    pinLinked = true;
    if (normalized.sourceDriveFileId) {
      if (driveSource) {
        moveDriveSourceToOriginal_(
          driveSource,
          DriveApp.getFolderById(String(mediaStructure.originalPhotos))
        );
        sourceMoveCompleted = true;
      } else {
        const archiveResult = archiveCompletedDriveSourceIfPending_(
          normalized.sourceDriveFileId,
          mediaStructure
        );
        sourceMoveCompleted = archiveResult.moved === true;
      }
    }
    finalized = true;
    return { ok: true, deduplicated: false, pin: pin };
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    let mappedError = error;
    let code = isImportItemError_(mappedError)
      ? String(mappedError.code) : 'IMPORT_ITEM_SAVE_FAILED';
    if (normalized && normalized.operationMode === 'attach-existing-pin') {
      if (code === 'DRIVE_MANAGED_COPY_CREATE_FAILED') {
        mappedError = importItemError_(
          'PIN_PHOTO_ATTACH_FILE_CREATE_FAILED',
          'photo attach managed file creation failed.',
          !!(error && error.retryable)
        );
      } else if (code === 'DRIVE_SOURCE_MOVE_FAILED'
          || code === 'DRIVE_SOURCE_MOVE_VERIFY_FAILED') {
        mappedError = importItemError_(
          'PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED',
          'photo attach source move failed.',
          true
        );
      }
      code = isImportItemError_(mappedError)
        ? String(mappedError.code) : 'IMPORT_ITEM_SAVE_FAILED';
    }
    if (receiptSheet && expected && pinLinked && isImportSourceMoveFailureCode_(code)) {
      markCompletedImportSourceMoveFailed_(receiptSheet, expected, code);
    }
    if (receiptSheet && expected && unpersistedDriveResult) {
      compensateUnpersistedImportDriveFile_(receiptSheet, expected, unpersistedDriveResult);
    }
    const preMoveCompensationCodes = {
      DRIVE_SOURCE_MOVE_FAILED: true,
      DRIVE_SOURCE_MOVE_VERIFY_FAILED: true,
      PIN_PHOTO_ATTACH_TARGET_NOT_FOUND: true,
      PIN_PHOTO_ATTACH_ALREADY_HAS_PHOTO: true,
      PIN_PHOTO_ATTACH_CONFLICT: true,
      PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED: true
    };
    if (receiptSheet && expected && persistedDriveResult && !sourceMoveCompleted && !pinLinked
        && preMoveCompensationCodes[code]) {
      compensatePersistedImportDriveFile_(
        receiptSheet,
        expected,
        persistedDriveResult,
        code
      );
    }
    if (receiptSheet && expected && !finalized && code !== 'IMPORT_ITEM_LEASE_LOST') {
      markImportReceiptFailed_(receiptSheet, expected, code);
    }
    return importItemFailureFromError_(mappedError);
  }
}
