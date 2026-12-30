// ============================================================
// Folder navigation
// ============================================================

function getFolderContents_(folderId) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const imageMimeTypes = ['image/jpeg', 'image/png', 'image/gif', 'image/webp'];
    const folders = [];
    const subFolders = folder.getFolders();
    while (subFolders.hasNext()) {
      const current = subFolders.next();
      folders.push({
        id: current.getId(),
        name: current.getName(),
        type: 'folder',
        url: getDriveFolderUrl_(current.getId())
      });
    }
    folders.sort(function(a, b) { return a.name.localeCompare(b.name, 'ja'); });

    const images = [];
    const files = folder.getFiles();
    while (files.hasNext()) {
      const currentFile = files.next();
      if (imageMimeTypes.indexOf(currentFile.getMimeType()) === -1) continue;
      images.push({
        id: currentFile.getId(),
        name: currentFile.getName(),
        type: 'image',
        url: currentFile.getUrl()
      });
    }
    images.sort(function(a, b) { return a.name.localeCompare(b.name, 'ja'); });

    return {
      items: folders.concat(images),
      folderId: folderId,
      folderName: folder.getName(),
      folderUrl: getDriveFolderUrl_(folderId)
    };
  } catch (error) {
    return { items: [], errorCode: 'DRIVE_IMPORT_FOLDER_READ_FAILED', error: translate_('import.drive.list') };
  }
}

function navigateToFolder(payload) {
  const context = requireActionContext_('settings', payload);
  if (context.mode !== 'legacy') {
    const root = getMediaDriveRootId_();
    const visited = new Set();
    let id = payload.folderId;
    try {
      while (id !== root) {
        if (!isValidDrivePhotoImportId_(id) || visited.has(id)) denyPinAccess_();
        visited.add(id);
        const folder = DriveApp.getFolderById(id);
        const parents = mediaDriveDirectParentIds_(folder);
        if (!mediaDriveIsActive_(folder) || parents.length !== 1) denyPinAccess_();
        id = parents[0];
      }
    } catch (_) { denyPinAccess_(); }
  }
  return getFolderContents_(payload.folderId);
}

function getRootFolderContents(payload) {
  assertEditToken_(payload);
  const folderId = getRootFolderId_();
  if (!folderId) {
    return { items: [], errorCode: 'DRIVE_FOLDER_MISSING', error: translate_('server.error.DRIVE_FOLDER_MISSING') };
  }
  return getFolderContents_(folderId);
}

// ============================================================
// Drive photo import source (Phase 9-1)
// ============================================================

const DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES = 15 * 1024 * 1024;
const DRIVE_PHOTO_IMPORT_MAX_FOLDER_ENTRIES = 500;
const DRIVE_PHOTO_IMPORT_ID_PATTERN = /^[A-Za-z0-9_-]{10,200}$/;
const DRIVE_PHOTO_IMPORT_DANGEROUS_IDS = {
  '__proto__': true,
  'constructor': true,
  'prototype': true
};
const DRIVE_PHOTO_IMPORT_SHORTCUT_MIME = 'application/vnd.google-apps.shortcut';
const DRIVE_PHOTO_IMPORT_UNSAFE_DISPLAY_NAME_PATTERN = /[\x00-\x1f\x7f-\x9f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]/;

const DRIVE_PHOTO_IMPORT_ERROR_MESSAGES = {
  DRIVE_IMPORT_ACCESS_DENIED: 'import.drive.access',
  DRIVE_IMPORT_ROOT_MISSING: 'import.drive.root',
  DRIVE_IMPORT_FOLDER_ID_INVALID: 'import.drive.folder',
  DRIVE_IMPORT_FOLDER_READ_FAILED: 'import.drive.list',
  DRIVE_IMPORT_FOLDER_OUTSIDE_ROOT: 'import.drive.outside',
  DRIVE_IMPORT_FOLDER_TOO_LARGE: 'import.drive.overflow',
  DRIVE_IMPORT_FILE_ID_INVALID: 'import.drive.photo',
  DRIVE_IMPORT_FILE_NOT_FOUND: 'import.drive.openPhoto',
  DRIVE_IMPORT_FILE_OUTSIDE_ROOT: 'import.drive.outsidePhoto',
  DRIVE_IMPORT_FILE_TYPE_UNSUPPORTED: 'import.drive.format',
  DRIVE_IMPORT_FILE_TOO_LARGE: 'import.drive.size',
  DRIVE_IMPORT_FILE_READ_FAILED: 'import.drive.read'
};

function drivePhotoImportHasOwn_(value, key) {
  return !!value && Object.prototype.hasOwnProperty.call(value, key);
}

function drivePhotoImportFailure_(code) {
  const safeCode = drivePhotoImportHasOwn_(DRIVE_PHOTO_IMPORT_ERROR_MESSAGES, code)
    ? code : 'DRIVE_IMPORT_FILE_READ_FAILED';
  return {
    ok: false,
    errorCode: safeCode,
    error: translate_(DRIVE_PHOTO_IMPORT_ERROR_MESSAGES[safeCode])
  };
}

function drivePhotoImportError_(code) {
  const error = new Error(code);
  error.code = code;
  return error;
}

function drivePhotoImportFailureFromError_(error, fallbackCode) {
  let code = fallbackCode;
  try {
    if (error
        && drivePhotoImportHasOwn_(error, 'code')
        && typeof error.code === 'string'
        && drivePhotoImportHasOwn_(DRIVE_PHOTO_IMPORT_ERROR_MESSAGES, error.code)) {
      code = error.code;
    }
  } catch (_error) {
    code = fallbackCode;
  }
  return drivePhotoImportFailure_(code);
}

function isValidDrivePhotoImportId_(value) {
  if (typeof value !== 'string') return false;
  if (!DRIVE_PHOTO_IMPORT_ID_PATTERN.test(value)) return false;
  return !drivePhotoImportHasOwn_(DRIVE_PHOTO_IMPORT_DANGEROUS_IDS, value);
}

function getDrivePhotoImportRootId_() {
  const rootFolderId = getRootFolderId_();
  if (!isValidDrivePhotoImportId_(rootFolderId)) {
    throw drivePhotoImportError_('DRIVE_IMPORT_ROOT_MISSING');
  }
  return rootFolderId;
}

function drivePhotoImportExtensionOf_(name) {
  const match = String(name || '').trim().match(/\.([^.\s]+)$/);
  return match ? match[1].toLowerCase() : '';
}

function classifyDrivePhotoImportFile_(value) {
  const mimeKinds = {
    'image/jpeg': 'jpeg',
    'image/jpg': 'jpeg',
    'image/png': 'png',
    'image/webp': 'webp',
    'image/heic': 'heic',
    'image/heif': 'heic'
  };
  const extensionKinds = {
    jpg: 'jpeg', jpeg: 'jpeg', png: 'png', webp: 'webp', heic: 'heic', heif: 'heic'
  };
  const deniedExtensions = {
    svg: true, gif: true, bmp: true, tif: true, tiff: true, pdf: true
  };
  const name = value && typeof value.name === 'string' ? value.name : '';
  const type = value && typeof value.type === 'string' ? value.type.trim().toLowerCase() : '';
  const extension = drivePhotoImportExtensionOf_(name);
  const mimeKind = mimeKinds[type] || '';
  const extensionKind = extensionKinds[extension] || '';
  const genericMime = !type || type === 'application/octet-stream' || type === 'binary/octet-stream';
  const explicitlyDenied = !!deniedExtensions[extension]
    || type === 'image/svg+xml'
    || type === 'image/gif'
    || type === 'image/bmp'
    || type === 'image/tiff'
    || type === 'application/pdf'
    || /^video\//.test(type);
  if (explicitlyDenied || (type && !mimeKind && !genericMime)) {
    return { supported: false, kind: '', normalizedMimeType: '', extension: '' };
  }
  if (extension && !extensionKind && !mimeKind) {
    return { supported: false, kind: '', normalizedMimeType: '', extension: '' };
  }
  if (mimeKind && extensionKind && mimeKind !== extensionKind) {
    return { supported: false, kind: '', normalizedMimeType: '', extension: '' };
  }
  const kind = mimeKind || extensionKind;
  if (!kind) return { supported: false, kind: '', normalizedMimeType: '', extension: '' };
  const normalizedMimeType = mimeKind
    ? (type === 'image/jpg' ? 'image/jpeg' : type)
    : (kind === 'jpeg' ? 'image/jpeg' : 'image/' + extension);
  return {
    supported: true,
    kind: kind,
    normalizedMimeType: normalizedMimeType,
    extension: extension === 'jpeg' ? 'jpg' : extension
  };
}

function isValidDrivePhotoImportFileName_(value) {
  return typeof value === 'string'
    && value.length > 0
    && value.length <= 255
    && !DRIVE_PHOTO_IMPORT_UNSAFE_DISPLAY_NAME_PATTERN.test(value)
    && !/[\\/]/.test(value);
}

function drivePhotoImportSort_(values) {
  values.sort(function(a, b) {
    const left = a.name.toLocaleLowerCase();
    const right = b.name.toLocaleLowerCase();
    if (left < right) return -1;
    if (left > right) return 1;
    return a.id < b.id ? -1 : (a.id > b.id ? 1 : 0);
  });
  return values;
}

function drivePhotoImportModifiedAt_(file) {
  try {
    const value = file.getLastUpdated();
    const date = value instanceof Date ? value : new Date(value);
    return Number.isFinite(date.getTime()) ? date.toISOString() : '';
  } catch (_error) {
    return '';
  }
}

function listDrivePhotoImportFolder(payload) {
  try {
    try {
      assertEditToken_(payload);
    } catch (_error) {
      throw drivePhotoImportError_('DRIVE_IMPORT_ACCESS_DENIED');
    }
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
      throw drivePhotoImportError_('DRIVE_IMPORT_FOLDER_ID_INVALID');
    }
    let inheritedFolderId = false;
    try {
      inheritedFolderId = !drivePhotoImportHasOwn_(payload, 'folderId') && 'folderId' in payload;
    } catch (_error) {
      inheritedFolderId = true;
    }
    if (inheritedFolderId) throw drivePhotoImportError_('DRIVE_IMPORT_FOLDER_ID_INVALID');
    if (drivePhotoImportHasOwn_(payload, 'folderId') && payload.folderId !== '') {
      if (!isValidDrivePhotoImportId_(payload.folderId)) {
        throw drivePhotoImportError_('DRIVE_IMPORT_FOLDER_ID_INVALID');
      }
      throw drivePhotoImportError_('DRIVE_IMPORT_FOLDER_OUTSIDE_ROOT');
    }
    const inbox = listDriveMediaInbox({
      __editToken: payload.__editToken,
      mediaKind: 'photo'
    });
    if (!inbox || inbox.ok !== true) {
      const mediaCode = inbox && String(inbox.errorCode || '');
      const mappedCode = mediaCode === 'DRIVE_MEDIA_ACCESS_DENIED'
        ? 'DRIVE_IMPORT_ACCESS_DENIED'
        : (mediaCode === 'DRIVE_MEDIA_ROOT_MISSING'
          ? 'DRIVE_IMPORT_ROOT_MISSING'
          : (mediaCode === 'DRIVE_MEDIA_INBOX_TOO_LARGE'
            ? 'DRIVE_IMPORT_FOLDER_TOO_LARGE' : 'DRIVE_IMPORT_FOLDER_READ_FAILED'));
      throw drivePhotoImportError_(mappedCode);
    }
    const photos = Array.isArray(inbox.items) ? inbox.items.map(function(item) {
      return Object.assign({}, item, { imported: false });
    }) : [];
    return {
      ok: true,
      folder: { id: '', name: 'Import inbox', isRoot: true },
      parent: null,
      folders: [],
      photos: photos,
      ignoredUnsupportedFileCount: 0,
      counts: { folders: 0, photos: photos.length }
    };
  } catch (error) {
    return drivePhotoImportFailureFromError_(error, 'DRIVE_IMPORT_FOLDER_READ_FAILED');
  }
}

function readDrivePhotoImportFile(payload) {
  try {
    assertEditToken_(payload);
  } catch (_error) {
    return drivePhotoImportFailureFromError_(
      drivePhotoImportError_('DRIVE_IMPORT_ACCESS_DENIED'),
      'DRIVE_IMPORT_FILE_READ_FAILED'
    );
  }
  return readDriveMediaImportFile_(payload, 'photo');
}
