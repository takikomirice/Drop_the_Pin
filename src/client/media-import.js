    const PhotoImportFileTypeCore = (function() {
      const MIME_KINDS = {
        'image/jpeg': 'jpeg',
        'image/jpg': 'jpeg',
        'image/png': 'png',
        'image/webp': 'webp',
        'image/heic': 'heic',
        'image/heif': 'heic'
      };
      const EXTENSION_KINDS = {
        jpg: 'jpeg', jpeg: 'jpeg', png: 'png', webp: 'webp', heic: 'heic', heif: 'heic'
      };
      const DENIED_EXTENSIONS = {
        svg: true, gif: true, bmp: true, tif: true, tiff: true, pdf: true
      };
      const DEFAULT_MIME_BY_EXTENSION = {
        jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', webp: 'image/webp',
        heic: 'image/heic', heif: 'image/heif'
      };
      const DEFAULT_EXTENSION_BY_KIND = {
        jpeg: 'jpg', png: 'png', webp: 'webp', heic: 'heic'
      };

      function extensionOf(name) {
        const match = String(name || '').trim().match(/\.([^.\s]+)$/);
        return match ? match[1].toLowerCase() : '';
      }

      function unsupported(reason) {
        return {
          supported: false,
          kind: '',
          normalizedMimeType: '',
          extension: '',
          reason: reason || 'unsupported'
        };
      }

      function classify(value) {
        let name = '';
        let type = '';
        try {
          name = value && typeof value.name === 'string' ? value.name : '';
          type = value && typeof value.type === 'string' ? value.type.trim().toLowerCase() : '';
        } catch (_error) {
          return unsupported('invalid-file');
        }
        const extension = extensionOf(name);
        const mimeKind = MIME_KINDS[type] || '';
        const extensionKind = EXTENSION_KINDS[extension] || '';
        const genericMime = !type
          || type === 'application/octet-stream'
          || type === 'binary/octet-stream';
        const explicitlyDenied = !!DENIED_EXTENSIONS[extension]
          || type === 'image/svg+xml'
          || type === 'image/gif'
          || type === 'image/bmp'
          || type === 'image/tiff'
          || type === 'application/pdf'
          || /^video\//.test(type);
        if (explicitlyDenied || (type && !mimeKind && !genericMime)) return unsupported('unsupported');
        if (extension && !extensionKind && !mimeKind) return unsupported('unsupported');
        if (mimeKind && extensionKind && mimeKind !== extensionKind) return unsupported('mismatch');
        const kind = mimeKind || extensionKind;
        if (!kind) return unsupported('unsupported');
        const normalizedExtension = extensionKind
          ? (extension === 'jpeg' ? 'jpg' : extension)
          : DEFAULT_EXTENSION_BY_KIND[kind];
        const normalizedMimeType = mimeKind
          ? (type === 'image/jpg' ? 'image/jpeg' : type)
          : DEFAULT_MIME_BY_EXTENSION[extension];
        return {
          supported: true,
          kind: kind,
          normalizedMimeType: normalizedMimeType,
          extension: normalizedExtension
        };
      }

      return { classify: classify };
    })();

    const DRIVE_PHOTO_IMPORT_DIAGNOSTIC_STAGES = Object.freeze([
      'response_not_object', 'response_not_ok', 'file_not_object',
      'expected_id_invalid', 'response_id_missing', 'response_id_mismatch',
      'filename_invalid', 'mime_missing', 'image_type_unsupported',
      'base64_missing', 'base64_read_failed', 'base64_not_string',
      'base64_format_invalid', 'base64_decode_failed', 'base64_decode_type_invalid',
      'decoded_size_empty', 'decoded_size_too_large',
      'file_constructor_failed', 'file_result_invalid'
    ]);

    function isSafeDrivePhotoImportDiagnosticStage(value) {
      return typeof value === 'string'
        && DRIVE_PHOTO_IMPORT_DIAGNOSTIC_STAGES.indexOf(value) !== -1;
    }

    const MediaImportShell = (function() {
      const MEDIA_KINDS = ['photo', 'audio'];
      const SOURCE_KINDS = ['local', 'drive'];
      const OPERATION_MODES = ['create-pin', 'attach-existing-pin', 'replace-existing-audio'];

      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function defaultCreateId(prefix) {
        let random = '';
        try {
          if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
            random = crypto.randomUUID();
          }
        } catch (_error) {
          random = '';
        }
        if (!random) random = Date.now().toString(36) + '-' + Math.random().toString(36).slice(2);
        return String(prefix || 'media') + '-' + random;
      }

      function create(options) {
        const config = options || {};
        const createId = typeof config.createId === 'function' ? config.createId : defaultCreateId;
        let current = null;
        let hooks = null;

        function snapshot() {
          if (!current) return null;
          return Object.freeze(Object.assign({}, current));
        }

        function begin(input) {
          const value = input || {};
          const mediaKind = String(value.mediaKind || '');
          const sourceKind = String(value.sourceKind || '');
          const operationMode = String(value.operationMode || '');
          const selectionLimit = Number(value.selectionLimit);
          if (MEDIA_KINDS.indexOf(mediaKind) === -1) {
            throw errorWithCode('MEDIA_IMPORT_KIND_INVALID', 'Media kind is invalid.');
          }
          if (SOURCE_KINDS.indexOf(sourceKind) === -1) {
            throw errorWithCode('MEDIA_IMPORT_SOURCE_INVALID', 'Source kind is invalid.');
          }
          if (OPERATION_MODES.indexOf(operationMode) === -1) {
            throw errorWithCode('MEDIA_IMPORT_MODE_INVALID', 'Operation mode is invalid.');
          }
          if (!Number.isInteger(selectionLimit) || selectionLimit < 1 || selectionLimit > 20) {
            throw errorWithCode('MEDIA_IMPORT_SELECTION_INVALID', 'Selection limit is invalid.');
          }
          const jobId = String(value.jobId || createId('media-job'));
          const itemId = String(value.itemId || createId('media-item'));
          if (!jobId || !itemId || /[\x00-\x20:]/.test(jobId) || /[\x00-\x20:]/.test(itemId)) {
            throw errorWithCode('MEDIA_IMPORT_ID_INVALID', 'Operation identity is invalid.');
          }
          const existingPinOperation = operationMode !== 'create-pin';
          const targetPinId = existingPinOperation ? String(value.targetPinId || '') : '';
          const expectedUpdatedAt = existingPinOperation
            ? String(value.expectedUpdatedAt == null ? '' : value.expectedUpdatedAt) : '';
          if (existingPinOperation && (!targetPinId || targetPinId.length > 200
              || /[\x00-\x20]/.test(targetPinId)
              || expectedUpdatedAt.length > 64
              || /[\x00-\x1f\x7f]/.test(expectedUpdatedAt))) {
            throw errorWithCode('MEDIA_IMPORT_TARGET_INVALID', 'Existing pin target is invalid.');
          }
          current = {
            mediaKind: mediaKind,
            sourceKind: sourceKind,
            operationMode: operationMode,
            selectionLimit: selectionLimit,
            returnOverlayId: String(value.returnOverlayId || ''),
            targetPinId: targetPinId,
            expectedUpdatedAt: expectedUpdatedAt,
            jobId: jobId,
            itemId: itemId,
            idempotencyKey: jobId + ':' + itemId,
            sourceDriveFileId: String(value.sourceDriveFileId || ''),
            status: 'active'
          };
          hooks = {
            onCancel: typeof value.onCancel === 'function' ? value.onCancel : null,
            onRetry: typeof value.onRetry === 'function' ? value.onRetry : null
          };
          return snapshot();
        }

        function cancel(reason) {
          if (!current || current.status !== 'active') return false;
          const active = snapshot();
          current.status = 'cancelled';
          if (hooks && hooks.onCancel) hooks.onCancel(active, String(reason || 'cancelled'));
          return true;
        }

        function retry() {
          if (!current) {
            return Promise.reject(errorWithCode('MEDIA_IMPORT_OPERATION_REQUIRED', 'No import operation exists.'));
          }
          current.status = 'active';
          const active = snapshot();
          return Promise.resolve(hooks && hooks.onRetry ? hooks.onRetry(active) : null)
            .then(function() { return snapshot(); });
        }

        function complete() {
          if (!current || current.status === 'completed') return false;
          current.status = 'completed';
          return true;
        }

        function setSourceDriveFileId(fileId) {
          if (!current || current.sourceKind !== 'drive' || current.status !== 'active') {
            throw errorWithCode('MEDIA_IMPORT_OPERATION_REQUIRED', 'Active Drive operation is required.');
          }
          current.sourceDriveFileId = String(fileId || '');
          return snapshot();
        }

        function release() {
          current = null;
          hooks = null;
        }

        return {
          begin: begin,
          cancel: cancel,
          retry: retry,
          complete: complete,
          release: release,
          getOperation: snapshot,
          setSourceDriveFileId: setSourceDriveFileId
        };
      }

      const defaultShell = create();
      return {
        create: create,
        begin: function(options) { return defaultShell.begin(options); },
        cancel: function(reason) { return defaultShell.cancel(reason); },
        retry: function() { return defaultShell.retry(); },
        complete: function() { return defaultShell.complete(); },
        release: function() { return defaultShell.release(); },
        getOperation: function() { return defaultShell.getOperation(); }
      };
    })();
