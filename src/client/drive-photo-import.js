    const DrivePhotoImportSourceCore = (function(fileTypeCore, importJobCore) {
      const DRIVE_PHOTO_IMPORT_MAX_ITEMS = importJobCore.MAX_ITEMS;
      const DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES = 15 * 1024 * 1024;
      const DRIVE_PHOTO_IMPORT_MAX_TOTAL_BYTES = 100 * 1024 * 1024;
      const DRIVE_PHOTO_IMPORT_MAX_FOLDER_ENTRIES = 500;
      const ID_PATTERN = /^[A-Za-z0-9_-]{10,200}$/;
      const DANGEROUS_IDS = ['__proto__', 'constructor', 'prototype'];
      const ISO_DATE_TIME_PATTERN = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?(?:Z|[+-]\d{2}:\d{2})$/;
      const DESCRIPTOR_FIELDS = ['id', 'name', 'mimeType', 'sizeBytes', 'modifiedAt', 'kind'];
      const UNSAFE_DISPLAY_NAME_PATTERN = /[\x00-\x1f\x7f-\x9f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]/;

      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function responseInvalid(stage) {
        const error = errorWithCode(
          'DRIVE_IMPORT_RESPONSE_INVALID', 'Drive photo response is invalid.'
        );
        if (isSafeDrivePhotoImportDiagnosticStage(stage)) error.diagnosticStage = stage;
        return error;
      }

      function hasOwn(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function isRecord(value) {
        return !!value && typeof value === 'object' && !Array.isArray(value);
      }

      function isDenseArray(value) {
        if (!Array.isArray(value)) return false;
        for (let index = 0; index < value.length; index += 1) {
          if (!hasOwn(value, index)) return false;
        }
        return true;
      }

      function snapshotOwnFields(value, fields, errorCode, message) {
        if (!isRecord(value)) throw errorWithCode(errorCode, message);
        const snapshot = {};
        try {
          for (let index = 0; index < fields.length; index += 1) {
            const field = fields[index];
            if (!hasOwn(value, field)) throw errorWithCode(errorCode, message);
            snapshot[field] = value[field];
          }
        } catch (_error) {
          throw errorWithCode(errorCode, message);
        }
        return snapshot;
      }

      function isValidId(value) {
        return typeof value === 'string'
          && ID_PATTERN.test(value)
          && DANGEROUS_IDS.indexOf(value) === -1;
      }

      function normalizeDisplayName(value, allowPathSeparators, errorCode) {
        if (typeof value !== 'string'
            || !value
            || value.length > 255
            || UNSAFE_DISPLAY_NAME_PATTERN.test(value)
            || (!allowPathSeparators && /[\\/]/.test(value))) {
          throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        }
        return value;
      }

      function validateDescriptor(value, errorCode, includeImported) {
        const snapshot = snapshotOwnFields(
          value,
          includeImported ? DESCRIPTOR_FIELDS.concat(['imported']) : DESCRIPTOR_FIELDS,
          errorCode,
          'Drive photo metadata is invalid.'
        );
        if (!isValidId(snapshot.id)) throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        const name = normalizeDisplayName(snapshot.name, false, errorCode);
        if (typeof snapshot.mimeType !== 'string') {
          throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        }
        if (snapshot.mimeType !== snapshot.mimeType.trim().toLowerCase()) {
          throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        }
        const classification = fileTypeCore.classify({
          name: name, type: snapshot.mimeType, size: snapshot.sizeBytes
        });
        if (!classification.supported
            || typeof snapshot.kind !== 'string'
            || snapshot.kind !== classification.kind) {
          throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        }
        if (!Number.isSafeInteger(snapshot.sizeBytes)
            || snapshot.sizeBytes <= 0
            || snapshot.sizeBytes > DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES) {
          throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        }
        if (typeof snapshot.modifiedAt !== 'string'
            || !ISO_DATE_TIME_PATTERN.test(snapshot.modifiedAt)) {
          throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        }
        const timestamp = Date.parse(snapshot.modifiedAt);
        if (!Number.isFinite(timestamp)) {
          throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        }
        if (includeImported && typeof snapshot.imported !== 'boolean') {
          throw errorWithCode(errorCode, 'Drive photo metadata is invalid.');
        }
        const descriptor = {
          id: snapshot.id,
          name: name,
          mimeType: classification.normalizedMimeType,
          sizeBytes: snapshot.sizeBytes,
          modifiedAt: new Date(timestamp).toISOString(),
          kind: classification.kind
        };
        if (includeImported) descriptor.imported = snapshot.imported;
        return Object.freeze(descriptor);
      }

      function validateFileDescriptor(value) {
        return validateDescriptor(value, 'DRIVE_IMPORT_SELECTION_INVALID', true);
      }

      function validateSelection(values) {
        if (!isDenseArray(values)) {
          throw errorWithCode('DRIVE_IMPORT_SELECTION_INVALID', 'Drive photo selection is invalid.');
        }
        if (values.length === 0) {
          throw errorWithCode('DRIVE_IMPORT_SELECTION_EMPTY', 'Select at least one Drive photo.');
        }
        if (values.length > DRIVE_PHOTO_IMPORT_MAX_ITEMS) {
          throw errorWithCode('DRIVE_IMPORT_SELECTION_LIMIT_EXCEEDED', 'Select at most 20 Drive photos.');
        }
        const seen = Object.create(null);
        let totalBytes = 0;
        const result = values.map(function(value) {
          const descriptor = validateFileDescriptor(value);
          if (descriptor.imported) {
            throw errorWithCode('DRIVE_IMPORT_SELECTION_INVALID', 'Imported Drive photo cannot be selected.');
          }
          if (hasOwn(seen, descriptor.id)) {
            throw errorWithCode('DRIVE_IMPORT_SELECTION_DUPLICATE', 'Drive photo selection contains a duplicate.');
          }
          seen[descriptor.id] = true;
          totalBytes += descriptor.sizeBytes;
          if (!Number.isSafeInteger(totalBytes) || totalBytes > DRIVE_PHOTO_IMPORT_MAX_TOTAL_BYTES) {
            throw errorWithCode('DRIVE_IMPORT_SELECTION_TOO_LARGE', 'Drive photo selection is too large.');
          }
          return descriptor;
        });
        return Object.freeze(result);
      }

      function validateFolderResponse(response) {
        const code = 'DRIVE_IMPORT_RESPONSE_INVALID';
        const snapshot = snapshotOwnFields(
          response,
          ['ok', 'folder', 'parent', 'folders', 'photos', 'ignoredUnsupportedFileCount', 'counts'],
          code,
          'Drive folder response is invalid.'
        );
        if (snapshot.ok !== true
            || !isRecord(snapshot.folder)
            || snapshot.parent !== null
            || !Array.isArray(snapshot.folders) || snapshot.folders.length !== 0
            || !isDenseArray(snapshot.photos)
            || !isRecord(snapshot.counts)) {
          throw errorWithCode(code, 'Drive folder response is invalid.');
        }
        const folderSnapshot = snapshotOwnFields(
          snapshot.folder, ['id', 'name', 'isRoot'], code, 'Drive folder response is invalid.'
        );
        if (folderSnapshot.isRoot !== true
            || (folderSnapshot.id !== '' && !isValidId(folderSnapshot.id))) {
          throw errorWithCode(code, 'Drive folder response is invalid.');
        }
        const folder = Object.freeze({
          id: folderSnapshot.id,
          name: normalizeDisplayName(folderSnapshot.name, true, code),
          isRoot: folderSnapshot.isRoot
        });
        const countsSnapshot = snapshotOwnFields(
          snapshot.counts, ['folders', 'photos'], code, 'Drive folder response is invalid.'
        );
        try {
          if (!Number.isSafeInteger(snapshot.ignoredUnsupportedFileCount)
              || snapshot.ignoredUnsupportedFileCount < 0
              || snapshot.photos.length + snapshot.ignoredUnsupportedFileCount > DRIVE_PHOTO_IMPORT_MAX_FOLDER_ENTRIES
              || countsSnapshot.folders !== 0
              || countsSnapshot.photos !== snapshot.photos.length) {
            throw errorWithCode(code, 'Drive folder response is invalid.');
          }
        } catch (_error) {
          throw errorWithCode(code, 'Drive folder response is invalid.');
        }
        let photos;
        try {
          photos = snapshot.photos.map(function(value) { return validateDescriptor(value, code, true); });
        } catch (_error) {
          throw errorWithCode(code, 'Drive folder response is invalid.');
        }
        const seenIds = Object.create(null);
        seenIds[folder.id] = true;
        photos.forEach(function(photo) {
          if (hasOwn(seenIds, photo.id)) throw errorWithCode(code, 'Drive folder response is invalid.');
          seenIds[photo.id] = true;
        });
        return Object.freeze({
          ok: true,
          folder: folder,
          parent: null,
          folders: Object.freeze([]),
          photos: Object.freeze(photos),
          ignoredUnsupportedFileCount: snapshot.ignoredUnsupportedFileCount,
          counts: Object.freeze({ folders: 0, photos: photos.length })
        });
      }

      function hasValidBase64Format(value) {
        if (typeof value !== 'string' || !value || value.length % 4 !== 0) return false;
        let padding = 0;
        if (value.endsWith('==')) {
          padding = 2;
        } else if (value.endsWith('=')) {
          padding = 1;
        }
        const contentLength = value.length - padding;
        if ((padding === 2 && contentLength % 4 !== 2)
            || (padding === 1 && contentLength % 4 !== 3)) return false;
        for (let index = 0; index < contentLength; index += 1) {
          const code = value.charCodeAt(index);
          if (!((code >= 65 && code <= 90)
              || (code >= 97 && code <= 122)
              || (code >= 48 && code <= 57)
              || code === 43
              || code === 47)) return false;
        }
        return true;
      }

      function validateFileResponse(response, expectedDescriptor) {
        const code = 'DRIVE_IMPORT_RESPONSE_INVALID';
        const message = 'Drive photo response is invalid.';
        if (!isRecord(response)) throw responseInvalid('response_not_object');
        let responseOk = false;
        try {
          responseOk = hasOwn(response, 'ok') && response.ok === true;
        } catch (_error) {
          throw responseInvalid('response_not_ok');
        }
        if (!responseOk) throw responseInvalid('response_not_ok');
        let responseFile = null;
        try {
          responseFile = hasOwn(response, 'file') ? response.file : null;
        } catch (_error) {
          throw responseInvalid('file_not_object');
        }
        if (!isRecord(responseFile)) throw responseInvalid('file_not_object');
        const responseSnapshot = { file: responseFile };
        let expected;
        try {
          expected = snapshotOwnFields(expectedDescriptor, ['id'], code, message);
        } catch (_error) {
          throw responseInvalid('expected_id_invalid');
        }
        if (!isValidId(expected.id)) throw responseInvalid('expected_id_invalid');
        let hasId = false;
        let hasName = false;
        let hasMimeType = false;
        try {
          hasId = hasOwn(responseSnapshot.file, 'id');
          hasName = hasOwn(responseSnapshot.file, 'name');
          hasMimeType = hasOwn(responseSnapshot.file, 'mimeType');
        } catch (_error) {
          throw responseInvalid('response_id_missing');
        }
        if (!hasId) throw responseInvalid('response_id_missing');
        if (!hasName) throw responseInvalid('filename_invalid');
        if (!hasMimeType) throw responseInvalid('mime_missing');
        let metadata;
        try {
          metadata = snapshotOwnFields(
            responseSnapshot.file, ['id', 'name', 'mimeType'], code, message
          );
        } catch (_error) {
          throw responseInvalid('response_id_missing');
        }
        if (metadata.id !== expected.id) throw responseInvalid('response_id_mismatch');
        let name;
        try {
          name = normalizeDisplayName(metadata.name, false, code);
        } catch (_error) {
          throw responseInvalid('filename_invalid');
        }
        if (typeof metadata.mimeType !== 'string') throw responseInvalid('mime_missing');
        const classification = fileTypeCore.classify({ name: name, type: metadata.mimeType });
        if (!classification.supported) throw responseInvalid('image_type_unsupported');
        let hasBase64 = false;
        try {
          hasBase64 = hasOwn(responseSnapshot.file, 'base64');
        } catch (_error) {
          throw responseInvalid('base64_missing');
        }
        if (!hasBase64) throw responseInvalid('base64_missing');
        let base64;
        try {
          base64 = responseSnapshot.file.base64;
        } catch (_error) {
          throw responseInvalid('base64_read_failed');
        }
        if (typeof base64 !== 'string' || !base64) throw responseInvalid('base64_not_string');
        if (!hasValidBase64Format(base64)) throw responseInvalid('base64_format_invalid');
        let modifiedAt = '';
        try {
          if (hasOwn(responseSnapshot.file, 'modifiedAt')) {
            const value = responseSnapshot.file.modifiedAt;
            modifiedAt = typeof value === 'string' ? value : '';
          }
        } catch (_error) {
          modifiedAt = '';
        }
        const file = Object.freeze({
          id: expected.id,
          name: name,
          mimeType: classification.normalizedMimeType,
          modifiedAt: modifiedAt,
          kind: classification.kind,
          base64: base64
        });
        return Object.freeze({ ok: true, file: file });
      }

      function materializeFile(response, environment) {
        if (!isRecord(response) || !isRecord(response.file)) {
          throw responseInvalid('file_not_object');
        }
        const validated = response;
        const env = environment || {};
        if (typeof env.atob !== 'function'
            || typeof env.Uint8Array !== 'function'
            || typeof env.File !== 'function') {
          throw errorWithCode('DRIVE_IMPORT_FILE_API_UNAVAILABLE', 'Browser File API is unavailable.');
        }
        let binary = '';
        let bytes = null;
        let file = null;
        try {
          try {
            binary = env.atob(validated.file.base64);
          } catch (_error) {
            throw responseInvalid('base64_decode_failed');
          }
          if (typeof binary !== 'string') throw responseInvalid('base64_decode_type_invalid');
          const sizeBytes = binary.length;
          if (sizeBytes <= 0) throw responseInvalid('decoded_size_empty');
          if (sizeBytes > DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES) {
            throw responseInvalid('decoded_size_too_large');
          }
          bytes = new env.Uint8Array(sizeBytes);
          for (let index = 0; index < sizeBytes; index += 1) {
            const byte = binary.charCodeAt(index);
            if (!Number.isInteger(byte) || byte < 0 || byte > 255) {
              throw responseInvalid('base64_decode_type_invalid');
            }
            bytes[index] = byte;
          }
          const lastModified = Date.parse(validated.file.modifiedAt) || Date.now();
          try {
            file = new env.File([bytes], validated.file.name, {
              type: validated.file.mimeType,
              lastModified: lastModified
            });
          } catch (_error) {
            throw responseInvalid('file_constructor_failed');
          }
          let resultName = '';
          let resultType = '';
          let resultSize = -1;
          let hasContentApi = false;
          try {
            if (!isRecord(file)) throw responseInvalid('file_result_invalid');
            resultName = normalizeDisplayName(file.name, false, 'DRIVE_IMPORT_RESPONSE_INVALID');
            resultType = typeof file.type === 'string' ? file.type : '';
            resultSize = file.size;
            hasContentApi = typeof file.arrayBuffer === 'function'
              || typeof file.stream === 'function'
              || typeof file.slice === 'function';
          } catch (_error) {
            throw responseInvalid('file_result_invalid');
          }
          const resultClassification = fileTypeCore.classify({
            name: resultName, type: resultType
          });
          if (!Number.isSafeInteger(resultSize)
              || resultSize <= 0
              || resultSize > DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES
              || resultSize !== sizeBytes
              || !hasContentApi
              || !resultClassification.supported) {
            throw responseInvalid('file_result_invalid');
          }
          return file;
        } finally {
          binary = '';
          bytes = null;
        }
      }

      return {
        MAX_ITEMS: DRIVE_PHOTO_IMPORT_MAX_ITEMS,
        MAX_FILE_BYTES: DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES,
        MAX_TOTAL_BYTES: DRIVE_PHOTO_IMPORT_MAX_TOTAL_BYTES,
        MAX_FOLDER_ENTRIES: DRIVE_PHOTO_IMPORT_MAX_FOLDER_ENTRIES,
        validateFolderResponse: validateFolderResponse,
        validateFileDescriptor: validateFileDescriptor,
        validateSelection: validateSelection,
        validateFileResponse: validateFileResponse,
        materializeFile: materializeFile
      };
    })(PhotoImportFileTypeCore, ImportJobCore);

    const DrivePhotoImportLoader = (function() {
      const SAFE_MESSAGES = {
        DRIVE_IMPORT_ACCESS_DENIED: 'import.drive.access',
        DRIVE_IMPORT_ROOT_MISSING: 'import.drive.root',
        DRIVE_IMPORT_FOLDER_ID_INVALID: 'import.drive.folder',
        DRIVE_IMPORT_FOLDER_NOT_FOUND: 'import.drive.open',
        DRIVE_IMPORT_FOLDER_READ_FAILED: 'import.drive.list',
        DRIVE_IMPORT_FOLDER_OUTSIDE_ROOT: 'import.drive.outside',
        DRIVE_IMPORT_FOLDER_TOO_LARGE: 'import.drive.overflow',
        DRIVE_IMPORT_FILE_ID_INVALID: 'import.drive.photo',
        DRIVE_IMPORT_FILE_NOT_FOUND: 'import.drive.openPhoto',
        DRIVE_IMPORT_FILE_OUTSIDE_ROOT: 'import.drive.outsidePhoto',
        DRIVE_IMPORT_FILE_TYPE_UNSUPPORTED: 'import.drive.format',
        DRIVE_IMPORT_FILE_TOO_LARGE: 'import.drive.size',
        DRIVE_IMPORT_FILE_READ_FAILED: 'import.drive.read',
        DRIVE_IMPORT_RESPONSE_INVALID: 'import.drive.read',
        DRIVE_IMPORT_FILE_API_UNAVAILABLE: 'import.drive.convert',
        DRIVE_IMPORT_SELECTION_EMPTY: 'import.drive.required',
        DRIVE_IMPORT_SELECTION_LIMIT_EXCEEDED: 'import.drive.limit',
        DRIVE_IMPORT_SELECTION_DUPLICATE: 'import.drive.duplicate',
        DRIVE_IMPORT_SELECTION_TOO_LARGE: 'import.drive.total',
        DRIVE_IMPORT_SELECTION_INVALID: 'import.drive.selection',
        DRIVE_IMPORT_ALREADY_RUNNING: 'import.drive.loading',
        DRIVE_IMPORT_CANCELLED: 'import.drive.cancelled',
        DRIVE_IMPORT_RELEASED: 'import.drive.start'
      };

      function hasOwn(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function safeError(code, diagnosticStage) {
        const safeCode = hasOwn(SAFE_MESSAGES, code) ? code : 'DRIVE_IMPORT_FILE_READ_FAILED';
        const error = new Error(DtpI18n.t(SAFE_MESSAGES[safeCode]));
        error.code = safeCode;
        if (safeCode === 'DRIVE_IMPORT_RESPONSE_INVALID'
            && isSafeDrivePhotoImportDiagnosticStage(diagnosticStage)) {
          error.diagnosticStage = diagnosticStage;
        }
        return error;
      }

      function safeErrorFrom(value, fallbackCode) {
        try {
          const code = value && hasOwn(value, 'code') && typeof value.code === 'string' ? value.code
            : value && hasOwn(value, 'errorCode') && typeof value.errorCode === 'string' ? value.errorCode
              : fallbackCode;
          const diagnosticStage = value && hasOwn(value, 'diagnosticStage')
            && typeof value.diagnosticStage === 'string' ? value.diagnosticStage : '';
          return safeError(code, diagnosticStage);
        } catch (_error) {
          return safeError(fallbackCode);
        }
      }

      function create(options) {
        const config = options || {};
        if (typeof config.callGAS !== 'function'
            || typeof config.withEditToken !== 'function'
            || !config.sourceCore
            || typeof config.sourceCore.validateSelection !== 'function'
            || typeof config.sourceCore.validateFileResponse !== 'function'
            || typeof config.sourceCore.materializeFile !== 'function') {
          throw safeError('DRIVE_IMPORT_SELECTION_INVALID');
        }
        const callGAS = config.callGAS;
        const withEditToken = config.withEditToken;
        const sourceCore = config.sourceCore;
        const environment = config.environment || {};
        const onProgress = typeof config.onProgress === 'function' ? config.onProgress : null;
        let activeRun = null;
        let generation = 0;
        let released = false;

        function notify(run, eventType, index) {
          if (!onProgress) return;
          const hasIndex = Number.isInteger(index) && index >= 0 && index < run.descriptors.length;
          const snapshot = Object.freeze({
            eventType: eventType,
            total: run.total,
            completed: run.completed,
            currentIndex: hasIndex ? index : null,
            currentName: hasIndex ? run.descriptors[index].name : ''
          });
          try {
            const result = onProgress(snapshot);
            if (result && typeof result.catch === 'function') result.catch(function() {});
          } catch (_error) {
            // Progress observers are isolated from source loading.
          }
        }

        function isCurrent(run) {
          return !released
            && !run.cancelled
            && activeRun === run
            && run.token === generation;
        }

        function notifyTerminal(run, eventType, index) {
          if (run.terminalNotified) return;
          run.terminalNotified = true;
          notify(run, eventType, index);
        }

        async function start(descriptors) {
          if (released) throw safeError('DRIVE_IMPORT_RELEASED');
          if (activeRun) throw safeError('DRIVE_IMPORT_ALREADY_RUNNING');
          let selection;
          try {
            selection = sourceCore.validateSelection(descriptors);
          } catch (error) {
            throw safeErrorFrom(error, 'DRIVE_IMPORT_SELECTION_INVALID');
          }
          const run = {
            token: ++generation,
            descriptors: selection.slice(),
            total: selection.length,
            completed: 0,
            files: [],
            cancelled: false,
            terminalNotified: false
          };
          selection = null;
          descriptors = null;
          activeRun = run;
          notify(run, 'start', null);
          let currentIndex = null;
          try {
            for (let index = 0; index < run.descriptors.length; index += 1) {
              currentIndex = index;
              if (!isCurrent(run)) throw safeError('DRIVE_IMPORT_CANCELLED');
              const expected = run.descriptors[index];
              notify(run, 'item-start', index);
              let payload = null;
              let response = null;
              let validated = null;
              let file = null;
              try {
                try {
                  payload = withEditToken({ fileId: expected.id });
                } catch (_error) {
                  throw safeError('DRIVE_IMPORT_ACCESS_DENIED');
                }
                response = await callGAS('readDrivePhotoImportFile', payload);
                payload = null;
                if (!isCurrent(run)) throw safeError('DRIVE_IMPORT_CANCELLED');
                if (!response || response.ok !== true) {
                  throw safeErrorFrom(response, 'DRIVE_IMPORT_FILE_READ_FAILED');
                }
                try {
                  validated = sourceCore.validateFileResponse(response, expected);
                } catch (error) {
                  throw safeErrorFrom(error, 'DRIVE_IMPORT_RESPONSE_INVALID');
                }
                response = null;
                if (!isCurrent(run)) throw safeError('DRIVE_IMPORT_CANCELLED');
                try {
                  file = sourceCore.materializeFile(validated, environment);
                } catch (error) {
                  throw safeErrorFrom(error, 'DRIVE_IMPORT_RESPONSE_INVALID');
                }
                validated = null;
                if (!isCurrent(run)) {
                  file = null;
                  throw safeError('DRIVE_IMPORT_CANCELLED');
                }
                run.files.push(file);
                file = null;
                run.completed += 1;
                notify(run, 'item-complete', index);
              } finally {
                payload = null;
                response = null;
                validated = null;
                file = null;
              }
            }
            if (!isCurrent(run)) throw safeError('DRIVE_IMPORT_CANCELLED');
            const result = run.files.slice();
            run.files.length = 0;
            notifyTerminal(run, 'complete', null);
            return result;
          } catch (error) {
            run.files.length = 0;
            if (run.cancelled || released || activeRun !== run || run.token !== generation) {
              notifyTerminal(run, 'cancelled', currentIndex);
              throw safeError('DRIVE_IMPORT_CANCELLED');
            }
            notifyTerminal(run, 'failed', currentIndex);
            throw safeErrorFrom(error, 'DRIVE_IMPORT_FILE_READ_FAILED');
          } finally {
            run.files.length = 0;
            run.descriptors.length = 0;
            if (activeRun === run) activeRun = null;
          }
        }

        function cancel() {
          const run = activeRun;
          if (!run || run.cancelled) return;
          run.cancelled = true;
          generation += 1;
          run.files.length = 0;
        }

        function isRunning() {
          return !!activeRun;
        }

        function release() {
          if (released) return;
          released = true;
          cancel();
          generation += 1;
        }

        return Object.freeze({
          start: start,
          cancel: cancel,
          isRunning: isRunning,
          release: release
        });
      }

      return { create: create };
    })();

    function createActionIconElement(documentApi, iconName, extraClass) {
      const namespace = 'http://www.w3.org/2000/svg';
      const createSvgElement = typeof documentApi.createElementNS === 'function'
        ? function(tagName) { return documentApi.createElementNS(namespace, tagName); }
        : function(tagName) { return documentApi.createElement(tagName); };
      const paths = {
        folder: 'M3 7h7l2 2h9v10H3V7Z',
        'chevron-right': 'm9 18 6-6-6-6',
        close: 'M6 6l12 12M18 6 6 18',
        add: 'M12 5v14M5 12h14',
        'more-vertical': 'M12 5h.01M12 12h.01M12 19h.01',
        chronological: 'M3 4v5h5M4.6 15.5A8 8 0 1 0 6 6M12 8v4l3 2',
        undo: 'm9 7-5 5 5 5M5 12h8a6 6 0 0 1 6 6',
        settings: 'M12 15.5a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7ZM19 12l2-1-2-3-2 .2-1.2-1.5.5-2.1L13 3l-1 2-1.8.3L8 4 5 6l.8 2-1 1.5L3 10v4l2 .5.8 1.5L5 18l3 2 2.2-1.3L12 19l1 2 3.3-1 .5-2.1L19 16l2-1-2-3Z',
        delete: 'M4 7h16M9 7V4h6v3M7 7l1 14h8l1-14M10 11v6M14 11v6'
      };
      const svg = createSvgElement('svg');
      svg.setAttribute('class', ['action-icon', 'dynamic-action-icon', String(extraClass || '').trim()].filter(Boolean).join(' '));
      svg.setAttribute('viewBox', '0 0 24 24');
      svg.setAttribute('fill', 'none');
      svg.setAttribute('stroke', 'currentColor');
      svg.setAttribute('stroke-width', '2');
      svg.setAttribute('stroke-linecap', 'round');
      svg.setAttribute('stroke-linejoin', 'round');
      svg.setAttribute('aria-hidden', 'true');
      svg.setAttribute('focusable', 'false');
      const path = createSvgElement('path');
      path.setAttribute('d', paths[iconName] || paths.folder);
      svg.appendChild(path);
      return svg;
    }

    const DrivePhotoImportUI = (function() {
      const SAFE_MESSAGES = Object.freeze({
        DRIVE_IMPORT_ACCESS_DENIED: 'import.drive.access',
        DRIVE_IMPORT_ROOT_MISSING: 'import.drive.root',
        DRIVE_IMPORT_FOLDER_ID_INVALID: 'import.drive.folder',
        DRIVE_IMPORT_FOLDER_NOT_FOUND: 'import.drive.open',
        DRIVE_IMPORT_FOLDER_READ_FAILED: 'import.drive.list',
        DRIVE_IMPORT_FOLDER_OUTSIDE_ROOT: 'import.drive.outside',
        DRIVE_IMPORT_FOLDER_TOO_LARGE: 'import.drive.overflow',
        DRIVE_IMPORT_FILE_ID_INVALID: 'import.drive.photo',
        DRIVE_IMPORT_FILE_NOT_FOUND: 'import.drive.openPhoto',
        DRIVE_IMPORT_FILE_OUTSIDE_ROOT: 'import.drive.outsidePhoto',
        DRIVE_IMPORT_FILE_TYPE_UNSUPPORTED: 'import.drive.format',
        DRIVE_IMPORT_FILE_TOO_LARGE: 'import.drive.size',
        DRIVE_IMPORT_FILE_READ_FAILED: 'import.drive.read',
        DRIVE_IMPORT_RESPONSE_INVALID: 'import.drive.response',
        DRIVE_IMPORT_FILE_API_UNAVAILABLE: 'import.drive.convert',
        DRIVE_IMPORT_SELECTION_EMPTY: 'import.drive.required',
        DRIVE_IMPORT_SELECTION_LIMIT_EXCEEDED: 'import.drive.limit',
        DRIVE_IMPORT_SELECTION_DUPLICATE: 'import.drive.duplicate',
        DRIVE_IMPORT_SELECTION_TOO_LARGE: 'import.drive.total',
        DRIVE_IMPORT_SELECTION_INVALID: 'import.drive.selection',
        DRIVE_IMPORT_ALREADY_RUNNING: 'import.drive.loading',
        DRIVE_IMPORT_CANCELLED: 'import.drive.cancelled',
        DRIVE_IMPORT_RELEASED: 'import.drive.start',
        DRIVE_IMPORT_TARGET_FOLDER_REQUIRED: 'import.drive.destination'
      });

      function own(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function safeCode(value, fallback) {
        try {
          const code = value && own(value, 'code') && typeof value.code === 'string' ? value.code
            : value && own(value, 'errorCode') && typeof value.errorCode === 'string' ? value.errorCode
              : fallback;
          return own(SAFE_MESSAGES, code) ? code : fallback;
        } catch (_error) {
          return fallback;
        }
      }

      function safeDiagnosticStage(value) {
        try {
          const stage = value && own(value, 'diagnosticStage')
            && typeof value.diagnosticStage === 'string' ? value.diagnosticStage : '';
          return isSafeDrivePhotoImportDiagnosticStage(stage) ? stage : '';
        } catch (_error) {
          return '';
        }
      }

      const PROGRESS_EVENT_TYPES = Object.freeze([
        'start', 'item-start', 'item-complete', 'complete', 'failed', 'cancelled'
      ]);

      function create(options) {
        const config = options || {};
        const sourceState = config.state;
        const documentApi = config.documentApi;
        const sourceCore = config.sourceCore;
        const loaderApi = config.loaderApi;
        if (!sourceState || !documentApi || typeof config.callGAS !== 'function'
            || typeof config.withEditToken !== 'function' || !sourceCore || !loaderApi) {
          throw new Error(DtpI18n.t(SAFE_MESSAGES.DRIVE_IMPORT_SELECTION_INVALID));
        }
        const canStart = typeof config.canStart === 'function' ? config.canStart : function() { return false; };
        const getDefaults = typeof config.getDefaults === 'function' ? config.getDefaults : function() { return {}; };
        const getSelectionLimit = typeof config.getSelectionLimit === 'function'
          ? config.getSelectionLimit : function() { return 20; };
        const onFilesReady = typeof config.onFilesReady === 'function'
          ? config.onFilesReady : function() { return Promise.resolve(); };
        const onSingleFileReady = typeof config.onSingleFileReady === 'function'
          ? config.onSingleFileReady : null;
        const openPicker = typeof config.openPicker === 'function' ? config.openPicker : function() {};
        const closePicker = typeof config.closePicker === 'function' ? config.closePicker : function() {};
        const returnToPhotoSource = typeof config.returnToPhotoSource === 'function'
          ? config.returnToPhotoSource : function() {};
        const onBusy = typeof config.onBusy === 'function' ? config.onBusy : function() {};
        let activeSession = null;

        function element(id) { return documentApi.getElementById(id); }

        function resetFields(open) {
          sourceState.open = !!open;
          sourceState.folderLoading = false;
          sourceState.rootFolderId = '';
          sourceState.rootFolderName = '';
          sourceState.photos = [];
          sourceState.ignoredUnsupportedFileCount = 0;
          sourceState.hideImported = false;
          sourceState.selectedIds = [];
          sourceState.selectedById = Object.create(null);
          sourceState.loader = null;
          sourceState.fileLoading = false;
          sourceState.progress = null;
          sourceState.handingOff = false;
          sourceState.errorCode = '';
          sourceState.errorDiagnosticStage = '';
          sourceState.statusMessage = '';
        }

        resetFields(false);

        function sameSession(session) { return !!session && activeSession === session; }
        function currentSession(session) { return sameSession(session) && sourceState.open; }

        function selectedDescriptors() {
          return sourceState.photos.filter(function(photo) {
            return own(sourceState.selectedById, photo.id);
          });
        }

        function visiblePhotos() {
          return sourceState.hideImported
            ? sourceState.photos.filter(function(photo) { return !photo.imported; })
            : sourceState.photos.slice();
        }

        function selectableVisiblePhotos() {
          return visiblePhotos().filter(function(photo) { return !photo.imported; });
        }

        function selectedBytes() {
          return selectedDescriptors().reduce(function(total, photo) { return total + photo.sizeBytes; }, 0);
        }

        function formatBytes(value) {
          const bytes = Number(value || 0);
          if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(bytes ? 1 : 0) + 'KB';
          return (bytes / (1024 * 1024)).toFixed(1) + 'MB';
        }

        function setError(code, diagnosticStage) {
          sourceState.errorCode = own(SAFE_MESSAGES, code) ? code : 'DRIVE_IMPORT_RESPONSE_INVALID';
          sourceState.errorDiagnosticStage = sourceState.errorCode === 'DRIVE_IMPORT_RESPONSE_INVALID'
            && isSafeDrivePhotoImportDiagnosticStage(diagnosticStage) ? diagnosticStage : '';
        }

        function clearError() {
          sourceState.errorCode = '';
          sourceState.errorDiagnosticStage = '';
        }

        function renderPhotos(disabled) {
          const list = element('drive-photo-import-photo-list');
          const children = visiblePhotos().map(function(photo) {
            const row = documentApi.createElement('label');
            row.className = 'folder-item';
            const checkbox = documentApi.createElement('input');
            checkbox.type = 'checkbox';
            checkbox.checked = own(sourceState.selectedById, photo.id);
            checkbox.disabled = disabled || photo.imported;
            checkbox.setAttribute('aria-label', DtpI18n.t('import.drive.choose', { name: photo.name }));
            checkbox.addEventListener('change', function() { toggle(photo.id, checkbox.checked); });
            const name = documentApi.createElement('span');
            name.textContent = photo.name;
            const badge = photo.imported ? documentApi.createElement('span') : null;
            if (badge) {
              row.setAttribute('aria-disabled', 'true');
              badge.className = 'drive-photo-import-badge';
              badge.textContent = DtpI18n.t('import.drive.imported');
            }
            const meta = documentApi.createElement('span');
            meta.className = 'muted';
            meta.textContent = photo.kind.toUpperCase() + ' / ' + formatBytes(photo.sizeBytes)
              + ' / ' + new Date(photo.modifiedAt).toLocaleString(DtpI18n.language);
            row.appendChild(checkbox);
            row.appendChild(name);
            if (badge) row.appendChild(badge);
            row.appendChild(meta);
            return row;
          });
          list.replaceChildren.apply(list, children);
        }

        function focusPhotoCheckbox(id) {
          const index = visiblePhotos().findIndex(function(photo) { return photo.id === id; });
          if (index < 0) return;
          try {
            const row = element('drive-photo-import-photo-list').children[index];
            const checkbox = row && row.children && row.children[0];
            if (checkbox && typeof checkbox.focus === 'function') checkbox.focus();
          } catch (_focusError) {}
        }

        function projectProgress(value, selection) {
          try {
            if (!value || typeof value !== 'object' || Array.isArray(value)) return null;
            const fields = ['eventType', 'total', 'completed', 'currentIndex', 'currentName'];
            if (fields.some(function(field) { return !own(value, field); })) return null;
            const eventType = value.eventType;
            const total = value.total;
            const completed = value.completed;
            const currentIndex = value.currentIndex;
            const currentName = value.currentName;
            if (typeof eventType !== 'string' || PROGRESS_EVENT_TYPES.indexOf(eventType) === -1
                || !Number.isSafeInteger(total) || total !== selection.length
                || !Number.isSafeInteger(completed) || completed < 0 || completed > total
                || typeof currentName !== 'string') return null;
            if (currentIndex === null) {
              if (currentName !== '') return null;
            } else if (!Number.isSafeInteger(currentIndex)
                || currentIndex < 0 || currentIndex >= total
                || currentName !== selection[currentIndex].name) {
              return null;
            }
            return Object.freeze({
              eventType: eventType,
              total: total,
              completed: completed,
              currentIndex: currentIndex,
              currentName: currentName
            });
          } catch (_error) {
            return null;
          }
        }

        function render(languageChange) {
          const disabled = !!(sourceState.folderLoading || sourceState.fileLoading
            || sourceState.handingOff);
          const selected = selectedDescriptors();
          const virtualInbox = sourceState.rootFolderId === '' && sourceState.rootFolderName === 'Import inbox';
          element('drive-photo-import-source-name').textContent = !sourceState.rootFolderName || virtualInbox
            ? DtpI18n.t('edit.importInbox') : sourceState.rootFolderName;
          renderPhotos(disabled);
          const visible = visiblePhotos();
          const importedCount = sourceState.photos.filter(function(photo) { return photo.imported; }).length;
          const hideImported = element('drive-photo-import-hide-imported');
          hideImported.checked = !!sourceState.hideImported;
          hideImported.disabled = disabled || !sourceState.rootFolderName;
          const empty = element('drive-photo-import-photo-empty');
          empty.hidden = !sourceState.rootFolderName || visible.length > 0;
          empty.textContent = sourceState.hideImported
            ? DtpI18n.t('import.drive.emptyNew')
            : DtpI18n.t('import.drive.empty');
          element('drive-photo-import-photo-count').textContent = DtpI18n.t('import.drive.count', { total: sourceState.photos.length, imported: importedCount });
          element('drive-photo-import-unsupported-count').textContent = sourceState.ignoredUnsupportedFileCount
            ? DtpI18n.t('import.drive.skipped', { count: sourceState.ignoredUnsupportedFileCount }) : '';
          element('drive-photo-import-selection-count').textContent = DtpI18n.t('import.drive.selected', { count: selected.length });
          element('drive-photo-import-selection-size').textContent = DtpI18n.t('import.drive.bytes', { size: formatBytes(selectedBytes()) });
          const limitCodes = [
            'DRIVE_IMPORT_SELECTION_LIMIT_EXCEEDED',
            'DRIVE_IMPORT_FILE_TOO_LARGE',
            'DRIVE_IMPORT_SELECTION_TOO_LARGE'
          ];
          element('drive-photo-import-limit-status').textContent = limitCodes.indexOf(sourceState.errorCode) !== -1
            ? DtpI18n.t(SAFE_MESSAGES[sourceState.errorCode]) : '';
          element('drive-photo-import-select-all').disabled = disabled || selectableVisiblePhotos().length === 0;
          element('drive-photo-import-clear-selection').disabled = disabled || selected.length === 0;
          const confirm = element('drive-photo-import-confirm');
          confirm.disabled = disabled || selected.length === 0;
          confirm.textContent = selected.length
            ? DtpI18n.t('import.drive.load', { count: selected.length }) : DtpI18n.t('import.drive.select');
          confirm.title = selected.length ? '' : DtpI18n.t('import.drive.minimum');
          const status = sourceState.fileLoading
            ? DtpI18n.t('import.drive.busy')
            : (sourceState.folderLoading ? DtpI18n.t('import.drive.checking') : sourceState.statusMessage && DtpI18n.t(sourceState.statusMessage, { count: sourceState.deselectedCount }));
          element('drive-photo-import-status').textContent = status || '';
          const progress = element('drive-photo-import-progress');
          const snapshot = sourceState.progress;
          progress.max = snapshot ? snapshot.total : 0;
          progress.value = snapshot ? snapshot.completed : 0;
          progress.style.display = sourceState.fileLoading ? '' : 'none';
          element('drive-photo-import-progress-current').textContent = snapshot
            ? DtpI18n.t('import.drive.progress', { done: snapshot.completed, total: snapshot.total })
              + (snapshot.currentName ? '\n' + DtpI18n.t('import.drive.current', { name: snapshot.currentName }) : '') : '';
          const error = element('drive-photo-import-error');
          error.textContent = sourceState.errorCode
            ? DtpI18n.t(SAFE_MESSAGES[sourceState.errorCode])
              + (sourceState.errorDiagnosticStage
                ? '\n' + DtpI18n.t('import.drive.diagnostic', { code: sourceState.errorDiagnosticStage }) : '')
            : '';
          error.style.display = sourceState.errorCode ? 'block' : 'none';
          if (!languageChange) { try { onBusy(); } catch (_error) {} }
        }

        function clearSelection(options) {
          const forced = !!(options && options.force === true);
          if (!forced && (!sourceState.open || sourceState.folderLoading
              || sourceState.fileLoading || sourceState.handingOff)) {
            render();
            return false;
          }
          sourceState.selectedIds = [];
          sourceState.selectedById = Object.create(null);
          clearError();
          if (!(options && options.silent)) sourceState.statusMessage = 'import.drive.cleared';
          render();
          return true;
        }

        function commitSelection(descriptors) {
          const map = Object.create(null);
          descriptors.forEach(function(photo) { map[photo.id] = true; });
          sourceState.selectedIds = descriptors.map(function(photo) { return photo.id; });
          sourceState.selectedById = map;
          clearError();
          sourceState.statusMessage = '';
          render();
        }

        function validateSelectionForMode(descriptors) {
          const validated = sourceCore.validateSelection(descriptors);
          const limit = Number(getSelectionLimit());
          if (!Number.isSafeInteger(limit) || limit < 1 || validated.length > limit) {
            const error = new Error(DtpI18n.t(SAFE_MESSAGES.DRIVE_IMPORT_SELECTION_INVALID));
            error.code = 'DRIVE_IMPORT_SELECTION_INVALID';
            throw error;
          }
          return validated;
        }

        function toggle(id, checked) {
          if (!sourceState.open || sourceState.folderLoading || sourceState.fileLoading
              || sourceState.handingOff) {
            render();
            return false;
          }
          const photo = sourceState.photos.find(function(candidate) { return candidate.id === id; });
          if (!photo || photo.imported) {
            setError('DRIVE_IMPORT_SELECTION_INVALID');
            render();
            return false;
          }
          const candidateMap = Object.create(null);
          selectedDescriptors().forEach(function(photo) { candidateMap[photo.id] = true; });
          if (checked) candidateMap[id] = true;
          else delete candidateMap[id];
          const candidate = sourceState.photos.filter(function(photo) { return own(candidateMap, photo.id); });
          if (!candidate.length) {
            clearSelection({ silent: true });
            focusPhotoCheckbox(id);
            return true;
          }
          try {
            commitSelection(validateSelectionForMode(candidate));
            focusPhotoCheckbox(id);
            return true;
          } catch (error) {
            setError(safeCode(error, 'DRIVE_IMPORT_SELECTION_INVALID'));
            render();
            focusPhotoCheckbox(id);
            return false;
          }
        }

        function changeImportedFilter() {
          if (!sourceState.open || sourceState.folderLoading
              || sourceState.fileLoading || sourceState.handingOff) {
            render();
            return false;
          }
          const hide = !!element('drive-photo-import-hide-imported').checked;
          let deselected = 0;
          if (hide) {
            sourceState.photos.forEach(function(photo) {
              if (photo.imported && own(sourceState.selectedById, photo.id)) {
                delete sourceState.selectedById[photo.id];
                deselected += 1;
              }
            });
            sourceState.selectedIds = sourceState.photos
              .filter(function(photo) { return own(sourceState.selectedById, photo.id); })
              .map(function(photo) { return photo.id; });
          }
          sourceState.hideImported = hide;
          clearError();
          sourceState.deselectedCount = deselected;
          sourceState.statusMessage = deselected
            ? 'import.drive.deselected' : '';
          render();
          return true;
        }

        function selectAll() {
          if (!sourceState.open || sourceState.folderLoading || sourceState.fileLoading
              || sourceState.handingOff) return false;
          try {
            commitSelection(validateSelectionForMode(selectableVisiblePhotos()));
            return true;
          } catch (error) {
            setError(safeCode(error, 'DRIVE_IMPORT_SELECTION_INVALID'));
            render();
            return false;
          }
        }

        function loadInbox(session) {
          if (!currentSession(session)) return Promise.resolve(false);
          sourceState.folderLoading = true;
          clearError();
          render();
          let payload = null;
          try {
            payload = config.withEditToken({ folderId: '' });
          } catch (_error) {
            sourceState.folderLoading = false;
            setError('DRIVE_IMPORT_ACCESS_DENIED');
            render();
            try { element('drive-photo-import-error').focus(); } catch (_focusError) {}
            return Promise.resolve(false);
          }
          return Promise.resolve().then(function() {
            return config.callGAS('listDrivePhotoImportFolder', payload);
          }).then(function(response) {
            payload = null;
            if (!currentSession(session)) return false;
            if (!response || response.ok !== true) {
              const error = new Error('Drive folder request failed.');
              error.code = safeCode(response, 'DRIVE_IMPORT_RESPONSE_INVALID');
              throw error;
            }
            const validated = sourceCore.validateFolderResponse(response);
            if (!currentSession(session)) return false;
            sourceState.rootFolderId = validated.folder.id;
            sourceState.rootFolderName = validated.folder.name;
            sourceState.photos = validated.photos.slice();
            sourceState.ignoredUnsupportedFileCount = validated.ignoredUnsupportedFileCount;
            clearError();
            return true;
          }).catch(function(error) {
            if (!currentSession(session)) return false;
            setError(safeCode(error, 'DRIVE_IMPORT_RESPONSE_INVALID'));
            return false;
          }).finally(function() {
            payload = null;
            if (!currentSession(session)) return;
            sourceState.folderLoading = false;
            render();
            if (sourceState.errorCode) {
              try { element('drive-photo-import-error').focus(); } catch (_focusError) {}
            }
          });
        }

        function open() {
          if (!canStart()) return Promise.resolve(false);
          reset();
          const session = {};
          activeSession = session;
          resetFields(true);
          render();
          openPicker();
          return loadInbox(session);
        }

        function reset() {
          const loader = sourceState.loader;
          activeSession = null;
          sourceState.loader = null;
          if (loader) {
            try { loader.cancel(); } catch (_cancelError) {}
            try { loader.release(); } catch (_releaseError) {}
          }
          const wasOpen = !!sourceState.open;
          resetFields(false);
          if (wasOpen) closePicker({ restoreFocus: false });
          try { onBusy(); } catch (_error) {}
        }

        function cancel() {
          const wasOpen = !!sourceState.open;
          reset();
          if (wasOpen) returnToPhotoSource();
          return wasOpen;
        }

        function confirmSelection() {
          const session = activeSession;
          if (!currentSession(session) || sourceState.folderLoading
              || sourceState.fileLoading || sourceState.handingOff) return Promise.resolve(false);
          let selection;
          let snapshot;
          try {
            selection = validateSelectionForMode(selectedDescriptors());
            snapshot = getDefaults();
          } catch (error) {
            setError(safeCode(error, 'DRIVE_IMPORT_SELECTION_INVALID'));
            render();
            return Promise.resolve(false);
          }
          snapshot = snapshot || {};
          let loader;
          try {
            loader = loaderApi.create({
              callGAS: config.callGAS,
              withEditToken: config.withEditToken,
              sourceCore: sourceCore,
              environment: config.environment || {},
              onProgress: function(progress) {
                if (!sameSession(session) || sourceState.loader !== loader) return;
                const projected = projectProgress(progress, selection);
                if (!projected) return;
                sourceState.progress = projected;
                render();
              }
            });
          } catch (error) {
            setError(
              safeCode(error, 'DRIVE_IMPORT_FILE_READ_FAILED'), safeDiagnosticStage(error)
            );
            render();
            try { element('drive-photo-import-error').focus(); } catch (_focusError) {}
            return Promise.resolve(false);
          }
          sourceState.loader = loader;
          sourceState.fileLoading = true;
          clearError();
          sourceState.statusMessage = '';
          render();
          let files = null;
          return Promise.resolve().then(function() {
            return loader.start(selection);
          }).then(function(result) {
            if (!sameSession(session) || sourceState.loader !== loader) return false;
            files = result;
            sourceState.fileLoading = false;
            sourceState.handingOff = true;
            sourceState.open = false;
            sourceState.loader = null;
            try { loader.release(); } catch (_releaseError) {}
            closePicker({ restoreFocus: false });
            render();
            const handoffAction = onSingleFileReady && Number(getSelectionLimit()) === 1
              ? onSingleFileReady : onFilesReady;
            const handoff = handoffAction(files, snapshot, {
              sourceDriveFileIds: selection.map(function(photo) { return photo.id; })
            });
            files = null;
            return Promise.resolve(handoff).then(function(handoffResult) {
              if (!sameSession(session)) return true;
              if (!handoffResult) {
                throw new Error('Drive photo handoff did not start.');
              }
              activeSession = null;
              resetFields(false);
              try { onBusy(); } catch (_error) {}
              return true;
            });
          }).catch(function(error) {
            files = null;
            if (!sameSession(session)) return false;
            const duringHandoff = sourceState.handingOff;
            sourceState.loader = null;
            try { loader.release(); } catch (_releaseError) {}
            if (duringHandoff) {
              const handoffCode = safeCode(error, 'DRIVE_IMPORT_RESPONSE_INVALID');
              const handoffMessage = handoffCode === 'DRIVE_IMPORT_TARGET_FOLDER_REQUIRED'
                ? DtpI18n.t(SAFE_MESSAGES[handoffCode])
                : DtpI18n.t('import.drive.handoff');
              activeSession = null;
              resetFields(false);
              returnToPhotoSource(handoffMessage);
              try { onBusy(); } catch (_busyError) {}
              return false;
            }
            sourceState.fileLoading = false;
            sourceState.handingOff = false;
            sourceState.progress = null;
            setError(
              safeCode(error, 'DRIVE_IMPORT_FILE_READ_FAILED'), safeDiagnosticStage(error)
            );
            render();
            try { element('drive-photo-import-error').focus(); } catch (_focusError) {}
            return false;
          }).finally(function() { files = null; selection = null; snapshot = null; });
        }

        if (documentApi.addEventListener) documentApi.addEventListener('dtp:languagechange', function() {
          if (!sourceState.open) return;
          const list = element('drive-photo-import-photo-list');
          const index = Array.from(list.children).findIndex(row => row.contains(documentApi.activeElement));
          render(true);
          if (index >= 0) focusPhotoCheckbox(visiblePhotos()[index].id);
        });

        element('drive-photo-import-select-all').addEventListener('click', selectAll);
        element('drive-photo-import-clear-selection').addEventListener('click', clearSelection);
        element('drive-photo-import-hide-imported').addEventListener('change', changeImportedFilter);
        element('drive-photo-import-confirm').addEventListener('click', confirmSelection);
        element('drive-photo-import-cancel').addEventListener('click', cancel);

        return Object.freeze({
          open: open,
          cancel: cancel,
          reset: reset,
          toggle: toggle,
          selectAll: selectAll,
          clearSelection: clearSelection,
          confirm: confirmSelection,
          isBusy: function() {
            return !!(sourceState.open || sourceState.folderLoading
              || sourceState.fileLoading || sourceState.handingOff);
          }
        });
      }

      return { create: create };
    })();
