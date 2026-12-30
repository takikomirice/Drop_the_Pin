    const ImportAudioItemProcessor = (function() {
      const WARN_LOCAL_BYTES = 50 * 1024 * 1024;
      const MAX_LOCAL_BYTES = 200 * 1024 * 1024;
      const MAX_DRIVE_BYTES = 15 * 1024 * 1024;
      const MAX_OUTPUT_BYTES = 4 * 1024 * 1024;
      const TYPE_BY_EXTENSION = {
        m4a: 'audio/mp4', mp3: 'audio/mpeg', wav: 'audio/wav'
      };
      const LOCAL_TYPES_BY_EXTENSION = {
        m4a: ['audio/mp4', 'audio/x-m4a', 'video/mp4'],
        mp3: ['audio/mpeg', 'audio/mp3'],
        wav: ['audio/wav', 'audio/x-wav', 'audio/wave', 'audio/vnd.wave']
      };
      const ID_PATTERN = /^[A-Za-z0-9_-]{10,200}$/;

      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function extensionOf(name) {
        const match = String(name || '').toLowerCase().match(/\.([a-z0-9]+)$/);
        return match ? match[1] : '';
      }

      function validateInputFile(file) {
        if (!file || typeof file !== 'object') {
          throw errorWithCode('AUDIO_FILE_INVALID', DtpI18n.t('edit.audio.import.invalidFile'));
        }
        const extension = extensionOf(file.name);
        const acceptedTypes = LOCAL_TYPES_BY_EXTENSION[extension];
        const type = String(file.type || '').trim().toLowerCase();
        const size = Number(file.size);
        if (!acceptedTypes || (type && acceptedTypes.indexOf(type) === -1)) {
          throw errorWithCode('AUDIO_FILE_TYPE_UNSUPPORTED', DtpI18n.t('edit.audio.import.unsupported'));
        }
        if (!Number.isSafeInteger(size) || size < 1) {
          throw errorWithCode('AUDIO_FILE_EMPTY', DtpI18n.t('edit.audio.import.empty'));
        }
        return file;
      }

      function hasValidBase64(value) {
        return typeof value === 'string' && value.length > 0 && value.length % 4 === 0
          && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value);
      }

      function validateDriveResponse(response, requestFileId, environment) {
        const invalid = function() {
          return errorWithCode('DRIVE_AUDIO_RESPONSE_INVALID', DtpI18n.t('edit.audio.import.driveInvalid'));
        };
        if (!ID_PATTERN.test(String(requestFileId || '')) || !response || response.ok !== true
            || !response.file || typeof response.file !== 'object') throw invalid();
        const file = response.file;
        if (String(file.id || '') !== String(requestFileId)) throw invalid();
        const name = String(file.name || '');
        if (!name || name === '.' || name === '..' || name.length > 255
            || name !== name.split(/[\\/]/).pop() || /[\x00-\x1f\x7f]/.test(name)) throw invalid();
        const extension = extensionOf(name);
        const mimeType = String(file.mimeType || '').toLowerCase();
        if (!TYPE_BY_EXTENSION[extension] || TYPE_BY_EXTENSION[extension] !== mimeType) throw invalid();
        const declaredSize = Number(file.sizeBytes);
        if (!Number.isSafeInteger(declaredSize) || declaredSize < 1 || declaredSize > MAX_DRIVE_BYTES
            || !hasValidBase64(file.base64)) throw invalid();
        let binary;
        try {
          binary = environment.atob(file.base64);
        } catch (_error) {
          throw invalid();
        }
        if (typeof binary !== 'string' || binary.length !== declaredSize) throw invalid();
        const bytes = new environment.Uint8Array(binary.length);
        for (let index = 0; index < binary.length; index += 1) {
          const code = binary.charCodeAt(index);
          if (!Number.isInteger(code) || code < 0 || code > 255) throw invalid();
          bytes[index] = code;
        }
        const lastModified = Date.parse(String(file.modifiedAt || ''));
        if (!Number.isFinite(lastModified)) throw invalid();
        let materialized;
        try {
          materialized = new environment.File([bytes], name, {
            type: mimeType, lastModified: lastModified
          });
        } catch (_error) {
          throw invalid();
        }
        if (!materialized || materialized.name !== name || materialized.type !== mimeType
            || materialized.size !== declaredSize) throw invalid();
        return materialized;
      }

      async function validateEditorResult(value) {
        const invalid = function() {
          return errorWithCode('AUDIO_EDITOR_RESULT_INVALID', DtpI18n.t('edit.audio.import.invalidResult'));
        };
        if (!value || typeof value !== 'object' || !(value.blob instanceof Blob)
            || value.mimeType !== 'audio/mpeg' || value.blob.type !== 'audio/mpeg'
            || Number(value.sizeBytes) !== value.blob.size || value.blob.size < 4
            || value.blob.size > MAX_OUTPUT_BYTES) throw invalid();
        const sourceDuration = Number(value.sourceDurationSeconds);
        const start = Number(value.selectionStart);
        const end = Number(value.selectionEnd);
        const duration = Number(value.durationSeconds);
        const channels = Number(value.numberOfChannels);
        if (!Number.isFinite(sourceDuration) || sourceDuration <= 0 || sourceDuration > 600
            || !Number.isFinite(start) || !Number.isFinite(end) || start < 0 || end > sourceDuration
            // Compare endpoints directly. For example, 1.4 - 0.9 rounds below 0.5.
            || end < start + 0.5 || end > start + 120
            || !Number.isFinite(duration) || Math.abs(duration - (end - start)) > 0.25
            || (channels !== 1 && channels !== 2)
            || Number(value.sampleRate) !== 48000 || Number(value.bitrate) !== 192000) throw invalid();
        let header;
        try {
          header = new Uint8Array(await value.blob.slice(0, 4).arrayBuffer());
        } catch (_error) {
          throw invalid();
        }
        const hasId3 = header[0] === 0x49 && header[1] === 0x44 && header[2] === 0x33;
        const hasFrame = header[0] === 0xff && (header[1] & 0xe0) === 0xe0;
        if (!hasId3 && !hasFrame) throw invalid();
        return value;
      }

      function create(options) {
        const config = options || {};
        const openAudioEditor = config.openAudioEditor;
        const confirmLargeLocal = typeof config.confirmLargeLocal === 'function'
          ? config.confirmLargeLocal : function() { return true; };
        const confirmLongDuration = typeof config.confirmLongDuration === 'function'
          ? config.confirmLongDuration : function() { return true; };
        const releaseEditorResult = typeof config.releaseEditorResult === 'function'
          ? config.releaseEditorResult : function() {};
        const environment = Object.assign({
          atob: typeof atob === 'function' ? atob : null,
          Uint8Array: typeof Uint8Array === 'function' ? Uint8Array : null,
          Blob: typeof Blob === 'function' ? Blob : null,
          File: typeof File === 'function' ? File : null
        }, config.environment || {});
        let generation = 0;
        let activeResult = null;

        async function handoff(file, details) {
          validateInputFile(file);
          if (typeof openAudioEditor !== 'function') {
            throw errorWithCode('AUDIO_EDITOR_UNAVAILABLE', DtpI18n.t('edit.audio.import.unavailable'));
          }
          const requestGeneration = ++generation;
          function requireCurrentGeneration() {
            if (requestGeneration !== generation) {
              throw errorWithCode('AUDIO_IMPORT_CANCELLED', DtpI18n.t('edit.audio.import.cancelled'));
            }
          }
          const result = await openAudioEditor(file, details || {});
          requireCurrentGeneration();
          await validateEditorResult(result);
          requireCurrentGeneration();
          if (Number(result.sourceDurationSeconds) > 300) {
            const confirmed = await confirmLongDuration(Number(result.sourceDurationSeconds), file);
            requireCurrentGeneration();
            if (!confirmed) {
              throw errorWithCode('AUDIO_LONG_DURATION_CANCELLED', DtpI18n.t('edit.audio.import.cancelled'));
            }
          }
          activeResult = result;
          return result;
        }

        async function processLocalFile(file, operation) {
          validateInputFile(file);
          if (file.size > MAX_LOCAL_BYTES) {
            throw errorWithCode('AUDIO_FILE_TOO_LARGE', DtpI18n.t('edit.audio.import.tooLarge'));
          }
          if (file.size > WARN_LOCAL_BYTES && !(await confirmLargeLocal(file))) {
            throw errorWithCode('AUDIO_LARGE_FILE_CANCELLED', DtpI18n.t('edit.audio.import.cancelled'));
          }
          return handoff(file, { sourceKind: 'local', operation: operation || null });
        }

        async function processDriveResponse(response, details) {
          if (!environment.atob || !environment.Uint8Array || !environment.Blob || !environment.File) {
            throw errorWithCode('DRIVE_AUDIO_UNSUPPORTED', DtpI18n.t('edit.audio.import.driveUnsupported'));
          }
          const request = details || {};
          const file = validateDriveResponse(response, request.requestFileId, environment);
          return handoff(file, {
            sourceKind: 'drive', operation: request.operation || null,
            sourceDriveFileId: String(request.requestFileId || '')
          });
        }

        function release() {
          generation += 1;
          if (!activeResult) return false;
          const result = activeResult;
          activeResult = null;
          releaseEditorResult(result);
          return true;
        }

        return {
          processLocalFile: processLocalFile,
          processDriveResponse: processDriveResponse,
          cancel: release,
          release: release
        };
      }

      return { create: create };
    })();

    const AudioPinImportWorkflow = (function() {
      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function filenameStem(name) {
        const basename = String(name || '').split(/[\\/]/).pop();
        return basename.replace(/\.[^.]+$/, '') || 'Audio pin';
      }

      function bytesToBase64(bytes) {
        const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
        let output = '';
        for (let index = 0; index < bytes.length; index += 3) {
          const a = bytes[index];
          const hasB = index + 1 < bytes.length;
          const hasC = index + 2 < bytes.length;
          const b = hasB ? bytes[index + 1] : 0;
          const c = hasC ? bytes[index + 2] : 0;
          output += alphabet[a >> 2];
          output += alphabet[((a & 3) << 4) | (b >> 4)];
          output += hasB ? alphabet[((b & 15) << 2) | (c >> 6)] : '=';
          output += hasC ? alphabet[c & 63] : '=';
        }
        return output;
      }

      async function defaultBlobToBase64(blob) {
        return bytesToBase64(new Uint8Array(await blob.arrayBuffer()));
      }

      function normalizeLocation(choice) {
        if (!choice || typeof choice !== 'object') {
          throw errorWithCode('AUDIO_LOCATION_REQUIRED', DtpI18n.t('edit.audio.import.location'));
        }
        if (choice.kind === 'unplaced') return { kind: 'unplaced', lat: null, lng: null };
        const lat = Number(choice.lat);
        const lng = Number(choice.lng);
        if (choice.kind !== 'map' || !Number.isFinite(lat) || !Number.isFinite(lng)
            || lat < -90 || lat > 90 || lng < -180 || lng > 180) {
          throw errorWithCode('AUDIO_LOCATION_REQUIRED', DtpI18n.t('edit.audio.import.location'));
        }
        return { kind: 'map', lat: lat, lng: lng };
      }

      function existingPinDraft(targetPin, targetPinId) {
        if (!targetPin || typeof targetPin !== 'object'
            || String(targetPin.id || '') !== String(targetPinId || '')) {
          throw errorWithCode('AUDIO_IMPORT_TARGET_INVALID', DtpI18n.t('edit.audio.import.target'));
        }
        return {
          title: String(targetPin.title || ''),
          description: String(targetPin.description || ''),
          eventAt: String(targetPin.eventAt || ''),
          color: String(targetPin.color || ''),
          icon: String(targetPin.icon || ''),
          status: String(targetPin.status == null ? '' : targetPin.status),
          tags: Array.isArray(targetPin.tags) ? targetPin.tags.slice() : [],
          links: Array.isArray(targetPin.links) ? targetPin.links.slice() : []
        };
      }

      function create(options) {
        const config = options || {};
        const callGAS = typeof config.callGAS === 'function'
          ? config.callGAS : function() { return Promise.reject(new Error('Save API is unavailable.')); };
        const withEditToken = typeof config.withEditToken === 'function'
          ? config.withEditToken : function(payload) { return payload; };
        const blobToBase64 = typeof config.blobToBase64 === 'function'
          ? config.blobToBase64 : defaultBlobToBase64;
        const openPreview = typeof config.openPreview === 'function' ? config.openPreview : function() {};
        const onSaved = typeof config.onSaved === 'function' ? config.onSaved : function() {};
        const onCleanupWarning = typeof config.onCleanupWarning === 'function'
          ? config.onCleanupWarning : function() {};
        const releaseEditorResult = typeof config.releaseEditorResult === 'function'
          ? config.releaseEditorResult : function() {};
        let pending = null;
        let locationChoice = null;
        let savePromise = null;
        let completedResponse = null;

        function observeSafely(observer, value) {
          try {
            Promise.resolve(observer(value)).then(function() {}, function() {});
          } catch (_error) {}
        }

        function releasePendingResult() {
          if (!pending || pending.released) return false;
          pending.released = true;
          observeSafely(releaseEditorResult, pending.editorResult);
          return true;
        }

        function start(input) {
          const value = input || {};
          const operation = value.operation;
          const editorResult = value.editorResult;
          const sourceFileName = String(value.sourceFileName || '');
          const operationMode = operation && String(operation.operationMode || '');
          const existingPinOperation = operationMode === 'attach-existing-pin'
            || operationMode === 'replace-existing-audio';
          if (!operation || operation.mediaKind !== 'audio'
              || (operationMode !== 'create-pin' && !existingPinOperation)
              || operation.selectionLimit !== 1 || !operation.jobId || !operation.itemId
              || operation.idempotencyKey !== operation.jobId + ':' + operation.itemId
              || (existingPinOperation && !String(operation.targetPinId || ''))
              || (existingPinOperation && typeof operation.expectedUpdatedAt !== 'string')
              || !editorResult || !(editorResult.blob instanceof Blob)) {
            throw errorWithCode('AUDIO_IMPORT_DRAFT_INVALID', DtpI18n.t('edit.audio.import.invalidDraft'));
          }
          if (pending) releasePendingResult();
          const operationSnapshot = Object.assign({}, operation);
          const draft = existingPinOperation
            ? existingPinDraft(value.targetPin, operationSnapshot.targetPinId)
            : { title: filenameStem(sourceFileName) };
          pending = {
            operation: operationSnapshot,
            sourceFileName: sourceFileName,
            editorResult: editorResult,
            draft: draft,
            submittedPayload: null,
            released: false
          };
          locationChoice = null;
          savePromise = null;
          completedResponse = null;
          openPreview(draft, {
            sourceFileName: sourceFileName,
            readOnlyFields: existingPinOperation,
            operationMode: operationMode,
            targetPinId: String(operationSnapshot.targetPinId || '')
          });
          return draft;
        }

        function setLocationChoice(choice) {
          if (!pending) throw errorWithCode('AUDIO_IMPORT_DRAFT_REQUIRED', DtpI18n.t('edit.audio.import.required'));
          if (pending.operation.operationMode !== 'create-pin') {
            throw errorWithCode('AUDIO_LOCATION_NOT_APPLICABLE', DtpI18n.t('edit.audio.import.fixedLocation'));
          }
          locationChoice = normalizeLocation(choice);
          return Object.assign({}, locationChoice);
        }

        function buildPayload(draft, audioBase64) {
          const operation = pending.operation;
          const payload = {
            jobId: operation.jobId,
            itemId: operation.itemId,
            idempotencyKey: operation.idempotencyKey,
            operationMode: operation.operationMode,
            sourceKind: operation.sourceKind,
            sourceDriveFileId: operation.sourceKind === 'drive'
              ? String(operation.sourceDriveFileId || '') : '',
            sourceFileName: pending.sourceFileName,
            audioMimeType: 'audio/mpeg',
            audioBase64: audioBase64
          };
          if (operation.operationMode === 'create-pin') {
            const location = normalizeLocation(locationChoice);
            const status = String(draft.status == null ? '' : draft.status);
            if (status && !PIN_STATUSES.includes(status)) {
              throw errorWithCode('AUDIO_IMPORT_DRAFT_INVALID', DtpI18n.t('edit.audio.import.invalidDraft'));
            }
            payload.pin = {
              title: String(draft.title || '').trim(),
              description: String(draft.description || '').trim(),
              eventTime: String(draft.eventAt || ''),
              lat: location.lat,
              lng: location.lng,
              color: String(draft.color || ''),
              icon: String(draft.icon || ''),
              status: status,
              tags: Array.isArray(draft.tags) ? draft.tags.slice() : [],
              links: Array.isArray(draft.links) ? draft.links.slice() : []
            };
          } else {
            payload.targetPinId = String(operation.targetPinId || '');
            payload.expectedUpdatedAt = String(operation.expectedUpdatedAt || '');
          }
          return withEditToken(payload);
        }

        function save(draft) {
          if (completedResponse) return Promise.resolve(completedResponse);
          if (savePromise) return savePromise;
          if (!pending || draft !== pending.draft) {
            return Promise.reject(errorWithCode('AUDIO_IMPORT_DRAFT_REQUIRED', DtpI18n.t('edit.audio.import.required')));
          }
          if (pending.operation.operationMode === 'create-pin') {
            try {
              normalizeLocation(locationChoice);
            } catch (error) {
              return Promise.reject(error);
            }
          }
          savePromise = (async function() {
            if (!pending.submittedPayload) {
              const base64 = await blobToBase64(pending.editorResult.blob);
              pending.submittedPayload = buildPayload(draft, base64);
            }
            const response = await callGAS('saveImportAudioItem', pending.submittedPayload);
            let responsePin = null;
            let responsePinId = '';
            try {
              if (response && response.ok === true && response.pin) {
                responsePin = response.pin;
                responsePinId = String(responsePin.id || '').trim();
              }
            } catch (_error) {
              responsePin = null;
              responsePinId = '';
            }
            if (!responsePin || !responsePinId) {
              let responseErrorCode = 'AUDIO_IMPORT_SAVE_FAILED';
              let responseError = DtpI18n.t('edit.audio.import.saveFailed');
              let responseRetryable = false;
              try {
                if (response && response.errorCode) responseErrorCode = String(response.errorCode);
                if (response && response.error) responseError = String(response.error);
                responseRetryable = !!(response && response.retryable);
              } catch (_error) {}
              const failure = errorWithCode(
                responseErrorCode,
                responseError
              );
              failure.retryable = responseRetryable;
              throw failure;
            }
            completedResponse = response;
            observeSafely(onSaved, responsePin);
            let cleanupRequired = false;
            try {
              cleanupRequired = !!response.cleanupRequired;
            } catch (_error) {
              cleanupRequired = false;
            }
            if (cleanupRequired) {
              observeSafely(onCleanupWarning, DtpI18n.t('edit.audio.import.cleanup'));
            }
            releasePendingResult();
            pending = null;
            locationChoice = null;
            return response;
          })().finally(function() {
            savePromise = null;
          });
          return savePromise;
        }

        function retry() {
          if (!pending) {
            return completedResponse ? Promise.resolve(completedResponse)
              : Promise.reject(errorWithCode('AUDIO_IMPORT_DRAFT_REQUIRED', DtpI18n.t('edit.audio.import.noRetry')));
          }
          return save(pending.draft);
        }

        function cancel() {
          if (!pending || savePromise) return false;
          releasePendingResult();
          pending = null;
          locationChoice = null;
          completedResponse = null;
          return true;
        }

        return {
          start: start,
          setLocationChoice: setLocationChoice,
          save: save,
          retry: retry,
          cancel: cancel,
          getDraft: function() { return pending ? pending.draft : null; }
        };
      }

      return { create: create };
    })();
