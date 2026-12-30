    const MultiPhotoImportBuilder = (function(importJobCore, fileTypeCore) {
      const SAFE_HEX_PATTERN = /^#[0-9a-fA-F]{6}$/;
      const jobResourceApis = new WeakMap();

      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function fileName(file) {
        try {
          return file && typeof file.name === 'string' ? file.name : '';
        } catch (_error) {
          return '';
        }
      }

      function classifyFile(file) {
        const invalidReference = !file
          || typeof file !== 'object'
          || Array.isArray(file)
          || !fileName(file).trim()
          || (typeof File === 'function' && !(file instanceof File));
        if (invalidReference) {
          return { supported: false, kind: '', reason: 'invalid-file' };
        }
        let type = '';
        try {
          type = typeof file.type === 'string' ? file.type : '';
        } catch (_error) {
          return { supported: false, kind: '', reason: 'invalid-file' };
        }
        const classification = fileTypeCore.classify({ name: fileName(file), type: type });
        return {
          supported: classification.supported === true,
          kind: classification.supported === true ? classification.kind : '',
          reason: classification.supported === true ? '' : (classification.reason || 'unsupported')
        };
      }

      function snapshotDefaults(value) {
        const source = value || {};
        const colors = typeof PIN_COLORS !== 'undefined' && Array.isArray(PIN_COLORS)
          ? PIN_COLORS.map(function(color) { return color.hex; }) : [];
        const iconIds = typeof PIN_ICONS !== 'undefined' && Array.isArray(PIN_ICONS)
          ? PIN_ICONS.map(function(icon) { return icon.id; }) : [];
        const statuses = typeof PIN_STATUSES !== 'undefined' && Array.isArray(PIN_STATUSES)
          ? PIN_STATUSES.slice() : [];
        if (!Array.isArray(source.tags) || source.tags.length > 5) {
          throw errorWithCode(
            'INVALID_MULTI_PHOTO_DEFAULT_TAGS',
            'Multi-photo tags must be an array of at most 5 items.'
          );
        }
        const tags = source.tags.map(function(tag) {
          if (typeof tag !== 'string' || !tag.trim()) {
            throw errorWithCode(
              'INVALID_MULTI_PHOTO_DEFAULT_TAGS',
              'Multi-photo tags must contain non-empty strings.'
            );
          }
          return tag;
        });
        if (typeof source.color !== 'string'
            || !SAFE_HEX_PATTERN.test(source.color)
            || colors.indexOf(source.color) === -1) {
          throw errorWithCode(
            'INVALID_MULTI_PHOTO_DEFAULT_COLOR',
            'Multi-photo color must be an allowed safe hex value.'
          );
        }
        if (typeof source.icon !== 'string' || iconIds.indexOf(source.icon) === -1) {
          throw errorWithCode(
            'INVALID_MULTI_PHOTO_DEFAULT_ICON',
            'Multi-photo icon is not supported.'
          );
        }
        if (typeof source.status !== 'string'
            || (source.status !== '' && statuses.indexOf(source.status) === -1)) {
          throw errorWithCode(
            'INVALID_MULTI_PHOTO_DEFAULT_STATUS',
            'Multi-photo status is not supported.'
          );
        }
        return { tags: tags.slice(), color: source.color, icon: source.icon, status: source.status };
      }

      function snapshotSourceDriveFileIds(value, total) {
        const source = value || {};
        if (!Object.prototype.hasOwnProperty.call(source, 'sourceDriveFileIds')) {
          return Array.from({ length: total }, function() { return ''; });
        }
        const ids = source.sourceDriveFileIds;
        if (!Array.isArray(ids) || ids.length !== total) {
          throw errorWithCode(
            'INVALID_MULTI_PHOTO_SOURCE_IDS',
            'Drive photo source ids must match the selected files.'
          );
        }
        return ids.map(function(id, index) {
          if (!Object.prototype.hasOwnProperty.call(ids, index)
              || typeof id !== 'string'
              || !/^[A-Za-z0-9_-]{10,200}$/.test(id)) {
            throw errorWithCode(
              'INVALID_MULTI_PHOTO_SOURCE_IDS',
              'Drive photo source ids are invalid.'
            );
          }
          return id;
        });
      }

      function titleFromFileName(name) {
        const withoutExtension = String(name || '').replace(/\.[^.]*$/, '').trim();
        const title = withoutExtension || 'Photo';
        return title.slice(0, importJobCore.TITLE_MAX_LENGTH);
      }

      function fallbackId(prefix) {
        const randomPart = Math.random().toString(36).slice(2, 12);
        return prefix + '-' + Date.now().toString(36) + '-' + randomPart;
      }

      function create(options) {
        const config = options || {};
        const concurrency = config.concurrency == null ? 2 : config.concurrency;
        if (concurrency !== 1 && concurrency !== 2) {
          throw errorWithCode(
            'INVALID_MULTI_PHOTO_CONCURRENCY',
            'Multi-photo concurrency must be 1 or 2.'
          );
        }
        const preparePhoto = typeof config.preparePhoto === 'function'
          ? config.preparePhoto
          : (typeof prepareMultiPhotoFile === 'function' ? prepareMultiPhotoFile : null);
        if (typeof preparePhoto !== 'function') {
          throw errorWithCode(
            'MULTI_PHOTO_PREPARER_UNAVAILABLE',
            'Multi-photo preparation is not available.'
          );
        }
        const createObjectURL = typeof config.createObjectURL === 'function'
          ? config.createObjectURL
          : (typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function'
            ? URL.createObjectURL.bind(URL) : null);
        const revokeObjectURL = typeof config.revokeObjectURL === 'function'
          ? config.revokeObjectURL
          : (typeof URL !== 'undefined' && typeof URL.revokeObjectURL === 'function'
            ? URL.revokeObjectURL.bind(URL) : function() {});
        const suppliedCreateId = typeof config.createId === 'function' ? config.createId : null;
        const onProgress = typeof config.onProgress === 'function' ? config.onProgress : null;
        const sessionUsedIds = new Set();
        const revokedUrls = new Set();
        let activeRun = null;
        let generation = 0;

        function revokeOwnedUrl(url) {
          if (!url || revokedUrls.has(url)) return;
          revokedUrls.add(url);
          try {
            revokeObjectURL(url);
          } catch (_error) {
            // Cleanup must remain idempotent even when the injected revoker fails.
          }
        }

        const resourceUrlApi = Object.freeze({ revokeObjectURL: revokeOwnedUrl });

        function createBaseId(prefix) {
          if (suppliedCreateId) {
            try {
              const supplied = String(suppliedCreateId() || '').trim();
              if (supplied) return supplied;
            } catch (_error) {
              // Fall through to a local identifier without exposing generator details.
            }
          }
          if (typeof crypto !== 'undefined' && crypto && typeof crypto.randomUUID === 'function') {
            try {
              return crypto.randomUUID();
            } catch (_error) {
              // Fall through when randomUUID is unavailable in this browser context.
            }
          }
          return fallbackId(prefix);
        }

        function uniqueId(prefix, usedIds) {
          const base = createBaseId(prefix);
          let candidate = base;
          let suffix = 2;
          while (usedIds.has(candidate)) {
            candidate = base + '-' + suffix;
            suffix += 1;
          }
          usedIds.add(candidate);
          return candidate;
        }

        function progressCounts(run) {
          const counts = {
            total: run.total,
            pending: 0,
            processing: 0,
            ready: 0,
            failed: 0,
            cancelled: 0
          };
          run.states.forEach(function(state) {
            if (Object.prototype.hasOwnProperty.call(counts, state)) counts[state] += 1;
          });
          return counts;
        }

        function notify(run, eventType, index) {
          if (!onProgress) return;
          const snapshot = Object.assign(progressCounts(run), {
            eventType: eventType,
            index: Number.isInteger(index) ? index : null,
            filename: Number.isInteger(index) ? run.filenames[index] : ''
          });
          try {
            const callbackResult = onProgress(Object.freeze(snapshot));
            if (callbackResult && typeof callbackResult.catch === 'function') {
              callbackResult.catch(function() {});
            }
          } catch (_error) {
            // Progress observers must never interrupt preparation.
          }
        }

        function revokeOnce(run, url) {
          if (!url || !run.urls.has(url)) return;
          run.urls.delete(url);
          revokeOwnedUrl(url);
        }

        function releaseItem(run, item) {
          if (!item || !item.runtime) return;
          const previewUrl = item.runtime.previewUrl;
          item.runtime.previewUrl = '';
          item.runtime.originalFile = null;
          item.runtime.uploadFile = null;
          delete item.runtime.sourceDriveFileId;
          revokeOnce(run, previewUrl);
        }

        function releaseRun(run) {
          run.results.forEach(function(item) { releaseItem(run, item); });
          Array.from(run.urls).forEach(function(url) { revokeOnce(run, url); });
        }

        function failedItem(run, index, details) {
          const file = run.files[index];
          const sourceRef = fileName(file);
          const failure = details || {};
          return {
            id: uniqueId('item', run.usedIds),
            sourceType: 'photo',
            sourceRef: sourceRef,
            title: titleFromFileName(sourceRef),
            description: '',
            lat: typeof failure.lat === 'number' && Number.isFinite(failure.lat) ? failure.lat : null,
            lng: typeof failure.lng === 'number' && Number.isFinite(failure.lng) ? failure.lng : null,
            capturedAt: failure.capturedAt || '',
            tags: run.defaults.tags.slice(),
            color: run.defaults.color,
            icon: run.defaults.icon,
            status: run.defaults.status,
            metadataStatus: failure.metadataStatus || 'unsupported',
            conversionStatus: failure.conversionStatus || 'unsupported',
            uploadStatus: 'failed',
            error: DtpI18n.t(failure.errorId || 'import.photo.unsupported'),
            attempts: 0,
            runtime: {
              errorId: failure.errorId || 'import.photo.unsupported',
              originalFile: file && typeof file === 'object' ? file : null,
              uploadFile: null,
              previewUrl: '',
              sourceDriveFileId: run.sourceDriveFileIds[index]
            }
          };
        }

        function preparationFailure(run, index, classification) {
          const heic = classification && classification.kind === 'heic';
          return failedItem(run, index, {
            metadataStatus: 'read-failed',
            conversionStatus: heic ? 'failed' : 'not-needed',
            errorId: heic
              ? 'import.photo.convert'
              : 'import.photo.prepare'
          });
        }

        async function buildItem(run, index, classification) {
          const file = run.files[index];
          let prepared;
          try {
            prepared = await preparePhoto(file, { index: index, kind: classification.kind });
          } catch (_error) {
            return preparationFailure(run, index, classification);
          }
          if (run.cancelled || activeRun !== run) return null;
          const source = prepared && typeof prepared === 'object' ? prepared : {};
          const originalFile = source.originalFile || file;
          const conversionStatus = source.conversionStatus
            || (classification.kind === 'heic' ? (source.uploadFile ? 'succeeded' : 'failed') : 'not-needed');
          if (!source.uploadFile) {
            return failedItem(run, index, {
              metadataStatus: source.metadataStatus || 'read-failed',
              conversionStatus: conversionStatus,
              lat: source.lat,
              lng: source.lng,
              capturedAt: source.capturedAt,
              errorId: conversionStatus === 'failed'
                ? 'import.photo.convert'
                : 'import.photo.prepare'
            });
          }
          if (typeof createObjectURL !== 'function') {
            return failedItem(run, index, {
              metadataStatus: source.metadataStatus || 'read-failed',
              conversionStatus: conversionStatus,
              lat: source.lat,
              lng: source.lng,
              capturedAt: source.capturedAt,
              errorId: 'import.photo.preview'
            });
          }
          let previewUrl = '';
          try {
            previewUrl = String(createObjectURL(source.uploadFile) || '');
          } catch (_error) {
            previewUrl = '';
          }
          if (!previewUrl) {
            return failedItem(run, index, {
              metadataStatus: source.metadataStatus || 'read-failed',
              conversionStatus: conversionStatus,
              lat: source.lat,
              lng: source.lng,
              capturedAt: source.capturedAt,
              errorId: 'import.photo.preview'
            });
          }
          revokedUrls.delete(previewUrl);
          run.urls.add(previewUrl);
          if (run.cancelled || activeRun !== run) {
            revokeOnce(run, previewUrl);
            return null;
          }
          return {
            id: uniqueId('item', run.usedIds),
            sourceType: 'photo',
            sourceRef: fileName(originalFile) || fileName(file),
            title: titleFromFileName(fileName(originalFile) || fileName(file)),
            description: '',
            lat: typeof source.lat === 'number' && Number.isFinite(source.lat) ? source.lat : null,
            lng: typeof source.lng === 'number' && Number.isFinite(source.lng) ? source.lng : null,
            capturedAt: source.capturedAt || '',
            tags: run.defaults.tags.slice(),
            color: run.defaults.color,
            icon: run.defaults.icon,
            status: run.defaults.status,
            metadataStatus: source.metadataStatus || 'no-gps',
            conversionStatus: conversionStatus,
            uploadStatus: 'queued',
            error: null,
            attempts: 0,
            runtime: {
              originalFile: originalFile,
              uploadFile: source.uploadFile,
              previewUrl: previewUrl,
              sourceDriveFileId: run.sourceDriveFileIds[index]
            }
          };
        }

        async function worker(run) {
          while (!run.cancelled && activeRun === run) {
            const index = run.cursor;
            if (index >= run.files.length) return;
            run.cursor += 1;
            run.states[index] = 'processing';
            notify(run, 'item-start', index);
            let classification = null;
            let item;
            try {
              classification = classifyFile(run.files[index]);
              if (!classification.supported) {
                item = failedItem(run, index, classification.reason === 'invalid-file' ? {
                  errorId: 'import.photo.file'
                } : null);
              } else {
                item = await buildItem(run, index, classification);
              }
            } catch (_error) {
              item = preparationFailure(run, index, classification);
            }
            if (run.cancelled || activeRun !== run || !item) {
              releaseItem(run, item);
              run.states[index] = 'cancelled';
              continue;
            }
            run.results[index] = item;
            run.states[index] = item.uploadStatus === 'failed' ? 'failed' : 'ready';
            notify(run, item.uploadStatus === 'failed' ? 'item-failure' : 'item-success', index);
          }
        }

        async function start(files, defaults, options) {
          if (activeRun) {
            throw errorWithCode(
              'MULTI_PHOTO_ALREADY_RUNNING',
              'A multi-photo preparation session is already running.'
            );
          }
          let fileList;
          try {
            fileList = Array.from(files || []);
          } catch (_error) {
            throw errorWithCode('MULTI_PHOTO_EMPTY', 'Select at least one photo.');
          }
          if (fileList.length === 0) {
            throw errorWithCode('MULTI_PHOTO_EMPTY', 'Select at least one photo.');
          }
          if (fileList.length > importJobCore.MAX_ITEMS) {
            throw errorWithCode(
              'IMPORT_ITEM_LIMIT_EXCEEDED',
              'Import jobs support at most ' + importJobCore.MAX_ITEMS + ' items.'
            );
          }
          const defaultsSnapshot = snapshotDefaults(defaults);
          const total = fileList.length;
          const sourceDriveFileIds = snapshotSourceDriveFileIds(options, total);
          const run = {
            token: ++generation,
            total: total,
            files: fileList,
            filenames: fileList.map(fileName),
            sourceDriveFileIds: sourceDriveFileIds,
            defaults: defaultsSnapshot,
            results: new Array(total),
            states: fileList.map(function() { return 'pending'; }),
            urls: new Set(),
            usedIds: sessionUsedIds,
            cursor: 0,
            cancelled: false
          };
          fileList = null;
          files = null;
          activeRun = run;
          notify(run, 'start', null);
          try {
            await Promise.all(Array.from({ length: Math.min(concurrency, total) }, function() {
              return worker(run);
            }));
            if (run.cancelled) {
              releaseRun(run);
              notify(run, 'cancelled', null);
              throw errorWithCode('MULTI_PHOTO_CANCELLED', 'Multi-photo preparation was cancelled.');
            }
            const job = importJobCore.createJob({
              id: uniqueId('job', run.usedIds),
              sourceType: 'multi-photo',
              createdAt: new Date().toISOString(),
              items: run.results
            });
            jobResourceApis.set(job, resourceUrlApi);
            run.urls.clear();
            notify(run, 'complete', null);
            return job;
          } catch (error) {
            releaseRun(run);
            throw error;
          } finally {
            run.files.length = 0;
            run.filenames.length = 0;
            run.sourceDriveFileIds.length = 0;
            run.defaults.tags.length = 0;
            if (activeRun === run) activeRun = null;
          }
        }

        function cancel() {
          const run = activeRun;
          if (!run || run.cancelled) return;
          run.cancelled = true;
          for (let index = run.cursor; index < run.states.length; index += 1) {
            if (run.states[index] === 'pending') run.states[index] = 'cancelled';
          }
          run.results.forEach(function(item, index) {
            if (!item) return;
            releaseItem(run, item);
            run.results[index] = null;
            run.states[index] = 'cancelled';
          });
          for (let index = 0; index < run.files.length; index += 1) {
            run.files[index] = null;
          }
          notify(run, 'cancel-request', null);
        }

        function release() {
          cancel();
        }

        return {
          start: start,
          cancel: cancel,
          isRunning: function() { return !!activeRun; },
          release: release
        };
      }

      return {
        create: create,
        classifyFile: classifyFile,
        getResourceUrlApi: function(job) { return jobResourceApis.get(job) || null; },
        rememberResourceUrlApi: function(job, resourceUrlApi) {
          if (job && resourceUrlApi && typeof resourceUrlApi.revokeObjectURL === 'function') {
            jobResourceApis.set(job, resourceUrlApi);
          }
        }
      };
    })(ImportJobCore, PhotoImportFileTypeCore);

    const ImportDraftValidationCore = (function() {
      const safeColorPattern = /^#[0-9a-fA-F]{6}$/;
      const allowedColors = typeof PIN_COLORS !== 'undefined' && Array.isArray(PIN_COLORS)
        ? PIN_COLORS.map(function(color) { return String(color.hex || '').toLowerCase(); })
        : [];
      const iconIds = typeof PIN_ICONS !== 'undefined' && Array.isArray(PIN_ICONS)
        ? PIN_ICONS.map(function(icon) { return icon.id; })
        : ['default', 'photo', 'food', 'hotel', 'nature', 'shop', 'transit', 'warning'];
      const statuses = typeof PIN_STATUSES !== 'undefined' && Array.isArray(PIN_STATUSES)
        ? PIN_STATUSES.slice()
        : ['pending', 'in_progress', 'done', 'on_hold'];
      function itemLabel(item) {
        const raw = String(item && (ImportJobCore.sourceLabel(item) || item.title) || DtpI18n.t('import.match.untitled'))
          .replace(/[\u0000-\u001f\u007f]/g, ' ')
          .trim();
        return (raw || DtpI18n.t('import.match.untitled')).slice(0, 120);
      }

      function validationError(code, item, reason) {
        const error = new Error(itemLabel(item) + ': ' + reason);
        error.code = code;
        error.itemId = item && item.id ? String(item.id) : '';
        return error;
      }

      function validHttpUrl(value) {
        return ImportInterchangeValidationCore.isValidHttpUrl(value);
      }

      function validEventAt(value) {
        return ImportInterchangeValidationCore.isValidEventAt(value);
      }

      function validateCommonItem(item) {
        const title = String(item && item.title || '').trim();
        if (!title) throw validationError('IMPORT_DRAFT_TITLE_REQUIRED', item, DtpI18n.t('import.field.title'));
        if (title.length > ImportJobCore.TITLE_MAX_LENGTH) {
          throw validationError('IMPORT_DRAFT_TITLE_TOO_LONG', item, DtpI18n.t('import.field.titleLimit'));
        }
        if (String(item && item.description || '').length > 400) {
          throw validationError('IMPORT_DRAFT_DESCRIPTION_TOO_LONG', item, DtpI18n.t('import.field.descriptionLimit'));
        }
        const latMissing = !item || item.lat == null;
        const lngMissing = !item || item.lng == null;
        if (latMissing !== lngMissing || (!latMissing && (
          typeof item.lat !== 'number' || typeof item.lng !== 'number'
          || !Number.isFinite(item.lat) || !Number.isFinite(item.lng)
          || item.lat < -90 || item.lat > 90 || item.lng < -180 || item.lng > 180
        ))) {
          throw validationError('IMPORT_DRAFT_COORDINATES_INVALID', item, DtpI18n.t('import.field.coordinates'));
        }
        if (!Array.isArray(item.tags)) {
          throw validationError('IMPORT_DRAFT_TAGS_INVALID', item, DtpI18n.t('import.field.tagLimit'));
        }
        const uniqueTags = Object.create(null);
        item.tags.forEach(function(tag) {
          const normalized = String(tag || '').trim().replace(/^#/, '').toLowerCase();
          if (normalized) uniqueTags[normalized] = true;
        });
        if (Object.keys(uniqueTags).length > 5) {
          throw validationError('IMPORT_DRAFT_TAGS_INVALID', item, DtpI18n.t('import.field.tagLimit'));
        }
        if (!Array.isArray(item.links) || item.links.some(function(link) {
          return typeof link !== 'string' || (!!link.trim() && !validHttpUrl(link.trim()));
        })) {
          throw validationError(
            'IMPORT_DRAFT_LINKS_INVALID',
            item,
            DtpI18n.t('import.field.url')
          );
        }
        if (typeof item.color !== 'string'
            || !safeColorPattern.test(item.color)
            || allowedColors.indexOf(item.color.toLowerCase()) === -1) {
          throw validationError('IMPORT_DRAFT_COLOR_INVALID', item, DtpI18n.t('import.field.chooseColor'));
        }
        if (typeof item.icon !== 'string' || iconIds.indexOf(item.icon) === -1) {
          throw validationError('IMPORT_DRAFT_ICON_INVALID', item, DtpI18n.t('import.field.chooseIcon'));
        }
        if (typeof item.status !== 'string' || (item.status !== '' && statuses.indexOf(item.status) === -1)) {
          throw validationError('IMPORT_DRAFT_STATUS_INVALID', item, DtpI18n.t('import.field.chooseStatus'));
        }
        if (!validEventAt(item && item.capturedAt)) {
          throw validationError('IMPORT_DRAFT_EVENT_AT_INVALID', item, DtpI18n.t('import.field.date'));
        }
        return true;
      }

      function validateJob(job, options) {
        const config = options || {};
        const itemLabelText = config.itemLabel || DtpI18n.t('import.field.item');
        if (!job || !Array.isArray(job.items) || job.items.length === 0) {
          const error = new Error(DtpI18n.t('import.field.empty', { item: itemLabelText }));
          error.code = 'IMPORT_DRAFT_JOB_EMPTY';
          throw error;
        }
        const failed = job.items.find(function(item) {
          return item.uploadStatus === 'failed' && Number(item.attempts || 0) === 0;
        });
        if (failed) {
          throw validationError(
            'IMPORT_DRAFT_PREPARATION_FAILED',
            failed,
            config.preparationMessage || (DtpI18n.t('import.field.prepare', { item: itemLabelText }))
          );
        }
        const queued = job.items.filter(function(item) { return item.uploadStatus === 'queued'; });
        if (queued.length === 0) {
          const error = new Error(DtpI18n.t('import.field.waiting', { item: itemLabelText }));
          error.code = 'IMPORT_DRAFT_NO_QUEUED_ITEMS';
          throw error;
        }
        queued.forEach(config.validateItem || validateCommonItem);
        return true;
      }

      return {
        validateCommonItem: validateCommonItem,
        validateJob: validateJob,
        validationError: validationError
      };
    })();

    const ImportPhotoDraftValidator = (function(core) {
      function validateItem(item) {
        core.validateCommonItem(item);
        if (!item.runtime || !item.runtime.uploadFile) {
          throw core.validationError(
            'IMPORT_DRAFT_UPLOAD_FILE_REQUIRED',
            item,
            DtpI18n.t('import.photo.missing')
          );
        }
        return true;
      }

      function validateJob(job) {
        return core.validateJob(job, {
          itemLabel: DtpI18n.t('import.preview.photo'),
          preparationMessage: DtpI18n.t('import.photo.remove'),
          validateItem: validateItem
        });
      }

      return { validateItem: validateItem, validateJob: validateJob };
    })(ImportDraftValidationCore);

    const ImportPinDraftValidator = (function(core) {
      function validateItem(item) {
        return core.validateCommonItem(item);
      }

      function validateJob(job) {
        return core.validateJob(job, {
          itemLabel: DtpI18n.t('import.preview.pin'),
          preparationMessage: DtpI18n.t('import.photo.invalid'),
          validateItem: validateItem
        });
      }

      return { validateItem: validateItem, validateJob: validateJob };
    })(ImportDraftValidationCore);


    const ImportPhotoItemProcessor = (function() {
      function errorWithCode(code, message, retryable) {
        const error = new Error(message);
        error.code = code;
        error.retryable = !!retryable;
        return error;
      }

      function jpegFileName(name) {
        const raw = String(name || '').trim();
        const base = raw.replace(/\.[^.]*$/, '').trim();
        return (base && base !== '.' ? base : 'image') + '.jpg';
      }

      function create(options) {
        const config = options || {};
        const resizePhoto = typeof config.resizePhoto === 'function'
          ? config.resizePhoto
          : (typeof resizeWithOrientation === 'function' ? resizeWithOrientation : null);
        const gasCall = typeof config.callGAS === 'function'
          ? config.callGAS
          : (typeof withGAS === 'function' ? function(method, payload) {
            return withGAS(method, payload);
          } : null);
        const addEditToken = typeof config.withEditToken === 'function'
          ? config.withEditToken
          : (typeof withEditToken === 'function' ? withEditToken : function(payload) { return payload; });
        const getTargetFolderId = typeof config.getTargetFolderId === 'function'
          ? config.getTargetFolderId
          : (typeof currentFolderIdOrRoot === 'function' ? currentFolderIdOrRoot : function() { return ''; });
        const getPhotoOperation = typeof config.getPhotoOperation === 'function'
          ? config.getPhotoOperation : function() { return { operationMode: 'create-pin' }; };
        const onSaved = typeof config.onSaved === 'function' ? config.onSaved : null;

        async function processItem(item, context) {
          const source = item || {};
          const details = context || {};
          const jobId = String(details.jobId || '').trim();
          const itemId = String(details.itemId || '').trim();
          const uploadFile = source.runtime && source.runtime.uploadFile;
          if (!uploadFile) {
            throw errorWithCode(
              'IMPORT_UPLOAD_FILE_REQUIRED',
              DtpI18n.t('import.photo.missing'),
              false
            );
          }
          if (!jobId || !itemId) {
            throw errorWithCode(
              'INVALID_IMPORT_PROCESS_CONTEXT',
              DtpI18n.t('import.save.id'),
              false
            );
          }
          if (typeof resizePhoto !== 'function' || typeof gasCall !== 'function') {
            throw errorWithCode(
              'IMPORT_PROCESSOR_UNAVAILABLE',
              DtpI18n.t('import.save.unavailable'),
              false
            );
          }
          const base64 = await resizePhoto(uploadFile, 1920);
          const payload = {
            jobId: jobId,
            itemId: itemId,
            idempotencyKey: jobId + ':' + itemId,
            base64: base64,
            filename: jpegFileName(uploadFile.name || source.sourceRef),
            title: source.title == null ? '' : String(source.title),
            description: source.description == null ? '' : String(source.description),
            eventAt: source.capturedAt == null ? '' : String(source.capturedAt),
            lat: source.lat == null ? null : source.lat,
            lng: source.lng == null ? null : source.lng,
            color: source.color == null ? '' : String(source.color),
            icon: source.icon == null ? '' : String(source.icon),
            links: Array.isArray(source.links) ? source.links.slice() : [],
            targetFolderId: String(getTargetFolderId() || ''),
            status: source.status == null ? '' : String(source.status),
            tags: Array.isArray(source.tags) ? source.tags.slice() : []
          };
          const sourceDriveFileId = source.runtime
            && typeof source.runtime.sourceDriveFileId === 'string'
            ? source.runtime.sourceDriveFileId : '';
          if (sourceDriveFileId) {
            payload.sourceDriveFileId = sourceDriveFileId;
          }
          const photoOperation = getPhotoOperation() || {};
          if (photoOperation.operationMode === 'attach-existing-pin') {
            payload.operationMode = 'attach-existing-pin';
            payload.targetPinId = String(photoOperation.targetPinId || '');
            payload.expectedUpdatedAt = String(photoOperation.expectedUpdatedAt || '');
          }
          let result;
          try {
            result = await gasCall('saveImportPhotoItem', addEditToken(payload));
          } catch (_error) {
            throw errorWithCode(
              'IMPORT_ITEM_SAVE_FAILED',
              DtpI18n.t('import.save.retry'),
              true
            );
          }
          let resultOk = false;
          try {
            resultOk = !!result && result.ok === true;
          } catch (_error) {
            throw errorWithCode(
              'IMPORT_ITEM_SAVE_FAILED',
              DtpI18n.t('import.save.retry'),
              true
            );
          }
          if (!resultOk) {
            let errorCode = 'IMPORT_ITEM_SAVE_FAILED';
            let retryable = true;
            try {
              const candidateCode = result && result.errorCode ? String(result.errorCode) : '';
              if (candidateCode === 'IDEMPOTENCY_PAYLOAD_CONFLICT'
                  || /^(?:(?:IMPORT|DRIVE|PIN_PHOTO_ATTACH)_[A-Z0-9_]{1,64})$/.test(candidateCode)) {
                errorCode = candidateCode;
              }
              if (result && typeof result.retryable === 'boolean') retryable = result.retryable;
            } catch (_error) {
              throw errorWithCode(
                'IMPORT_ITEM_SAVE_FAILED',
                DtpI18n.t('import.save.retry'),
                true
              );
            }
            const safeMessages = {
              IDEMPOTENCY_PAYLOAD_CONFLICT: 'import.save.photoConflict',
              DRIVE_PHOTO_RECOVERY_REQUIRED: 'import.save.photoRecovery',
              IMPORT_RECEIPT_SHEET_MISSING: 'import.history.help',
              IMPORT_RECEIPT_CORRUPTED: 'import.history.help',
              IMPORT_ITEM_IN_PROGRESS: 'import.save.busy',
              IMPORT_DRIVE_FILE_FAILED: 'import.save.managed',
              IMPORT_DRIVE_SOURCE_INVALID: 'import.save.select',
              IMPORT_DRIVE_SOURCE_DELETE_FAILED: 'import.save.previous',
              DRIVE_SOURCE_NOT_EDITABLE: 'import.save.display',
              DRIVE_SOURCE_CHECK_FAILED: 'import.save.verify',
              DRIVE_LINK_SHARING_DENIED: 'import.save.sharing',
              DRIVE_LINK_SHARING_FAILED: 'import.save.checkSharing',
              DRIVE_MANAGED_COPY_CREATE_FAILED: 'import.save.copy',
              DRIVE_MANAGED_COPY_FINALIZE_FAILED: 'import.save.finalize',
              DRIVE_SOURCE_ALREADY_LINKED: 'import.save.linked',
              DRIVE_ORIGINAL_FOLDER_CREATE_FAILED: 'import.save.createFolder',
              DRIVE_ORIGINAL_FOLDER_AMBIGUOUS: 'import.save.folders',
              DRIVE_SOURCE_MOVE_FAILED: 'import.save.move',
              DRIVE_SOURCE_MOVE_VERIFY_FAILED: 'import.save.moveUnknown',
              IMPORT_MAP_ROW_FAILED_AFTER_SOURCE_MOVE: 'import.save.afterMove',
              IMPORT_MAP_ROW_FAILED: 'import.save.pinRetry',
              PIN_PHOTO_ATTACH_TARGET_NOT_FOUND: 'import.save.target',
              PIN_PHOTO_ATTACH_ALREADY_HAS_PHOTO: 'import.save.attached',
              PIN_PHOTO_ATTACH_CONFLICT: 'import.save.changed',
              PIN_PHOTO_ATTACH_FILE_CREATE_FAILED: 'import.save.displayCopy',
              PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED: 'import.save.attachMove',
              PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED: 'import.save.attach'
            };
            const messageId = safeMessages[errorCode] || 'import.save.photo';
            const error = errorWithCode(errorCode, DtpI18n.t(messageId), retryable);
            error.messageId = messageId;
            throw error;
          }
          let pin = null;
          let validPin = false;
          try {
            pin = result.pin || null;
            validPin = !!pin
              && typeof pin === 'object'
              && !Array.isArray(pin)
              && Object.prototype.hasOwnProperty.call(pin, 'id')
              && typeof pin.id === 'string'
              && !!pin.id.trim();
          } catch (_error) {
            pin = null;
          }
          if (!validPin) {
            throw errorWithCode(
              'IMPORT_ITEM_SAVE_FAILED',
              DtpI18n.t('import.save.retry'),
              true
            );
          }
          if (onSaved) {
            try {
              const callbackResult = onSaved(pin, {
                jobId: jobId,
                itemId: itemId,
                attempt: Number.isInteger(details.attempt) ? details.attempt : 0,
                deduplicated: result.deduplicated === true
              });
              if (callbackResult && typeof callbackResult.catch === 'function') {
                callbackResult.catch(function() {});
              }
            } catch (_error) {
              // A saved server result must not become a failed queue item because of observers.
            }
          }
          return pin;
        }

        return { processItem: processItem };
      }

      return { create: create };
    })();

    const ImportPinItemProcessor = (function() {
      const saveMessages = {
        IMPORT_RECEIPT_SHEET_MISSING: 'import.history.help',
        IMPORT_RECEIPT_CORRUPTED: 'import.history.help',
        INVALID_IMPORT_PAYLOAD: 'import.save.pin',
        INVALID_IDEMPOTENCY_KEY: 'import.save.pin',
        IDEMPOTENCY_PAYLOAD_CONFLICT: 'import.save.pin',
        IMPORT_ITEM_IN_PROGRESS: 'import.save.busy',
        IMPORT_ITEM_LEASE_LOST: 'import.save.retryPin',
        IMPORT_MAP_ROW_FAILED: 'import.save.pinRetry',
        IMPORT_ITEM_SAVE_FAILED: 'import.save.pin'
      };

      function errorWithCode(code, messageId, retryable) {
        const error = new Error(DtpI18n.t(messageId));
        error.messageId = messageId;
        error.code = code;
        error.retryable = !!retryable;
        return error;
      }

      function create(options) {
        const config = options || {};
        const gasCall = typeof config.callGAS === 'function' ? config.callGAS : null;
        const addEditToken = typeof config.withEditToken === 'function'
          ? config.withEditToken
          : (typeof withEditToken === 'function' ? withEditToken : function(payload) { return payload; });
        const onSaved = typeof config.onSaved === 'function' ? config.onSaved : null;

        async function processItem(item, context) {
          const source = item || {};
          const details = context || {};
          const jobId = String(details.jobId || '').trim();
          const itemId = String(details.itemId || '').trim();
          if (!jobId || !itemId) {
            throw errorWithCode(
              'INVALID_IMPORT_PROCESS_CONTEXT',
              'import.save.id',
              false
            );
          }
          if (typeof gasCall !== 'function') {
            throw errorWithCode('IMPORT_PROCESSOR_UNAVAILABLE', 'import.save.pinUnavailable', false);
          }
          const payload = {
            jobId: jobId,
            itemId: itemId,
            idempotencyKey: jobId + ':' + itemId,
            title: source.title == null ? '' : String(source.title),
            description: source.description == null ? '' : String(source.description),
            eventAt: source.capturedAt == null ? '' : String(source.capturedAt),
            lat: source.lat == null ? null : source.lat,
            lng: source.lng == null ? null : source.lng,
            color: source.color == null ? '' : String(source.color),
            icon: source.icon == null ? '' : String(source.icon),
            links: Array.isArray(source.links) ? source.links.slice() : [],
            status: source.status == null ? '' : String(source.status),
            tags: Array.isArray(source.tags) ? source.tags.slice() : []
          };
          let result;
          try {
            result = await gasCall('saveImportPinItem', addEditToken(payload));
          } catch (_error) {
            throw errorWithCode('IMPORT_ITEM_SAVE_FAILED', 'import.save.retryPin', true);
          }
          if (!result || result.ok !== true) {
            const code = result && result.errorCode;
            const errorCode = typeof code === 'string' && Object.prototype.hasOwnProperty.call(saveMessages, code)
              ? code : 'IMPORT_ITEM_SAVE_FAILED';
            throw errorWithCode(errorCode, saveMessages[errorCode], result && result.retryable === true);
          }
          const pin = result.pin || null;
          if (!pin || typeof pin !== 'object' || Array.isArray(pin)
              || !String(pin.id == null ? '' : pin.id).trim()) {
            throw errorWithCode('IMPORT_ITEM_SAVE_FAILED', 'import.save.retryPin', true);
          }
          if (onSaved) {
            try {
              const callbackResult = onSaved(pin, {
                jobId: jobId,
                itemId: itemId,
                attempt: Number.isInteger(details.attempt) ? details.attempt : 0,
                deduplicated: result.deduplicated === true
              });
              if (callbackResult && typeof callbackResult.catch === 'function') {
                callbackResult.catch(function() {});
              }
            } catch (_error) {
              // Saved results remain successful even if a local observer fails.
            }
          }
          return pin;
        }

        return { processItem: processItem };
      }

      return { create: create };
    })();

    const MultiPhotoImportWorkflow = (function() {
      const PARALLEL_REGISTRATION_MAX_FILE_BYTES = 8 * 1024 * 1024;
      const PARALLEL_REGISTRATION_MAX_BATCH_BYTES = 64 * 1024 * 1024;

      function codedError(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function invokeSafely(callback, args) {
        if (typeof callback !== 'function') return;
        try {
          const result = callback.apply(null, args || []);
          if (result && typeof result.catch === 'function') result.catch(function() {});
        } catch (_error) {
          // Workflow observers never own Builder, Queue, or saved server results.
        }
      }

      function registrationConcurrency(job) {
        const items = job && Array.isArray(job.items) ? job.items : [];
        let readyItems = 0;
        let totalBytes = 0;
        for (let index = 0; index < items.length; index += 1) {
          const runtime = items[index] && items[index].runtime;
          const uploadFile = runtime && runtime.uploadFile;
          if (!uploadFile) continue;
          const size = Number(uploadFile.size);
          if (!Number.isSafeInteger(size) || size <= 0
              || size > PARALLEL_REGISTRATION_MAX_FILE_BYTES) return 1;
          readyItems += 1;
          totalBytes += size;
          if (!Number.isSafeInteger(totalBytes)
              || totalBytes > PARALLEL_REGISTRATION_MAX_BATCH_BYTES) return 1;
        }
        return readyItems > 1 ? 2 : 1;
      }

      function create(options) {
        const config = options || {};
        const workflowState = config.state;
        const builderApi = config.builderApi;
        const processorApi = config.processorApi;
        const flowApi = config.flowApi;
        if (!workflowState || !builderApi || !processorApi || !flowApi) {
          throw codedError('INVALID_MULTI_PHOTO_WORKFLOW', DtpI18n.t('import.photo.init'));
        }
        let activeTrackMatchController = null;

        function isBusy() {
          return !!(
            workflowState.preparing
            || workflowState.cancellingPreparation
            || workflowState.registering
            || workflowState.job
            || workflowState.controller
          );
        }

        function cleanup() {
          if (activeTrackMatchController && typeof activeTrackMatchController.cleanup === 'function') {
            try { activeTrackMatchController.cleanup(); } catch (_trackMatchCleanupError) {}
          }
          activeTrackMatchController = null;
          invokeSafely(config.resetTrackMatch, []);
          workflowState.requestToken = Number(workflowState.requestToken || 0) + 1;
          workflowState.builder = null;
          workflowState.controller = null;
          workflowState.job = null;
          workflowState.resourceUrlApi = null;
          workflowState.targetFolderId = '';
          workflowState.preparing = false;
          workflowState.registering = false;
          workflowState.cancellingPreparation = false;
        }

        function start(files, snapshot, options) {
          if (isBusy()) {
            return Promise.reject(codedError(
              'MULTI_PHOTO_WORKFLOW_BUSY',
              DtpI18n.t('import.photo.busy')
            ));
          }
          invokeSafely(config.resetTrackMatch, []);
          const fileList = Array.from(files || []);
          const source = snapshot || {};
          const operation = options && options.photoOperation
            && options.photoOperation.operationMode === 'attach-existing-pin'
            ? {
              operationMode: 'attach-existing-pin',
              targetPinId: String(options.photoOperation.targetPinId || ''),
              expectedUpdatedAt: String(options.photoOperation.expectedUpdatedAt || ''),
              targetTitle: String(options.photoOperation.targetTitle || ''),
              sourceKind: String(options.photoOperation.sourceKind || '')
            }
            : {
              operationMode: 'create-pin', targetPinId: '', expectedUpdatedAt: '',
              targetTitle: '', sourceKind: ''
            };
          const attachingExistingPin = operation.operationMode === 'attach-existing-pin';
          if (attachingExistingPin && fileList.length !== 1) {
            const selectionError = codedError(
              'PIN_PHOTO_ATTACH_SELECTION_INVALID',
              DtpI18n.t('import.photo.single')
            );
            invokeSafely(config.onPreparationError, [selectionError.message]);
            return Promise.reject(selectionError);
          }
          const targetFolderId = String(source.targetFolderId || '').trim();
          if (!targetFolderId && !config.useConfiguredDestination?.()) {
            const targetError = codedError(
              'MULTI_PHOTO_TARGET_FOLDER_REQUIRED',
              DtpI18n.t('import.photo.destination')
            );
            invokeSafely(config.onPreparationError, [targetError.message]);
            return Promise.reject(targetError);
          }
          const defaults = {
            tags: Array.isArray(source.tags) ? source.tags.slice() : [],
            color: String(source.color || ''),
            icon: String(source.icon || ''),
            status: String(source.status == null ? '' : source.status)
          };
          const token = Number(workflowState.requestToken || 0) + 1;
          workflowState.requestToken = token;
          workflowState.targetFolderId = targetFolderId;
          workflowState.preparing = true;
          workflowState.registering = false;
          workflowState.cancellingPreparation = false;

          let builder;
          try {
            builder = builderApi.create({
              concurrency: 2,
              onProgress: function(progress) {
                if (workflowState.requestToken !== token || !workflowState.preparing) return;
                invokeSafely(config.onProgress, [progress]);
              }
            });
          } catch (_error) {
            cleanup();
            const safeError = codedError(
              'MULTI_PHOTO_PREPARATION_FAILED',
              DtpI18n.t('import.photo.prepareAgain')
            );
            invokeSafely(config.onPreparationError, [safeError.message]);
            return Promise.reject(safeError);
          }
          workflowState.builder = builder;
          let preparedJob = null;
          let preparedResourceUrlApi = null;

          return Promise.resolve().then(function() {
            const builderOptions = options && Array.isArray(options.sourceDriveFileIds)
              ? { sourceDriveFileIds: options.sourceDriveFileIds.slice() } : {};
            return builder.start(fileList, defaults, builderOptions);
          }).then(function(job) {
            preparedJob = job;
            preparedResourceUrlApi = builderApi.getResourceUrlApi(job);
            if (workflowState.requestToken !== token) {
              if (job && preparedResourceUrlApi
                  && typeof preparedResourceUrlApi.revokeObjectURL === 'function') {
                ImportJobCore.releaseJobResources(job, preparedResourceUrlApi);
              }
              preparedJob = null;
              preparedResourceUrlApi = null;
              return null;
            }
            const resourceUrlApi = preparedResourceUrlApi;
            if (typeof config.createTrackMatch === 'function') {
              activeTrackMatchController = config.createTrackMatch();
              if (!activeTrackMatchController
                  || typeof activeTrackMatchController.initialize !== 'function'
                  || typeof activeTrackMatchController.getViewModel !== 'function') {
                throw codedError('INVALID_MULTI_PHOTO_WORKFLOW', DtpI18n.t('import.photo.match'));
              }
              activeTrackMatchController.initialize(job);
            }
            const processor = processorApi.create({
              resizePhoto: config.resizePhoto,
              callGAS: config.callGAS,
              withEditToken: config.withEditToken,
              getTargetFolderId: function() { return targetFolderId; },
              getPhotoOperation: function() { return operation; },
              onSaved: config.onSaved
            });
            let controller;
            controller = flowApi.create({
              processItem: processor.processItem,
              concurrency: registrationConcurrency(job),
              validateJob: config.validator && config.validator.validateJob,
              onJobChange: function(nextJob, event) {
                if (workflowState.requestToken !== token) return;
                workflowState.job = nextJob;
                workflowState.registering = nextJob.status === 'running'
                  || !!(nextJob.counts && nextJob.counts.processing > 0);
                builderApi.rememberResourceUrlApi(nextJob, resourceUrlApi);
                invokeSafely(config.onJobChange, [nextJob, event]);
              },
              onSettled: function(finalJob) {
                if (workflowState.requestToken !== token) return;
                workflowState.job = finalJob;
                workflowState.registering = false;
                builderApi.rememberResourceUrlApi(finalJob, resourceUrlApi);
                invokeSafely(config.onSettled, [finalJob]);
              }
            });
            workflowState.preparing = false;
            workflowState.job = job;
            workflowState.resourceUrlApi = resourceUrlApi;
            workflowState.controller = controller;
            builderApi.rememberResourceUrlApi(job, resourceUrlApi);
            const previewOptions = {
              job: job,
              get primaryLabel() {
                return attachingExistingPin ? String(config.primaryLabel || DtpI18n.t('import.photo.add')) : '';
              },
              get title() { return DtpI18n.t(attachingExistingPin ? 'import.photo.attach' : 'import.photo.review'); },
              get sourceLabel() {
                if (!attachingExistingPin) return DtpI18n.t('import.photo.count', { count: job.items.length });
                return DtpI18n.t('import.photo.target', {
                  title: operation.targetTitle,
                  source: operation.sourceKind === 'drive' ? 'Drive' : DtpI18n.t('import.photo.device')
                });
              },
              resourceUrlApi: resourceUrlApi,
              loadInputPresets: config.loadInputPresets,
              getInputPresets: config.getInputPresets,
              trackMatch: activeTrackMatchController,
              closePolicy: 'discard-only',
              onClose: function(info) {
                cleanup();
                invokeSafely(config.onClose, [info]);
              }
            };
            if (attachingExistingPin) {
              Object.assign(previewOptions, {
                loadInputPresets: null,
                getInputPresets: null,
                trackMatch: null,
                readOnlyFields: config.readOnlyFields === true
              });
            }
            controller.open(previewOptions);
            invokeSafely(config.onPrepared, [job]);
            return job;
          }).catch(function(error) {
            if (workflowState.requestToken !== token) return null;
            try {
              if (preparedJob && preparedResourceUrlApi
                  && typeof preparedResourceUrlApi.revokeObjectURL === 'function') {
                ImportJobCore.releaseJobResources(preparedJob, preparedResourceUrlApi);
              }
              if (builder && typeof builder.release === 'function') builder.release();
            } catch (_releaseError) {
              // Builder owns its cleanup; release failures are not shown to users.
            }
            const cancelled = error && error.code === 'MULTI_PHOTO_CANCELLED';
            cleanup();
            if (cancelled) {
              invokeSafely(config.onPreparationCancelled, []);
              return null;
            }
            const safeError = codedError(
              'MULTI_PHOTO_PREPARATION_FAILED',
              DtpI18n.t('import.photo.prepareAgain')
            );
            invokeSafely(config.onPreparationError, [safeError.message]);
            throw safeError;
          });
        }

        function cancelPreparation() {
          if (!workflowState.preparing || workflowState.cancellingPreparation || !workflowState.builder) {
            return false;
          }
          workflowState.cancellingPreparation = true;
          try {
            workflowState.builder.cancel();
          } catch (_error) {
            // The start promise remains the authoritative settlement path.
          }
          return true;
        }

        return {
          start: start,
          cancelPreparation: cancelPreparation,
          isBusy: isBusy,
          getState: function() { return workflowState; }
        };
      }

      return { create: create };
    })();
