    const ImportJobCore = (function() {
      const MAX_ITEMS = 20;
      const TITLE_MAX_LENGTH = 80;
      const ITEM_UPLOAD_STATUSES = ['queued', 'processing', 'succeeded', 'failed'];
      const REGISTRATION_STATUSES = ['pending', 'in_progress', 'done', 'on_hold'];
      const LEGACY_STATUSES = ['未対応', '対応中', '完了', '保留'];
      const DRAFT_ITEM_FIELDS = [
        'title', 'description', 'lat', 'lng', 'capturedAt', 'tags', 'color', 'icon',
        'status', 'links', 'metadataStatus', 'conversionStatus'
      ];

      function text(value) {
        return value == null ? '' : String(value);
      }

      function coordinate(value) {
        return typeof value === 'number' && Number.isFinite(value) ? value : null;
      }

      function attempts(value) {
        return Number.isInteger(value) && value >= 0 ? value : 0;
      }

      function textArray(value) {
        return Array.isArray(value) ? value.map(text) : [];
      }

      function itemUploadStatus(value) {
        const status = text(value) || 'queued';
        if (ITEM_UPLOAD_STATUSES.indexOf(status) !== -1) return status;
        throw errorWithCode('INVALID_IMPORT_ITEM_STATUS', 'Unknown import item status: ' + status);
      }

      function statusId(value) {
        const status = text(value);
        const index = LEGACY_STATUSES.indexOf(status);
        return index < 0 ? status : REGISTRATION_STATUSES[index];
      }

      function registrationStatus(value) {
        const status = statusId(value);
        if (!status || REGISTRATION_STATUSES.indexOf(status) !== -1) return status;
        throw errorWithCode('INVALID_IMPORT_DRAFT_FIELD', 'Unknown registration status: ' + status);
      }

      function createRuntime(runtime) {
        const source = runtime || {};
        const result = {
          originalFile: source.originalFile || null,
          uploadFile: source.uploadFile || null,
          previewUrl: text(source.previewUrl)
        };
        const sourceDriveFileId = text(source.sourceDriveFileId);
        if (sourceDriveFileId) result.sourceDriveFileId = sourceDriveFileId;
        if (Number.isInteger(source.sourceNumber)) result.sourceNumber = source.sourceNumber;
        if (source.errorId) result.errorId = text(source.errorId);
        return result;
      }

      function sourceLabel(item) {
        const number = item && item.runtime && item.runtime.sourceNumber;
        if (!number) return item ? item.sourceRef : '';
        const id = item.sourceRef;
        const key = item.sourceType === 'csv'
          ? (id ? 'import.csv.rowId' : 'import.csv.row')
          : (id ? 'import.geojson.featureId' : 'import.geojson.feature');
        return DtpI18n.t(key, { number: number, id: id });
      }

      function errorLabel(item) {
        const runtime = item && item.runtime;
        if (!runtime || !runtime.errorId) return item ? item.error : '';
        const message = DtpI18n.t(runtime.errorId);
        if (!runtime.sourceNumber || !/^(CSV_ROW_|GEOJSON_FEATURE_)/.test(item.errorCode)) return message;
        return DtpI18n.t(item.sourceType === 'csv' ? 'import.csv.invalidItem' : 'import.geojson.invalidItem',
          { number: runtime.sourceNumber, message: message });
      }

      function createItem(input) {
        const source = input || {};
        return {
          id: text(source.id),
          sourceType: text(source.sourceType),
          sourceRef: text(source.sourceRef),
          title: text(source.title),
          description: text(source.description),
          lat: coordinate(source.lat),
          lng: coordinate(source.lng),
          capturedAt: text(source.capturedAt),
          tags: textArray(source.tags),
          links: textArray(source.links),
          color: text(source.color),
          icon: text(source.icon),
          status: registrationStatus(source.status),
          metadataStatus: text(source.metadataStatus) || 'idle',
          conversionStatus: text(source.conversionStatus) || 'idle',
          uploadStatus: itemUploadStatus(source.uploadStatus),
          error: source.error == null ? null : text(source.error),
          errorCode: source.errorCode == null ? null : text(source.errorCode),
          retryable: typeof source.retryable === 'boolean' ? source.retryable : null,
          attempts: attempts(source.attempts),
          runtime: createRuntime(source.runtime)
        };
      }

      function toPersistableItem(item) {
        const normalized = createItem(item);
        return {
          id: normalized.id,
          sourceType: normalized.sourceType,
          sourceRef: normalized.sourceRef,
          title: normalized.title,
          description: normalized.description,
          lat: normalized.lat,
          lng: normalized.lng,
          capturedAt: normalized.capturedAt,
          tags: normalized.tags.slice(),
          links: normalized.links.slice(),
          color: normalized.color,
          icon: normalized.icon,
          status: normalized.status,
          metadataStatus: normalized.metadataStatus,
          conversionStatus: normalized.conversionStatus,
          uploadStatus: normalized.uploadStatus,
          error: normalized.runtime.errorId || normalized.error,
          errorCode: normalized.errorCode,
          retryable: normalized.retryable,
          attempts: normalized.attempts
        };
      }

      function assertItemLimit(items) {
        if (items.length <= MAX_ITEMS) return;
        const error = new Error('Import jobs support at most ' + MAX_ITEMS + ' items.');
        error.code = 'IMPORT_ITEM_LIMIT_EXCEEDED';
        throw error;
      }

      function assertItemIds(items) {
        const seen = Object.create(null);
        items.forEach(function(item) {
          if (!item.id) {
            throw errorWithCode('INVALID_IMPORT_ITEM_ID', 'Import item id must not be empty.');
          }
          if (Object.prototype.hasOwnProperty.call(seen, item.id)) {
            throw errorWithCode('DUPLICATE_IMPORT_ITEM_ID', 'Import item id must be unique: ' + item.id);
          }
          seen[item.id] = true;
        });
      }

      function countItems(items) {
        const counts = {
          total: items.length,
          succeeded: 0,
          failed: 0,
          processing: 0,
          waiting: 0
        };
        items.forEach(function(item) {
          if (item.uploadStatus === 'succeeded') counts.succeeded += 1;
          if (item.uploadStatus === 'failed') counts.failed += 1;
          if (item.uploadStatus === 'processing') counts.processing += 1;
          if (item.uploadStatus === 'queued') counts.waiting += 1;
        });
        return counts;
      }

      function createJob(input) {
        const source = input || {};
        const items = Array.isArray(source.items) ? source.items.map(createItem) : [];
        assertItemLimit(items);
        assertItemIds(items);
        return {
          id: text(source.id),
          sourceType: text(source.sourceType),
          items: items,
          status: 'idle',
          cancelRequested: false,
          cancelRequestedAt: null,
          counts: countItems(items),
          createdAt: source.createdAt == null ? null : text(source.createdAt),
          startedAt: null,
          finishedAt: null
        };
      }

      function draftCoordinate(value, field) {
        if (value === null || (typeof value === 'number' && Number.isFinite(value))) return value;
        throw errorWithCode(
          'INVALID_IMPORT_COORDINATE',
          'Import draft ' + field + ' must be a finite number or null.'
        );
      }

      function draftPatchValue(field, value) {
        if (field === 'lat' || field === 'lng') return draftCoordinate(value, field);
        if (field === 'status') return registrationStatus(value);
        if (field === 'tags' || field === 'links') {
          if (!Array.isArray(value)) {
            throw errorWithCode(
              'INVALID_IMPORT_DRAFT_FIELD',
              'Import draft ' + field + ' must be an array.'
            );
          }
          return textArray(value);
        }
        return text(value);
      }

      function normalizeDraftPatch(patch) {
        if (!patch || typeof patch !== 'object' || Array.isArray(patch)) {
          throw errorWithCode('INVALID_IMPORT_DRAFT_PATCH', 'Import draft patch must be an object.');
        }
        const normalized = {};
        Object.keys(patch).forEach(function(field) {
          if (DRAFT_ITEM_FIELDS.indexOf(field) === -1) {
            throw errorWithCode(
              'INVALID_IMPORT_DRAFT_PATCH',
              'Import draft field cannot be changed: ' + field
            );
          }
          normalized[field] = draftPatchValue(field, patch[field]);
        });
        return normalized;
      }

      function findItemIndex(job, itemId) {
        const index = job.items.findIndex(function(item) {
          return item.id === itemId;
        });
        if (index !== -1) return index;
        throw errorWithCode('IMPORT_ITEM_NOT_FOUND', 'Import item not found: ' + itemId);
      }

      function updateDraftItem(job, itemId, patch) {
        return updateDraftItems(job, [{ itemId: itemId, patch: patch }]);
      }

      function updateDraftItems(job, updates) {
        assertJobStatus(job, 'idle');
        if (!Array.isArray(updates)) {
          throw errorWithCode('INVALID_IMPORT_DRAFT_PATCH', 'Import draft updates must be an array.');
        }
        const seen = Object.create(null);
        const normalizedUpdates = updates.map(function(update) {
          const itemId = text(update && update.itemId);
          if (!itemId || seen[itemId]) {
            throw errorWithCode('INVALID_IMPORT_DRAFT_PATCH', 'Import draft update item ids must be unique.');
          }
          seen[itemId] = true;
          return {
            index: findItemIndex(job, itemId),
            changes: normalizeDraftPatch(update.patch)
          };
        });
        const items = job.items.slice();
        normalizedUpdates.forEach(function(update) {
          items[update.index] = Object.assign({}, items[update.index], update.changes, {
            tags: update.changes.tags || items[update.index].tags.slice(),
            links: update.changes.links || items[update.index].links.slice(),
            runtime: createRuntime(items[update.index].runtime)
          });
        });
        return Object.assign({}, job, {
          items: items,
          counts: countItems(items)
        });
      }

      function removeDraftItem(job, itemId, urlApi) {
        assertJobStatus(job, 'idle');
        const index = findItemIndex(job, itemId);
        const disposable = Object.assign({}, job.items[index], {
          runtime: createRuntime(job.items[index].runtime)
        });
        releaseItemResources(disposable, urlApi);
        const items = job.items.slice(0, index).concat(job.items.slice(index + 1));
        return Object.assign({}, job, {
          items: items,
          status: 'idle',
          counts: countItems(items)
        });
      }

      function locationPatchCoordinate(value, field) {
        const maximum = field === 'lat' ? 90 : 180;
        if (typeof value !== 'number' || !Number.isFinite(value)
            || value < -maximum || value > maximum) {
          throw errorWithCode(
            'INVALID_IMPORT_LOCATION_PATCH',
            'Import location patch ' + field + ' must be a valid coordinate.'
          );
        }
        return value;
      }

      function applyLocationPatches(job, patches) {
        assertJobStatus(job, 'idle');
        if (!Array.isArray(patches)) {
          throw errorWithCode('INVALID_IMPORT_LOCATION_PATCH', 'Import location patches must be an array.');
        }
        const dangerousItemIds = ['__proto__', 'constructor', 'prototype'];
        const seen = Object.create(null);
        const normalized = patches.map(function(entry) {
          const ownsItemId = !!entry && typeof entry === 'object' && !Array.isArray(entry)
            && Object.prototype.hasOwnProperty.call(entry, 'itemId');
          const itemId = ownsItemId ? entry.itemId : null;
          const patch = entry && entry.patch;
          if (typeof itemId !== 'string' || !itemId || itemId.length > 128
              || /[\u0000-\u001f\u007f]/.test(itemId)
              || dangerousItemIds.indexOf(itemId) !== -1
              || Object.prototype.hasOwnProperty.call(seen, itemId)
              || !patch || typeof patch !== 'object' || Array.isArray(patch)) {
            throw errorWithCode('INVALID_IMPORT_LOCATION_PATCH', 'Import location patches are invalid.');
          }
          const keys = Object.keys(patch).sort();
          if (keys.length !== 2 || keys[0] !== 'lat' || keys[1] !== 'lng'
              || !Object.prototype.hasOwnProperty.call(patch, 'lat')
              || !Object.prototype.hasOwnProperty.call(patch, 'lng')) {
            throw errorWithCode('INVALID_IMPORT_LOCATION_PATCH', 'Import location patches require lat and lng only.');
          }
          seen[itemId] = true;
          return {
            index: findItemIndex(job, itemId),
            lat: locationPatchCoordinate(patch.lat, 'lat'),
            lng: locationPatchCoordinate(patch.lng, 'lng')
          };
        });
        const byIndex = Object.create(null);
        normalized.forEach(function(entry) { byIndex[entry.index] = entry; });
        const items = job.items.map(function(item, index) {
          const location = byIndex[index];
          return Object.assign({}, item, location ? { lat: location.lat, lng: location.lng } : {}, {
            tags: Array.isArray(item.tags) ? item.tags.slice() : [],
            links: Array.isArray(item.links) ? item.links.slice() : [],
            runtime: createRuntime(item.runtime)
          });
        });
        return Object.assign({}, job, { items: items, counts: countItems(items) });
      }

      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function assertJobStatus(job, expected) {
        if (job.status === expected) return;
        throw errorWithCode(
          'INVALID_IMPORT_JOB_TRANSITION',
          'Import job cannot transition from ' + job.status + '; expected ' + expected + '.'
        );
      }

      function readyJob(job) {
        assertJobStatus(job, 'idle');
        if (job.items.length === 0) {
          throw errorWithCode('IMPORT_JOB_EMPTY', 'Import jobs require at least one item before becoming ready.');
        }
        const hasInvalidItem = job.items.some(function(item) {
          return item.uploadStatus !== 'queued' && item.uploadStatus !== 'succeeded';
        });
        if (hasInvalidItem) {
          throw errorWithCode(
            'INVALID_IMPORT_JOB_ITEMS',
            'Ready import jobs may contain only queued or already succeeded items.'
          );
        }
        const hasQueuedItem = job.items.some(function(item) {
          return item.uploadStatus === 'queued';
        });
        if (!hasQueuedItem) {
          throw errorWithCode('IMPORT_JOB_NO_QUEUED_ITEMS', 'Import job has no queued items to process.');
        }
        return Object.assign({}, job, { status: 'ready' });
      }

      function startJob(job, startedAt) {
        assertJobStatus(job, 'ready');
        return Object.assign({}, job, {
          status: 'running',
          cancelRequested: false,
          cancelRequestedAt: null,
          startedAt: job.startedAt || (startedAt == null ? null : text(startedAt)),
          finishedAt: null
        });
      }

      function getNextItem(job) {
        if (job.status !== 'running' || job.cancelRequested) return null;
        return job.items.find(function(item) {
          return item.uploadStatus === 'queued';
        }) || null;
      }

      function updateItem(job, itemId, expectedStatus, changes) {
        const index = job.items.findIndex(function(item) {
          return item.id === itemId;
        });
        if (index === -1) {
          throw errorWithCode('IMPORT_ITEM_NOT_FOUND', 'Import item not found: ' + itemId);
        }
        const item = job.items[index];
        if (item.uploadStatus !== expectedStatus) {
          throw errorWithCode(
            'INVALID_IMPORT_ITEM_TRANSITION',
            'Import item cannot transition from ' + item.uploadStatus + '; expected ' + expectedStatus + '.'
          );
        }
        const items = job.items.slice();
        const runtime = createRuntime(item.runtime);
        delete runtime.errorId;
        items[index] = Object.assign({}, item, changes, {
          tags: item.tags.slice(),
          links: item.links.slice(),
          runtime: runtime
        });
        return Object.assign({}, job, {
          items: items,
          counts: countItems(items)
        });
      }

      function markItemProcessing(job, itemId) {
        if (job.status === 'cancelled' || job.cancelRequested) {
          throw errorWithCode('IMPORT_JOB_CANCELLED', 'Cancelled import jobs cannot start new items.');
        }
        assertJobStatus(job, 'running');
        const item = job.items.find(function(candidate) {
          return candidate.id === itemId;
        });
        return updateItem(job, itemId, 'queued', {
          uploadStatus: 'processing',
          error: null,
          errorCode: null,
          retryable: null,
          attempts: item ? item.attempts + 1 : 0
        });
      }

      function finishIfSettled(job, finishedAt) {
        if (job.status === 'running') {
          if (job.counts.waiting !== 0 || job.counts.processing !== 0) return job;
          return Object.assign({}, job, {
            status: 'completed',
            finishedAt: finishedAt == null ? null : text(finishedAt)
          });
        }
        if (job.status !== 'cancelled' || job.counts.processing !== 0) return job;
        return Object.assign({}, job, {
          finishedAt: finishedAt == null ? null : text(finishedAt)
        });
      }

      function assertCanSettleItem(job) {
        if (job.status === 'running' || job.status === 'cancelled') return;
        throw errorWithCode(
          'INVALID_IMPORT_JOB_TRANSITION',
          'Items can settle only while an import job is running or cancelled.'
        );
      }

      function markItemSucceeded(job, itemId, finishedAt) {
        assertCanSettleItem(job);
        const updated = updateItem(job, itemId, 'processing', {
          uploadStatus: 'succeeded',
          error: null,
          errorCode: null,
          retryable: null
        });
        return finishIfSettled(updated, finishedAt);
      }

      function importErrorMessage(error) {
        if (error == null) return 'Import item failed.';
        try {
          if (error.message != null) return text(error.message);
        } catch (_messageError) {
          // Fall back to stringifying the rejection itself.
        }
        try {
          return text(error);
        } catch (_stringError) {
          return 'Import item failed.';
        }
      }

      function importErrorCode(error) {
        try {
          return error && error.code != null ? text(error.code) : null;
        } catch (_error) {
          return null;
        }
      }

      function importErrorRetryable(error) {
        try {
          return error && typeof error.retryable === 'boolean' ? error.retryable : null;
        } catch (_error) {
          return null;
        }
      }

      function markItemFailed(job, itemId, error, finishedAt) {
        assertCanSettleItem(job);
        const updated = updateItem(job, itemId, 'processing', {
          uploadStatus: 'failed',
          error: importErrorMessage(error),
          errorCode: importErrorCode(error),
          retryable: importErrorRetryable(error)
        });
        const failed = updated.items.find(item => item.id === itemId);
        try {
          if (error && typeof error.messageId === 'string') failed.runtime.errorId = error.messageId;
        } catch (_invalidError) {
          // A rejected operation may expose throwing accessors.
        }
        return finishIfSettled(updated, finishedAt);
      }

      function requestCancel(job, requestedAt) {
        assertJobStatus(job, 'running');
        const cancelRequestedAt = requestedAt == null ? null : text(requestedAt);
        return Object.assign({}, job, {
          status: 'cancelled',
          cancelRequested: true,
          cancelRequestedAt: cancelRequestedAt,
          finishedAt: job.counts.processing === 0 ? cancelRequestedAt : null
        });
      }

      function retryFailedItems(job) {
        if (job.status !== 'completed' && job.status !== 'cancelled') {
          throw errorWithCode(
            'INVALID_IMPORT_JOB_TRANSITION',
            'Only completed or settled cancelled import jobs can retry failed items.'
          );
        }
        if (job.status === 'cancelled'
            && (job.counts.processing !== 0 || job.counts.waiting !== 0)) {
          throw errorWithCode(
            'INVALID_IMPORT_JOB_TRANSITION',
            'Cancelled import jobs must resume queued items before retrying failures.'
          );
        }
        const hasFailures = job.items.some(function(item) {
          return item.uploadStatus === 'failed' && item.retryable !== false;
        });
        if (!hasFailures) return job;
        const items = job.items.map(function(item) {
          const cloned = Object.assign({}, item, {
            tags: item.tags.slice(),
            links: item.links.slice(),
            runtime: createRuntime(item.runtime)
          });
          if (item.uploadStatus !== 'failed' || item.retryable === false) return cloned;
          delete cloned.runtime.errorId;
          return Object.assign(cloned, {
            uploadStatus: 'queued',
            error: null,
            errorCode: null,
            retryable: null
          });
        });
        return Object.assign({}, job, {
          items: items,
          status: 'ready',
          cancelRequested: false,
          cancelRequestedAt: null,
          counts: countItems(items),
          finishedAt: null
        });
      }

      function resumeCancelledJob(job) {
        assertJobStatus(job, 'cancelled');
        if (job.counts.processing !== 0) {
          throw errorWithCode(
            'IMPORT_JOB_PROCESSING_ITEMS_REMAIN',
            'Cancelled import job still has processing items.'
          );
        }
        const items = job.items.map(function(item) {
          return Object.assign({}, item, {
            tags: item.tags.slice(),
            links: item.links.slice(),
            runtime: createRuntime(item.runtime)
          });
        });
        const counts = countItems(items);
        if (counts.waiting === 0) {
          throw errorWithCode(
            'IMPORT_JOB_NO_RESUMABLE_ITEMS',
            'Cancelled import job has no queued items to resume.'
          );
        }
        return Object.assign({}, job, {
          items: items,
          status: 'ready',
          cancelRequested: false,
          cancelRequestedAt: null,
          counts: counts,
          finishedAt: null
        });
      }

      function releaseItemResources(item, urlApi) {
        if (!item || typeof item !== 'object') return item;
        const runtime = item.runtime;
        const previewUrl = runtime ? runtime.previewUrl : '';
        if (runtime) {
          runtime.previewUrl = '';
          runtime.originalFile = null;
          runtime.uploadFile = null;
          delete runtime.sourceDriveFileId;
          delete runtime.errorId;
        }
        item.error = null;
        item.errorCode = null;
        item.retryable = null;

        const objectUrlApi = urlApi || (typeof URL !== 'undefined' ? URL : null);
        if (previewUrl && objectUrlApi && typeof objectUrlApi.revokeObjectURL === 'function') {
          try {
            objectUrlApi.revokeObjectURL(previewUrl);
          } catch (error) {
            // Browser cleanup failures must not leave File references or break disposal.
          }
        }
        return item;
      }

      function releaseJobResources(job, urlApi) {
        if (!job || !Array.isArray(job.items)) return job;
        job.items.forEach(function(item) {
          releaseItemResources(item, urlApi);
        });
        return job;
      }

      return {
        MAX_ITEMS: MAX_ITEMS,
        TITLE_MAX_LENGTH: TITLE_MAX_LENGTH,
        statusId: statusId,
        registrationStatus: registrationStatus,
        sourceLabel: sourceLabel,
        errorLabel: errorLabel,
        createItem: createItem,
        toPersistableItem: toPersistableItem,
        createJob: createJob,
        updateDraftItem: updateDraftItem,
        updateDraftItems: updateDraftItems,
        applyLocationPatches: applyLocationPatches,
        removeDraftItem: removeDraftItem,
        readyJob: readyJob,
        startJob: startJob,
        getNextItem: getNextItem,
        markItemProcessing: markItemProcessing,
        markItemSucceeded: markItemSucceeded,
        markItemFailed: markItemFailed,
        requestCancel: requestCancel,
        retryFailedItems: retryFailedItems,
        resumeCancelledJob: resumeCancelledJob,
        releaseItemResources: releaseItemResources,
        releaseJobResources: releaseJobResources
      };
    })();
