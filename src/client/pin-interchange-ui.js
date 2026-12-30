    const CsvInterchangeUI = (function() {
      const MAX_FILE_BYTES = 2 * 1024 * 1024;

      function text(value) {
        return value == null ? '' : String(value);
      }

      function twoDigits(value) {
        return String(value).padStart(2, '0');
      }

      function downloadFileName(date) {
        return 'drop-the-pin-'
          + date.getFullYear()
          + twoDigits(date.getMonth() + 1)
          + twoDigits(date.getDate())
          + '-'
          + twoDigits(date.getHours())
          + twoDigits(date.getMinutes())
          + twoDigits(date.getSeconds())
          + '.csv';
      }

      function safeImportMessage(error) {
        const code = text(error && error.code);
        if (code === 'CSV_FILE_TYPE_INVALID') return 'import.csv.file';
        if (code === 'CSV_FILE_TOO_LARGE') return 'import.csv.size';
        if (code === 'IMPORT_ITEM_LIMIT_EXCEEDED') return 'import.csv.limit';
        if (code === 'CSV_REQUIRED_HEADER_MISSING' || code === 'CSV_DUPLICATE_HEADER'
          || code === 'CSV_HEADER_MISSING') {
          return 'import.csv.headers';
        }
        if (code === 'CSV_DATA_ROWS_REQUIRED') return 'import.csv.required';
        if (code === 'CSV_FILE_READ_FAILED') return 'import.csv.read';
        return 'import.csv.invalid';
      }

      function create(options) {
        const config = options || {};
        const interchangeState = config.state;
        const canUse = typeof config.canUse === 'function' ? config.canUse : function() { return false; };
        const canExport = typeof config.canExport === 'function'
          ? config.canExport : function() { return true; };
        const canStartImport = typeof config.canStartImport === 'function'
          ? config.canStartImport : function() { return true; };
        const isSettingsOpen = typeof config.isSettingsOpen === 'function'
          ? config.isSettingsOpen : function() { return false; };
        const getPins = typeof config.getPins === 'function' ? config.getPins : function() { return []; };
        const csvCore = config.csvCore;
        const documentApi = config.documentApi;
        const urlApi = config.urlApi;
        const BlobCtor = config.BlobCtor;
        const now = typeof config.now === 'function' ? config.now : function() { return new Date(); };
        const onStatus = interchangeFeedback(documentApi, 'csv-operation-status', config.onStatus);
        const onError = interchangeFeedback(documentApi, 'csv-operation-error', config.onError);
        const onBusy = typeof config.onBusy === 'function' ? config.onBusy : function() {};
        const onPreview = typeof config.onPreview === 'function' ? config.onPreview : function() {};

        function downloadCsv(csvText, fileName) {
          let objectUrl = '';
          let anchor = null;
          try {
            const blob = new BlobCtor([csvText], { type: 'text/csv;charset=utf-8' });
            objectUrl = urlApi.createObjectURL(blob);
            anchor = documentApi.createElement('a');
            anchor.href = objectUrl;
            anchor.download = fileName;
            anchor.style.display = 'none';
            documentApi.body.appendChild(anchor);
            anchor.click();
          } finally {
            if (anchor) {
              if (typeof anchor.remove === 'function') anchor.remove();
              else if (documentApi.body && typeof documentApi.body.removeChild === 'function') {
                try { documentApi.body.removeChild(anchor); } catch (_error) {}
              }
            }
            if (objectUrl) {
              try { urlApi.revokeObjectURL(objectUrl); } catch (_error) {}
            }
          }
        }

        function hasOwnedJob() {
          return !!(interchangeState.loading || interchangeState.job
            || interchangeState.controller || interchangeState.registering);
        }

        function setBusy(value) {
          interchangeState.loading = !!value;
          onBusy(!!value);
        }

        function requireAccess() {
          if (canUse()) return true;
          onError('import.csv.edit');
          return false;
        }

        function exportPins() {
          onError('');
          onStatus('');
          if (!requireAccess()) return false;
          if (!canExport()) {
            onError('import.csv.busy');
            return false;
          }
          if (interchangeState.registering) {
            onError('import.csv.wait');
            return false;
          }
          const sourcePins = getPins();
          const pins = Array.isArray(sourcePins) ? sourcePins : [];
          try {
            const csvText = csvCore.serializePins(pins.slice());
            downloadCsv(csvText, downloadFileName(now()));
            onStatus(pins.length === 0 ? 'import.csv.zero' : 'import.csv.exported', { count: pins.length });
            return true;
          } catch (_error) {
            onError('import.csv.exportError');
            return false;
          }
        }

        function downloadReference() {
          if (interchangeState.referenceDownloading) return Promise.resolve(false);
          onError('');
          onStatus('');
          if (!requireAccess()) return Promise.resolve(false);
          if (!canExport() || interchangeState.registering) {
            onError('import.csv.referenceBusy');
            return Promise.resolve(false);
          }
          interchangeState.referenceDownloading = true;
          onBusy(!!interchangeState.loading);
          return new Promise(function(resolve) { setTimeout(resolve, 0); }).then(function() {
            downloadCsv(csvCore.serializeReference(), 'pin-csv-reference.csv');
            onStatus('import.csv.reference');
            return true;
          }).catch(function() {
            onError('import.csv.referenceError');
            return false;
          }).then(function(result) {
            interchangeState.referenceDownloading = false;
            onBusy(!!interchangeState.loading);
            return result;
          });
        }

        function validateFile(file) {
          let name = '';
          let type = '';
          let size = 0;
          try {
            name = text(file && file.name).trim();
            type = text(file && file.type).trim().toLowerCase();
            size = Number(file && file.size);
          } catch (_error) {
            throw Object.assign(new Error('Invalid CSV file.'), { code: 'CSV_FILE_TYPE_INVALID' });
          }
          if (!file || (!/\.csv$/i.test(name) && type !== 'text/csv')) {
            throw Object.assign(new Error('Invalid CSV file.'), { code: 'CSV_FILE_TYPE_INVALID' });
          }
          if (!Number.isFinite(size) || size < 0 || size > MAX_FILE_BYTES) {
            throw Object.assign(new Error('CSV file is too large.'), { code: 'CSV_FILE_TOO_LARGE' });
          }
          if (typeof file.text !== 'function') {
            throw Object.assign(new Error('CSV file cannot be read.'), { code: 'CSV_FILE_READ_FAILED' });
          }
        }

        function abandonIfInactive(token) {
          if (token !== interchangeState.requestToken) return true;
          if (canUse() && isSettingsOpen()) return false;
          interchangeState.job = null;
          setBusy(false);
          return true;
        }

        function importFile(file) {
          onError('');
          onStatus('');
          if (!requireAccess()) return Promise.resolve(null);
          if (!canStartImport()) {
            onError('import.csv.otherBusy');
            return Promise.resolve(null);
          }
          if (hasOwnedJob()) {
            onError('import.csv.close');
            return Promise.resolve(null);
          }
          const token = Number(interchangeState.requestToken || 0) + 1;
          interchangeState.requestToken = token;
          interchangeState.job = null;
          setBusy(true);
          return Promise.resolve().then(function() {
            validateFile(file);
            return file.text();
          }).catch(function(error) {
            if (error && /^CSV_/.test(text(error.code))) throw error;
            throw Object.assign(new Error('CSV file read failed.'), { code: 'CSV_FILE_READ_FAILED' });
          }).then(function(csvText) {
            if (abandonIfInactive(token)) return null;
            const job = csvCore.buildImportJob(csvText);
            if (abandonIfInactive(token)) return null;
            if (job && job.empty === true) {
              interchangeState.job = null;
              interchangeState.controller = null;
              interchangeState.registering = false;
              setBusy(false);
              onError('');
              onStatus('import.csv.noPins');
              return job;
            }
            interchangeState.job = job;
            setBusy(false);
            onStatus('import.csv.loaded', { count: job.items.length });
            onPreview(job);
            return job;
          }).catch(function(error) {
            if (token !== interchangeState.requestToken) return null;
            interchangeState.job = null;
            setBusy(false);
            onError(safeImportMessage(error));
            return null;
          });
        }

        function handleFileSelected(event) {
          const input = event && event.target;
          let file = null;
          try {
            file = input && input.files && input.files.length ? input.files[0] : null;
          } catch (_error) {
            file = null;
          }
          if (input) input.value = '';
          if (!file) return Promise.resolve(null);
          return importFile(file);
        }

        function invalidate() {
          interchangeState.requestToken = Number(interchangeState.requestToken || 0) + 1;
          interchangeState.job = null;
          setBusy(false);
        }

        return {
          exportPins: exportPins,
          downloadReference: downloadReference,
          importFile: importFile,
          handleFileSelected: handleFileSelected,
          invalidate: invalidate
        };
      }

      return { MAX_FILE_BYTES: MAX_FILE_BYTES, create: create };
    })();

    const GeoJsonInterchangeUI = (function() {
      const MAX_FILE_BYTES = 2 * 1024 * 1024;
      const ACCEPTED_MIME_TYPES = ['application/geo+json', 'application/json'];

      function text(value) {
        return value == null ? '' : String(value);
      }

      function twoDigits(value) {
        return String(value).padStart(2, '0');
      }

      function downloadFileName(date) {
        return 'drop-the-pin-'
          + date.getFullYear()
          + twoDigits(date.getMonth() + 1)
          + twoDigits(date.getDate())
          + '-'
          + twoDigits(date.getHours())
          + twoDigits(date.getMinutes())
          + twoDigits(date.getSeconds())
          + '.geojson';
      }

      function safeImportMessage(error) {
        const code = text(error && error.code);
        if (code === 'GEOJSON_FILE_TYPE_INVALID') return 'import.geo.file';
        if (code === 'GEOJSON_FILE_TOO_LARGE') return 'import.geo.size';
        if (code === 'IMPORT_ITEM_LIMIT_EXCEEDED') return 'import.geo.limit';
        if (code === 'GEOJSON_FEATURES_REQUIRED') return 'import.geo.required';
        if (code === 'GEOJSON_SCHEMA_VERSION_UNSUPPORTED') {
          return 'import.geo.version';
        }
        if (code === 'GEOJSON_UNSUPPORTED_CRS') return 'import.geo.crs';
        if (code === 'GEOJSON_FILE_READ_FAILED') return 'import.geo.read';
        if (code === 'GEOJSON_INVALID_JSON') return 'import.geo.syntax';
        if (code === 'GEOJSON_FEATURE_COLLECTION_REQUIRED') {
          return 'import.geo.collection';
        }
        return 'import.geo.invalid';
      }

      function create(options) {
        const config = options || {};
        const interchangeState = config.state;
        const canUse = typeof config.canUse === 'function' ? config.canUse : function() { return false; };
        const canExport = typeof config.canExport === 'function'
          ? config.canExport : function() { return true; };
        const canStartImport = typeof config.canStartImport === 'function'
          ? config.canStartImport : function() { return true; };
        const isSettingsOpen = typeof config.isSettingsOpen === 'function'
          ? config.isSettingsOpen : function() { return false; };
        const getPins = typeof config.getPins === 'function' ? config.getPins : function() { return []; };
        const geoJsonCore = config.geoJsonCore;
        const documentApi = config.documentApi;
        const urlApi = config.urlApi;
        const BlobCtor = config.BlobCtor;
        const now = typeof config.now === 'function' ? config.now : function() { return new Date(); };
        const onStatus = interchangeFeedback(documentApi, 'geojson-operation-status', config.onStatus);
        const onError = interchangeFeedback(documentApi, 'geojson-operation-error', config.onError);
        const onBusy = typeof config.onBusy === 'function' ? config.onBusy : function() {};
        const onPreview = typeof config.onPreview === 'function' ? config.onPreview : function() {};

        function hasOwnedJob() {
          return !!(interchangeState.loading || interchangeState.job
            || interchangeState.controller || interchangeState.registering);
        }

        function setBusy(value) {
          interchangeState.loading = !!value;
          onBusy(!!value);
        }

        function requireAccess() {
          if (canUse()) return true;
          onError('import.geo.edit');
          return false;
        }

        function exportPins() {
          onError('');
          onStatus('');
          if (!requireAccess()) return false;
          if (!canExport()) {
            onError('import.geo.busy');
            return false;
          }
          if (interchangeState.registering) {
            onError('import.geo.wait');
            return false;
          }
          const sourcePins = getPins();
          const pins = Array.isArray(sourcePins) ? sourcePins : [];
          let objectUrl = '';
          let anchor = null;
          try {
            const geoJsonText = geoJsonCore.serializePins(pins.slice());
            const blob = new BlobCtor([geoJsonText], { type: 'application/geo+json;charset=utf-8' });
            objectUrl = urlApi.createObjectURL(blob);
            anchor = documentApi.createElement('a');
            anchor.href = objectUrl;
            anchor.download = downloadFileName(now());
            anchor.style.display = 'none';
            documentApi.body.appendChild(anchor);
            anchor.click();
            onStatus(pins.length === 0 ? 'import.geo.zero' : 'import.geojson.exported', { count: pins.length });
            return true;
          } catch (_error) {
            onError('import.geo.exportError');
            return false;
          } finally {
            if (anchor) {
              if (typeof anchor.remove === 'function') anchor.remove();
              else if (documentApi.body && typeof documentApi.body.removeChild === 'function') {
                try { documentApi.body.removeChild(anchor); } catch (_error) {}
              }
            }
            if (objectUrl) {
              try { urlApi.revokeObjectURL(objectUrl); } catch (_error) {}
            }
          }
        }

        function validateFile(file) {
          let name = '';
          let type = '';
          let size = 0;
          try {
            name = text(file && file.name).trim();
            type = text(file && file.type).trim().toLowerCase();
            size = Number(file && file.size);
          } catch (_error) {
            throw Object.assign(new Error('Invalid GeoJSON file.'), { code: 'GEOJSON_FILE_TYPE_INVALID' });
          }
          const extensionAccepted = /\.(?:geojson|json)$/i.test(name);
          const mimeAccepted = ACCEPTED_MIME_TYPES.indexOf(type) !== -1;
          if (!file || (!extensionAccepted && !mimeAccepted)) {
            throw Object.assign(new Error('Invalid GeoJSON file.'), { code: 'GEOJSON_FILE_TYPE_INVALID' });
          }
          if (!Number.isFinite(size) || size < 0 || size > MAX_FILE_BYTES) {
            throw Object.assign(new Error('GeoJSON file is too large.'), { code: 'GEOJSON_FILE_TOO_LARGE' });
          }
          if (typeof file.text !== 'function') {
            throw Object.assign(new Error('GeoJSON file cannot be read.'), { code: 'GEOJSON_FILE_READ_FAILED' });
          }
        }

        function abandonIfInactive(token) {
          if (token !== interchangeState.requestToken) return true;
          if (canUse() && isSettingsOpen()) return false;
          interchangeState.job = null;
          setBusy(false);
          return true;
        }

        function importFile(file) {
          onError('');
          onStatus('');
          if (!requireAccess()) return Promise.resolve(null);
          if (!canStartImport()) {
            onError('import.csv.otherBusy');
            return Promise.resolve(null);
          }
          if (hasOwnedJob()) {
            onError('import.geo.close');
            return Promise.resolve(null);
          }
          const token = Number(interchangeState.requestToken || 0) + 1;
          interchangeState.requestToken = token;
          interchangeState.job = null;
          setBusy(true);
          return Promise.resolve().then(function() {
            validateFile(file);
            return file.text();
          }).catch(function(error) {
            if (error && /^GEOJSON_FILE_/.test(text(error.code))) throw error;
            throw Object.assign(new Error('GeoJSON file read failed.'), { code: 'GEOJSON_FILE_READ_FAILED' });
          }).then(function(geoJsonText) {
            if (abandonIfInactive(token)) return null;
            const job = geoJsonCore.buildImportJob(geoJsonText);
            if (abandonIfInactive(token)) return null;
            if (job && job.empty === true) {
              interchangeState.job = null;
              interchangeState.controller = null;
              interchangeState.registering = false;
              setBusy(false);
              onError('');
              onStatus('import.csv.noPins');
              return job;
            }
            interchangeState.job = job;
            setBusy(false);
            onStatus('import.geojson.loaded', { count: job.items.length });
            onPreview(job);
            return job;
          }).catch(function(error) {
            if (token !== interchangeState.requestToken) return null;
            interchangeState.job = null;
            interchangeState.controller = null;
            interchangeState.registering = false;
            setBusy(false);
            onError(safeImportMessage(error));
            return null;
          });
        }

        function handleFileSelected(event) {
          const input = event && event.target;
          let file = null;
          try {
            file = input && input.files && input.files.length ? input.files[0] : null;
          } catch (_error) {
            file = null;
          }
          if (input) input.value = '';
          if (!file) return Promise.resolve(null);
          return importFile(file);
        }

        function invalidate() {
          interchangeState.requestToken = Number(interchangeState.requestToken || 0) + 1;
          interchangeState.job = null;
          interchangeState.controller = null;
          interchangeState.registering = false;
          setBusy(false);
        }

        return {
          exportPins: exportPins,
          importFile: importFile,
          handleFileSelected: handleFileSelected,
          invalidate: invalidate
        };
      }

      return { MAX_FILE_BYTES: MAX_FILE_BYTES, create: create };
    })();

    // Refresh visible feedback only, without repeating callbacks, downloads or file reads.
    function interchangeFeedback(documentApi, elementId, notify) {
      let messageId = '';
      let params;
      if (documentApi && documentApi.addEventListener) {
        documentApi.addEventListener('dtp:languagechange', function() {
          const element = documentApi.getElementById(elementId);
          if (messageId && element && element.textContent) element.textContent = DtpI18n.t(messageId, params);
        });
      }
      return function(id, values) {
        messageId = id;
        params = values;
        if (typeof notify === 'function') notify(id ? DtpI18n.t(id, values) : '');
      };
    }
