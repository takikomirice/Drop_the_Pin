    function isHeicFile(file) {
      if (!file) return false;
      const type = String(file.type || '').toLowerCase();
      const name = String(file.name || '');
      return type === 'image/heic' || type === 'image/heif' || /\.(?:heic|heif)$/i.test(name);
    }

    function normalizeJpegFileName(name) {
      const base = String(name || '').replace(/\.(?:heic|heif)$/i, '').trim();
      return (base && base !== '.' ? base : 'image') + '.jpg';
    }

    function rationalToNumber(value) {
      if (typeof value === 'number') return Number.isFinite(value) ? value : null;
      if (typeof value === 'string' && value.trim() !== '') {
        const numberValue = Number(value);
        return Number.isFinite(numberValue) ? numberValue : null;
      }
      if (Array.isArray(value) && value.length === 2 && !Array.isArray(value[0])) {
        const numerator = Number(value[0]);
        const denominator = Number(value[1]);
        return Number.isFinite(numerator) && Number.isFinite(denominator) && denominator !== 0
          ? numerator / denominator
          : null;
      }
      if (value && typeof value === 'object') {
        const numerator = Number(value.numerator != null ? value.numerator : value[0]);
        const denominator = Number(value.denominator != null ? value.denominator : value[1]);
        return Number.isFinite(numerator) && Number.isFinite(denominator) && denominator !== 0
          ? numerator / denominator
          : null;
      }
      return null;
    }

    function gpsValueToDecimal(value, ref) {
      let decimal = null;
      if (Array.isArray(value) && value.length >= 3) {
        const parts = value.slice(0, 3).map(rationalToNumber);
        if (parts.every(part => part != null) && parts[1] >= 0 && parts[1] < 60 && parts[2] >= 0 && parts[2] < 60) {
          decimal = Math.abs(parts[0]) + parts[1] / 60 + parts[2] / 3600;
          if (parts[0] < 0) decimal = -decimal;
        }
      } else {
        decimal = rationalToNumber(value);
      }
      if (decimal == null || !Number.isFinite(decimal)) return null;
      const normalizedRef = String(Array.isArray(ref) ? ref[0] : (ref || '')).trim().toUpperCase();
      if (normalizedRef === 'S' || normalizedRef === 'W') return -Math.abs(decimal);
      if (normalizedRef === 'N' || normalizedRef === 'E') return Math.abs(decimal);
      return decimal;
    }

    function tagValue(tag) {
      if (tag == null) return null;
      if (typeof tag !== 'object' || Array.isArray(tag)) return tag;
      if (Object.prototype.hasOwnProperty.call(tag, 'value')) return tag.value;
      if (Object.prototype.hasOwnProperty.call(tag, 'description')) return tag.description;
      return tag;
    }

    function normalizeGpsResult(tags) {
      const source = tags || {};
      const gps = source.gps || {};
      const latTag = gps.Latitude != null ? gps.Latitude : source.GPSLatitude;
      const lngTag = gps.Longitude != null ? gps.Longitude : source.GPSLongitude;
      if (latTag == null && lngTag == null) {
        return { status: 'no-gps', lat: null, lng: null };
      }
      const lat = gpsValueToDecimal(tagValue(latTag), tagValue(source.GPSLatitudeRef));
      const lng = gpsValueToDecimal(tagValue(lngTag), tagValue(source.GPSLongitudeRef));
      if (lat == null || lng == null || lat < -90 || lat > 90 || lng < -180 || lng > 180) {
        return { status: 'invalid-gps', lat: null, lng: null };
      }
      return { status: 'success', lat: lat, lng: lng };
    }

    function isUnsupportedMetadataError(error) {
      const message = String(error && error.message ? error.message : error || '');
      return /invalid image format|unsupported (?:image |file )?format|format (?:is )?not supported|unknown image format/i.test(message);
    }

    async function readHeicMetadata(file, reader) {
      if (!reader || typeof reader.load !== 'function') {
        return { status: 'unsupported', lat: null, lng: null, capturedAt: '' };
      }
      try {
        const tags = await reader.load(file, { expanded: true });
        const gps = normalizeGpsResult(tags);
        const dateTag = tags && tags.exif && tags.exif.DateTimeOriginal != null
          ? tags.exif.DateTimeOriginal
          : tags && tags.DateTimeOriginal;
        return {
          status: gps.status,
          lat: gps.lat,
          lng: gps.lng,
          capturedAt: parseExifDateTimeOriginal(tagValue(dateTag))
        };
      } catch (error) {
        return {
          status: isUnsupportedMetadataError(error) ? 'unsupported' : 'read-failed',
          lat: null,
          lng: null,
          capturedAt: ''
        };
      }
    }

    async function convertHeicToJpeg(file, converter, FileCtor) {
      if (typeof converter !== 'function' || typeof FileCtor !== 'function') {
        throw new Error(DtpI18n.t('edit.thisBrowserCannotConvertHeic'));
      }
      const converted = await converter({ blob: file, type: 'image/jpeg', quality: 0.9 });
      const firstFrame = Array.isArray(converted) ? converted[0] : converted;
      if (!(firstFrame instanceof Blob)) throw new Error(DtpI18n.t('edit.heicJpegFailed'));
      return new FileCtor([firstFrame], normalizeJpegFileName(file.name), {
        type: 'image/jpeg',
        lastModified: Number(file.lastModified || Date.now())
      });
    }

    async function prepareUploadPhoto(file, deps) {
      const options = deps || {};
      if (!isHeicFile(file)) {
        try {
          const rawGps = options.readStandardGps ? await options.readStandardGps(file) : null;
          const gps = rawGps && rawGps.status
            ? rawGps
            : normalizeGpsResult(rawGps ? { gps: { Latitude: rawGps.lat, Longitude: rawGps.lng } } : {});
          const capturedAt = options.readStandardDate ? await options.readStandardDate(file) : '';
          return {
            originalFile: file,
            uploadFile: file,
            metadataStatus: gps.status,
            lat: gps.lat,
            lng: gps.lng,
            capturedAt: capturedAt || '',
            conversionError: ''
          };
        } catch (_error) {
          return {
            originalFile: file, uploadFile: file, metadataStatus: 'read-failed',
            lat: null, lng: null, capturedAt: '', conversionError: ''
          };
        }
      }

      const metadata = await readHeicMetadata(file, options.metadataReader);
      try {
        const uploadFile = await convertHeicToJpeg(file, options.converter, options.FileCtor);
        return {
          originalFile: file,
          uploadFile: uploadFile,
          metadataStatus: metadata.status,
          lat: metadata.lat,
          lng: metadata.lng,
          capturedAt: metadata.capturedAt,
          conversionError: ''
        };
      } catch (error) {
        return {
          originalFile: file,
          uploadFile: null,
          metadataStatus: 'conversion-failed',
          lat: metadata.lat,
          lng: metadata.lng,
          capturedAt: metadata.capturedAt,
          conversionError: error && error.message ? error.message : String(error)
        };
      }
    }

    async function prepareMultiPhotoFile(file, details) {
      const kind = details && details.kind;
      if (kind === 'heic') {
        const metadata = await readHeicMetadata(
          file,
          typeof ExifReader !== 'undefined' ? ExifReader : null
        );
        try {
          const uploadFile = await convertHeicToJpeg(
            file,
            typeof HeicTo === 'function' ? HeicTo : null,
            typeof File === 'function' ? File : null
          );
          return {
            originalFile: file,
            uploadFile: uploadFile,
            metadataStatus: metadata.status,
            conversionStatus: 'succeeded',
            lat: metadata.lat,
            lng: metadata.lng,
            capturedAt: metadata.capturedAt
          };
        } catch (_error) {
          return {
            originalFile: file,
            uploadFile: null,
            metadataStatus: metadata.status,
            conversionStatus: 'failed',
            lat: metadata.lat,
            lng: metadata.lng,
            capturedAt: metadata.capturedAt
          };
        }
      }

      let gps = { status: 'no-gps', lat: null, lng: null };
      let capturedAt = '';
      let metadataReadFailed = false;
      try {
        gps = await readExifGps(file);
      } catch (_error) {
        metadataReadFailed = true;
      }
      try {
        capturedAt = await readExifDateTimeOriginal(file);
      } catch (_error) {
        metadataReadFailed = true;
      }
      return {
        originalFile: file,
        uploadFile: file,
        metadataStatus: metadataReadFailed ? 'read-failed' : (gps.status || 'no-gps'),
        conversionStatus: 'not-needed',
        lat: gps.lat,
        lng: gps.lng,
        capturedAt: capturedAt || ''
      };
    }

    function readExifGps(file) {
      return new Promise(resolve => {
        EXIF.getData(file, function() {
          resolve(normalizeGpsResult({
            GPSLatitude: EXIF.getTag(this, 'GPSLatitude'),
            GPSLatitudeRef: EXIF.getTag(this, 'GPSLatitudeRef'),
            GPSLongitude: EXIF.getTag(this, 'GPSLongitude'),
            GPSLongitudeRef: EXIF.getTag(this, 'GPSLongitudeRef')
          }));
        });
      });
    }

    function parseExifDateTimeOriginal(value) {
      const match = String(value || '').trim().match(/^(\d{4}):(\d{2}):(\d{2})\s+(\d{2}):(\d{2})(?::\d{2})?$/);
      if (!match) return '';
      return match[1] + '-' + match[2] + '-' + match[3] + 'T' + match[4] + ':' + match[5];
    }

    function readExifDateTimeOriginal(file) {
      return new Promise(resolve => {
        if (!file) {
          resolve('');
          return;
        }
        EXIF.getData(file, function() {
          resolve(parseExifDateTimeOriginal(EXIF.getTag(this, 'DateTimeOriginal')));
        });
      });
    }

    async function fillUploadEventAtFromExif(showMessage) {
      const selectionToken = state.upload.selectionToken;
      const originalFile = state.upload.originalFile;
      const value = state.upload.capturedAt || await readExifDateTimeOriginal(originalFile);
      if (selectionToken !== state.upload.selectionToken || originalFile !== state.upload.originalFile) return;
      if (value) {
        document.getElementById('upload-event-at').value = value;
      } else if (showMessage) {
        showAppNotification({ get title() { return DtpI18n.t('edit.couldNotReadCaptureTime'); }, get message() { return DtpI18n.t('edit.exifReadFailed'); } });
      }
    }

    function refreshUploadPhotoStatus() {
      const element = document.getElementById('upload-photo-status');
      let message = '';
      let className = '';
      if (state.upload.converting) {
        message = DtpI18n.t('edit.convertingHeicPhoto');
        className = 'is-info';
      } else if (state.upload.metadataStatus === 'conversion-failed') {
        message = DtpI18n.t('edit.heicConversionFailedChooseAnotherPhoto');
        className = 'is-error';
      } else if (state.upload.metadataStatus === 'success') {
        message = DtpI18n.t('edit.locationReadFromPhoto');
        className = 'is-success';
      } else if (state.upload.metadataStatus === 'no-gps') {
        message = DtpI18n.t('edit.noGpsDataChooseALocation');
        className = 'is-info';
      } else if (state.upload.metadataStatus === 'unsupported') {
        message = DtpI18n.t('edit.unsupportedGpsFormat');
        className = 'is-warning';
      } else if (state.upload.metadataStatus === 'invalid-gps') {
        message = DtpI18n.t('edit.invalidGps');
        className = 'is-warning';
      } else if (state.upload.metadataStatus === 'read-failed') {
        message = DtpI18n.t('edit.couldNotReadPhotoLocation');
        className = 'is-warning';
      }
      element.textContent = message;
      element.className = className;
    }

    function refreshUploadSubmitState() {
      const disabled = !!state.upload.converting || !!state.upload.conversionError || !!state.upload.saving;
      const photoSelectionDisabled = !!state.upload.converting || !!state.upload.saving;
      const fileDrop = document.getElementById('file-drop');
      const fileInput = document.getElementById('file-input');
      document.getElementById('upload-submit').disabled = disabled;
      document.getElementById('upload-save-unplaced').disabled = disabled;
      if (fileDrop) fileDrop.disabled = photoSelectionDisabled;
      if (fileInput) fileInput.disabled = photoSelectionDisabled;
      if (typeof refreshUploadPositionControls === 'function') refreshUploadPositionControls();
      if (typeof refreshMultiPhotoButtonState === 'function') refreshMultiPhotoButtonState();
      if (state.accessExpired && state.uploadDraft) lockPinDraft('upload');
    }

    function refreshUploadFormState() {
      const status = document.getElementById('upload-form-status');
      if (status) {
        DtpI18n.bind(status, () => { status.textContent = state.upload.saving
          ? DtpI18n.t('edit.savingUpload')
          : (state.upload.saveError || ''); });
        status.className = state.upload.saving ? 'is-saving' : (state.upload.saveError ? 'is-error' : '');
      }
      const cancel = document.getElementById('upload-cancel');
      if (cancel) cancel.disabled = !!state.upload.saving;
      refreshUploadSubmitState();
    }

    async function jpegForManualOrientation(file) {
      // After reading GPS and capture time, disable EXIF APP1 only in the rendering copy.
      // Apply the orientation, including mirroring, once using Canvas.
      const header = new DataView(await file.arrayBuffer());
      if (header.byteLength < 2 || header.getUint16(0) !== 0xffd8) return file;
      let offset = 2;
      while (offset + 4 <= header.byteLength && header.getUint8(offset) === 0xff) {
        const marker = header.getUint8(++offset);
        if (marker === 0xff) continue; // Marker padding
        if (marker === 0xda || marker === 0xd9) break; // Image data or end of file
        const length = header.getUint16(++offset);
        if (length < 2 || offset + length > header.byteLength) break;
        if (marker === 0xe1 && length >= 8
            && header.getUint32(offset + 2) === 0x45786966 && header.getUint16(offset + 6) === 0) {
          header.setUint8(offset + 2, 0); // Remove only the EXIF signature and keep other segments.
        }
        offset += length;
      }
      return new Blob([header], { type: 'image/jpeg' });
    }

    async function resizeWithOrientation(file, maxSize) {
      const orientation = Number(EXIF.getTag(file, 'Orientation'));
      const source = [2, 3, 4, 5, 6, 7, 8].includes(orientation) ? await jpegForManualOrientation(file) : file;
      const url = URL.createObjectURL(source);
      try {
        const image = new Image();
        image.src = url;
        await image.decode();
        const canvas = document.createElement('canvas');
        const rotated = [5, 6, 7, 8].includes(orientation);
        const scale = Math.min(maxSize / Math.max(image.width, image.height), 1);
        const drawWidth = Math.max(1, Math.round(image.width * scale));
        const drawHeight = Math.max(1, Math.round(image.height * scale));
        canvas.width = rotated ? drawHeight : drawWidth;
        canvas.height = rotated ? drawWidth : drawHeight;
        const ctx = canvas.getContext('2d');
        switch (orientation) {
          case 2: ctx.transform(-1, 0, 0, 1, canvas.width, 0); break;
          case 3: ctx.transform(-1, 0, 0, -1, canvas.width, canvas.height); break;
          case 4: ctx.transform(1, 0, 0, -1, 0, canvas.height); break;
          case 5: ctx.transform(0, 1, 1, 0, 0, 0); break;
          case 6: ctx.transform(0, 1, -1, 0, canvas.width, 0); break;
          case 7: ctx.transform(0, -1, -1, 0, canvas.width, canvas.height); break;
          case 8: ctx.transform(0, -1, 1, 0, 0, canvas.height); break;
        }
        ctx.drawImage(image, 0, 0, drawWidth, drawHeight);
        return canvas.toDataURL('image/jpeg', 0.85);
      } finally {
        URL.revokeObjectURL(url);
      }
    }

    async function handleUploadPhotoSelected(event) {
      const file = event.target.files[0];
      if (!file) return;
      if (clearUploadPhotoState() === false) return;
      state.upload.photoSaveIdentity = createSinglePhotoSaveIdentity();
      const selectionToken = state.upload.selectionToken;
      state.upload.originalFile = file;
      state.upload.converting = isHeicFile(file);
      state.upload.metadataStatus = 'idle';
      state.upload.conversionError = '';
      if (!document.getElementById('upload-title').value.trim()) {
        document.getElementById('upload-title').value = file.name.replace(/\.[^.]+$/, '');
      }
      setActionButtonLabel('file-drop', file.name);
      document.getElementById('file-drop').classList.add('has-file');
      refreshUploadPhotoStatus();
      refreshUploadSubmitState();

      const prepared = await prepareUploadPhoto(file, {
        metadataReader: typeof ExifReader !== 'undefined' ? ExifReader : null,
        converter: typeof HeicTo === 'function' ? HeicTo : null,
        FileCtor: typeof File === 'function' ? File : null,
        readStandardGps: readExifGps,
        readStandardDate: readExifDateTimeOriginal
      });
      if (selectionToken !== state.upload.selectionToken) return;

      state.upload.originalFile = prepared.originalFile;
      state.upload.uploadFile = prepared.uploadFile;
      state.upload.lat = prepared.lat;
      state.upload.lng = prepared.lng;
      state.upload.capturedAt = prepared.capturedAt;
      state.upload.metadataStatus = prepared.metadataStatus;
      state.upload.conversionError = prepared.conversionError;
      state.upload.converting = false;

      if (prepared.uploadFile) {
        state.upload.previewUrl = URL.createObjectURL(prepared.uploadFile);
        const preview = document.getElementById('upload-preview');
        if (typeof updatePhotoViewerTrigger === 'function') {
          updatePhotoViewerTrigger(
            document.getElementById('upload-preview-trigger'),
            preview,
            {
              sourceUrl: state.upload.previewUrl,
              title: prepared.uploadFile.name || DtpI18n.t('edit.selectedPhoto'),
              alt: DtpI18n.t('edit.previewOfSelectedPhoto')
            }
          );
        } else {
          preview.src = state.upload.previewUrl;
          preview.style.display = 'block';
        }
        setActionButtonLabel('file-drop', prepared.uploadFile.name);
      }
      if (!document.getElementById('upload-event-at').value && prepared.capturedAt) {
        document.getElementById('upload-event-at').value = prepared.capturedAt;
      }
      if (!state.upload.positionModeManual && hasUsableUploadGps()) {
        setUploadPositionMode('photo', { manual: false });
      } else if (state.upload.positionMode === 'photo' && !hasUsableUploadGps()) {
        setUploadPositionMode('map', { manual: false });
      }
      refreshUploadPhotoStatus();
      refreshUploadSubmitState();
      refreshRenameNotes();
    }

    document.getElementById('upload-title').addEventListener('input', refreshRenameNotes);
    document.getElementById('edit-title').addEventListener('input', refreshRenameNotes);
    document.getElementById('upload-event-at-exif').addEventListener('click', function() {
      fillUploadEventAtFromExif(true).catch(showAsyncError_);
    });
    document.getElementById('edit-event-at-exif').addEventListener('click', function() {
      showAppNotification({
        get title() { return DtpI18n.t('edit.captureTimeUnavailable'); },
        get message() { return DtpI18n.t('edit.exifNewPhotoOnly'); }
      });
    });
