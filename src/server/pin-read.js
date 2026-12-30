// ============================================================
// Pin data access
// ============================================================

function startupTimingNow_() {
  if (typeof performance !== 'undefined' && performance
      && typeof performance.now === 'function') return performance.now();
  return Date.now();
}

function logStartupGasStage_(operation, stage, result, startedAt) {
  const durationMs = Math.max(0, Math.round(startupTimingNow_() - startedAt));
  if (typeof Logger !== 'undefined' && Logger && typeof Logger.log === 'function') {
    Logger.log('[startup] gas=' + operation + ' stage=' + stage
      + ' result=' + result + ' durationMs=' + durationMs);
  }
}

function measureStartupGasStage_(operation, stage, callback) {
  const startedAt = startupTimingNow_();
  try {
    const result = callback();
    logStartupGasStage_(operation, stage, 'success', startedAt);
    return result;
  } catch (caught) {
    logStartupGasStage_(operation, stage, 'failure', startedAt);
    throw caught;
  }
}

function getMapData(payload) {
  const context = payload && Object.prototype.hasOwnProperty.call(payload, '__editToken')
    ? requireActionContext_('pin.create', payload) : null;
  const totalStartedAt = startupTimingNow_();
  try {
    const sheetData = measureStartupGasStage_('getMapData', 'sheet-read', function() {
      const sheet = openMapInfoSheet_();
      if (sheet.getLastRow() === 0) return { empty: true, rows: [] };
      return { empty: false, rows: sheet.getDataRange().getValues() };
    });
    const pins = measureStartupGasStage_('getMapData', 'row-convert', function() {
      return sheetData.empty ? [] : PinData.rowsToPins(sheetData.rows);
    });
    const enrichedPins = measureStartupGasStage_('getMapData', 'drive-info', function() {
      return pins.map(function(pin) { return enrichPinWithDriveMeta_(pin); });
    });
    const response = measureStartupGasStage_('getMapData', 'response-build', function() {
      const index = context && pinAccessIndex_(context, sheetData.rows);
      return enrichedPins.map(function(pin) {
        const projected = toClientPin_(pin);
        if (index) projected.permissions = index.permissions(pin.id);
        return projected;
      });
    });
    logStartupGasStage_('getMapData', 'total', 'success', totalStartedAt);
    return response;
  } catch (caught) {
    logStartupGasStage_('getMapData', 'total', 'failure', totalStartedAt);
    throw caught;
  }
}

function toClientPin_(pin) {
  const projected = Object.assign({}, pin, { hasAudio: Boolean(pin.audioId) });
  delete projected.audioId;
  return projected;
}

function getPinDriveMeta(payload) {
  assertEditToken_(payload);
  const pinId = String(payload && payload.pinId || '').trim();
  if (!pinId) return { ok: false, folderUrl: '', error: 'missing_pin_id' };

  const sheet = openMapInfoSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { ok: false, folderUrl: '', error: 'pin_not_found' };

  const pinDriveRows = sheet.getRange(2, 7, lastRow - 1, 3).getValues();
  const pinDriveRow = pinDriveRows.find(function(row) {
    return row[2] === pinId;
  });
  if (!pinDriveRow) return { ok: false, folderUrl: '', error: 'pin_not_found' };

  const fileId = String(pinDriveRow[0] || '').trim();
  if (!fileId) return { ok: true, folderUrl: '' };

  try {
    return { ok: true, folderUrl: getParentFolderUrlByFileId_(fileId) };
  } catch (error) {
    if (typeof Logger !== 'undefined' && Logger.log) {
      Logger.log('getPinDriveMeta: drive lookup failed');
    }
    return { ok: false, folderUrl: '', error: 'drive_meta_unavailable' };
  }
}
