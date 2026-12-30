// ============================================================
// Input presets
// ============================================================

function normalizeInputPresetEnabled_(value) {
  if (value === false) return false;
  const normalized = String(value == null ? '' : value).trim().toLowerCase();
  if (normalized === 'false' || normalized === '0') return false;
  return true;
}

function normalizeInputPresetMode_(value, allowedModes, errorCode) {
  const mode = String(value || '').trim().toLowerCase();
  if (allowedModes.indexOf(mode) === -1) {
    return serverFailure_(errorCode);
  }
  return { ok: true, value: mode };
}

function normalizeInputPresetForSave_(source) {
  const data = source || {};
  const name = String(data.name || '').trim();
  if (!name) return serverFailure_('PRESET_NAME_REQUIRED');
  if (name.length > INPUT_PRESET_NAME_MAX_LENGTH) {
    return serverFailure_('PRESET_NAME_TOO_LONG', { limit: INPUT_PRESET_NAME_MAX_LENGTH });
  }

  const tagsModeResult = normalizeInputPresetMode_(data.tagsMode, ['keep', 'set', 'clear'], 'PRESET_TAGS_MODE_INVALID');
  if (!tagsModeResult.ok) return tagsModeResult;
  const colorModeResult = normalizeInputPresetMode_(data.colorMode, ['keep', 'set'], 'PRESET_COLOR_MODE_INVALID');
  if (!colorModeResult.ok) return colorModeResult;
  const iconModeResult = normalizeInputPresetMode_(data.iconMode, ['keep', 'set'], 'PRESET_ICON_MODE_INVALID');
  if (!iconModeResult.ok) return iconModeResult;
  const statusModeResult = normalizeInputPresetMode_(data.statusMode, ['keep', 'set', 'clear'], 'PRESET_STATUS_MODE_INVALID');
  if (!statusModeResult.ok) return statusModeResult;

  const tagsMode = tagsModeResult.value;
  const colorMode = colorModeResult.value;
  const iconMode = iconModeResult.value;
  const statusMode = statusModeResult.value;
  if (tagsMode === 'keep' && colorMode === 'keep' && iconMode === 'keep' && statusMode === 'keep') {
    return serverFailure_('PRESET_NO_CHANGES');
  }

  let tags = [];
  if (tagsMode === 'set') {
    try {
      tags = PinData.normalizeTags(data.tags);
    } catch (_error) {
      return serverFailure_('PRESET_TAG_LIMIT');
    }
  }

  let color = null;
  if (colorMode === 'set') {
    color = String(data.color || '').trim().toLowerCase();
    if (!SAFE_COLOR_RE.test(color)) {
      return serverFailure_('PRESET_COLOR_INVALID');
    }
  }

  let icon = null;
  if (iconMode === 'set') {
    icon = String(data.icon || '').trim().toLowerCase();
    if (PinData.ICON_OPTIONS.indexOf(icon) === -1) {
      return serverFailure_('PRESET_ICON_INVALID');
    }
  }

  let status = null;
  if (statusMode === 'set') {
    try {
      status = PinData.normalizeStatus(data.status);
    } catch (_error) {
      return serverFailure_('PRESET_STATUS_INVALID');
    }
    if (!status) return serverFailure_('PRESET_STATUS_REQUIRED');
  }

  return {
    ok: true,
    preset: {
      presetId: String(data.presetId || '').trim(),
      name: name,
      enabled: normalizeInputPresetEnabled_(data.enabled),
      orderIndex: Number(data.orderIndex),
      tagsMode: tagsMode,
      tags: tags,
      colorMode: colorMode,
      color: color,
      iconMode: iconMode,
      icon: icon,
      statusMode: statusMode,
      status: status,
      createdAt: data.createdAt ? String(data.createdAt) : '',
      updatedAt: data.updatedAt ? String(data.updatedAt) : ''
    }
  };
}

function inputPresetRowToSource_(row, fallbackOrderIndex) {
  return {
    presetId: row[0],
    name: row[1],
    enabled: row[2],
    orderIndex: Number.isFinite(Number(row[3])) ? Number(row[3]) : fallbackOrderIndex,
    tagsMode: row[4],
    tags: PinData.deserializeTags(row[5] || ''),
    colorMode: row[6],
    color: row[7] || null,
    iconMode: row[8],
    icon: row[9] || null,
    statusMode: row[10],
    status: row[11] || null,
    createdAt: row[12],
    updatedAt: row[13]
  };
}

function inputPresetRowToModel_(row, fallbackOrderIndex) {
  const result = normalizeInputPresetForSave_(inputPresetRowToSource_(row, fallbackOrderIndex));
  if (!result.ok) {
    throw new Error('Invalid input_presets row: ' + result.errorCode);
  }
  return result.preset;
}

function inputPresetToRow_(preset) {
  return [
    preset.presetId,
    preset.name,
    preset.enabled,
    preset.orderIndex,
    preset.tagsMode,
    preset.tagsMode === 'set' ? PinData.serializeTags(preset.tags) : '',
    preset.colorMode,
    preset.colorMode === 'set' ? preset.color : '',
    preset.iconMode,
    preset.iconMode === 'set' ? preset.icon : '',
    preset.statusMode,
    preset.statusMode === 'set' ? preset.status : '',
    preset.createdAt,
    preset.updatedAt
  ];
}

function readInputPresetRows_(sheet) {
  const rowCount = Math.max(0, sheet.getLastRow() - 1);
  if (rowCount === 0) return [];
  return sheet.getRange(2, 1, rowCount, INPUT_PRESET_COLUMN_COUNT).getValues();
}

function inputPresetEntriesFromRows_(rows) {
  const entries = [];
  const seenIds = {};
  rows.forEach(function(row, index) {
    const presetId = String(row && row[0] || '').trim();
    if (!presetId) return;
    if (seenIds[presetId]) {
      throw new Error('Duplicate presetId in input_presets.');
    }
    seenIds[presetId] = true;
    entries.push({ rowIndex: index, rowNumber: index + 2, model: inputPresetRowToModel_(row, index) });
  });
  return entries;
}

function compareInputPresets_(left, right) {
  const orderDifference = Number(left.orderIndex) - Number(right.orderIndex);
  if (orderDifference !== 0) return orderDifference;
  const nameDifference = String(left.name).localeCompare(String(right.name), 'ja');
  if (nameDifference !== 0) return nameDifference;
  return String(left.presetId).localeCompare(String(right.presetId), 'ja');
}

function sortedInputPresetModels_(entries) {
  return entries.map(function(entry) { return entry.model; }).sort(compareInputPresets_);
}

function listInputPresets(data) {
  requireAction_('pin.create', data);
  const sheet = openInputPresetsSheet_();
  const entries = inputPresetEntriesFromRows_(readInputPresetRows_(sheet));
  return { ok: true, presets: sortedInputPresetModels_(entries) };
}

function saveInputPreset(data) {
  requireAction_('map.manage', data);
  const payload = data || {};
  const requestedPresetId = String(payload.presetId || '').trim();

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openInputPresetsSheet_();
    const rows = readInputPresetRows_(sheet);
    const entries = inputPresetEntriesFromRows_(rows);
    let existing = null;
    for (var i = 0; i < entries.length; i += 1) {
      if (entries[i].model.presetId === requestedPresetId) {
        existing = entries[i];
        break;
      }
    }
    if (requestedPresetId && !existing) {
      return serverFailure_('PRESET_NOT_FOUND');
    }
    if (!existing && entries.length >= MAX_INPUT_PRESETS) {
      return serverFailure_('PRESET_LIMIT', { limit: MAX_INPUT_PRESETS });
    }

    const source = Object.assign({}, existing ? existing.model : {}, payload);
    const normalized = normalizeInputPresetForSave_(source);
    if (!normalized.ok) return normalized;

    const now = currentUpdatedAt_();
    const preset = normalized.preset;
    preset.presetId = existing ? existing.model.presetId : Utilities.getUuid();
    preset.createdAt = existing ? existing.model.createdAt : now;
    preset.updatedAt = now;
    if (existing) {
      preset.orderIndex = existing.model.orderIndex;
    } else {
      const requestedOrderIndex = Number(payload.orderIndex);
      const tailOrderIndex = entries.reduce(function(maximum, entry) {
        const savedOrderIndex = Number(entry.model.orderIndex);
        return Number.isFinite(savedOrderIndex) ? Math.max(maximum, savedOrderIndex) : maximum;
      }, -1) + 1;
      preset.orderIndex = Number.isInteger(requestedOrderIndex) && requestedOrderIndex >= 0
        ? requestedOrderIndex
        : tailOrderIndex;
    }

    const rowNumber = existing ? existing.rowNumber : rows.length + 2;
    if (rowNumber > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), rowNumber - sheet.getMaxRows());
    }
    sheet.getRange(rowNumber, 1, 1, INPUT_PRESET_COLUMN_COUNT).setValues([inputPresetToRow_(preset)]);
    return { ok: true, preset: preset };
  });
}

function deleteInputPreset(data) {
  requireAction_('map.manage', data);
  const presetId = String(data && data.presetId || '').trim();
  if (!presetId) return serverFailure_('PRESET_ID_REQUIRED');

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openInputPresetsSheet_();
    const snapshot = readFormulaPreservingDataRows_(sheet, INPUT_PRESET_COLUMN_COUNT);
    const entries = inputPresetEntriesFromRows_(snapshot.values);
    let deleted = null;
    entries.forEach(function(entry) {
      entry.outputRow = snapshot.outputRows[entry.rowIndex].slice();
      if (entry.model.presetId === presetId) deleted = entry;
    });
    if (!deleted) return serverFailure_('PRESET_NOT_FOUND');

    const keptEntries = entries.filter(function(entry) {
      return entry.model.presetId !== presetId;
    }).sort(function(left, right) {
      return compareInputPresets_(left.model, right.model);
    });
    const outputRows = keptEntries.map(function(entry, index) {
      entry.model.orderIndex = index;
      const fixedWidth = inputPresetToRow_(entry.model);
      fixedWidth.forEach(function(value, columnIndex) {
        entry.outputRow[columnIndex] = value;
      });
      return entry.outputRow;
    });
    rewriteFixedWidthDataRows_(sheet, INPUT_PRESET_COLUMN_COUNT, snapshot.values.length, outputRows);
    return {
      ok: true,
      preset: deleted.model,
      presets: keptEntries.map(function(entry) { return entry.model; })
    };
  });
}

function updateInputPresetOrder(data) {
  requireAction_('map.manage', data);
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openInputPresetsSheet_();
    const rows = readInputPresetRows_(sheet);
    const entries = inputPresetEntriesFromRows_(rows);
    const requestedIds = data && data.presetIds;
    if (!Array.isArray(requestedIds)) {
      return serverFailure_('PRESET_ORDER_INVALID');
    }

    const normalizedIds = [];
    const requestedIdSet = {};
    for (var i = 0; i < requestedIds.length; i += 1) {
      const presetId = String(requestedIds[i] || '').trim();
      if (!presetId || requestedIdSet[presetId]) {
        return serverFailure_('PRESET_DUPLICATE_ID');
      }
      requestedIdSet[presetId] = true;
      normalizedIds.push(presetId);
    }

    const savedIdSet = {};
    entries.forEach(function(entry) { savedIdSet[entry.model.presetId] = true; });
    if (normalizedIds.length !== entries.length || normalizedIds.some(function(presetId) { return !savedIdSet[presetId]; })) {
      return serverFailure_('PRESET_ORDER_MISMATCH');
    }

    const orderById = {};
    normalizedIds.forEach(function(presetId, index) { orderById[presetId] = index; });
    const orderValues = rows.map(function(row) {
      const presetId = String(row && row[0] || '').trim();
      return [presetId ? orderById[presetId] : row[3]];
    });
    if (orderValues.length > 0) {
      sheet.getRange(2, 4, orderValues.length, 1).setValues(orderValues);
    }
    entries.forEach(function(entry) {
      entry.model.orderIndex = orderById[entry.model.presetId];
    });
    return { ok: true, presets: sortedInputPresetModels_(entries) };
  });
}
