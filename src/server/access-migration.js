// A trusted operator must match the original installation record independently.
// Neither bindContainer_ nor any web request can provision these attestations.
const MIGRATION_INSTALLER_KEY_ = 'DTP_MIGRATION_INSTALLER_V1';

function privateInstallation_() {
  const { active, effective } = readIdentity_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scriptId = ScriptApp.getScriptId();
  const spreadsheetId = ss.getId();
  if (!active || active !== effective || !validContainerId_(scriptId) || !validContainerId_(spreadsheetId)) throw Error();
  const binding = { scriptId, spreadsheetId, installerHash: sha256Hex_(active) };
  const current = readContainerBinding_();
  if ((current && JSON.stringify(current) !== JSON.stringify(binding))
      || SpreadsheetApp.openById(spreadsheetId).getId() !== spreadsheetId) throw Error();
  return { ss, binding, current, active, properties: PropertiesService.getScriptProperties() };
}

// The editor's active parent is required before waiting and again inside the lock.
// Avoid returning provider messages, user identifiers or the contents of config.
function privateInstallationStep_(argumentCount, inspect, apply, failure) {
  try {
    if (argumentCount) throw Error();
    const before = inspect(privateInstallation_());
    const result = withSpreadsheetMutationLock_(function() {
      const target = privateInstallation_();
      const now = inspect(target);
      if (JSON.stringify(before) !== JSON.stringify(now)) throw Error();
      return apply(target, now);
    });
    if (result === true) return true;
  } catch (_error) {
    // A failed call may already have committed its last checkpoint.
  }
  throw new Error(failure);
}

function migrationLayout_(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2);
  const values = range.getValues();
  const formulas = range.getFormulas();
  const rows = {};
  values.forEach(([key], i) => {
    if (![EDIT_KEY_CONFIG_KEY, EDIT_URL_CONFIG_KEY, ACCESS_KEY_, 'IMAGE_DRIVE_URL',
          'RENAME_FILE_WITH_TITLE', WEB_APP_URL_CONFIG_KEY].includes(key)) return;
    if (rows[key] || formulas[i][0] || (formulas[i][1] && key !== EDIT_URL_CONFIG_KEY)) throw Error();
    rows[key] = i + 2;
    // Validate this value separately. The rest must match even after the
    // final sheet write succeeds but the corresponding property write fails.
    // A legacy edit URL formula can recalculate when the key disappears.
    if (key === ACCESS_KEY_ || formulas[i][1]) values[i][1] = '';
  });
  const history = ss.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME);
  if (ss.getSheetByName('pin_owners')
      || checkedPinHeaders_(ss.getSheetByName(SHEET_NAME), SHEET_NAME).length !== MAP_INFO_COLUMN_COUNT
      || inspectImportReceiptSchemaForSave_(history, true).state !== 'current') throw Error();
  // A legacy Drive reservation has no member identity, even before a pin exists.
  for (const row of readFixedWidthDataRows_(history, IMPORT_RECEIPT_COLUMN_COUNT)) {
    if (row[16] !== '' && row[17] !== 'audio' && row[4] !== IMPORT_RECEIPT_STATES.COMPLETED) throw Error();
  }
  function fingerprint() {
    // Clearing a last URL row may shorten the used range.
    while (values.length && values[values.length - 1].every(v => v === '')
        && formulas[formulas.length - 1].every(v => v === '')) {
      values.pop();
      formulas.pop();
    }
    return sha256Hex_(JSON.stringify([values, formulas]));
  }
  const layout = { rows, fingerprint: fingerprint() };
  if (rows[EDIT_KEY_CONFIG_KEY]) {
    values[rows[EDIT_KEY_CONFIG_KEY] - 2] = [ACCESS_KEY_, ''];
    layout.afterKey = fingerprint();
    if (rows[EDIT_URL_CONFIG_KEY]) {
      const index = rows[EDIT_URL_CONFIG_KEY] - 2;
      values[index] = ['', ''];
      formulas[index] = ['', ''];
    }
    layout.retired = fingerprint();
  }
  return layout;
}

function migrationInspection_(target) {
  const { ss, binding, current, properties } = target;
  const identity = sha256Hex_(JSON.stringify(binding));
  if (setupAnchor_(ss) !== null || properties.getProperty(MIGRATION_INSTALLER_KEY_) !== identity
      || properties.getProperty(WEB_SETUP_KEY_) !== null) throw Error();
  const marker = properties.getProperty(ACCESS_KEY_);
  const job = readMigrationJob_(properties.getProperty(MIGRATION_KEY_));
  if (job && job.marker.split('/')[2] !== identity) throw Error();
  const layout = migrationLayout_(ss);
  return { identity, current, marker, job, layout, sheetMarker: readAccessConfig_(ss).marker,
    hasRoster: !!ss.getSheetByName('members'), stopped: properties.getProperty(LEGACY_STOPPED_KEY_) };
}

function migrationReadyMarker_(job) {
  return job.marker.replace(/^migrating\//, 'members/') + '/migrated';
}

// Private checkpoints only. Never run Drive setup here: it can move legacy files.
function migrationPhotos_(ss) {
  const selected = new Map();
  const pins = new Set();
  for (const row of readMapSnapshot_(ss.getSheetByName(SHEET_NAME)).slice(1)) {
    const fileId = row[MAP_PHOTO_INDEX];
    if (fileId === '') continue;
    const pin = row[MAP_ID_INDEX];
    if (!isValidDrivePhotoImportId_(fileId) || !pin || pins.has(pin) || selected.has(fileId)) throw Error();
    selected.set(fileId, { pin, kind: 'photo' });
    pins.add(pin);
  }
  if (!selected.size) return '';
  checkFileReceipts_(selected);
  const entries = Array.from(selected.keys(), fileId => ({ fileId }));
  const protection = requirePinPhotoProtection_(entries);
  const rootId = getMediaDriveRootId_();
  const root = DriveApp.getFolderById(rootId);
  if (!mediaDriveIsActive_(root) || root.getId() !== rootId) throw Error();
  const photos = mediaDriveInspectFolder_(root, MEDIA_DRIVE_NAMES.photos);
  if (!photos || !isValidDrivePhotoImportId_(photos.getId())) throw Error();
  for (const entry of entries) {
    if (pinDriveFileIsProtectedSource_(entry, protection)) throw Error();
    const file = DriveApp.getFileById(entry.fileId);
    if (file.getId() !== entry.fileId || !readPinPhotoFileBlob_(file, photos)) throw Error();
  }
  return sha256Hex_(JSON.stringify([photos.getId(), Array.from(selected)]));
}

// Drive reads can outlast a manual change to the release evidence. Check
// the active installation again before committing the inspected state.
function checkedMigrationPhotos_(ss, state) {
  const photos = migrationPhotos_(ss);
  if (JSON.stringify(migrationInspection_(privateInstallation_())) !== JSON.stringify(state)
      || (state.job && photos !== state.job.photos)) throw Error();
  return photos;
}

// Detect accidental edits (including stage or shutdown time). Script editors
// remain trusted. Never recreate a missing checkpoint from a sheet marker.
function readMigrationJob_(raw, allowPreviousComplete = false) {
  if (raw === null) return null;
  const { checksum, ...job } = JSON.parse(raw);
  if (!/^migrating\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\/[0-9a-f]{64}$/.test(job.marker)) throw Error();
  // Preserve an already completed pair from the previous build. Never use
  // this format for a transition, including repair of a partial completion.
  if (allowPreviousComplete && checksum === undefined && job.stage === 'complete'
      && Object.keys(job).length === 4 && /^[0-9a-f]{64}$/.test(job.fingerprint)
      && Number.isSafeInteger(job.stoppedAt) && job.stoppedAt > 0
      && Date.now() - job.stoppedAt >= EDIT_TOKEN_TTL_SECONDS * 1000) return job;
  if (checksum !== sha256Hex_(JSON.stringify(job))) throw Error();
  return job;
}

function migrationCheckpoint_(properties, job, marker) {
  const raw = JSON.stringify({ ...job, checksum: sha256Hex_(JSON.stringify(job)) });
  const records = { [MIGRATION_KEY_]: raw };
  if (marker) records[ACCESS_KEY_] = marker;
  properties.setProperties(records);
  if (Object.keys(records).some(key => properties.getProperty(key) !== records[key])) throw Error();
}

function checkMigrationReview_(ss, job, properties) {
  if (properties.getProperty(MIGRATION_INSTALLER_KEY_) !== job.marker.split('/')[2]
      || properties.getProperty(WEB_SETUP_KEY_) !== null
      || migrationLayout_(ss).fingerprint !== job.fingerprint || readMemberRoster_(ss).revision !== 0) throw Error();
}

function prepareMigrationReview_(target, job) {
  const { ss, properties } = target;
  if (!ss.getSheetByName('members')) createMemberRoster_(ss);
  checkMigrationReview_(ss, job, properties);
  migrationCheckpoint_(properties, { ...job, stage: 'review' });
  return readAccessContext_()?.migration?.stage === 'review';
}

function startAccessMigration_() {
  return privateInstallationStep_(arguments.length, migrationInspection_, (target, state) => {
    const { ss, properties } = target;
    const { identity, marker, sheetMarker, layout, hasRoster, stopped } = state;
    if (marker !== null || sheetMarker !== null || hasRoster || stopped !== null
        || properties.getProperty(MIGRATION_KEY_) !== null || !readAccessConfig_(ss).key) throw Error();
    const job = { stage: 'retiring', marker: 'migrating/' + Utilities.getUuid() + '/' + identity,
      bound: !!state.current, original: layout.fingerprint, afterKey: layout.afterKey,
      fingerprint: layout.retired, photos: checkedMigrationPhotos_(ss, state) };
    // One durable record blocks this version's legacy paths before any sheet write.
    migrationCheckpoint_(properties, job);
    return retireLegacyAccess_(target, state, job);
  }, 'MIGRATION_UNAVAILABLE');
}

function retireLegacyAccess_(target, state, job) {
  const { ss, binding, properties } = target;
  const { current, identity, sheetMarker, marker, layout, hasRoster, stopped } = state;
  const urlRow = layout.rows[EDIT_URL_CONFIG_KEY];
  if (hasRoster || stopped !== null) throw Error();
  if (sheetMarker === null) {
    if (marker !== null || layout.fingerprint !== job.original || (!current && job.bound)) throw Error();
  } else if (!current || sheetMarker !== job.marker
      || layout.fingerprint !== (urlRow ? job.afterKey : job.fingerprint)
      || (marker !== null && (urlRow || marker !== job.marker))) throw Error();
  if (state.job) checkedMigrationPhotos_(ss, state);
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (sheetMarker === null) {
    if (!current) {
      properties.setProperties({ [CONTAINER_KEY_]: JSON.stringify(binding), [CONTAINER_CHECK_KEY_]: identity });
      if (JSON.stringify(readContainerBinding_()) !== JSON.stringify(binding)) throw Error();
    }
    sheet.getRange(layout.rows[EDIT_KEY_CONFIG_KEY], 1, 1, 2).setValues([[ACCESS_KEY_, job.marker]]);
  }
  if (urlRow) sheet.getRange(urlRow, 1, 1, 2).setValues([['', '']]);
  SpreadsheetApp.flush();
  if (readAccessConfig_(ss).marker !== job.marker || migrationLayout_(ss).fingerprint !== job.fingerprint) throw Error();
  if (marker === null) {
    properties.setProperties({ [ACCESS_KEY_]: job.marker });
    if (properties.getProperty(ACCESS_KEY_) !== job.marker) throw Error();
  }
  const preparing = { stage: 'preparing', marker: job.marker, fingerprint: job.fingerprint, photos: job.photos };
  migrationCheckpoint_(properties, preparing);
  return prepareMigrationReview_(target, preparing);
}

// Confirmation records the installer’s review only. No deployment assertion,
// timestamp, destination or mode can be supplied by the browser.
function confirmAccessMigration(payload) {
  requireActionContext_('migration.confirm', payload);
  if (!memberFields_(payload, ['__editToken', 'confirmed']) || payload.confirmed !== true) throw Error('EDIT_ACCESS_DENIED');
  return withSpreadsheetMutationLock_(function() {
    const { migration } = requireActionContext_('migration.confirm', payload);
    try {
      migrationCheckpoint_(PropertiesService.getScriptProperties(), { ...migration, stage: 'confirmed' });
      return { ok: true };
    } catch (_error) {
      return serverFailure_('MIGRATION_INTERRUPTED');
    }
  });
}

// After all old deployments and in-flight executions have been retired,
// the release operator independently records this migration's marker.
function recordLegacyShutdown_() {
  return privateInstallationStep_(arguments.length, migrationInspection_, (target, state) => {
    const { job, marker, stopped } = state;
    if (job?.stage !== 'confirmed' || stopped !== marker || readAccessContext_()?.migration?.stage !== 'confirmed') throw Error();
    migrationCheckpoint_(target.properties, { ...job, stage: 'waiting', stoppedAt: Date.now() });
    return true;
  }, 'MIGRATION_UNAVAILABLE');
}

function commitAccessMigration_(target, state) {
  const { ss, properties } = target;
  const { job, marker, stopped, sheetMarker, layout } = state;
  const ready = migrationReadyMarker_(job);
  if (stopped !== job.marker || !Number.isSafeInteger(job.stoppedAt) || job.stoppedAt <= 0
      || Date.now() - job.stoppedAt < EDIT_TOKEN_TTL_SECONDS * 1000) throw Error();
  // Sheet first, then the two properties. Accept either partial result only
  // with the exact ready sheet for this job, never a completed pair.
  if (sheetMarker === job.marker) {
    if (marker !== job.marker || job.stage === 'complete') throw Error();
  } else if (sheetMarker !== ready || !(
    (job.stage === 'finishing' && (marker === job.marker || marker === ready))
    || (job.stage === 'complete' && marker === job.marker)
  )) throw Error();
  checkMigrationReview_(ss, job, properties);
  checkedMigrationPhotos_(ss, state);
  if (sheetMarker === job.marker) {
    const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
    const row = layout.rows[ACCESS_KEY_];
    const finishing = { ...job, stage: 'finishing' };
    migrationCheckpoint_(properties, finishing);
    sheet.getRange(row, 2).setValue(ready);
    SpreadsheetApp.flush();
    checkedMigrationPhotos_(ss, { ...state, job: finishing, sheetMarker: ready });
  }
  checkMigrationReview_(ss, job, properties);
  if (readAccessConfig_(ss).marker !== ready
      || layout.rows[EDIT_KEY_CONFIG_KEY] || layout.rows[EDIT_URL_CONFIG_KEY]) throw Error();
  migrationCheckpoint_(properties, { ...job, stage: 'complete' }, ready);
  return readAccessContext_()?.marker === ready;
}

function finishAccessMigration_() {
  return privateInstallationStep_(arguments.length, migrationInspection_, (target, state) => {
    if (state.job?.stage !== 'waiting' || readAccessContext_()?.migration?.stage !== 'waiting') throw Error();
    return commitAccessMigration_(target, state);
  }, 'MIGRATION_UNAVAILABLE');
}

function resumeAccessMigration_() {
  return privateInstallationStep_(arguments.length, migrationInspection_, (target, state) => {
    const { current, job, marker, sheetMarker, layout, stopped } = state;
    if (job?.stage === 'retiring') return retireLegacyAccess_(target, state, job);
    if (!current || !job) throw Error();
    if (job.stage === 'preparing' && stopped === null && marker === job.marker
        && marker === sheetMarker && layout.fingerprint === job.fingerprint) {
      checkedMigrationPhotos_(target.ss, state);
      return prepareMigrationReview_(target, job);
    }
    if (job.stage === 'finishing' || job.stage === 'complete') return commitAccessMigration_(target, state);
    throw Error();
  }, 'MIGRATION_UNAVAILABLE');
}
