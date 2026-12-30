// Keep a separate, non-secret witness in the book before creating anything
// in Drive. Loss of both script checkpoints must not mean "start again".
function setupAnchor_(ss) {
  const records = ss.getDeveloperMetadata().filter(entry => entry.getKey() === WEB_SETUP_KEY_);
  if (!records.length) return null;
  if (records.length !== 1 || !records[0].getValue()) throw Error();
  return records[0].getValue();
}

function initializeMap(payload) {
  requireActionContext_('initialize', payload);
  return withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('initialize', payload);
    try {
      return initializeEmptyMap_(context, payload);
    } catch (_error) {
      // No provider details or retry suggestion on an uncertain write.
      return serverFailure_('SETUP_INTERRUPTED');
    }
  });
}

function setupFolder_(id, active, privateOnly) {
  if (!/^[\w-]{10,200}$/.test(id)) throw Error();
  const folder = DriveApp.getFolderById(id);
  if (folder.getId() !== id || folder.isTrashed()
      || ![DriveApp.Permission.OWNER, DriveApp.Permission.EDIT].includes(folder.getAccess(active))) throw Error();
  if (privateOnly && (folder.getSharingAccess() !== DriveApp.Access.PRIVATE
      || folder.getEditors().length || folder.getViewers().length)) throw Error();
}

function initializeEmptyMap_({ ss, mode, marker, active, binding }, payload) {
  const { name, requestId, folderId, folderMode } = payload;
  const auto = folderMode === 'auto';
  const url = normalizeWebAppUrl_(ScriptApp.getService().getUrl());
  if (typeof name !== 'string' || !name.trim() || name !== name.trim() || name.length > 100
      || /^[=+@'-]|[\x00-\x1f]/.test(name) || typeof requestId !== 'string' || !/^[\w-]{1,100}$/.test(requestId)
      || typeof folderId !== 'string' || (auto ? folderId !== '' : folderMode !== 'existing' || !/^[\w-]{10,200}$/.test(folderId))
      || !/^https:\/\/script\.google\.com\/(?:a\/)?macros\/(?:[a-z0-9.-]+\/)?s\/[\w-]+\/exec$/i.test(url)
      || typeof createMemberRoster_ !== 'function' || typeof readMemberRoster_ !== 'function') {
    return serverFailure_('SETUP_INVALID');
  }

  function checkBlank() {
    if (ss.getSheets().some(sheet => sheet.getLastRow() !== 0) || ss.getSheetByName('members')
        || inspectImportReceiptSchemaForSave_(ss.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), true).state !== 'missing') throw Error();
  }
  checkBlank();
  const properties = PropertiesService.getScriptProperties();
  const fingerprint = sha256Hex_(JSON.stringify([name, folderMode, folderId, url, binding]));
  const previous = properties.getProperty(WEB_SETUP_KEY_);
  let job;
  function checkpoint(stage) {
    job.stage = stage;
    properties.setProperties({ [ACCESS_KEY_]: job.marker, [WEB_SETUP_KEY_]: JSON.stringify(job) });
    if (properties.getProperty(ACCESS_KEY_) !== job.marker
        || properties.getProperty(WEB_SETUP_KEY_) !== JSON.stringify(job)) throw Error();
  }

  if (mode === 'empty') {
    if (previous !== null) throw Error();
    if (!auto) setupFolder_(folderId, active, false);
    job = { requestId, fingerprint, folderId, marker: 'initializing/' + Utilities.getUuid() + '/' + sha256Hex_(JSON.stringify(binding)) };
    ss.addDeveloperMetadata(WEB_SETUP_KEY_, job.marker);
    SpreadsheetApp.flush();
    if (setupAnchor_(ss) !== job.marker) throw Error();
    if (auto) {
      checkpoint('creating');
      checkSetupOwner_(job.marker, active);
      job.folderId = DriveApp.createFolder(name).getId();
    }
    checkpoint('folder');
  } else {
    job = JSON.parse(previous);
    if (job.marker !== marker || setupAnchor_(ss) !== marker || job.stage !== 'folder' || job.fingerprint !== fingerprint
        || (!auto && job.folderId !== folderId)) throw Error();
  }
  // Only the known folder stage can resume on the Web. Never repair partial sheets here.
  checkSetupOwner_(job.marker, active);
  setupFolder_(job.folderId, active, auto);
  checkBlank();
  checkpoint('sheets');
  const config = prepareConfigSheetFirst_(ss);
  config.getRange(2, 1, 5, 3).setValues([
    [ACCESS_KEY_, job.marker, ''],
    ['MAP_NAME', pinTextCellInput_(name), ''],
    ['IMAGE_DRIVE_URL', getDriveFolderUrl_(job.folderId), configDescription_('IMAGE_DRIVE_URL', 'en')],
    ['RENAME_FILE_WITH_TITLE', 'false', configDescription_('RENAME_FILE_WITH_TITLE', 'en')],
    [WEB_APP_URL_CONFIG_KEY, url, configDescription_(WEB_APP_URL_CONFIG_KEY, 'en')]
  ]);
  prepareMapSheets_(ss, null, 'missing');
  createMemberRoster_(ss);
  SpreadsheetApp.flush();
  const roster = readMemberRoster_(ss);
  if (roster.revision !== 0 || !Array.isArray(roster.members)
      || roster.members.length || !Array.isArray(roster.groups) || roster.groups.length || !ss.getSheetByName('members')
      || inspectImportReceiptSchemaForSave_(ss.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), true).state !== 'current'
      || readAccessConfig_(ss).marker !== job.marker) throw Error();
  checkSetupOwner_(job.marker, active);
  job.revision = roster.revision;
  job.ready = job.marker.replace(/^initializing\//, 'members/');
  checkpoint('verified');
  completeWebSetup_(ss, properties, job);
  return { ok: true, revision: roster.revision };
}

function completeWebSetup_(ss, properties, job) {
  const { ready } = job;
  if (readAccessConfig_(ss).marker === job.marker) {
    ss.getSheetByName(CONFIG_SHEET_NAME).getRange(2, 2).setValue(ready);
    SpreadsheetApp.flush();
  }
  if (readAccessConfig_(ss).marker !== ready) throw Error();
  properties.setProperties({ [ACCESS_KEY_]: ready, [WEB_SETUP_KEY_]: JSON.stringify({ ...job, stage: 'complete' }) });
  if (properties.getProperty(WEB_SETUP_KEY_) !== JSON.stringify({ ...job, stage: 'complete' })
      || readAccessContext_()?.marker !== ready) throw Error();
}

function checkSetupOwner_(marker, active) {
  // Setting the first marker invalidates the original token. Check the current binding and identity directly.
  const current = readAccessContext_();
  if (current?.mode !== 'initializing' || current.marker !== marker
      || current.actor.role !== 'owner' || current.active !== active) throw Error();
}

function inspectSetupRecovery_({ ss, binding, current, properties }) {
  const job = JSON.parse(properties.getProperty(WEB_SETUP_KEY_));
  const marker = job?.marker;
  const access = properties.getProperty(ACCESS_KEY_);
  if (!current || !marker || setupAnchor_(ss) !== marker
      || (access !== marker && !(job.stage === 'verified' && job.ready === access && readAccessConfig_(ss).marker === access))
      || !/^initializing\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\/[0-9a-f]{64}$/.test(marker)
      || marker.split('/')[2] !== sha256Hex_(JSON.stringify(binding))
      || properties.getProperty(MIGRATION_KEY_) !== null || properties.getProperty(LEGACY_STOPPED_KEY_) !== null) throw Error();
  return { job, access, folderEvidence: properties.getProperty('DTP_RECOVER_FOLDER_V1') };
}

// Only complete, untouched headers and the original empty roster can be
// finalized. Never fill gaps, repair history, adopt data or create a folder.
function recoverWebSetup_() {
  return privateInstallationStep_(arguments.length, inspectSetupRecovery_, (target, { job, folderEvidence }) => {
    const { ss, properties, active, binding } = target;
    if (job.stage === 'creating') {
      if (job.folderId !== '' || !folderEvidence?.startsWith(job.marker + '/')
          || ss.getSheets().some(sheet => sheet.getLastRow() !== 0)) throw Error();
      const folderId = folderEvidence.slice(job.marker.length + 1);
      setupFolder_(folderId, active, true);
      const raw = JSON.stringify({ ...job, stage: 'folder', folderId });
      properties.setProperties({ [WEB_SETUP_KEY_]: raw });
      return properties.getProperty(WEB_SETUP_KEY_) === raw;
    }
    const ready = job.marker.replace(/^initializing\//, 'members/');
    if (job.stage !== 'sheets' && !(job.stage === 'verified' && job.revision === 0 && job.ready === ready)) throw Error();
    const config = ss.getSheetByName(CONFIG_SHEET_NAME);
    const range = config.getDataRange();
    const rows = range.getValues();
    const url = normalizeWebAppUrl_(ScriptApp.getService().getUrl());
    if (rows.length !== 6 || config.getLastColumn() !== 3 || range.getFormulas().some(row => row.some(Boolean))
        || JSON.stringify(rows[0]) !== JSON.stringify(CONFIG_HEADERS_)
        || rows[1][0] !== ACCESS_KEY_ || (rows[1][1] !== job.marker && rows[1][1] !== job.ready)
        || rows[2][0] !== 'MAP_NAME' || rows[3][0] !== 'IMAGE_DRIVE_URL' || rows[3][1] !== getDriveFolderUrl_(job.folderId)
        || rows[4][0] !== 'RENAME_FILE_WITH_TITLE' || ![false, 'false'].includes(rows[4][1])
        || rows[5][0] !== WEB_APP_URL_CONFIG_KEY || rows[5][1] !== url) throw Error();
    const matches = (mode, id) => sha256Hex_(JSON.stringify([rows[2][1], mode, id, url, binding])) === job.fingerprint;
    const auto = matches('auto', '');
    if (!auto && !matches('existing', job.folderId)) throw Error();
    setupFolder_(job.folderId, active, auto);
    for (const [name, headers] of [
      [SHEET_NAME, MAP_INFO_HEADERS], [SHARE_LINKS_SHEET_NAME, SHARE_LINKS_HEADERS],
      [ROUTES_SHEET_NAME, ROUTES_HEADERS], [ROUTE_PINS_SHEET_NAME, ROUTE_PINS_HEADERS],
      [ROUTE_CACHE_SHEET_NAME, ROUTE_CACHE_HEADERS], [TRACKS_SHEET_NAME, TRACKS_HEADERS],
      [TRACK_SEGMENTS_SHEET_NAME, TRACK_SEGMENTS_HEADERS], [INPUT_PRESETS_SHEET_NAME, INPUT_PRESET_HEADERS],
      [IMPORT_RECEIPTS_SHEET_NAME, IMPORT_RECEIPT_HEADERS]
    ]) {
      const sheet = ss.getSheetByName(name);
      if (sheet.getLastRow() !== 1 || sheet.getLastColumn() !== headers.length) throw Error();
      const header = sheet.getRange(1, 1, 1, headers.length);
      if (header.getFormulas()[0].some(Boolean) || JSON.stringify(header.getValues()[0]) !== JSON.stringify(headers)) throw Error();
    }
    if (ss.getSheetByName('pin_owners') || readMemberRoster_(ss).revision !== 0) throw Error();
    if (job.stage === 'sheets') {
      Object.assign(job, { stage: 'verified', revision: 0, ready });
      properties.setProperties({ [WEB_SETUP_KEY_]: JSON.stringify(job) });
      if (properties.getProperty(WEB_SETUP_KEY_) !== JSON.stringify(job)) throw Error();
    }
    completeWebSetup_(ss, properties, job);
    return true;
  }, 'SETUP_RECOVERY_UNAVAILABLE');
}
