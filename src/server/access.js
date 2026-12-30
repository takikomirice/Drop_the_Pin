function normalizeIdentityEmail_(value) {
  const normalized = typeof value === 'string' ? value.trim().toLowerCase() : '';
  return /^[a-z0-9_][a-z0-9_+.'%-]*@[a-z0-9-]+(?:\.[a-z0-9-]+)+$/.test(normalized)
    && !/\.\.|\.@|@-|\.-|-(?:\.|$)/.test(normalized) ? normalized : '';
}

// A missing visitor identity must never borrow the deployment's authority.
function readIdentity_() {
  function email(getUser) {
    try {
      return normalizeIdentityEmail_(getUser().getEmail());
    } catch (_error) {
      return '';
    }
  }
  return {
    active: email(() => Session.getActiveUser()),
    effective: email(() => Session.getEffectiveUser())
  };
}

// Private to this execution. Compare the visitor and deployment separately:
// after redeployment they can agree with each other but not the installer.
function identityChecks_(identity, binding) {
  const { active, effective } = identity;
  const matchesEffective = !!active && active === effective;
  const effectiveMatchesInstaller = !!binding && !!effective && sha256Hex_(effective) === binding.installerHash;
  return {
    hasActive: !!active,
    matchesEffective,
    matchesInstaller: matchesEffective ? effectiveMatchesInstaller
      : !!binding && !!active && sha256Hex_(active) === binding.installerHash,
    effectiveMatchesInstaller
  };
}

const CONTAINER_KEY_ = 'DTP_CONTAINER_V1';
const CONTAINER_CHECK_KEY_ = 'DTP_CONTAINER_CHECK_V1';

function validContainerId_(value) {
  return typeof value === 'string' && /^[A-Za-z0-9_-]{1,200}$/.test(value);
}

// A separate checksum detects incomplete writes, deletion of either property
// and accidental edits. Script editors remain trusted. No client-supplied IDs.
function readContainerBinding_() {
  try {
    const properties = PropertiesService.getScriptProperties();
    const raw = properties.getProperty(CONTAINER_KEY_);
    const check = properties.getProperty(CONTAINER_CHECK_KEY_);
    if (raw === null && check === null) return null;
    if (typeof raw === 'string' && check === sha256Hex_(raw)) {
      const binding = JSON.parse(raw);
      if (validContainerId_(binding.scriptId) && binding.scriptId === ScriptApp.getScriptId()
          && validContainerId_(binding.spreadsheetId)
          && typeof binding.installerHash === 'string' && /^[a-f0-9]{64}$/.test(binding.installerHash)) {
        return binding;
      }
    }
  } catch (_error) {
    // Never expose provider errors or treat an unreadable binding as absent.
  }
  throw new Error('CONTAINER_UNAVAILABLE');
}

// Run manually once from the bound script editor, before deployment.
function bindContainer_() {
  if (arguments.length) throw new Error('CONTAINER_UNAVAILABLE');
  try {
    const result = withSpreadsheetMutationLock_(function() {
      if (readContainerBinding_() || hasInstallationRecord_()) return false;
      const identity = readIdentity_();
      if (!identity.active || identity.active !== identity.effective) return false;
      const scriptId = ScriptApp.getScriptId();
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const spreadsheetId = ss.getId();
      if (!validContainerId_(scriptId) || !validContainerId_(spreadsheetId)) return false;
      if (hasInstallationSheets_(ss) || setupAnchor_(ss) !== null) return false;
      const raw = JSON.stringify({ scriptId, spreadsheetId, installerHash: sha256Hex_(identity.active) });
      PropertiesService.getScriptProperties().setProperties({
        [CONTAINER_KEY_]: raw,
        [CONTAINER_CHECK_KEY_]: sha256Hex_(raw)
      });
      return JSON.stringify(readContainerBinding_()) === raw;
    });
    if (result === true) return true;
  } catch (_error) {
    // Do not retry or overwrite a possibly committed binding.
  }
  throw new Error('CONTAINER_UNAVAILABLE');
}

// A mode change is a private installation operation. No RPC writes these
// markers. A half-written transition or a surviving roster blocks legacy use.
const ACCESS_KEY_ = 'DTP_ACCESS_V1';
const WEB_SETUP_KEY_ = 'DTP_WEB_SETUP_V1';
const LEGACY_STOPPED_KEY_ = 'DTP_LEGACY_STOPPED_V1';
const MIGRATION_KEY_ = 'DTP_MIGRATION_V1';

function hasInstallationRecord_() {
  const properties = PropertiesService.getScriptProperties();
  return [ACCESS_KEY_, WEB_SETUP_KEY_, MIGRATION_KEY_, LEGACY_STOPPED_KEY_]
    .some(key => properties.getProperty(key) !== null);
}

function hasInstallationSheets_(ss) {
  return !!ss.getSheetByName('members') || !!ss.getSheetByName('pin_owners') || readAccessConfig_(ss).marker !== null;
}

function readAccessConfig_(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  const access = { key: '', marker: null };
  const last = sheet ? sheet.getLastRow() : 0;
  if (last < 2) return access;
  const range = sheet.getRange(2, 1, last - 1, 2);
  const formulas = range.getFormulas();
  const seen = new Set();
  range.getValues().forEach(([name, value], i) => {
    if (name === 'IMAGE_DRIVE_URL' || name === 'RENAME_FILE_WITH_TITLE') access[name] = String(value || '');
    if (name !== EDIT_KEY_CONFIG_KEY && name !== ACCESS_KEY_) return;
    if (seen.has(name) || formulas[i][0] || formulas[i][1] || typeof value !== 'string') {
      throw new Error('EDIT_ACCESS_DENIED');
    }
    seen.add(name);
    if (name === ACCESS_KEY_) access.marker = value;
    else access.key = value.trim();
  });
  return access;
}

function viewerActor_() {
  return { role: 'viewer', memberId: '', groupId: '', scope: 'self', revision: 0 };
}

// D reads and validates the entire rectangle, including headers and metadata.
// Validate the authorization projection too, before granting even the owner.
function rosterActor_(roster, identity, checks) {
  const { revision, members, groups } = roster;
  if (!Number.isSafeInteger(revision) || revision < 0 || !Array.isArray(members) || !Array.isArray(groups)) {
    return viewerActor_();
  }
  const byGroup = new Map();
  for (const group of groups) {
    if (!validContainerId_(group.groupId) || byGroup.has(group.groupId)
        || !['self', 'group', 'all'].includes(group.scope) || typeof group.enabled !== 'boolean') return viewerActor_();
    byGroup.set(group.groupId, group);
  }
  const byEmail = new Map();
  const ids = new Set(['owner']);
  for (const row of members) {
    if (!validContainerId_(row.memberId) || ids.has(row.memberId)
        || !row.email || normalizeIdentityEmail_(row.email) !== row.email || byEmail.has(row.email)
        || row.email === identity.effective
        || !['admin', 'editor', 'viewer'].includes(row.role) || typeof row.enabled !== 'boolean'
        || (row.groupId !== '' && !byGroup.has(row.groupId))) return viewerActor_();
    ids.add(row.memberId);
    byEmail.set(row.email, row);
  }
  if (checks.hasActive && checks.matchesEffective && checks.matchesInstaller && checks.effectiveMatchesInstaller) {
    return { role: 'owner', memberId: 'owner', groupId: '', scope: 'all', revision };
  }
  const member = byEmail.get(identity.active);
  if (!member || !member.enabled || member.role === 'viewer') return viewerActor_();
  const { role, memberId, groupId } = member;
  const group = byGroup.get(groupId);
  if (role === 'editor' && group && !group.enabled) return viewerActor_();
  return { role, memberId, groupId, scope: role === 'admin' ? 'all' : group ? group.scope : 'self', revision };
}

function readAccessContext_() {
  const binding = readContainerBinding_();
  const properties = PropertiesService.getScriptProperties();
  const marker = properties.getProperty(ACCESS_KEY_);
  const identity = readIdentity_();
  const checks = identityChecks_(identity, binding);
  const ss = openCheckedSpreadsheet_(binding, checks);
  const config = readAccessConfig_(ss);
  const hasRoster = !!ss.getSheetByName('members');
  if (!binding) {
    if (marker !== null || config.marker !== null || !config.key || hasRoster
        || hasInstallationRecord_()) return null;
    return { mode: 'legacy', ss, config, actor: viewerActor_() };
  }
  if (!checks.hasActive || !checks.effectiveMatchesInstaller) return null;

  const migration = properties.getProperty(MIGRATION_KEY_);
  const migrated = typeof marker === 'string' && marker.endsWith('/migrated');
  const empty = marker === null && config.marker === null && !config.key && !hasRoster && !hasInstallationRecord_()
    && ss.getSheets().every(sheet => sheet.getLastRow() === 0) && setupAnchor_(ss) === null;
  if (!empty && (typeof marker !== 'string'
      || !/^(members|initializing|migrating)\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\/[0-9a-f]{64}(?:\/migrated)?$/.test(marker)
      || marker.split('/')[2] !== sha256Hex_(JSON.stringify(binding)))) return null;
  const mode = empty ? 'empty' : marker.split('/')[0];
  if (migrated) {
    const job = readMigrationJob_(migration, true);
    if (mode !== 'members' || job?.stage !== 'complete' || migrationReadyMarker_(job) !== marker || config.key) return null;
  } else if (mode !== 'migrating' && migration !== null) return null;
  if (mode === 'members' && !migrated) {
    const setup = properties.getProperty(WEB_SETUP_KEY_);
    if (setup !== null) {
      const job = JSON.parse(setup);
      if (job?.stage !== 'complete' || (job.ready && job.ready !== marker)) return null;
    }
  }
  let actor;
  if (mode === 'migrating' && checks.matchesEffective && checks.matchesInstaller && marker === config.marker) {
    const job = readMigrationJob_(migration);
    if (!['review', 'confirmed', 'waiting'].includes(job?.stage) || job.marker !== marker) return null;
    checkMigrationReview_(ss, job, properties);
    return { mode, ss, config, marker, binding, active: identity.active, migration: job,
      actor: { role: 'owner', memberId: 'owner', groupId: '', scope: 'all', revision: 0 } };
  }
  if (mode === 'members' && marker === config.marker && hasRoster && typeof readMemberRoster_ === 'function') {
    actor = rosterActor_(readMemberRoster_(ss), identity, checks);
  } else if ((empty || (mode === 'initializing' && !config.key && (config.marker === null || marker === config.marker)))
      && checks.matchesEffective && checks.matchesInstaller) {
    actor = { role: 'owner', memberId: 'owner', groupId: '', scope: 'all', revision: 0 };
  }
  if (!actor || actor.role === 'viewer') return null;
  return { mode, ss, config, actor, marker, binding, active: identity.active };
}

function resolveActor_() {
  try {
    const context = readAccessContext_();
    return context ? context.actor : viewerActor_();
  } catch (_error) {
    return viewerActor_();
  }
}

// Store only a fingerprint. It is recomputed from server data on every RPC,
// including checks made after waiting for a mutation lock.
function editSessionValue_(context) {
  const { mode, ss, config, marker, binding, active, actor } = context;
  const fields = [mode, ss.getId(), config.key, marker, binding, active, actor];
  if (context.migration) fields.push(context.migration);
  return 'v2/' + sha256Hex_(JSON.stringify(fields));
}

function accessPermissions_(context) {
  const legacy = context?.mode === 'legacy';
  const member = context?.mode === 'members';
  const owner = member && context.actor.role === 'owner';
  const manager = owner || (member && context.actor.role === 'admin');
  return {
    ...(context?.migration ? { migration: context.migration.stage } : {}),
    canInitialize: context?.mode === 'empty' || context?.mode === 'initializing',
    canChangeSettings: legacy || owner,
    canManageMembers: manager,
    canManageAdmins: owner,
    canExpandScope: owner,
    canManageMap: manager || legacy,
    canCreatePin: member || legacy
  };
}

// Action is a server literal. Never dispatch by an RPC-supplied action.
// E must check ownership and side effects separately for existing pins.
function requireAction_(action, targets) {
  return requireActionContext_(action, targets).actor;
}

function requireActionContext_(action, targets) {
  const context = requireEditSession_(targets);
  const flags = accessPermissions_(context);
  switch (action) {
    case 'initialize': if (flags.canInitialize) return context; break;
    case 'migration.confirm': if (flags.migration === 'review') return context; break;
    case 'settings': if (flags.canChangeSettings) return context; break;
    case 'members.manage': if (flags.canManageMembers) return context; break;
    case 'members.admin': if (flags.canManageAdmins) return context; break;
    case 'scope.expand': if (flags.canExpandScope) return context; break;
    case 'map.manage': if (flags.canManageMap) return context; break;
    case 'pin.create': if (flags.canCreatePin) return context; break;
  }
  throw new Error('EDIT_ACCESS_DENIED');
}
