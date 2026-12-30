const MEMBER_HEADERS_ = ['kind', 'id', 'email', 'role', 'groupId', 'name', 'scope', 'enabled'];
const MEMBER_ROLES_ = ['admin', 'editor', 'viewer'];
const MEMBER_SCOPES_ = ['self', 'group', 'all'];
const MEMBER_CONTROLS_ = /[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/u;

function memberEmail_(value) {
  if (typeof value !== 'string' || MEMBER_CONTROLS_.test(value)) return '';
  const email = normalizeIdentityEmail_(value);
  return email.length <= 50000 ? email : '';
}

function memberGroupName_(value) {
  if (typeof value !== 'string' || MEMBER_CONTROLS_.test(value)) return '';
  const name = value.trim();
  return /^[=+\-@']/.test(name) || name.length > 50000 ? '' : name;
}

function memberRequestId_(value) {
  return validContainerId_(value) && /^[a-zA-Z0-9]/.test(value);
}

// Bind the entire rectangle, including its last receipt, to this book. This
// detects accidental edits and lost rows. Sheet/script editors remain trusted.
function memberChecksum_(ss, revision, requestId, digest, rows) {
  return sha256Hex_(JSON.stringify([ss.getId(), revision, requestId, digest, rows]));
}

function readMemberTable_(ss) {
  try {
    const sheet = ss.getSheetByName('members');
    const height = sheet.getLastRow();
    if (height < 2 || sheet.getLastColumn() !== MEMBER_HEADERS_.length) throw Error();
    const range = sheet.getRange(1, 1, height, MEMBER_HEADERS_.length);
    const formulas = range.getFormulas();
    const values = range.getValues();
    if (values.length !== height || formulas.length !== height
        || values.some(row => row.length !== MEMBER_HEADERS_.length)
        || formulas.some(row => row.length !== MEMBER_HEADERS_.length || row.some(cell => cell !== ''))
        || MEMBER_HEADERS_.some((header, i) => values[0][i] !== header)) throw Error();

    const [kind, revision, requestId, digest, checksum, ...unused] = values[1];
    const rows = values.slice(2);
    if (kind !== 'meta' || unused.some(value => value !== '')
        || !Number.isSafeInteger(revision) || revision < 0
        || (revision === 0 ? requestId !== '' || digest !== '' || rows.length
          : !memberRequestId_(requestId) || typeof digest !== 'string' || !/^[a-f0-9]{64}$/.test(digest))
        || checksum !== memberChecksum_(ss, revision, requestId, digest, rows)) throw Error();

    const members = [];
    const groups = [];
    const ids = new Set(['owner']);
    const emails = new Set([readIdentity_().effective]);
    const groupIds = new Set();
    for (const [type, id, email, role, groupId, name, scope, enabled] of rows) {
      if (!validContainerId_(id) || ids.has(id) || typeof enabled !== 'boolean') throw Error();
      ids.add(id);
      if (type === 'group') {
        if (email !== '' || role !== '' || groupId !== '' || !name || memberGroupName_(name) !== name
            || !MEMBER_SCOPES_.includes(scope)) throw Error();
        groups.push({ groupId: id, name, scope, enabled });
        groupIds.add(id);
      } else if (type === 'member') {
        if (name !== '' || scope !== '' || !email || memberEmail_(email) !== email
            || emails.has(email) || !MEMBER_ROLES_.includes(role)) throw Error();
        members.push({ memberId: id, email, role, groupId, enabled });
        emails.add(email);
      } else throw Error();
    }
    if (members.some(row => row.groupId !== '' && !groupIds.has(row.groupId))) throw Error();
    return { sheet, height, requestId, digest, roster: { revision, members, groups } };
  } catch (_error) {
    throw new Error('MEMBER_ROSTER_INVALID');
  }
}

function readMemberRoster_(ss) {
  return readMemberTable_(ss).roster;
}

function writeMemberTable_(ss, sheet, height, roster, requestId, digest) {
  try {
    const { revision, groups, members } = roster;
    const rows = groups.map(g => ['group', g.groupId, '', '', '', g.name, g.scope, g.enabled]);
    for (const m of members) rows.push(['member', m.memberId, m.email, m.role, m.groupId, '', '', m.enabled]);
    const checksum = memberChecksum_(ss, revision, requestId, digest, rows);
    // Sheets consumes the apostrophe. Keep numeric-looking names and IDs as text.
    const meta = ['meta', revision, requestId ? "'" + requestId : '', digest, checksum, '', '', ''];
    for (let i = 0; i < groups.length; i++) rows[i][5] = "'" + rows[i][5];
    const values = [MEMBER_HEADERS_, meta, ...rows];
    while (values.length < height) values.push(Array(MEMBER_HEADERS_.length).fill(''));
    const capacity = sheet.getMaxRows();
    if (values.length > capacity) sheet.insertRowsAfter(capacity, values.length - capacity);
    sheet.getRange(1, 1, values.length, MEMBER_HEADERS_.length).setValues(values);
    SpreadsheetApp.flush();
    const saved = readMemberTable_(ss);
    if (saved.roster.revision !== revision || saved.requestId !== requestId || saved.digest !== digest) throw Error();
    return saved.roster;
  } catch (_error) {
    throw new Error('MEMBER_SAVE_FAILED');
  }
}

// The installer has already been checked and the caller holds ScriptLock.
// Interrupted setup must verify its own progress before reading an existing sheet.
function createMemberRoster_(ss) {
  if (ss.getSheetByName('members')) throw new Error('MEMBER_ROSTER_EXISTS');
  return writeMemberTable_(ss, ss.insertSheet('members'), 0, { revision: 0, members: [], groups: [] }, '', '');
}

function memberFields_(data, required, optional = []) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) return false;
  // Only plain records with enumerable own fields participate in the receipt.
  const proto = Object.getPrototypeOf(data);
  const keys = Object.keys(data);
  return (!proto || !Object.getPrototypeOf(proto)) && keys.length === Reflect.ownKeys(data).length
    && required.every(key => Object.prototype.hasOwnProperty.call(data, key))
    && keys.every(key => required.includes(key) || optional.includes(key));
}

function memberInvalid_() {
  return { ok: false, errorCode: 'MEMBER_INVALID_REQUEST' };
}

function memberManagement_(payload) {
  const context = requireActionContext_('members.manage', payload);
  try {
    const table = readMemberTable_(context.ss);
    const installer = readIdentity_().effective;
    if (table.roster.revision === context.actor.revision && installer
        && sha256Hex_(installer) === context.binding.installerHash) return { ...table, context, installer };
  } catch (_error) {
    // No provider/roster details in RPC errors.
  }
  throw new Error('EDIT_ACCESS_DENIED');
}

function listMembers(payload) {
  const { roster } = memberManagement_(payload);
  return arguments.length === 1 && memberFields_(payload, ['__editToken']) ? roster : memberInvalid_();
}

// The optional advanced service runs as the deployer. Only the bound installer
// may read it. Keep provider errors and incomplete pages out of RPC responses.
function classroomPages_(payload, key, fetchPage) {
  const rows = [];
  const seen = new Set();
  let pageToken;
  do {
    try {
      const page = fetchPage(pageToken ? { pageToken } : {});
      if (!page || typeof page !== 'object' || Array.isArray(page)) return null;
      const items = page[key] === undefined ? [] : page[key];
      if (!Array.isArray(items)) return null;
      rows.push(...items);
      pageToken = page.nextPageToken;
      if (pageToken !== undefined && (typeof pageToken !== 'string' || seen.has(pageToken))) return null;
      seen.add(pageToken);
    } catch (_error) {
      return null;
    }
    // The RPC checked the first call. Recheck after each page before continuing
    // to another page, reading students, or returning any data.
    requireActionContext_('members.admin', payload);
  } while (pageToken);
  return rows;
}

function classroomTeachingCourses_(payload) {
  const courses = classroomPages_(payload, 'courses', page => Classroom.Courses.list({
    teacherId: 'me', courseStates: ['ACTIVE'], pageSize: 100,
    fields: 'nextPageToken,courses(id,name,section)', ...page
  }));
  if (!courses || courses.some(c => !c || typeof c.id !== 'string' || !c.id
      || typeof c.name !== 'string' || !c.name
      || (c.section != null && typeof c.section !== 'string'))) return null;
  return courses.map(({ id, name, section }) => ({ id, name, section: section || '' }));
}

function listClassroomCourses(payload) {
  requireActionContext_('members.admin', payload);
  if (arguments.length !== 1 || !memberFields_(payload, ['__editToken'])) return memberInvalid_();
  const courses = classroomTeachingCourses_(payload);
  return courses ? { courses } : { ok: false, errorCode: 'CLASSROOM_UNAVAILABLE' };
}

function listClassroomStudents(payload) {
  requireActionContext_('members.admin', payload);
  if (arguments.length !== 1 || !memberFields_(payload, ['__editToken', 'courseId'])
      || typeof payload.courseId !== 'string' || !payload.courseId) return memberInvalid_();
  const unavailable = { ok: false, errorCode: 'CLASSROOM_UNAVAILABLE' };
  // Recheck membership even for callers with domain-wide Classroom visibility.
  const courses = classroomTeachingCourses_(payload);
  if (!courses || !courses.some(course => course.id === payload.courseId)) return unavailable;
  const students = classroomPages_(payload, 'students', page => Classroom.Courses.Students.list(payload.courseId, {
    pageSize: 100, fields: 'nextPageToken,students(profile(emailAddress,name(fullName)))', ...page
  }));
  if (!students) return unavailable;
  const emails = students.map(student => memberEmail_(student?.profile?.emailAddress));
  if (emails.includes('')) return unavailable;
  // Keep the preview in source order, including duplicate addresses. Only
  // emails go to previewMembers and applyMemberChanges.
  const names = students.map(student => {
    const name = student.profile?.name?.fullName;
    if (typeof name !== 'string' || name.length > 512 || MEMBER_CONTROLS_.test(name)
        || /[@＠﹫\p{Cs}]/u.test(name)
        || !/[^\s\p{Default_Ignorable_Code_Point}\p{M}\u2800]/u.test(name)) return '';
    return name.trim();
  });
  return { emails, names };
}

function previewMembers(payload) {
  const { roster, installer } = memberManagement_(payload);
  const { text, role, groupId } = payload;
  const group = roster.groups.find(row => row.groupId === groupId);
  if (arguments.length !== 1 || !memberFields_(payload, ['__editToken', 'text', 'role', 'groupId'])
      || typeof text !== 'string' || !MEMBER_ROLES_.includes(role) || (groupId !== '' && !group)) return memberInvalid_();
  if (role === 'admin') requireActionContext_('members.admin', payload);
  if (role === 'editor' && group && group.scope !== 'self') requireActionContext_('scope.expand', payload);

  const existing = new Map(roster.members.map(m => [m.email, m]));
  const seen = new Set();
  const rows = [];
  const counts = { add: 0, existing: 0, duplicate: 0, invalid: 0, changeRequired: 0 };
  text.split(/\r\n?|\n/).forEach((line, index) => {
    for (const cell of line.split(/[,\t]/)) {
      if (!cell.trim() && !MEMBER_CONTROLS_.test(cell)) continue;
      const email = memberEmail_(cell);
      const match = existing.get(email);
      let status = 'add';
      if (!email || email === installer) status = 'invalid';
      else if (seen.has(email)) status = 'duplicate';
      else if (match) status = match.role === role && match.groupId === groupId ? 'existing' : 'changeRequired';
      if (email) seen.add(email);
      counts[status]++;
      rows.push({ line: index + 1, email: email || cell.trim(), status });
    }
  });
  return { revision: roster.revision, rows, counts };
}

function validMemberChange_(change) {
  switch (change?.type) {
    case 'add':
      return memberFields_(change, ['type', 'email', 'role', 'groupId'])
        && !!memberEmail_(change.email) && MEMBER_ROLES_.includes(change.role)
        && (change.groupId === '' || validContainerId_(change.groupId));
    case 'update':
      return memberFields_(change, ['type', 'memberId'], ['role', 'groupId', 'enabled'])
        && Object.keys(change).length > 2 && validContainerId_(change.memberId)
        && (!('role' in change) || MEMBER_ROLES_.includes(change.role))
        && (!('groupId' in change) || change.groupId === '' || validContainerId_(change.groupId))
        && (!('enabled' in change) || typeof change.enabled === 'boolean');
    case 'delete':
      return memberFields_(change, ['type', 'memberId']) && validContainerId_(change.memberId);
    case 'createGroup':
      return memberFields_(change, ['type', 'name', 'scope'])
        && !!memberGroupName_(change.name) && MEMBER_SCOPES_.includes(change.scope);
    case 'updateGroup':
      return memberFields_(change, ['type', 'groupId'], ['name', 'scope', 'enabled'])
        && Object.keys(change).length > 2 && validContainerId_(change.groupId)
        && (!('name' in change) || !!memberGroupName_(change.name))
        && (!('scope' in change) || MEMBER_SCOPES_.includes(change.scope))
        && (!('enabled' in change) || typeof change.enabled === 'boolean');
    default:
      return false;
  }
}

// Evaluate all targets against the same starting roster, independent of
// request order. A batch cannot remove and re-add an address or edit a row twice.
function checkMemberBatch_(payload, table) {
  const { roster, context } = table;
  const { revision, requestId, changes } = payload;
  if (!memberFields_(payload, ['__editToken', 'revision', 'requestId', 'changes'])
      || !Number.isSafeInteger(revision) || revision < 0 || !memberRequestId_(requestId)
      || !Array.isArray(changes) || !changes.length) return memberInvalid_();

  const counts = { add: 0, update: 0, delete: 0, createGroup: 0, updateGroup: 0 };
  const canonical = [];
  for (const change of changes) {
    if (!validMemberChange_(change)) return memberInvalid_();
    counts[change.type]++;
    canonical.push(Object.keys(change).sort().map(key => [key, change[key]]));
  }
  // The token changes after a reload. The authenticated member and original
  // revision, not the token or an asserted caller identity, bind the receipt.
  const digest = sha256Hex_(JSON.stringify([context.actor.memberId, revision, canonical]));
  const conflict = { ok: false, errorCode: 'MEMBER_REVISION_CONFLICT' };
  if (requestId === table.requestId) {
    return revision + 1 === roster.revision && digest === table.digest
      ? { revision: roster.revision, counts } : conflict;
  }
  if (revision !== roster.revision || !Number.isSafeInteger(revision + 1)) return conflict;

  const members = new Map(roster.members.map(row => [row.memberId, row]));
  const groups = new Map(roster.groups.map(row => [row.groupId, row]));
  const emails = new Set(roster.members.map(row => row.email));
  const touched = new Set();
  let admin = false;
  let expand = false;
  for (const change of changes) {
    const { type, groupId, memberId } = change;
    if (type === 'createGroup') {
      if (change.scope !== 'self') expand = true;
      continue;
    }
    if (type === 'updateGroup') {
      const group = groups.get(groupId);
      if (!group || touched.has(groupId)) return memberInvalid_();
      touched.add(groupId);
      const scope = change.scope ?? group.scope;
      if (MEMBER_SCOPES_.indexOf(scope) > MEMBER_SCOPES_.indexOf(group.scope)
          || (scope !== 'self' && change.enabled && !group.enabled)) expand = true;
      continue;
    }
    const current = members.get(memberId);
    if (type === 'add') {
      const email = memberEmail_(change.email);
      if (emails.has(email) || email === table.installer) return memberInvalid_();
      emails.add(email);
    } else {
      if (!current || touched.has(memberId)) return memberInvalid_();
      touched.add(memberId);
      if (memberId === context.actor.memberId) throw new Error('EDIT_ACCESS_DENIED');
    }
    if (current?.role === 'admin' || change.role === 'admin') admin = true;
    if (type === 'delete') continue;
    const target = groupId ?? current.groupId;
    const group = groups.get(target);
    if (target !== '' && !group) return memberInvalid_();
    if ((change.role ?? current.role) === 'editor' && group && group.scope !== 'self'
        && (current?.role !== 'editor' || current.groupId !== target || (!current.enabled && change.enabled))) {
      expand = true;
    }
  }
  if (admin) requireActionContext_('members.admin', payload);
  if (expand) requireActionContext_('scope.expand', payload);
  return { members, groups, digest, counts };
}

function applyMemberChanges(payload) {
  const start = memberManagement_(payload);
  if (arguments.length !== 1) return memberInvalid_();
  const checked = checkMemberBatch_(payload, start);
  if (checked.ok === false) return checked;

  return withSpreadsheetMutationLock_(function() {
    const table = memberManagement_(payload);
    const result = checkMemberBatch_(payload, table);
    // Even an apparent replay must be confirmed against the locked table.
    if (!result.digest) return result;
    const { members, groups, digest, counts } = result;
    const revision = table.roster.revision + 1;
    function newId(prefix) {
      const id = prefix + revision + '_' + Utilities.getUuid();
      if (!validContainerId_(id) || members.has(id) || groups.has(id)) throw new Error('MEMBER_SAVE_FAILED');
      return id;
    }
    for (const change of payload.changes) {
      const { type, email, role, groupId, memberId, enabled, name, scope } = change;
      if (type === 'add') {
        const id = newId('m');
        members.set(id, { memberId: id, email: memberEmail_(email), role, groupId, enabled: true });
      } else if (type === 'update') {
        const member = members.get(memberId);
        if (role !== undefined) member.role = role;
        if (groupId !== undefined) member.groupId = groupId;
        if (enabled !== undefined) member.enabled = enabled;
      } else if (type === 'delete') {
        members.delete(memberId);
      } else if (type === 'createGroup') {
        const id = newId('g');
        groups.set(id, { groupId: id, name: memberGroupName_(name), scope, enabled: true });
      } else {
        const group = groups.get(groupId);
        if (name !== undefined) group.name = memberGroupName_(name);
        if (scope !== undefined) group.scope = scope;
        if (enabled !== undefined) group.enabled = enabled;
      }
    }
    writeMemberTable_(table.context.ss, table.sheet, table.height,
      { revision, members: [...members.values()], groups: [...groups.values()] }, payload.requestId, digest);
    return { revision, counts };
  });
}
