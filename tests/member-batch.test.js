const assert = require('node:assert/strict');
const { randomUUID } = require('node:crypto');
const test = require('node:test');
const { fixture, installer, address, other } = require('./access-harness');
const { makeHarness } = require('./audio-storage-harness');

const denied = /^Error: EDIT_ACCESS_DENIED$/;
const invalid = { ok: false, errorCode: 'MEMBER_INVALID_REQUEST' };
const conflict = { ok: false, errorCode: 'MEMBER_REVISION_CONFLICT' };
const empty = { revision: 0, members: [], groups: [] };
const admin = address('admin');
const peer = address('peer');
const add = (email, role = 'editor', groupId = '') => ({ type: 'add', email, role, groupId });
const createGroup = (name, scope = 'self') => ({ type: 'createGroup', name, scope });
const update = (memberId, fields) => ({ type: 'update', memberId, ...fields });
const group = (groupId, fields) => ({ type: 'updateGroup', groupId, ...fields });
const remove = memberId => ({ type: 'delete', memberId });
const request = (revision, changes) => ({ revision, requestId: randomUUID(), changes });

function setup() {
  const f = fixture();
  const { api, book, sheets, state, entries } = f;
  api.bindContainer_();
  const marker = ['DTP_ACCESS_V1', 'members/' + randomUUID() + '/' + entries.get('DTP_CONTAINER_CHECK_V1')];
  entries.set(...marker);
  sheets.get('config').rows.splice(2, 1, marker);

  // Use the existing Sheets double, adding only the storage/lock effects needed here.
  const sheet = makeHarness({ sheets: { members: [] } }).sheets.get('members');
  const writes = [];
  const range = sheet.getRange;
  sheet.getRange = (...args) => {
    const result = range(...args);
    const set = result.setValues;
    result.setValues = values => {
      assert.equal(state.locked, true);
      assert.deepEqual(args, [1, 1, values.length, 8]);
      assert.ok(values.every(row => row.length === 8));
      writes.push(values.length);
      if (state.failWrite) throw Error('private write error');
      return set(values.map(row => row.map(value =>
        typeof value === 'string' ? value.replace(/^'/, '') : value)));
    };
    if (state.formula) result.getFormulas = () => {
      const cells = result.getValues().map(row => row.map(() => ''));
      cells.at(-1)[7] = '=TRUE()';
      return cells;
    };
    return result;
  };
  book.insertSheet = name => {
    assert.equal(state.locked, true);
    assert.equal(name, 'members');
    assert.ok(!sheets.has(name));
    sheets.set(name, sheet);
    return sheet;
  };
  api.SpreadsheetApp.flush = () => {
    assert.equal(state.locked, true);
    if (state.lost) throw Error('private flush error');
  };
  const create = () => structuredClone(api.withSpreadsheetMutationLock_(() => api.createMemberRoster_(book)));
  const session = () => ({ __editToken: api.issueEditTokenFromRequest_({}) });
  const list = (token = session()) => structuredClone(api.listMembers(token));
  const preview = (text, role = 'editor', groupId = '') =>
    structuredClone(api.previewMembers({ ...session(), text, role, groupId }));
  const apply = (data, token = session()) => structuredClone(api.applyMemberChanges({ ...token, ...data }));
  const change = (...changes) => {
    const revision = list().revision;
    assert.equal(apply(request(revision, changes)).revision, revision + 1);
    return list();
  };
  return { ...f, sheet, writes, create, session, list, preview, apply, change };
}

function ready() {
  const f = setup();
  assert.deepEqual(f.create(), empty);
  f.writes.length = 0;
  return f;
}

test('create writes revision zero once and never replaces an existing or damaged sheet', () => {
  const f = setup();
  assert.equal(typeof f.api.createMemberRoster_, 'function');
  assert.throws(() => f.api.readMemberRoster_(f.book), /MEMBER_ROSTER_INVALID/);
  assert.equal(f.sheets.has('members'), false);
  assert.deepEqual(f.create(), empty);
  assert.deepEqual(f.list(), empty);
  assert.throws(f.create, /MEMBER_ROSTER_EXISTS/);
  f.sheet.rows.length = 0;
  assert.throws(f.create, /MEMBER_ROSTER_EXISTS/);
  f.sheet.rows.push(['unrelated']);
  assert.throws(f.create, /MEMBER_ROSTER_EXISTS/);
  assert.throws(() => f.api.readMemberRoster_(f.book), /MEMBER_ROSTER_INVALID/);
  assert.deepEqual(f.sheet.rows, [['unrelated']]);
  assert.deepEqual(f.writes, [2]);
});

test('35 selected rows commit once, preserving source lines and excluding duplicates and invalid cells', () => {
  const f = ready();
  const emails = Array.from({ length: 35 }, (_, i) => address('user' + i));
  const text = emails.join('\r\n') + ', ' + emails[0].toUpperCase() + '\t' + emails[34] + '\n\n bad ';
  const preview = f.preview(text);
  assert.deepEqual(preview.counts, { add: 35, existing: 0, duplicate: 2, invalid: 1, changeRequired: 0 });
  assert.deepEqual(preview.rows.slice(-3), [
    { line: 35, email: emails[0], status: 'duplicate' },
    { line: 35, email: emails[34], status: 'duplicate' },
    { line: 37, email: 'bad', status: 'invalid' }
  ]);
  assert.equal(preview.revision, 0);
  assert.deepEqual(f.writes, []);
  const selected = preview.rows.filter(row => row.status === 'add').map(row => add(row.email));
  assert.deepEqual(f.apply(request(preview.revision, selected)), {
    revision: 1, counts: { add: 35, update: 0, delete: 0, createGroup: 0, updateGroup: 0 }
  });
  assert.deepEqual(f.list().members.map(row => row.email), emails);
  assert.deepEqual(f.writes, [37]);
});

test('preview keeps aliases and dots distinct and never changes an existing role, group or stop', () => {
  const f = ready();
  const { groups: [{ groupId }] } = f.change(createGroup('001'));
  const { members: [first] } = f.change(add(other), add(admin, 'admin'), add(peer, 'editor', groupId));
  const before = f.change(update(first.memberId, { enabled: false }));
  const text = [' ' + other.toUpperCase() + ' ', other, admin, peer, address('o.ther'), address('other+x')];
  const result = f.preview(text.join(','));
  assert.deepEqual(result.rows.map(row => row.status),
    ['existing', 'duplicate', 'changeRequired', 'changeRequired', 'add', 'add']);
  assert.deepEqual(result.counts, { existing: 1, duplicate: 1, changeRequired: 2, add: 2, invalid: 0 });
  assert.deepEqual(f.apply(request(3, [add(other, 'admin')])), invalid);
  assert.deepEqual(f.apply(request(3, [add(admin)])), invalid);
  assert.deepEqual(f.list(), before);
  assert.equal(before.groups[0].name, '001');
});

test('owner batch manages multiple admins, reassigns and demotes by stable ID with no metadata returned', () => {
  const f = ready();
  const { groups: [{ groupId }] } = f.change(createGroup('A'));
  const { members: [a, b, c] } = f.change(add(admin, 'admin'), add(peer, 'admin'), add(other, 'viewer'));
  const data = request(2, [remove(a.memberId), update(b.memberId, { role: 'editor', groupId }),
    update(c.memberId, { role: 'admin' }), group(groupId, { name: 'B', scope: 'group' })]);
  assert.deepEqual(f.apply(data), {
    revision: 3, counts: { add: 0, update: 2, delete: 1, createGroup: 0, updateGroup: 1 }
  });
  assert.deepEqual(f.list(), { revision: 3, members: [
    { memberId: b.memberId, email: peer, role: 'editor', groupId, enabled: true },
    { memberId: c.memberId, email: other, role: 'admin', groupId: '', enabled: true }
  ], groups: [{ groupId, name: 'B', scope: 'group', enabled: true }] });
  assert.equal(f.sheet.rows[5].every(value => value === ''), true);
  assert.deepEqual(f.writes, [3, 6, 6]);
  assert.deepEqual(f.calls.logs, []);
});

test('group stop leaves admins active and group resume preserves individual stops', () => {
  const f = ready();
  const { groups: [{ groupId }] } = f.change(createGroup('A'));
  const { members: [, b] } = f.change(add(admin, 'admin', groupId), add(peer, 'editor', groupId));
  f.state.active = admin;
  f.change(update(b.memberId, { enabled: false }), add(other, 'editor', groupId));
  f.change(group(groupId, { enabled: false }));
  assert.equal(f.api.resolveActor_().role, 'admin');
  f.state.active = other;
  assert.equal(f.api.resolveActor_().role, 'viewer');
  f.state.active = admin;
  const after = f.change(group(groupId, { enabled: true }));
  assert.equal(after.members[1].enabled, false);
  f.state.active = peer;
  assert.equal(f.api.resolveActor_().role, 'viewer');
  f.state.active = other;
  assert.equal(f.api.resolveActor_().role, 'editor');
});

test('admin cannot change self or peers, grant admin or widen scope through groups or mixed batches', () => {
  const f = ready();
  const { groups: [a, b, c] } = f.change(createGroup('A'), createGroup('B', 'group'), createGroup('C', 'all'));
  const before = f.change(add(admin, 'admin'), add(peer, 'admin'), add(other, 'editor', a.groupId),
    add(address('v'), 'viewer', c.groupId), add(address('x'), 'editor', b.groupId));
  const [self, same, editor, viewer, wide] = before.members.map(row => row.memberId);
  f.state.active = admin;
  assert.throws(() => f.preview(other, 'admin'), denied);
  assert.throws(() => f.preview(other, 'editor', b.groupId), denied);
  for (const change of [remove(self), update(self, { enabled: false }), update(same, { role: 'viewer' }),
    remove(same), add(address('new'), 'admin'), update(editor, { role: 'admin' }),
    createGroup('D', 'group'), group(a.groupId, { scope: 'group' }), group(b.groupId, { scope: 'all' }),
    add(address('new'), 'editor', b.groupId), update(editor, { groupId: b.groupId }),
    update(viewer, { role: 'editor' }), update(wide, { groupId: c.groupId })]) {
    assert.throws(() => f.apply(request(2, [add(address('ok')), change])), denied);
  }
  f.change(group(b.groupId, { enabled: false }), update(viewer, { role: 'viewer', enabled: false }));
  assert.throws(() => f.apply(request(3, [group(b.groupId, { enabled: true })])), denied);
  assert.throws(() => f.apply(request(3, [group(b.groupId, { enabled: true }), update(wide, { enabled: true })])), denied);
  assert.equal(f.writes.length, 3);
  assert.equal(f.state.locked, false);
});

test('only current managers can call any roster RPC, regardless of submitted identity', () => {
  const f = ready();
  f.change(add(other), add(peer, 'viewer'));
  const token = f.session();
  for (const user of [other, peer, '', address('unknown')]) {
    f.state.active = user;
    for (const session of [token, f.session()]) {
      assert.throws(() => f.list(session), denied);
      assert.throws(() => f.api.previewMembers({ ...session, text: admin, role: 'admin', groupId: '' }), denied);
      assert.throws(() => f.apply(request(1, [add(admin)]), session), denied);
    }
  }
  f.state.active = installer;
  assert.deepEqual(f.list({ ...token, actor: 'owner' }), invalid);
  assert.deepEqual(f.apply({ ...request(1, [add(admin)]), email: installer }), invalid);
  assert.equal(f.writes.length, 1);
});

test('old sessions fail first and two managers cannot overwrite one another after refresh', () => {
  const f = ready();
  f.change(add(admin, 'admin'));
  const token = f.session();
  const second = request(f.preview(peer).revision, [add(peer)]);
  f.state.active = admin;
  const first = request(1, [add(other)]);
  f.apply(first);
  f.state.active = installer;
  assert.throws(() => f.apply(second, token), denied);
  assert.deepEqual(f.apply(second), conflict);
  assert.deepEqual(f.apply(first), conflict);
  assert.equal(f.list().members.length, 2);
  assert.deepEqual(f.writes, [3, 4]);
});

test('lock contention and a change of visitor while waiting never cause a write', () => {
  const f = ready();
  const data = request(0, [add(admin, 'admin')]);
  f.state.busy = true;
  assert.equal(f.apply(data).errorCode, 'SPREADSHEET_MUTATION_BUSY');
  f.state.busy = false;
  const lock = f.api.LockService.getScriptLock();
  f.api.LockService.getScriptLock = () => ({
    ...lock, tryLock() { f.state.active = other; return lock.tryLock(); }
  });
  assert.throws(() => f.apply(data), denied);
  assert.equal(f.state.locked, false);
  assert.deepEqual(f.writes, []);
});

test('response loss requires a new session, same request and original version for replay', () => {
  const f = ready();
  const token = f.session();
  const data = request(0, [add(other)]);
  f.state.lost = true;
  assert.throws(() => f.apply(data, token), /^Error: MEMBER_SAVE_FAILED$/);
  f.state.lost = false;
  assert.equal(f.state.locked, false);
  assert.throws(() => f.apply(data, token), denied);
  const before = f.list();
  const result = f.apply({ ...data, changes: [{ role: 'editor', groupId: '', type: 'add', email: other }] });
  assert.deepEqual(result, { revision: 1, counts: { add: 1, update: 0, delete: 0, createGroup: 0, updateGroup: 0 } });
  assert.deepEqual(f.apply({ ...data, changes: [add(peer)] }), conflict);
  assert.deepEqual(f.apply({ ...data, revision: 1 }), conflict);
  assert.deepEqual(f.list(), before);
  assert.deepEqual(f.writes, [3]);
  assert.deepEqual(f.calls.logs, []);
});

test('write failure preserves the previous revision and releases the lock without exposing provider errors', () => {
  const f = ready();
  const data = request(0, [add(other)]);
  f.state.failWrite = true;
  assert.throws(() => f.apply(data), /^Error: MEMBER_SAVE_FAILED$/);
  assert.equal(f.state.locked, false);
  assert.deepEqual(f.list(), empty);
  f.state.failWrite = false;
  assert.equal(f.apply(data).revision, 1);
});

test('deletion replay is idempotent and re-registration never revives old pin ownership', () => {
  const f = ready();
  const { members: [original] } = f.change(add(other));
  const data = request(1, [remove(original.memberId)]);
  const result = f.apply(data);
  assert.deepEqual(f.apply(data), result);
  assert.deepEqual(f.list(), { ...empty, revision: 2 });
  assert.deepEqual(f.writes, [3, 3]);
  const { members: [replacement] } = f.change(add(other.toUpperCase()));
  assert.equal(replacement.email, other);
  assert.notEqual(original.memberId, replacement.memberId);
  assert.deepEqual(f.apply(data), conflict);
});

test('invalid input, formulas and controls cannot hide in a partially valid batch', () => {
  const f = ready();
  const { groups: [{ groupId }], members: [{ memberId }] } = f.change(createGroup('A'), add(other));
  const unsafe = [installer, 'bad', '=' + other, '+' + other, '-' + other, '@' + other,
    '\u0000' + other, other + '\u000b', other + '\u200b', other + '\u202e'];
  assert.equal(f.preview(unsafe.join(',')).counts.invalid, unsafe.length);
  for (const text of [null, [], {}, 42]) assert.deepEqual(f.preview(text), invalid);
  assert.deepEqual(f.preview(peer, 'owner'), invalid);
  assert.deepEqual(f.preview(peer, 'editor', 'missing'), invalid);
  const ok = add(peer);
  for (const bad of [null, [], {}, 'delete', { ...ok, type: 'unknown' }, { ...ok, type: ['add'] },
    { ...ok, memberId }, { ...ok, enabled: false }, { ...ok, scope: 'all' }, { ...ok, groupId: null },
    add(address('a'), 'owner'), add(address('a'), 'viewer', 'missing'), add(peer.toUpperCase()),
    ...unsafe.map(value => add(value)), add(other + '\t'), add(other + '\n'),
    update(memberId, {}), update(memberId, { enabled: 0 }), update(memberId, { email: address('a') }),
    update(memberId, { groupId: [] }), update(memberId, { role: 'owner' }), remove('missing'),
    { ...remove(memberId), enabled: false }, group(groupId, {}), group(groupId, { scope: 'any' }),
    group('missing', { enabled: false }), group(groupId, { enabled: 'true' }), group(groupId, { name: '   ' }),
    ...['=1', '   +a', '-1', '@x', "'=1", 'A\n', '\tA', 'A\u202e', 'x\u0000', 'x\u007f'].map(name => createGroup(name)),
    { ...createGroup('B'), groupId }, createGroup('B', 'admin')]) {
    assert.deepEqual(f.apply(request(1, [ok, bad])), invalid);
  }
  for (const changes of [[], {}, null, [remove(memberId), add(other)], [remove(memberId), remove(memberId)],
    [update(memberId, { enabled: true }), remove(memberId)],
    [group(groupId, { enabled: false }), group(groupId, { enabled: true })]]) {
    assert.deepEqual(f.apply(request(1, changes)), invalid);
  }
  for (const revision of ['1', -1, 1.2, null, Number.MAX_SAFE_INTEGER + 1]) {
    assert.deepEqual(f.apply(request(revision, [ok])), invalid);
  }
  for (const requestId of ['=bad', '', 'a\n', 'a'.repeat(201), [], null]) {
    assert.deepEqual(f.apply({ ...request(1, [ok]), requestId }), invalid);
  }
  assert.deepEqual(f.writes, [4]);
  assert.deepEqual(f.calls.logs, []);
});

test('even well-typed manual edits, extra cells, formulas and truncated rows invalidate the whole roster', () => {
  const f = ready();
  const { groups: [{ groupId }] } = f.change(createGroup('A'));
  f.change(add(other, 'editor', groupId), add(peer, 'viewer'));
  const original = structuredClone(f.sheet.rows);
  const token = f.session();
  for (const corrupt of [
    rows => { rows[0][0] = 'wrong'; },
    rows => { rows[1][1]++; },
    rows => { rows[1][2] = ''; },
    rows => { rows[1][3] = '0'.repeat(64); },
    rows => { rows[1][7] = 'extra'; },
    rows => { rows[2][6] = 'all'; },
    rows => { rows[3][3] = 'admin'; },
    rows => { rows[3][4] = 'missing'; },
    rows => { rows[3][2] = installer; },
    rows => { rows[3][7] = 'true'; },
    rows => { rows[4][1] = rows[3][1]; },
    rows => { rows[4][2] = rows[3][2]; },
    rows => { rows[4].push('extra'); },
    rows => { rows.pop(); },
    rows => { rows.push(rows[4]); },
    () => { f.state.formula = true; }
  ]) {
    corrupt(f.sheet.rows);
    assert.throws(() => f.api.readMemberRoster_(f.book), /MEMBER_ROSTER_INVALID/);
    assert.equal(f.api.resolveActor_().role, 'viewer');
    assert.throws(() => f.list(token), denied);
    assert.throws(() => f.apply(request(2, [add(admin)]), token), denied);
    f.sheet.rows.splice(0, f.sheet.rows.length, ...structuredClone(original));
    f.state.formula = false;
  }
  assert.deepEqual(f.writes, [3, 5]);
  assert.equal(f.list(token).revision, 2);
});

test('a repeated generated ID cannot silently drop one row of the batch', () => {
  const f = ready();
  const token = f.session();
  const id = randomUUID();
  f.api.Utilities.getUuid = () => id;
  for (const changes of [[add(other), add(peer)], [createGroup('A'), createGroup('B')]]) {
    assert.throws(() => f.apply(request(0, changes), token), /^Error: MEMBER_SAVE_FAILED$/);
    assert.deepEqual(f.writes, []);
    assert.deepEqual(f.list(token), empty);
    assert.equal(f.state.locked, false);
  }
});

test('inherited update fields cannot grant a role absent from the confirmed request', () => {
  const f = ready();
  const { members: [{ memberId }] } = f.change(add(other));
  const inherited = Object.assign(Object.create({ role: 'admin' }), update(memberId, { enabled: false }));
  assert.deepEqual(f.apply(request(1, [add(peer), inherited])), invalid);
  assert.deepEqual(f.writes, [3]);
});

test('addresses too large for a cell are rejected before writing', () => {
  const f = ready();
  const tooLong = address('x'.repeat(50001));
  assert.equal(f.preview(tooLong).counts.invalid, 1);
  assert.deepEqual(f.apply(request(0, [add(peer), add(tooLong)])), invalid);
  assert.deepEqual(f.writes, []);
});

test('a competing commit during lock acquisition invalidates the already checked session', () => {
  const f = ready();
  f.change(add(admin, 'admin'));
  const waiting = f.session();
  const original = f.api.LockService.getScriptLock;
  f.api.LockService.getScriptLock = () => {
    f.api.LockService.getScriptLock = original;
    f.state.active = admin;
    f.change(add(other));
    f.state.active = installer;
    return original();
  };
  assert.throws(() => f.apply(request(1, [add(peer)]), waiting), denied);
  assert.deepEqual(f.list().members.map(m => m.email), [admin, other]);
  assert.deepEqual(f.writes, [3, 4]);
  assert.equal(f.state.locked, false);
});

test('owner can resume a broad group and stopped editor, while an admin cannot regrant expanded access', () => {
  const f = ready();
  const { groups: [{ groupId }] } = f.change(createGroup('A', 'group'));
  const { members: [, { memberId }] } = f.change(add(admin, 'admin'), add(other, 'editor', groupId));
  f.change(update(memberId, { enabled: false }), group(groupId, { enabled: false }));
  f.state.active = admin;
  assert.throws(() => f.apply(request(3, [update(memberId, { enabled: true })])), denied);
  f.state.active = installer;
  f.change(group(groupId, { enabled: true }));
  f.state.active = other;
  assert.equal(f.api.resolveActor_().role, 'viewer');
  f.state.active = installer;
  f.change(update(memberId, { enabled: true }));
  f.state.active = other;
  assert.equal(f.api.resolveActor_().scope, 'group');
});

test('row semantics are enforced even when a faulty writer supplied a matching table checksum', () => {
  const f = ready();
  const { groups: [{ groupId }] } = f.change(createGroup('A'));
  f.change(add(other, 'editor', groupId), add(peer, 'viewer'));
  const original = structuredClone(f.sheet.rows);
  for (const [row, column, value] of [
    [2, 0, 'other'], [2, 1, 'owner'], [2, 2, peer], [2, 5, '+formula'], [2, 6, 'unknown'],
    [3, 1, original[2][1]], [3, 2, installer], [3, 2, other.toUpperCase()], [3, 3, 'owner'],
    [3, 4, 'unknown'], [3, 5, 'extra'], [3, 7, 'false'], [4, 1, original[3][1]], [4, 2, other]
  ]) {
    const rows = f.sheet.rows;
    rows.splice(0, rows.length, ...structuredClone(original));
    rows[row][column] = value;
    rows[1][4] = f.api.memberChecksum_(f.book, 2, rows[1][2], rows[1][3], rows.slice(2));
    assert.throws(() => f.api.readMemberRoster_(f.book), /MEMBER_ROSTER_INVALID/);
  }
  assert.deepEqual(f.writes, [3, 5]);
});

test('legacy editor sessions cannot list, preview or apply on a book without a roster', () => {
  const f = fixture();
  const session = { __editToken: f.api.issueEditTokenFromRequest_({ mode: 'edit', editKey: f.sheets.get('config').rows[2][1] }) };
  assert.ok(session.__editToken);
  assert.throws(() => f.api.listMembers(session), denied);
  assert.throws(() => f.api.previewMembers({ ...session, text: other, role: 'editor', groupId: '' }), denied);
  assert.throws(() => f.api.applyMemberChanges({ ...session, ...request(0, [add(other)]) }), denied);
  assert.equal(f.sheets.has('members'), false);
  assert.equal(f.calls.writes, 0);
});
