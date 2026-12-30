const assert = require('node:assert/strict');
const test = require('node:test');
const { membersFixture, fixture, address, other } = require('./access-harness');

const denied = /EDIT_ACCESS_DENIED/;
const unavailable = { ok: false, errorCode: 'CLASSROOM_UNAVAILABLE' };
const course = { id: '123', name: 'Science', section: 'A' };
const student = (emailAddress, fullName) => ({
  profile: { emailAddress, name: { fullName, familyName: 'private' }, photoUrl: 'private' }
});
function setup(actor) {
  const f = membersFixture(actor);
  const calls = [];
  const courses = {
    list(options) {
      calls.push(structuredClone(options));
      return { courses: [{ ...course, ownerId: 'private' }] };
    },
    Students: { list(id, options) {
      calls.push([id, structuredClone(options)]);
      return { students: [student(other)] };
    } }
  };
  f.api.Classroom = { Courses: courses };
  const token = f.session();
  const list = () => structuredClone(f.api.listClassroomCourses(token));
  const read = (courseId = '123') => structuredClone(f.api.listClassroomStudents({ ...token, courseId }));
  return { ...f, courses, token, list, read, accessCalls: f.calls, calls };
}

test('Classroom requires a live installer session before provider access', () => {
  for (const actor of [address('admin'), other, address('viewer'), '']) {
    const f = setup(actor);
    assert.throws(f.list, denied);
    assert.throws(() => f.read(), denied);
    assert.equal(f.calls.length, 0);
  }
  const legacy = fixture();
  const key = legacy.sheets.get('config').rows[2][1];
  const session = { __editToken: legacy.api.issueEditTokenFromRequest_({ mode: 'edit', editKey: key }) };
  assert.ok(session.__editToken);
  assert.throws(() => legacy.api.listClassroomCourses(session), denied);
  assert.throws(() => legacy.api.listClassroomStudents({ ...session, courseId: '123' }), denied);
  const f = setup();
  f.roster.revision++;
  assert.throws(f.list, denied);
  assert.throws(() => f.read(), denied);
  assert.equal(f.calls.length, 0);
});

test('Classroom keeps each full name aligned with its email across pages without storing profiles', () => {
  const f = setup();
  const before = structuredClone(f.roster);
  assert.deepEqual(f.list(), { courses: [course] });
  assert.equal(f.calls[0].teacherId, 'me');
  assert.deepEqual(f.calls[0].courseStates, ['ACTIVE']);
  const initial = f.courses.list;
  f.courses.list = o => o.pageToken === 'second' ? initial(o) : { nextPageToken: 'second' };
  const students = f.courses.Students.list;
  f.courses.Students.list = (id, o) => o.pageToken === 'more' ? students(id, o)
    : { students: [student('NEW@example.org', ' 例示 花子 ')], nextPageToken: 'more' };
  assert.deepEqual(f.read(), { emails: ['new@example.org', other], names: ['例示 花子', ''] });
  assert.equal(f.calls.at(-1)[0], '123');
  assert.equal(f.calls.at(-1)[1].fields, 'nextPageToken,students(profile(emailAddress,name(fullName)))');
  assert.deepEqual(f.roster, before);
  f.courses.Students.list = () => ({});
  assert.deepEqual(f.read(), { emails: [], names: [] });
});

test('Classroom keeps duplicate rows separate and never substitutes an email for a missing display name', () => {
  const f = setup();
  const writes = f.accessCalls.writes;
  f.courses.Students.list = () => ({ students: [
    student(other, 'Example One'), student(other, 'Example Two'),
    student(address('blank'), '  '), student(address('invalid'), {}),
    student(address('control'), 'bad\nname'), student(address('null'), null),
    student(other, 'Example <' + other + '>')
  ] });
  assert.deepEqual(f.read(), {
    emails: [other, other, address('blank'), address('invalid'), address('control'), address('null'), other],
    names: ['Example One', 'Example Two', '', '', '', '', '']
  });
  assert.equal(f.accessCalls.writes, writes);
  assert.deepEqual(f.accessCalls.logs, []);
});

test('Classroom accepts absent and null sections but rejects malformed course data', () => {
  const f = setup();
  for (const section of [undefined, null, '']) {
    f.courses.list = () => ({ courses: [{ ...course, section }] });
    assert.deepEqual(f.list(), { courses: [{ ...course, section: '' }] });
  }
  f.courses.list = () => ({ courses: [{ ...course, section: {} }] });
  assert.deepEqual(f.list(), unavailable);
});

test('Classroom suppresses email-like, invisible, malformed and oversized display names only', () => {
  const f = setup();
  const names = ['a﹫example.invalid', 'a＠example.invalid', '\u3164', '\u2800 \u1160',
    'bad\ud800', '\udc00', 'x'.repeat(200000), '𠮷野 花子', '山田 太郎', 'A'.repeat(512)];
  const emails = names.map((_, i) => address('student' + i));
  f.courses.Students.list = () => ({ students: names.map((name, i) => student(emails[i], name)) });
  const result = f.read();
  assert.deepEqual(result.emails, emails);
  assert.deepEqual(result.names.map(name => name.length), [0, 0, 0, 0, 0, 0, 0, ...names.slice(7).map(n => n.length)]);
  assert.deepEqual(result.names.slice(7), names.slice(7));
});

test('Classroom rejects extra input and verifies current teaching assignment on every import', () => {
  const f = setup();
  assert.equal(f.api.listClassroomCourses({ ...f.token, teacherId: 'other' }).errorCode, 'MEMBER_INVALID_REQUEST');
  assert.equal(f.read(['123']).errorCode, 'MEMBER_INVALID_REQUEST');
  assert.equal(f.calls.length, 0);
  assert.deepEqual(f.read('456'), unavailable);
  f.courses.list = () => ({});
  assert.deepEqual(f.read(), unavailable);
  assert.equal(f.calls.length, 1);
});

test('Classroom never returns partial data or provider errors and detects revoked sessions', () => {
  const f = setup();
  for (const bad of [() => { throw Error('private'); }, () => ({ students: [student('')] }),
    () => ({ students: [student('a@example.org,b@example.org')] }), () => ({ nextPageToken: 'more' }),
    () => null, () => ({ students: {} })]) {
    f.courses.Students.list = (_, o) => o.pageToken ? bad() : { students: [student(other)], nextPageToken: 'more' };
    assert.deepEqual(f.read(), unavailable);
  }
  delete f.api.Classroom;
  assert.deepEqual(f.list(), unavailable);
  const g = setup();
  g.courses.Students.list = () => { g.cache.clear(); return { students: [student(other)] }; };
  assert.throws(() => g.read(), denied);
});
