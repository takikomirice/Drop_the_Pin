const test = require('node:test');
const assert = require('node:assert/strict');
const { harness, source, edit, plain } = require('./journey-harness');

test('journey source exposes only the guarded read and save RPCs, even before distribution', () => {
  const { api, audit } = harness();
  assert.equal(typeof api.saveJourney, 'function');
  const functions = [...source('journeys').matchAll(/^function (\w+)\(/gm)].map(m => m[1]);
  assert.deepEqual(functions.filter(name => !name.endsWith('_')), ['getJourney', 'saveJourney']);
  for (const data of [null, {}, { __editToken: 'expired' }]) {
    assert.throws(() => api.saveJourney(data), /EDIT_ACCESS_DENIED/);
  }
  assert.deepEqual(audit.writes, []);
  assert.equal(audit.releases, 0);
});

test('legacy reads use server vertices and keep imports unclassified, without initialization', () => {
  const { read, sheets, audit, journeys } = harness();
  const plan = read('pin-route:tokyo-road');
  assert.equal(plan.revision, 0);
  assert.deepEqual(plan.plan.segments, journeys.tokyo.plan.segments);
  assert.equal(plan.plan.profile, 'driving');
  assert.equal(plan.plan.estimatedSeconds, undefined);
  const actual = read('track:split').actual;
  assert.equal(actual.kind, 'imported');
  assert.deepEqual(actual.segments, journeys.tokyo.actual.segments);
  delete sheets.routes;
  assert.equal(read('track:split').actual.kind, 'imported');
  assert.equal(read('absent'), null);
  assert.equal(sheets.journeys, undefined);
  assert.deepEqual(audit.writes, []);
});

test('road cache misses, wrong provider/route and invalid vertices never become straight plans', () => {
  for (const [col, value] of [[0, 'obsolete'], [1, 'another'], [3, 'other'], [2, '[[35,1],null,[35,2]]'], [2, '[[91,1],[35,2]]']]) {
    const { sheets, read } = harness();
    sheets.route_cache.rows[1][col] = value;
    assert.equal(read('pin-route:tokyo-road'), null);
    sheets.routes.rows[1][3] = 'straight';
    sheets.routes.rows[1][4] = true;
    const path = read('pin-route:tokyo-road').plan;
    assert.equal(path.segments[0].length, 7);
    assert.deepEqual(path.segments[0].at(-1), path.segments[0][0]);
  }
});

test('save reads back exact stops, segmented paths and literal name, batches writes under lock', () => {
  const { api, read, request, audit, sheets, journeys } = harness();
  const req = request();
  req.journey.name = '=literal';
  const receipt = api.saveJourney(req);
  assert.equal(receipt.ok, true);
  assert.equal(receipt.revision, 1);
  assert.ok(receipt.id);
  const saved = read(receipt.id);
  assert.equal(saved.name, '=literal');
  assert.deepEqual(saved.stops, journeys.tokyo.stops);
  assert.deepEqual(saved.plan.segments, journeys.tokyo.plan.segments);
  assert.deepEqual(saved.actual.segments, journeys.tokyo.actual.segments);
  assert.equal(saved.actual.kind, 'recorded');
  assert.deepEqual(audit.writes.filter(w => w.name === 'journey_stops' && w.row > 1).map(w => w.height), [6]);
  assert.ok(audit.writes.every(w => w.locked && w.name.startsWith('journey')));
  assert.equal(audit.locked, false);
  assert.doesNotMatch(JSON.stringify(sheets.journeys.rows), /synthetic|"=literal"/);
});

test('reject untrusted fields, revisions, missing references and invalid visits before writing', () => {
  for (const mutate of [
    j => j.plan.segments = [[{ lat: 1, lng: 2 }]], j => j.plan.estimatedSeconds = 1,
    j => j.plan.sourceRevision = 'other', j => j.actual.sourceRevision = 'rev0',
    j => j.actual.sourceId = 'absent', j => j.stops[0].pinId = 'absent',
    j => j.stops[0].occurrence = 2, j => j.stops[0].segmentIndex = -1,
    j => j.stops[0].pointIndex = 3, j => j.stops[0].match = 'pending',
    j => j.stops[0].match = 'guessed', j => j.stops[0].pointIndex = '1',
    j => j.stops[0].lat = 1, j => j.id = 'caller-selected', j => j.name = ''
  ]) {
    const { api, request, audit } = harness();
    const req = request();
    mutate(req.journey);
    assert.equal(api.saveJourney(req).ok, false, String(mutate));
    assert.equal(audit.locked, false);
    assert.deepEqual(audit.writes, []);
  }
});

test('stale writer loses, exact replay survives later revisions, altered replay cannot overwrite', () => {
  const { api, request, update, read, audit } = harness();
  const req = request();
  const first = api.saveJourney(req);
  const next = update(req, first);
  next.journey.name = 'New';
  const second = api.saveJourney(next);
  assert.equal(second.revision, 2);
  const writes = audit.writes.length;
  assert.equal(api.saveJourney(update(req, first)).errorCode, 'JOURNEY_CONFLICT');
  assert.deepEqual(api.saveJourney(req), first);
  assert.deepEqual(api.saveJourney(next), second);
  next.journey.stops[0].match = 'manual';
  assert.equal(api.saveJourney(next).errorCode, 'JOURNEY_REQUEST_MISMATCH');
  assert.equal(read(first.id).name, 'New');
  assert.equal(audit.writes.length, writes);
  assert.equal(audit.locked, false);
});

test('busy lock, source replacement at lock acquisition and corrupt headers never mutate', () => {
  const { api, request, audit, sheets } = harness();
  const req = request();
  audit.busy = true;
  assert.equal(api.saveJourney(req).errorCode, 'SPREADSHEET_MUTATION_BUSY');
  assert.equal(audit.releases, 0);
  audit.busy = false;
  audit.onLock = () => { sheets.tracks.rows[1][6] = 'changed'; };
  assert.equal(api.saveJourney(req).errorCode, 'JOURNEY_SOURCE_CHANGED');
  assert.equal(audit.locked, false);
  assert.deepEqual(audit.writes, []);
  audit.onLock = null;
  sheets.tracks.rows[1][6] = 'rev1';
  const saved = api.saveJourney(req);
  sheets.journey_stops.rows[0][0] = 'custom';
  const count = audit.writes.length;
  assert.equal(api.saveJourney({ ...req, requestId: 'other' }).ok, false);
  assert.equal(audit.writes.length, count);
  assert.equal(saved.ok, true);
});

for (const failure of ['stops', 'readback', 'commit', 'response']) {
  test('interrupt ' + failure + ', isolate attempts, release lock and converge on retry', () => {
    const { api, request, update, read, audit, sheets } = harness();
    const req = request();
    const first = api.saveJourney(req);
    const next = update(req, first);
    next.journey.name = 'New';
    function inject(w) {
      if (w.name === 'journey_stops' && failure === 'readback') {
        sheets.journey_stops.rows.at(-1)[3] = 'tampered';
      }
      if ((w.name === 'journey_stops' && failure === 'stops') ||
          (w.name === 'journeys' && w.width === 1 && ['commit', 'response'].includes(failure))) {
        throw new Error('interrupted');
      }
    }
    audit[['response', 'readback'].includes(failure) ? 'after' : 'before'] = inject;
    assert.equal(api.saveJourney(next).ok, false);
    assert.equal(audit.locked, false);
    assert.equal(read(first.id).name, failure === 'response' ? 'New' : req.journey.name);
    audit.before = audit.after = null;
    const changed = structuredClone(next);
    changed.journey.name = 'other';
    assert.equal(api.saveJourney(changed).errorCode, 'JOURNEY_REQUEST_MISMATCH');
    const receipt = api.saveJourney(next);
    assert.equal(receipt.revision, 2);
    assert.deepEqual(api.saveJourney(next), receipt);
    assert.deepEqual(read(first.id).stops, req.journey.stops);
    assert.equal(read(first.id).name, 'New');
  });
}

test('a changed pin flags the frozen plan, normal edits keep it and explicit reconfirm replaces it', () => {
  const { api, request, update, read, sheets, pins, ref } = harness();
  const req = request();
  const first = api.saveJourney(req);
  const old = read(first.id).plan;
  sheets.route_cache.rows.pop();
  pins[0].lat += 0.1;
  const stale = read(first.id);
  assert.deepEqual(stale.plan, old);
  assert.equal(stale.planChanged, true);
  const next = update(req, first);
  const second = api.saveJourney(next);
  assert.equal(second.revision, 2);
  assert.deepEqual(read(first.id).plan, old);
  sheets.routes.rows[1][3] = 'straight';
  const confirm = update(next, second);
  confirm.journey.plan = ref(read('pin-route:tokyo-road').plan);
  assert.equal(api.saveJourney(confirm).revision, 3);
  assert.equal(read(first.id).plan.segments[0][0].lat, pins[0].lat);
  assert.ok(!read(first.id).planChanged);
});

test('track replacement, route deletion and missing pins invalidate old indices, unlink preserves originals', () => {
  const { api, request, update, read, sheets, pins, track, journeys, ref } = harness();
  const req = request();
  const first = api.saveJourney(req);
  sheets.tracks.rows.pop();
  sheets.track_segments.rows.length = 1;
  track(journeys.tokyo.actual, 'rev2');
  assert.equal(read(first.id).actual, undefined);
  assert.ok(read(first.id).actualChanged);
  assert.deepEqual(read(first.id).stops, journeys.pinsOnly.stops);
  const next = update(req, first);
  assert.equal(api.saveJourney(next).errorCode, 'JOURNEY_SOURCE_CHANGED');
  next.journey.actual = ref(read('track:split').actual);
  assert.equal(api.saveJourney(next).ok, false);
  sheets.routes.rows.pop();
  pins.shift();
  const missing = read(first.id);
  assert.equal(missing.plan, undefined);
  assert.equal(missing.stops.length, 5);
  const original = JSON.stringify(sheets.tracks.rows);
  delete next.journey.plan;
  delete next.journey.actual;
  next.journey.stops = [];
  assert.equal(api.saveJourney(next).revision, 2);
  assert.deepEqual(read(first.id).stops, []);
  assert.equal(JSON.stringify(sheets.tracks.rows), original);
});

test('standalone imports can be explicitly classified as plans, repeated visits survive round trip', () => {
  const { api, read, track, journeys, ref } = harness();
  track(journeys.roundTrip.actual);
  const actual = ref(read('track:loop').actual);
  const req = { ...edit, expectedRevision: 0, requestId: 'loop', journey: {
    name: 'Loop', actual, stops: journeys.roundTrip.stops
  } };
  const result = read(api.saveJourney(req).id);
  assert.deepEqual(result.stops, journeys.roundTrip.stops);
  assert.equal(result.actual.kind, 'imported');
  const planOnly = api.saveJourney({ ...req, requestId: 'plan', journey: {
    name: 'Plan', plan: { ...actual, kind: 'plan' }, stops: []
  } });
  assert.deepEqual(read(planOnly.id).plan.segments, result.actual.segments);
});

test('reloading the journey list exposes only the latest committed metadata, never pending rows', () => {
  const { api, request, update, audit, sheets } = harness();
  assert.deepEqual(plain(api.journeyList_()), []);
  assert.equal(sheets.journeys, undefined);
  const req = request();
  const first = api.saveJourney(req);
  const second = update(req, first);
  second.journey.name = 'Latest';
  const receipt = api.saveJourney(second);
  audit.before = w => { if (w.name === 'journey_stops') throw new Error('interrupted'); };
  assert.equal(api.saveJourney(update(second, receipt)).ok, false);
  assert.deepEqual(plain(api.journeyList_()), [{ id: first.id, name: 'Latest', revision: 2 }]);
});

test('a corrupt latest name isolates only that entry without falling back, replaying or overwriting', () => {
  const { api, request, update, audit, sheets } = harness();
  const first = request();
  const second = update(first, api.saveJourney(first));
  const latest = api.saveJourney(second);
  const other = api.saveJourney({ ...request(), requestId: 'other' });
  const row = sheets.journeys.rows[2];
  const writes = audit.writes.length;
  for (const cell of ['broken', 'null', '42', '{}', '""', '"  "', JSON.stringify('x'.repeat(101))]) {
    row[2] = cell;
    assert.deepEqual(plain(api.getJourney(edit)), [
      { id: latest.id, revision: 2, name: '', storageError: true },
      { id: other.id, revision: 1, name: first.journey.name }
    ]);
    assert.equal(api.getJourney({ ...edit, id: other.id }).revision, 1);
    assert.throws(() => api.getJourney({ ...edit, id: latest.id }), { journeyCode: 'JOURNEY_STORAGE' });
    assert.equal(api.saveJourney(second).errorCode, 'JOURNEY_STORAGE');
    assert.equal(api.saveJourney(update(second, latest)).errorCode, 'JOURNEY_STORAGE');
    assert.equal(audit.locked, false);
    assert.equal(audit.writes.length, writes);
    assert.equal(row[2], cell);
  }
});

test('even a matching checksum cannot make an invalid stored name readable or writable', () => {
  const { api, request, update, audit, sheets, read } = harness();
  const req = request();
  const saved = api.saveJourney(req);
  const row = sheets.journeys.rows[1];
  row[2] = 'null';
  row[8] = api.journeyHash_([row.slice(0, 8), sheets.journey_stops.rows.slice(1)]);
  const writes = audit.writes.length;
  assert.throws(() => read(saved.id), { journeyCode: 'JOURNEY_STORAGE' });
  assert.equal(api.saveJourney(update(req, saved)).errorCode, 'JOURNEY_STORAGE');
  assert.equal(audit.writes.length, writes);
  assert.equal(audit.locked, false);
});

test('a changed chunk fails readback, then create retry reuses the allocated id and skips the bad snapshot', () => {
  const { api, request, read, sheets, audit } = harness();
  const req = request();
  audit.after = w => {
    if (w.name === 'journey_plans' && w.row > 1) {
      const chunk = sheets.journey_plans.rows[1];
      chunk[4] = chunk[4].replace('35.6586', '35.6587');
    }
  };
  assert.equal(api.saveJourney(req).errorCode, 'JOURNEY_STORAGE');
  assert.equal(audit.locked, false);
  const id = sheets.journeys.rows[1][0];
  assert.equal(read(id), null);
  audit.after = null;
  assert.equal(api.saveJourney(req).id, id);
  assert.equal(read(id).revision, 1);
  assert.equal(read(id).plan.segments[0][0].lat, 35.6586);
});

test('commit acknowledgement requires persisted state, retry remains safe after a lost marker', () => {
  const { api, request, audit, sheets, read } = harness();
  const req = request();
  audit.after = w => {
    if (w.name === 'journeys' && w.width === 1) sheets.journeys.rows[w.row - 1][w.col - 1] = 'pending';
  };
  assert.equal(api.saveJourney(req).errorCode, 'JOURNEY_STORAGE');
  assert.equal(audit.locked, false);
  audit.after = null;
  assert.equal(read(api.saveJourney(req).id).revision, 1);
});

test('a broken active track does not erase a valid plan or rebind its stop indices', () => {
  const { api, request, sheets, read, journeys } = harness();
  const first = api.saveJourney(request());
  sheets.track_segments.rows.pop();
  const saved = read(first.id);
  assert.equal(saved.actualChanged, true);
  assert.equal(saved.actual, undefined);
  assert.deepEqual(saved.plan.segments, journeys.tokyo.plan.segments);
  assert.deepEqual(saved.stops, journeys.pinsOnly.stops);
});

test('a source replaced under the same identifier and geometry must be selected again', () => {
  const { api, request, sheets, read } = harness();
  const req = request();
  sheets.tracks.rows[1][16] = '2026-12-01';
  assert.equal(api.saveJourney(req).errorCode, 'JOURNEY_SOURCE_CHANGED');
  const first = api.saveJourney(request());
  sheets.routes.rows[1][7] = '2026-12-01';
  assert.equal(read(first.id).planChanged, true);
});

test('a wrong route header or expired cache cannot authorize a new road snapshot', () => {
  for (const change of [s => s.routes.rows[0][3] = 'other', s => s.route_cache.rows[1][5] = '2020-01-01']) {
    const { api, request, audit, sheets } = harness();
    const req = request();
    change(sheets);
    assert.equal(api.saveJourney(req).ok, false);
    assert.deepEqual(audit.writes, []);
  }
});

test('a pin-only journey can coexist with a second one using the same pins without track sheets', () => {
  const { api, sheets, read, journeys } = harness();
  delete sheets.tracks;
  delete sheets.track_segments;
  const ids = ['a', 'b'].map(requestId => api.saveJourney({ ...edit, requestId, expectedRevision: 0,
    journey: { name: 'Pins', stops: journeys.pinsOnly.stops } }).id);
  assert.notEqual(ids[0], ids[1]);
  for (const id of ids) assert.deepEqual(read(id).stops, journeys.pinsOnly.stops);
  assert.equal(sheets.journey_plans, undefined);
});
