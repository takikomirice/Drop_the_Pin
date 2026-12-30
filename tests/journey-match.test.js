const assert = require('node:assert/strict');
const test = require('node:test');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { glassRoute } = require('./fixtures/glass-route');

const api = {};
for (const file of ['track-geometry', 'photo-track-match', 'journey']) {
  const filename = path.join(__dirname, '../src/client', file + '.js');
  if (file === 'journey' && !fs.existsSync(filename)) continue;
  vm.runInNewContext(fs.readFileSync(filename, 'utf8'), api, { filename });
}

// Simulate one private read. The fixture timestamps are NOT server revisions.
function read(name = 'tokyo') {
  const { journeys, pins } = glassRoute();
  const journey = journeys[name];
  if (journey.plan) Object.assign(journey.plan, { sourceType: 'pin-route', sourceRevision: 'a'.repeat(64) });
  if (journey.actual) Object.assign(journey.actual, { sourceType: 'gpx-route', sourceRevision: 'b'.repeat(64) });
  return { journey, pins };
}

const pending = (pinId = 'tower', occurrence = 1) => ({ pinId, occurrence, match: 'pending' });
const match = (inputs, target) => structuredClone(api.matchStops(inputs, target));
const bind = (journey, pins) => {
  assert.equal(typeof api.bindJourneyStops, 'function');
  return Array.from(api.bindJourneyStops(journey, pins));
};

function suggest(pin, actual, pinId = 'tower') {
  const journey = { id: 'test', revision: 1, actual, stops: [pending(pinId)] };
  return match(bind(journey, [{ ...pin, id: pinId }]), actual)[0];
}

test('two visits to one pin stay distinct even with identical, untimed coordinates', () => {
  const { journey, pins } = read('untimed');
  journey.stops.push(pending('minato'), pending('tower', 2));
  const rows = match(bind(journey, pins), journey.actual);
  assert.deepEqual(rows.map(row => row.stop), journey.stops);
  for (const row of [rows[0], rows[2]]) {
    assert.deepEqual(row.candidates.map(c => [c.segmentIndex, c.pointIndex, c.match]),
      [[0, 0, 'position'], [0, 2, 'position']]);
  }
  assert.equal(rows[1].candidates.length, 1);
  assert.equal(rows[1].candidates[0].pointIndex, 1);
});

test('manual correction overrides time, survives a fresh read, then clears both indices', () => {
  const { journey, pins } = read('roundTrip');
  pins[0].timeZone = 'Asia/Tokyo';
  const original = structuredClone(journey);
  const inputs = bind(journey, pins);
  const rows = match(inputs, journey.actual);
  assert.deepEqual(rows.map(r => r.stop), journey.stops);
  assert.equal(rows[1].candidates[0].pointIndex, 0);
  const corrected = match([{ ...inputs[0], match: 'manual', pointIndex: 2 }, inputs[1]], journey.actual);
  const stops = corrected.map(r => r.stop);
  assert.deepEqual(stops[0], { ...pending(), match: 'manual', segmentIndex: 0, pointIndex: 2 });
  assert.deepEqual(journey, original);
  const saved = structuredClone({ ...journey, revision: 2, stops });
  const reloaded = bind(saved, pins);
  assert.deepEqual(match(reloaded, saved.actual).map(r => r.stop), stops);
  const cleared = match([reloaded[0], { ...reloaded[1], match: 'pending' }], saved.actual);
  assert.deepEqual(cleared.map(r => r.stop), [stops[0], pending('tower', 2)]);
});

test('out-of-range, non-integer, unbound and invalid visit references cannot confirm', () => {
  const { journey, pins } = read();
  const [bound] = bind(journey, pins);
  for (const override of [{ segmentIndex: 2 }, { pointIndex: 3 }, { pointIndex: -1 }, { pointIndex: '0' },
    { pointIndex: 0.5 }, { match: 'auto' }, { occurrence: 2 }, { source: undefined }]) {
    assert.deepEqual(match([{ ...bound, ...override }], journey.actual)[0].stop, pending());
  }
  assert.deepEqual(match(journey.stops, journey.actual).map(r => r.stop),
    journey.stops.map(s => pending(s.pinId)));
});

test('same-length replacement invalidates every choice until saved pending and reloaded', () => {
  const { journey, pins } = read();
  const inputs = bind(journey, pins);
  const original = structuredClone(journey.actual);
  for (const change of [{ sourceType: 'geojson-route' }, { sourceId: 'other' },
    { sourceRevision: 'c'.repeat(64) }, { sourceRevision: '' }, { sourceType: undefined }]) {
    Object.assign(journey.actual, original, change);
    const rows = match(inputs, journey.actual);
    assert.deepEqual(rows.map(r => r.stop), journey.stops.map(s => pending(s.pinId)));
    assert.ok(rows.every(r => !r.canSelect && !r.candidates.length));
  }
  const actual = { ...original, sourceRevision: 'd'.repeat(64) };
  const stops = match(inputs, actual).map(r => r.stop);
  const reloaded = bind({ ...journey, actual, stops, revision: 2 }, pins);
  assert.ok(match(reloaded, actual).every(r => r.canSelect && r.stop.match === 'pending'));
  const selection = { ...reloaded[0], match: 'manual', segmentIndex: 1, pointIndex: 0 };
  assert.equal(match([selection], actual)[0].stop.match, 'manual');
});

test('actual takes precedence, even when imported, and cannot transfer its points to plan', () => {
  const { journey, pins } = read();
  journey.actual.kind = 'imported';
  const inputs = bind(journey, pins);
  assert.deepEqual(match(inputs, journey.actual).map(r => r.stop), journey.stops);
  assert.ok(match(inputs, journey.plan).every(r => !r.canSelect && r.stop.match === 'pending'));
  const plan = read('planOnly').journey;
  const planInputs = bind(plan, pins);
  assert.equal(match(planInputs, plan.plan)[0].candidates[0].pointIndex, 0);
  assert.ok(match(planInputs, journey.actual).every(r => !r.canSelect));
});

test('a lost actual does not silently switch to plan, but a retained fixed plan stays usable', () => {
  const { journey, pins } = read();
  delete journey.actual;
  journey.actualChanged = true;
  const lost = match(bind(journey, pins), journey.plan);
  assert.ok(lost.every(r => !r.canSelect && r.stop.match === 'pending'));
  delete journey.actualChanged;
  journey.planChanged = true;
  journey.stops = journey.stops.slice(0, 1);
  assert.deepEqual(match(bind(journey, pins), journey.plan)[0].stop, journey.stops[0]);
  delete journey.plan;
  assert.deepEqual(match(bind(journey, pins), undefined)[0].stop, pending());
});

test('a shared projection has no source binding or candidate information', () => {
  const { journey, pins } = read();
  const { kind, sourceId, sourceType, segments } = journey.actual;
  const actual = { kind, sourceId, sourceType, segments: segments.map(s => s.map(({ lat, lng }) => ({ lat, lng }))) };
  const shared = { actual, stops: [{ pinId: 'tower', occurrence: 1 }] };
  assert.deepEqual(bind(shared, pins), []);
  assert.deepEqual(match(shared.stops, actual)[0].candidates, []);
});

test('wall time uses the source zone or explicit offset, independent of browser time', () => {
  const { journey, pins } = read('roundTrip');
  for (const time of [
    { eventAt: pins[0].eventAt, timeZone: 'Asia/Tokyo' },
    { eventAt: '2026-09-30T20:00', timeZone: 'America/New_York' },
    { eventAt: '2026-10-01T05:30', utcOffsetMinutes: 330 },
    { eventAt: '2026-09-30T17:00:00-07:00' },
    { eventAt: '2026-10-01T00:00:00.000Z' }
  ]) {
    const row = suggest({ ...pins[0], ...time }, journey.actual);
    assert.deepEqual(row.stop, pending());
    assert.deepEqual(row.candidates, [
      { segmentIndex: 0, pointIndex: 0, match: 'time', distanceMeters: 0, timeDeltaSeconds: 0 }
    ]);
  }
});

test('invalid or unknown local times never establish a time match', () => {
  const { journey, pins } = read();
  for (const time of [
    { eventAt: '2026-10-01T00:00:00' },
    { eventAt: '2026-10-01T00:00:00', timeZone: 'Unknown/Zone' },
    { eventAt: '2026-10-01T00:00:00', utcOffsetMinutes: null },
    { eventAt: '2026-10-01T00:00:00', utcOffsetMinutes: 841 },
    { eventAt: '2026-09-31T00:00:00', utcOffsetMinutes: 0 },
    { eventAt: '2026-09-31T00:00:00Z' },
    { timestamp: '2026-10-01T00:00:00Z' }, {}
  ]) {
    assert.deepEqual(suggest(time, journey.actual).candidates, []);
    const row = suggest({ lat: pins[0].lat, lng: pins[0].lng, ...time }, journey.actual);
    assert.deepEqual(row.stop, pending());
    assert.deepEqual(row.candidates.map(c => [c.match, c.timeDeltaSeconds]), [['position', null]]);
  }
});

test('ambiguous or skipped daylight saving wall times cannot select a visit', () => {
  const { journey } = read();
  for (const [eventAt, times] of [
    ['2026-11-01T01:30', ['2026-11-01T05:30:00Z', '2026-11-01T06:30:00Z']],
    ['2026-03-08T02:30', ['2026-03-08T06:30:00Z', '2026-03-08T07:30:00Z']]
  ]) {
    journey.actual.segments = [times.map(time => ({ lat: 0, lng: 0, time }))];
    assert.deepEqual(suggest({ eventAt, timeZone: 'America/New_York' }, journey.actual).candidates, []);
  }
});

test('a distant photo cannot win by time alone and invalid GPS is not an unplaced pin', () => {
  const { journey, pins } = read();
  const eventAt = journey.actual.segments[0][0].time;
  for (const position of [pins[5], { lat: 91, lng: 0 }, { lat: 35, lng: null },
    { ...pins[0], lat: pins[0].lat + 0.0005 }]) {
    assert.deepEqual(suggest({ ...position, eventAt }, journey.actual).candidates, []);
  }
  const near = suggest({ ...pins[0], lat: pins[0].lat + 0.0004, eventAt }, journey.actual);
  assert.ok(Math.abs(near.candidates[0].distanceMeters - 44.48) < 0.1);
  const unplaced = suggest({ lat: null, lng: null, eventAt }, journey.actual);
  assert.equal(unplaced.candidates[0].distanceMeters, null);
  assert.deepEqual(unplaced.stop, pending());
});

test('time hints refer to existing nearest vertices only, retaining ties and duplicate times', () => {
  const { journey } = read();
  const [a, b] = journey.actual.segments[0];
  b.time = '2026-10-01T00:01:00Z';
  journey.actual.segments = [[a, b], [a]];
  const query = eventAt => suggest({ eventAt }, journey.actual).candidates
    .map(c => [c.segmentIndex, c.pointIndex, c.timeDeltaSeconds]);
  assert.deepEqual(query(a.time), [[0, 0, 0], [1, 0, 0]]);
  assert.deepEqual(query('2026-10-01T00:00:30Z'), [[0, 0, -30], [0, 1, 30]]);
  assert.deepEqual(query('2026-10-01T00:00:50Z'), [[0, 1, 10]]);
});

test('no time candidate crosses a recording break, missing time, reverse clock or long gap', () => {
  const { journey, pins } = read();
  const [a, b] = journey.actual.segments[0];
  const c = { ...b, time: '2026-10-01T00:01:00Z' };
  const eventAt = '2026-10-01T00:00:30Z';
  for (const segments of [[[a], [c]], [[a, { lat: 0, lng: 0 }, c]], [[c, a]], [[a, b]], [[c]]]) {
    const actual = { ...journey.actual, segments };
    assert.deepEqual(suggest({ ...pins[0], eventAt }, actual).candidates, []);
    assert.deepEqual(suggest({ eventAt }, actual).candidates, []);
  }
});

function compare(journey) {
  assert.equal(typeof api.compareJourney, 'function');
  return structuredClone(api.compareJourney(journey));
}

const unknown = {
  planDistanceMeters: null, actualDistanceMeters: null, distanceDifferenceMeters: null,
  estimatedSeconds: null, elapsedSeconds: null, timeDifferenceSeconds: null, confirmedStops: null
};

test('Tokyo compares the road vertices to two recorded lines, excluding the seven-minute break', () => {
  const { journey } = read();
  const original = structuredClone(journey);
  const result = compare(journey);
  // Spherical law of cosines, 6371008.8 m sphere. Recorded parts are 2645.20 and 2242.14 m.
  assert.ok(Math.abs(result.planDistanceMeters - 5869.36) < 0.01);
  assert.ok(Math.abs(result.actualDistanceMeters - 4887.34) < 0.01);
  assert.ok(Math.abs(result.distanceDifferenceMeters + 982.02) < 0.01);
  assert.equal(result.estimatedSeconds, 1800);
  assert.equal(result.elapsedSeconds, 1680);
  assert.equal(result.timeDifferenceSeconds, -120);
  assert.equal(result.confirmedStops, 6);
  assert.deepEqual(journey, original);
});

test('only valid confirmed occurrences count, including repeat visits and plan-only stops', () => {
  const { journey } = read('roundTrip');
  assert.equal(compare(journey).confirmedStops, 2);
  journey.stops[1].pointIndex = 3;
  assert.equal(compare(journey).confirmedStops, 1);
  journey.stops[0] = pending();
  assert.equal(compare(journey).confirmedStops, 0);
  const { journey: planned } = read('planOnly');
  planned.stops[0] = { ...pending(), match: 'manual', segmentIndex: 0, pointIndex: 0 };
  assert.equal(compare(planned).confirmedStops, 1);
});

test('recording alone has no estimate or difference, plan alone has no elapsed time', () => {
  const plan = compare(read('planOnly').journey);
  assert.deepEqual(plan, { ...unknown, planDistanceMeters: plan.planDistanceMeters, estimatedSeconds: 1800, confirmedStops: 0 });
  assert.ok(plan.planDistanceMeters > 5800);
  const actual = compare(read('recordedOnly').journey);
  assert.deepEqual(actual, { ...unknown, actualDistanceMeters: actual.actualDistanceMeters, elapsedSeconds: 1680, confirmedStops: 0 });
  assert.ok(actual.actualDistanceMeters > 4800);
  assert.deepEqual(compare(read('pinsOnly').journey), { ...unknown, confirmedStops: 0 });
});

test('unclassified timed imports cannot contribute actuals, counts or differences', () => {
  const { journey } = read('imported');
  assert.deepEqual(compare(journey), unknown);
  const tokyo = read().journey;
  tokyo.actual.kind = 'imported';
  assert.deepEqual(compare(tokyo), { ...unknown, estimatedSeconds: 1800,
    planDistanceMeters: compare(read('planOnly').journey).planDistanceMeters });
});

test('distance stays independent of a missing estimate or incomplete, invalid or reversed times', () => {
  for (const time of [undefined, '', 'invalid', '2026-10-01T00:03:00', '2026-09-30T23:59:59Z']) {
    const { journey } = read();
    journey.actual.segments[0][1].time = time;
    const result = compare(journey);
    assert.equal(result.elapsedSeconds, null);
    assert.equal(result.estimatedSeconds, 1800);
    assert.equal(result.timeDifferenceSeconds, null);
    assert.ok(result.distanceDifferenceMeters < -982);
  }
  for (const value of [undefined, null, '', -1, NaN, Infinity, '1800']) {
    const { journey } = read();
    journey.plan.estimatedSeconds = value;
    const result = compare(journey);
    assert.equal(result.estimatedSeconds, null);
    assert.equal(result.elapsedSeconds, 1680);
    assert.equal(result.timeDifferenceSeconds, null);
  }
});

test('real zero values and zero differences survive, without inventing a duration from one timestamp', () => {
  const { journey } = read();
  const origin = { lat: 0, lng: 0, time: '1970-01-01T00:00:00Z' };
  journey.plan.estimatedSeconds = 0;
  journey.plan.segments = [[origin, origin]];
  journey.actual.segments = [[origin, origin]];
  journey.stops = [];
  assert.deepEqual(compare(journey), {
    planDistanceMeters: 0, actualDistanceMeters: 0, distanceDifferenceMeters: 0,
    estimatedSeconds: 0, elapsedSeconds: 0, timeDifferenceSeconds: 0, confirmedStops: 0
  });
  journey.actual.segments = [[origin]];
  assert.equal(compare(journey).elapsedSeconds, null);
  assert.equal(compare(journey).actualDistanceMeters, 0);
});

test('a changed fixed plan remains visible, lost paths and deleted stops do not yield stale counts', () => {
  const { journey } = read();
  journey.planChanged = true;
  assert.equal(compare(journey).confirmedStops, 6);
  assert.equal(compare(journey).timeDifferenceSeconds, -120);
  delete journey.plan;
  assert.equal(compare(journey).confirmedStops, 6);
  assert.equal(compare(journey).distanceDifferenceMeters, null);
  journey.stopsChanged = true;
  assert.equal(compare(journey).confirmedStops, null);
  assert.equal(compare(journey).elapsedSeconds, 1680);
  const lost = read().journey;
  lost.actualChanged = true;
  delete lost.actual;
  assert.equal(compare(lost).confirmedStops, null);
  assert.equal(compare(lost).actualDistanceMeters, null);
  assert.equal(compare(lost).timeDifferenceSeconds, null);
});

test('no actual derived from fallback lines, planned straight paths or invalid segments', () => {
  for (const change of [{ fallback: true }, { profile: 'straight' }, { sourceType: 'pin-route' },
    { segments: [] }, { segments: [[]] }, { segments: [[{ lat: null, lng: 0 }]] },
    { segments: [[{ lat: 91, lng: 20 }]] }]) {
    const { journey } = read();
    Object.assign(journey.actual, change);
    const result = compare(journey);
    assert.equal(result.actualDistanceMeters, null);
    assert.equal(result.elapsedSeconds, null);
    assert.equal(result.confirmedStops, null);
    assert.equal(result.distanceDifferenceMeters, null);
    assert.equal(result.timeDifferenceSeconds, null);
  }
});

test('shared data never regenerates a private comparison from coordinates', () => {
  const { plan, actual } = read().journey;
  assert.equal(compare({ plan, actual, stops: [] }), null);
  assert.equal(compare(null), null);
});

test('unverifiable source metadata cannot turn unknown confirmed counts into zero', () => {
  for (const change of [{ sourceType: undefined }, { sourceId: '' }, { sourceRevision: undefined },
    { sourceType: 'unknown-route' }]) {
    const { journey, pins } = read();
    Object.assign(journey.actual, change);
    assert.equal(compare(journey).confirmedStops, null);
    const rows = match(bind(journey, pins), journey.actual);
    assert.ok(rows.every(row => !row.canSelect && row.stop.match === 'pending'));
  }
});

test('a position hint becomes saveable only by explicit choice and is invalid on another revision', () => {
  const { journey, pins } = read('untimed');
  const [input] = bind(journey, pins);
  const [row] = match([input], journey.actual);
  const accepted = { ...input, ...row.candidates[1] };
  const chosen = { ...pending(), match: 'position', segmentIndex: 0, pointIndex: 2 };
  assert.deepEqual(match([accepted], journey.actual)[0].stop, chosen);
  assert.deepEqual(match([accepted], { ...journey.actual, sourceRevision: 'e'.repeat(64) })[0].stop, pending());
  const saved = { ...journey, revision: 2, stops: [chosen] };
  assert.deepEqual(match(bind(saved, pins), saved.actual)[0].stop, chosen);
});

test('a supplied wall-clock offset only adds time suggestions on intact timed edges', () => {
  const { journey } = read();
  const [a, b] = journey.actual.segments[0];
  const c = { ...b, time: '2026-10-01T00:01:00Z' };
  const pin = Object.freeze({ eventAt: '2026-10-01T05:30:20' });
  const candidates = (segments, text) => structuredClone(api.journeyOffsetCandidates(pin,segments,text));
  assert.deepEqual(candidates([[a,c]],'+05:30').map(p=>p.match), ['time']);
  for (const segments of [[[a],[c]], [[a,{lat:0,lng:0},c]], [[c,a]], [[a,b]], [[a]]]) {
    assert.deepEqual(candidates(segments,'+05:30'), []);
  }
  for (const text of ['', '+14:01', '-00:00', 'local']) {
    assert.deepEqual(candidates([[a,c]],text), []);
  }
});
