const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { glassRoute } = require('./fixtures/glass-route');

function source(name) {
  return fs.readFileSync(path.join(__dirname, '../src/client', name), 'utf8');
}

function playback() {
  const file = path.join(__dirname, '../src/client/route-playback.js');
  assert.ok(fs.existsSync(file), 'Missing route playback implementation');
  return new Function(source('track-geometry.js') + '\n' + source('route-playback.js')
    + '\nreturn RoutePlayback;')();
}

const point = (lng, time) => ({ lat: 0, lng, time });
const recorded = (...segments) => ({ kind: 'recorded', sourceId: 'test', segments });
const utc = seconds => new Date(seconds * 1000).toISOString();
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-7, actual + ' ≠ ' + expected);

test('empty or corrupt paths cannot start, even with an otherwise valid point', () => {
  const { buildTimeline } = playback();
  for (const path of [undefined, recorded([], []), recorded([point(0), point(181)]),
    recorded([{ lat: null, lng: 1 }]), recorded([point(NaN)])]) {
    assert.equal(buildTimeline(path), null);
  }
});

test('one point and stationary duplicates remain visible for a finite interval', () => {
  const { buildTimeline, sampleTimeline } = playback();
  for (const points of [[point(1)], [point(1), point(1)]]) {
    const line = buildTimeline(recorded(points));
    assert.ok(line.durationMs > 0 && Number.isFinite(line.durationMs));
    const start = sampleTimeline(line, -100);
    assert.deepEqual(start.position, { lat: 0, lng: 1 });
    assert.equal(start.elapsedMs, 0);
    assert.equal(start.ended, false);
    const end = sampleTimeline(line, line.durationMs + 1);
    assert.deepEqual(end.position, start.position);
    assert.equal(end.elapsedMs, line.durationMs);
    assert.equal(end.ended, true);
  }
});

test('clock spacing controls recorded movement, not edge length', () => {
  const { buildTimeline, sampleTimeline } = playback();
  const line = buildTimeline(recorded([point(0, utc(0)), point(1, utc(10)), point(2, utc(40))]));
  assert.equal(line.basis, 'time');
  assert.equal(line.recordedDurationMs, 40000);
  near(sampleTimeline(line, line.motionMs / 4).position.lng, 1);
  near(sampleTimeline(line, line.motionMs / 2).position.lng, 4 / 3);
});

test('an overnight rest is shortened without changing recorded duration', () => {
  const { buildTimeline, sampleTimeline } = playback();
  const line = buildTimeline(recorded([point(0, utc(0)), point(0, utc(86400)), point(1, utc(86460))]));
  assert.equal(line.recordedDurationMs, 86460000);
  assert.ok(line.durationMs < 120000);
  assert.ok(sampleTimeline(line, line.motionMs * 0.95).position.lng > 0);
});

for (const [label, time] of [['missing', undefined], ['reversed', utc(3)], ['equal', utc(10)],
  ['invalid calendar', '2026-02-30T00:00:00Z'], ['unknown zone', '2026-01-01T00:00:00']]) {
  test(label + ' timestamps use distance without reordering vertices', () => {
    const { buildTimeline, sampleTimeline } = playback();
    const line = buildTimeline(recorded([point(0, utc(0)), point(1, utc(10)), point(3, time)]));
    assert.equal(line.basis, 'distance');
    assert.equal(line.recordedDurationMs, null);
    near(sampleTimeline(line, line.motionMs / 2).position.lng, 1.5);
  });
}

test('plans, unclassified imports and untimed paths never claim a measured time', () => {
  const { journeys } = glassRoute();
  const { buildTimeline } = playback();
  for (const path of [journeys.planOnly.plan, journeys.imported.actual, journeys.untimed.actual,
    { ...journeys.imported.actual, kind: 'plan' }]) {
    const line = buildTimeline(path);
    assert.equal(line.kind, path.kind);
    assert.equal(line.basis, 'distance');
    assert.equal(line.recordedDurationMs, null);
  }
});

test('jump across missing segments preserves separate trails and clears the previous stop', () => {
  const { buildTimeline, sampleTimeline } = playback();
  const route = recorded([point(0, utc(0)), point(1, utc(10))], [],
    [point(90, utc(990)), point(91, utc(1000))]);
  const original = structuredClone(route);
  const stop = { pinId: 'start', occurrence: 1, match: 'manual', segmentIndex: 0, pointIndex: 1 };
  const line = buildTimeline(route, [stop]);
  assert.equal(line.recordedDurationMs, 20000);
  const boundary = line.stops[0].atMs;
  assert.equal(sampleTimeline(line, boundary - 1).currentStop, null);
  assert.equal(sampleTimeline(line, boundary).currentStop.pinId, 'start');
  for (let ms = 0; ms < line.durationMs; ms += 5) {
    const frame = sampleTimeline(line, ms);
    assert.ok(frame.position.lng <= 1 || frame.position.lng >= 90);
    if (frame.segmentIndex === 2) assert.equal(frame.currentStop, null);
  }
  const end = sampleTimeline(line, line.durationMs);
  assert.deepEqual(end.passedSegments.map(s => s.map(p => p.lng)), [[0, 1], [90, 91]]);
  const back = sampleTimeline(line, boundary / 2);
  assert.deepEqual(back.passedSegments.map(s => s.map(p => p.lng)), [[0, 0.5]]);
  assert.deepEqual(route, original);
});

test('distance excludes segment gaps and preserves original segment indices', () => {
  const { buildTimeline, sampleTimeline } = playback();
  const line = buildTimeline(recorded([], [point(0)], [point(90), point(90.001)]));
  assert.ok(line.distanceMeters > 111 && line.distanceMeters < 112);
  assert.equal(sampleTimeline(line, 0).segmentIndex, 1);
  assert.equal(sampleTimeline(line, line.durationMs).segmentIndex, 2);
});

test('only confirmed in-range visits get cues and each return is independently seekable', () => {
  const { buildTimeline, sampleTimeline } = playback();
  const { actual, stops } = glassRoute().journeys.roundTrip;
  const line = buildTimeline(actual, [...stops, { pinId: 'shared', occurrence: 1 },
    { ...stops[0], match: 'pending' }, { ...stops[0], occurrence: 0 },
    { ...stops[0], segmentIndex: 5 }, { ...stops[0], pointIndex: 3 },
    { ...stops[0], pointIndex: 0.5 }, { ...stops[0], sourceRevision: 'obsolete' }]);
  assert.equal(line.stops.length, 2);
  for (const i of [1, 0, 1]) {
    const frame = sampleTimeline(line, line.stops[i].atMs);
    assert.equal(frame.currentStop.occurrence, i + 1);
    assert.equal(frame.currentStop.pinId, 'tower');
  }
});

test('different stops on one vertex have separate arrival times', () => {
  const { buildTimeline, sampleTimeline } = playback();
  const { actual, stops } = glassRoute().journeys.tokyo;
  const line = buildTimeline(actual, [stops[0], { ...stops[0], pinId: 'minato' }]);
  assert.ok(line.stops[1].atMs > line.stops[0].atMs);
  assert.equal(sampleTimeline(line, line.stops[1].atMs).currentStop.pinId, 'minato');
});

function player(reducedMotion = false) {
  const { createController } = playback();
  assert.equal(typeof createController, 'function', 'Missing playback controls');
  let now = 0;
  let id = 0;
  const frames = new Map();
  const exits = new Set();
  const clock = {
    performance: { now: () => now },
    requestAnimationFrame(fn) { frames.set(++id, fn); return id; },
    cancelAnimationFrame(key) { frames.delete(key); },
    addEventListener(type, fn) { if (type === 'pagehide') exits.add(fn); },
    removeEventListener(type, fn) { if (type === 'pagehide') exits.delete(fn); },
    matchMedia: () => ({ matches: reducedMotion })
  };
  const state = {
    frames, exits, arrivals: [], audio: [], pans: [], fits: [], restored: [], clears: 0,
    selection: 'original', center: { lat: 34, lng: 138 }, zoom: 12,
    advance(ms, render = true) {
      now += ms;
      if (!render) return;
      const callbacks = [...frames.values()];
      frames.clear();
      for (const fn of callbacks) fn(now);
    }
  };
  const map = {
    getCenter: () => state.center,
    getZoom: () => state.zoom,
    fitBounds(points, opts) { state.fits.push({ points, opts }); },
    getSize: () => ({ x: 800, y: 600 }),
    latLngToContainerPoint: p => ({
      x: 400 + (p.lng - state.center.lng) * 10000, y: 300 - (p.lat - state.center.lat) * 10000
    }),
    panBy([x, y], opts) {
      state.pans.push({ x, y, opts });
      state.center = { lat: state.center.lat - y / 10000, lng: state.center.lng + x / 10000 };
    },
    setView(center, zoom, opts) {
      state.restored.push({ center, zoom, opts });
      // Leaflet's same-zoom pan truncates the offset to whole pixels.
      state.center = !opts.reset && zoom === state.zoom
        ? { lat: center.lat + 0.00002, lng: center.lng } : center;
      state.zoom = zoom;
    }
  };
  state.controls = createController({
    map, clock,
    getSelection: () => state.selection,
    restoreSelection(selection) { state.selection = selection; },
    showStop(stop) {
      state.arrivals.push(stop?.pinId ?? null);
      state.selection = stop?.pinId ?? null;
    },
    audio: {
      playOnRequest(pinId) { state.audio.push(pinId); },
      close() { state.audio.push('closed'); }
    },
    render(frame, timeline) { state.frame = frame; state.timeline = timeline; },
    clear() { state.clears++; }
  });
  return state;
}

test('start uses actual by default and never transfers its indices to plan', () => {
  const s = player();
  const { journeys } = glassRoute();
  const c = s.controls;
  assert.equal(c.start(journeys.pinsOnly), false);
  assert.equal(s.frames.size, 0);
  assert.equal(c.start(journeys.tokyo), true);
  assert.equal(s.timeline.kind, 'recorded');
  assert.equal(s.frame.currentStop.pinId, 'tower');
  c.start(journeys.tokyo, 'plan');
  assert.equal(s.timeline.kind, 'plan');
  assert.equal(s.timeline.stops.length, 0);
  c.start({ ...journeys.planOnly, stops: [journeys.tokyo.stops[0]] });
  assert.equal(s.timeline.stops.length, 1);
  c.leave();
});

test('shared projection and paths without a revision cannot reconstruct visits', () => {
  const s = player();
  const { actual, stops } = glassRoute().journeys.tokyo;
  const shared = {
    actual: { sourceType: 'gpx-route', sourceId: actual.sourceId, kind: actual.kind,
      segments: actual.segments.map(a => a.map(({ lat, lng }) => ({ lat, lng }))) },
    stops: stops.map(({ pinId, occurrence }) => ({ pinId, occurrence }))
  };
  for (const input of [shared, { ...shared, stops }]) {
    s.controls.start(input);
    assert.equal(s.timeline.basis, 'distance');
    assert.equal(s.timeline.recordedDurationMs, null);
    assert.deepEqual(s.timeline.stops, []);
    assert.equal(s.frame.currentStop, null);
    s.controls.playAudio(null);
    assert.equal(s.audio.filter(v => v !== 'closed').length, 0);
  }
  s.controls.leave();
});

test('speed changes between frames preserve elapsed time and pause freezes it', () => {
  const s = player();
  const c = s.controls;
  c.start(glassRoute().journeys.tokyo);
  s.advance(200, false);
  c.setSpeed(1.5);
  s.advance(100);
  assert.equal(s.frame.elapsedMs, 350);
  c.setSpeed(0);
  c.setSpeed(Infinity);
  s.advance(100, false);
  c.pause();
  assert.equal(s.frame.elapsedMs, 500);
  assert.equal(s.frame.playing, false);
  assert.equal(s.frames.size, 0);
  s.advance(5000);
  c.setSpeed(2);
  c.play();
  c.play();
  assert.equal(s.frames.size, 1);
  s.advance(200);
  assert.equal(s.frame.elapsedMs, 900);
  assert.equal(s.frame.speed, 2);
  c.leave();
});

test('previous, next and seek update photos on arrivals, without automatic audio', () => {
  const s = player();
  const c = s.controls;
  c.start(glassRoute().journeys.tokyo);
  c.previous();
  s.advance(100);
  assert.deepEqual(s.arrivals, ['tower']);
  c.pause();
  c.next();
  assert.equal(s.frame.currentStop.pinId, 'minato');
  c.next();
  c.previous();
  assert.equal(s.frame.elapsedMs, s.timeline.stops[1].atMs);
  c.seek(s.timeline.stops[4].atMs);
  c.seek(-100);
  assert.deepEqual(s.arrivals, ['tower', 'minato', 'tsukiji', 'minato', 'hibiya', 'tower']);
  assert.equal(s.frames.size, 0);
  assert.ok(s.audio.every(value => value === 'closed'));
  c.play();
  s.advance(s.timeline.stops[1].atMs);
  assert.equal(s.arrivals.at(-1), 'minato');
  c.leave();
});

test('only a click on the current cue pauses playback and delegates to existing audio', () => {
  const s = player();
  const c = s.controls;
  c.start(glassRoute().journeys.tokyo);
  const first = s.frame.currentStop;
  c.playAudio(first);
  assert.equal(s.audio.at(-1), 'tower');
  assert.equal(s.frame.playing, false);
  assert.equal(s.frames.size, 0);
  c.next();
  assert.equal(s.audio.at(-1), 'closed');
  c.play();
  c.playAudio(first);
  assert.equal(s.frame.playing, true);
  c.playAudio(s.frame.currentStop);
  assert.equal(s.audio.at(-1), 'minato');
  c.play();
  assert.equal(s.audio.at(-1), 'closed');
  c.playAudio(s.frame.currentStop);
  c.leave();
  assert.equal(s.audio.at(-1), 'closed');
  c.playAudio(first);
  assert.equal(s.audio.at(-1), 'closed');
});

test('end, seeking past the end and pagehide restore the map and remove all playback work', () => {
  const s = player();
  const c = s.controls;
  const journey = glassRoute().journeys.tokyo;
  for (let i = 0; i < 10; i++) {
    c.start(journey);
    assert.equal(s.exits.size, 1);
    if (i % 2 === 0) s.zoom = 15;
    if (i % 3 === 0) s.advance(s.timeline.durationMs);
    if (i % 3 === 1) c.seek(s.timeline.durationMs + 1);
    if (i % 3 === 2) for (const exit of s.exits) exit();
    c.leave();
    assert.equal(s.frames.size, 0);
    assert.equal(s.exits.size, 0);
    assert.equal(s.selection, 'original');
    assert.deepEqual(s.center, { lat: 34, lng: 138 });
    assert.equal(s.zoom, 12);
    assert.equal(s.restored.at(-1).opts.animate, false);
    assert.equal(s.clears, i + 1);
    assert.equal(s.restored.length, i + 1);
  }
});

test('restart rejects stale callbacks and resets speed and selection', () => {
  const s = player();
  const c = s.controls;
  const { journeys } = glassRoute();
  c.start(journeys.tokyo);
  c.setSpeed(2);
  const stale = [...s.frames.values()][0];
  c.start(journeys.imported);
  stale(90000);
  assert.equal(s.frames.size, 1);
  assert.equal(s.frame.elapsedMs, 0);
  assert.equal(s.frame.speed, 1);
  assert.equal(s.timeline.kind, 'imported');
  c.leave();
  assert.equal(s.selection, 'original');
});

test('follow ignores small movements and never zooms, reduced motion skips continuous following', () => {
  for (const reduced of [false, true]) {
    const s = player(reduced);
    const actual = recorded([point(0), point(1)]);
    s.controls.start({ actual });
    const initialPans = s.pans.length;
    for (let i = 0; i < 10; i++) s.advance(10);
    assert.equal(s.pans.length, initialPans);
    s.advance(s.timeline.motionMs / 2);
    if (reduced) assert.equal(s.pans.length, initialPans);
    else assert.ok(s.pans.length > initialPans);
    assert.equal(s.fits.length, reduced ? 1 : 0);
    if (reduced) {
      assert.equal(s.fits[0].opts.animate, false);
      assert.equal(s.fits[0].opts.maxZoom, 12);
      assert.deepEqual(s.fits[0].points.map(p => p.lng), [0, 1]);
    }
    assert.equal(s.restored.length, 0);
    assert.equal(s.zoom, 12);
    s.controls.seek(0);
    assert.ok(s.pans.every(p => p.opts.animate === false));
    s.controls.leave();
  }
});

test('20,000 vertices support forward and reverse seeks without joining tracks', () => {
  const s = player();
  const segments = [0, 10].map(base => Array.from({ length: 10000 }, (_, i) => point(base + i / 10000)));
  s.controls.start({ actual: recorded(...segments) });
  s.controls.pause();
  for (let i = 1; i <= 1000; i++) {
    s.controls.seek((i % 2 ? 0.9 : 0.1) * s.timeline.durationMs);
    assert.equal(s.frame.segmentIndex, i % 2 ? 1 : 0);
  }
  s.controls.seek(s.timeline.durationMs - 1);
  assert.deepEqual(s.frame.passedSegments.map(a => a.length), [10000, 10000]);
  s.controls.leave();
});

test('the walker and line use the same nearby Leaflet world across the date line', () => {
  const { buildTimeline, sampleTimeline } = playback();
  for (const sign of [1, -1]) {
    const line = buildTimeline(recorded([point(179 * sign), point(-179 * sign)]));
    near(sampleTimeline(line, line.motionMs / 2).position.lng, 180 * sign);
    const end = sampleTimeline(line, line.durationMs);
    near(end.position.lng, 181 * sign);
    near(end.passedSegments[0][1].lng, 181 * sign);
  }
});

test('the Leaflet trail removes future segments on rewind and clears all layers on leave', () => {
  const { buildTimeline, sampleTimeline, createTrail } = playback();
  assert.equal(typeof createTrail, 'function', 'Missing Leaflet trail');
  const map = new Set();
  const L = {
    polyline(points) {
      return {
        points,
        addTo(target) { target.add(this); return this; },
        remove() { map.delete(this); },
        setLatLngs(value) { this.points = value; },
        setLatLng(value) { this.position = value; }
      };
    },
    circleMarker() { return this.polyline(null); }
  };
  const trail = createTrail(map, { L });
  const line = buildTimeline(recorded([point(0), point(1)], [point(50), point(51)]));
  function lines() {
    return [...map].flatMap(layer => layer.points || []).map(segment => segment.map(p => p.lng));
  }
  for (let i = 0; i < 10; i++) {
    trail.render(sampleTimeline(line, line.durationMs - 1), line);
    assert.deepEqual(lines(), [[0, 1], [50, 51]]);
    const back = sampleTimeline(line, line.motionMs / 4);
    trail.render(back, line);
    assert.deepEqual(lines(), [[0, 0.5]]);
    assert.deepEqual([...map].find(layer => layer.position).position, back.position);
    trail.clear();
    assert.equal(map.size, 0);
  }
});

test('reduced motion renders discrete movement but does not delay a seek or pause', () => {
  const s = player(true);
  s.controls.start(glassRoute().journeys.tokyo);
  const start = s.frame;
  s.advance(16);
  assert.equal(s.frame, start);
  s.controls.seek(3000);
  assert.equal(s.frame.elapsedMs, 3000);
  s.advance(16);
  s.controls.pause();
  assert.equal(s.frame.elapsedMs, 3016);
  s.controls.leave();
});

test('closing a player with pending sound also clears the view when the audio host throws', () => {
  const { createController } = playback();
  const events = [];
  const c = createController({
    clock: {
      performance, matchMedia: () => ({ matches: false }),
      addEventListener() {}, removeEventListener() {},
      requestAnimationFrame() { return 1; }, cancelAnimationFrame() { events.push('cancel'); }
    },
    map: {
      getCenter() {}, getZoom() {}, getSize: () => ({ x: 400, y: 400 }),
      latLngToContainerPoint: () => ({ x: 200, y: 200 }), setView() { events.push('view'); }
    },
    getSelection() {}, restoreSelection() { events.push('selection'); },
    showStop() {}, render() {}, clear() { events.push('clear'); },
    audio: { close() { throw new Error('host closed'); } }
  });
  c.start(glassRoute().journeys.tokyo);
  assert.throws(c.leave, /host closed/);
  assert.deepEqual(events, ['cancel', 'clear', 'view', 'selection']);
});

test('many stationary GPS samples shorten the same rest as two samples', () => {
  const { buildTimeline } = playback();
  const samples = Array.from({ length: 241 }, (_, i) => point(0, utc(60 * i)));
  const end = point(1, utc(14500));
  const dense = buildTimeline(recorded([...samples, end]));
  const sparse = buildTimeline(recorded([samples[0], samples.at(-1), end]));
  assert.equal(dense.recordedDurationMs, 14500000);
  near(dense.durationMs, sparse.durationMs);
});

test('a single-point path reaches its end and restores the previous map on the clock', () => {
  const s = player();
  s.controls.start({ actual: recorded([point(0)]) });
  s.advance(s.timeline.durationMs - 1);
  assert.equal(s.clears, 0);
  s.advance(1);
  assert.equal(s.frame.ended, true);
  assert.equal(s.clears, 1);
  assert.equal(s.frames.size, 0);
});
