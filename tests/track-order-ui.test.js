const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { indexLanguage } = require('./index-language');

const indexHtml = fs.readFileSync(path.resolve(__dirname, '..', 'index.html'), 'utf8');

function functionSource(name) {
  const asyncStart = indexHtml.indexOf(`async function ${name}(`);
  // The page's cloneTrack wrapper follows the private geometry helper of the same name.
  const start = asyncStart === -1 ? indexHtml.lastIndexOf(`function ${name}(`) : asyncStart;
  assert.notEqual(start, -1, `Expected function ${name}`);
  const open = indexHtml.indexOf('{', start);
  let depth = 0;
  for (let index = open; index < indexHtml.length; index += 1) {
    if (indexHtml[index] === '{') depth += 1;
    if (indexHtml[index] === '}') depth -= 1;
    if (depth === 0) return indexHtml.slice(start, index + 1);
  }
  assert.fail(`Could not parse ${name}`);
}

function createHarness(options = {}) {
  const { vm } = indexLanguage(options.language || 'ja');
  const state = {
    tracks: (options.ids || ['track-a', 'track-b']).map((id, orderIndex) => ({
      id, trackId: id, orderIndex, revisionId: 'v1', name: id, color: '#2196f3', sourceType: 'gpx',
      segments: [{ index: 0, points: [
        { lat: 35, lng: 139, elevation: 0, time: '' },
        { lat: 35, lng: 139.1, elevation: id === 'track-c' ? null : 1, time: '' }
      ] }]
    })),
    trackOrderSaving: false
  };
  const calls = [];
  const notifications = [];
  const context = {
    state,
    canManageMap: () => true, canEdit: () => true,
    getTrackId: (track) => String(track && (track.trackId || track.id) || ''),
    withEditToken: (payload) => ({ ...payload, __editToken: 'fresh-token' }),
    withGAS(method, payload) {
      calls.push({ method, payload });
      if (options.reject) return Promise.reject(new Error('raw order failure'));
      if (options.response) return Promise.resolve(options.response(structuredClone(state.tracks)));
      return Promise.resolve({ ok: true, tracks: state.tracks.map((track) => ({ ...track })) });
    },
    renderTrackLayers() {},
    renderTrackPanel() {},
    renderTrackImportBusy() {},
    showAppNotification(value) { notifications.push(value); }
  };
  const names = [
    'getTrackIdsForState', 'sameTrackOrder', 'setTracksOrder', 'rollbackTracksOrder',
    'saveTracksOrder', 'updateTracksOrderOptimistic', 'normalizeTrackForState', 'cloneTrack'
  ];
  const geometry = indexHtml.slice(indexHtml.indexOf('const TrackGeometryCore ='),
    indexHtml.indexOf('const PhotoTrackMatchCore ='));
  vm.runInNewContext(`${geometry}\n${names.map(functionSource).join('\n')}\nthis.api = { updateTracksOrderOptimistic };`, context);
  return { api: context.api, state, calls, notifications };
}

test('imported route ordering uses a guarded updateTracksOrder mutation and a dedicated pending state', () => {
  assert.match(indexHtml, /trackOrderSaving:\s*false/);
  assert.match(functionSource('saveTracksOrder'), /withGAS\('updateTracksOrder',\s*withEditToken\(/);
  assert.match(functionSource('attachRouteGroupSortable'), /\.route-item, \.imported-route-item/);
  assert.match(functionSource('attachRouteGroupSortable'), /updateTracksOrderOptimistic/);
});

test('optimistic imported route reorder persists and keeps the returned formal order', async () => {
  const harness = createHarness();

  await harness.api.updateTracksOrderOptimistic(['track-b', 'track-a']);

  assert.deepEqual(harness.state.tracks.map((track) => [track.trackId, track.orderIndex]), [
    ['track-b', 0], ['track-a', 1]
  ]);
  assert.deepEqual(harness.calls, [{
    method: 'updateTracksOrder',
    payload: { orderedIds: ['track-b', 'track-a'], __editToken: 'fresh-token' }
  }]);
  assert.equal(harness.state.trackOrderSaving, false);
});

test('failed imported route reorder restores the previous order without exposing raw errors', async () => {
  for (const [language, message] of [
    ['ja', /順序を保存できません/],
    ['en', /Could not save the GPX \/ GeoJSON route order/]
  ]) {
    const harness = createHarness({ reject: true, language });
    await harness.api.updateTracksOrderOptimistic(['track-b', 'track-a']);
    assert.deepEqual(harness.state.tracks.map((track) => track.trackId), ['track-a', 'track-b']);
    assert.equal(JSON.stringify(harness.notifications).includes('raw order failure'), false);
    assert.match(harness.notifications.at(-1).message, message);
    assert.equal(harness.state.trackOrderSaving, false);
  }
});

test('reordering keeps canonical mixed elevations after the response drops null fields', async () => {
  const harness = createHarness({
    ids: ['track-a', 'track-b', 'track-c'],
    response(tracks) {
      const segment = tracks[2].segments[0];
      segment.nullElevationMask = '01';
      delete segment.points[1].elevation;
      return { ok: true, tracks };
    }
  });
  const order = ['track-b', 'track-a', 'track-c'];
  assert.equal(await harness.api.updateTracksOrderOptimistic(order), true);
  assert.deepEqual(harness.state.tracks.map(track => track.trackId), order);
  const segment = harness.state.tracks[2].segments[0];
  assert.equal(segment.points[0].elevation, 0);
  assert.equal(segment.points[1].elevation, null);
  assert.equal(Object.hasOwn(segment, 'nullElevationMask'), false);
  assert.equal(harness.notifications.length, 0);
});

test('reordering still rejects unproven elevation loss and mismatched IDs', async () => {
  for (const damage of [
    tracks => { delete tracks[0].segments[0].points[0].elevation; },
    tracks => { tracks.reverse(); },
    tracks => { tracks.pop(); }
  ]) {
    const harness = createHarness({ response(tracks) { damage(tracks); return { ok: true, tracks }; } });
    assert.equal(await harness.api.updateTracksOrderOptimistic(['track-b', 'track-a']), false);
    assert.deepEqual(harness.state.tracks.map(track => track.trackId), ['track-a', 'track-b']);
    assert.equal(harness.notifications.length, 1);
    assert.equal(harness.state.trackOrderSaving, false);
  }
});
