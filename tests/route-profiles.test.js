const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const { glassRoute } = require('./fixtures/glass-route');

const layers = fs.readFileSync(path.join(__dirname, '../src/client/route-display.js'), 'utf8').split('// @dtp ordering')[0];

test('declining location transfer keeps the fallback and sends no request',async()=>{
  const a=setup();
  a.requestAppConfirmation=async()=>false;
  await a.request();
  assert.equal(a.status().reason,'cache_miss');
  assert.equal(a.urls.length,0);
  assert.equal(a.writes.length,0);
  assert.deepEqual(a.lines,['straight']);
  assert.equal(a.resolve(),null);
});

test('viewers never prompt or submit coordinates, even after a cache miss', async () => {
  const a = setup();
  a.canEditRouteControls = () => false;
  let prompts = 0;
  a.requestAppConfirmation = async () => { prompts++; return true; };
  await a.request();
  assert.equal(a.status().reason, 'cache_miss');
  assert.equal(prompts, 0);
  assert.equal(a.urls.length + a.writes.length, 0);
  a.cache = { ok: true, cacheKey: a.key(), provider: 'osrm', routeId: a.id, coords: a.coords };
  await a.request();
  assert.equal(a.status().status, 'ok');
  assert.equal(prompts, 0);
  assert.equal(a.urls.length + a.writes.length, 0);
});

function setup() {
  const { pins, sharedPinIds, journeys: { tokyo: { plan } } } = glassRoute();
  const id = plan.sourceId;
  const group = { id, pinIds: sharedPinIds, routeMode: 'road', updatedAt: plan.sourceRevision };
  const coords = plan.segments[0].map(p => [p.lat, p.lng]);
  const state = { routeRoadStatus: {}, roadRequestAbort: {}, routeCache: {}, shareManager: {} };
  const writes = [], urls = [], lines = [], reads = [];
  const api = {
    state, group, pins, coords, writes, urls, lines, reads, plan, id,
    console: { log() {}, warn() {} }, AbortController, setTimeout, clearTimeout, window: { AbortController, confirm: () => true },
    requestAppConfirmation: async () => true,
    ROAD_TIMEOUT_MS: 5000, ROAD_WAYPOINT_LIMIT: 25, ROAD_ROUTE_PROVIDER: 'osrm',
    OSRM_ROUTE_BASE_URL: 'https://router.project-osrm.org/route/v1/driving/',
    DtpI18n: { t: key => "translated:" + key }, getRouteId: g => g.id, getRouteGroupById: () => group,
    getPinById: key => pins.find(p => p.id === key), getFilteredPinIdSet: () => api.filter,
    getRouteDisplayVisible: () => true, renderRoutePanel() {}, withEditToken: data => data,
    canEditRouteControls: () => true,
    async withGAS(method, data) {
      if (method === 'putRouteCache') { writes.push(data); return { ok:true }; }
      reads.push(data.cacheKey);
      return api.cache || { ok: false, miss: true };
    },
    async fetch(url) {
      urls.push(url);
      return { ok: true, json: async () => ({ code: 'Ok', routes: [{
        duration: 1800, geometry: { type: 'LineString', coordinates: coords.map(([lat, lng]) => [lng, lat]) }
      }] }) };
    }
  };
  vm.runInNewContext(layers, api);
  api.drawRoadRouteLine = (_, line) => lines.push(line);
  api.drawStraightRouteLine = () => lines.push('straight');
  api.key = () => api.buildRoadRouteCacheKey(group, api.filter, 'osrm');
  api.request = () => api.requestRoadRoute(id, api.key(), api.getRouteLatLngsForDisplay(group, api.filter),
    group, { clearLayers() {} }, group.pinIds.length);
  api.status = () => api.getRouteRoadStatus(id);
  api.resolve = () => api.getResolvedRoutePath(id);
  return api;
}

test('a delayed approval cannot authorize a changed route, cancelled request or revoked editor', async () => {
  for (const change of ['editor', 'share', 'cancel', 'mode', 'profile', 'order', 'coords', 'hidden', 'different ID']) {
    const a = setup();
    const answer = Promise.withResolvers();
    let prompts = 0;
    a.requestAppConfirmation = () => { prompts++; return answer.promise; };
    const pending = a.request();
    await new Promise(setImmediate);
    assert.equal(prompts, 1);
    assert.equal(a.urls.length, 0);
    if (change === 'editor') a.canEditRouteControls = () => false;
    if (change === 'share') a.state.shareManager.previewing = true;
    if (change === 'cancel') a.clearRoadRouteState(a.id);
    if (change === 'mode') a.group.routeMode = 'straight';
    if (change === 'profile') a.group.profile = 'walking';
    if (change === 'order') a.group.pinIds.reverse();
    if (change === 'coords') a.pins[0].lat += 0.00001;
    if (change === 'hidden') {
      a.filter = new Set(a.group.pinIds);
      a.group.pinIds.push('excluded');
    }
    if (change === 'different ID') a.group.id = 'another';
    answer.resolve(true);
    await pending;
    assert.equal(a.urls.length + a.writes.length, 0, change);
    assert.equal(a.state.roadRequestAbort[a.id], undefined);
    assert.notEqual(a.status()?.status, 'ok', change);
    if (change === 'mode') {
      assert.deepEqual(JSON.parse(JSON.stringify(a.resolve().segments[0])),
        a.pins.slice(0, 6).map(({lat, lng}) => ({lat, lng})));
    } else assert.equal(a.resolve(), null, change);
  }
});

test('an old approval cannot release or authorize its same-key replacement', async () => {
  const a = setup();
  const first = Promise.withResolvers(), second = Promise.withResolvers();
  const dialogs = [first, second];
  a.requestAppConfirmation = () => dialogs.shift().promise;
  const old = a.request();
  await new Promise(setImmediate);
  const replacement = a.request();
  await new Promise(setImmediate);
  const current = a.state.roadRequestAbort[a.id];
  assert.ok(current);
  first.resolve(true);
  await old;
  assert.equal(a.state.roadRequestAbort[a.id], current);
  assert.equal(a.urls.length, 0);
  second.resolve(false);
  await replacement;
  assert.equal(a.urls.length + a.writes.length, 0);
  assert.equal(a.status().status, 'fallback');
});

test('driving defaults only for legacy groups and key binds provider, mode, order, closure and exact coordinates', () => {
  const a = setup();
  const key = a.key();
  assert.match(key, /^osrm\|driving\|road\|false\|tower:35.6586,139.7454>/);
  assert.notEqual(a.buildRoadRouteCacheKey(a.group, null, 'other'), key);
  a.group.profile = 'driving';
  assert.equal(a.key(), key);
  a.pins[0].lat += 0.000001;
  assert.notEqual(a.key(), key);
  a.pins[0].lat = 35.6586;
  a.group.pinIds.reverse();
  assert.notEqual(a.key(), key);
  a.group.pinIds.reverse();
  a.group.closed = true;
  assert.notEqual(a.key(), key);
  a.group.routeMode = 'straight';
  a.group.profile = 'walking';
  const path = a.resolve();
  assert.equal(path.profile, 'walking');
  assert.equal(path.segments[0].length, 7);
  assert.deepEqual(path.segments[0][0], path.segments[0][6]);
  assert.equal(a.urls.length, 0);
});

test('walking, cycling and unknown profiles never request car routes or consume car cache', async () => {
  for (const profile of ['walking', 'cycling', 'other']) {
    const a = setup();
    const old = a.key();
    a.group.profile = profile;
    assert.notEqual(a.key(), old);
    await a.request();
    assert.equal(a.reads.length + a.urls.length + a.writes.length, 0);
    assert.equal(a.status().reason, 'profile_unavailable');
    assert.match(a.getRouteRoadFallbackMessage(a.status().reason), /profileUnavailable/);
    assert.equal(a.resolve(), null);
  }
});

for (const language of ['en', 'ja']) test('unsupported road modes explain driving only and both alternatives in ' + language, () => {
  const a = setup();
  const messages = new Map(require('../src/i18n/common.' + language + '.json'));
  a.DtpI18n.t = key => messages.get(key);
  const reason = a.getRouteRoadFallbackMessage('profile_unavailable');
  assert.match(reason, language === 'en' ? /driving only/i : /自動車のみ/);
  assert.match(reason, language === 'en' ? /walking.*cycling.*straight lines.*GPX/i : /徒歩.*自転車.*直線.*GPX/);
});

test('all turns, duration and requested loop survive a current response, exact memory hit avoids another request', async () => {
  const a = setup();
  a.group.closed = true;
  a.coords.push(a.coords[0]);
  await a.request();
  assert.match(a.urls[0], /driving\/139.745400,35.658600;.*;139.745400,35.658600\?overview=full/);
  assert.equal(a.writes.length, 1);
  assert.equal(a.writes[0].cacheKey, a.key());
  assert.deepEqual(JSON.parse(JSON.stringify(a.resolve().segments[0])), [...a.plan.segments[0], a.plan.segments[0][0]]);
  assert.equal(a.resolve().estimatedSeconds, 1800);
  await a.request();
  assert.equal(a.urls.length, 1);
  a.group.closed = false;
  assert.equal(a.resolve(), null);
});

test('obsolete success, failure, profile switch or timeout cannot draw, save or resolve', async () => {
  for (const change of ['order', 'failure', 'profile', 'move', 'timeout']) {
    const a = setup();
    const response = a.fetch;
    a.fetch = async url => {
      if (change === 'order') a.group.pinIds.reverse();
      if (change === 'profile') a.group.profile = 'cycling';
      if (change === 'move') a.pins[0].lat += 0.000001;
      if (change === 'timeout') a.state.roadRequestAbort[a.id].timedOut = true;
      if (change === 'failure') { a.group.closed = true; throw Error(); }
      return response(url);
    };
    await a.request();
    assert.equal(a.writes.length, 0, change);
    assert.equal(a.lines.filter(line => line !== 'straight').length, 0, change);
    assert.equal(a.resolve(), null);
    assert.equal(a.state.roadRequestAbort[a.id], undefined);
  }
});

test('service errors and invalid intermediate coordinates fall back without bridging or saving', async () => {
  for (const invalid of ['offline', [139, 35], [null, 139], [NaN, 139]]) {
    const a = setup();
    if (invalid === 'offline') a.fetch = async () => { throw Error(); };
    else a.coords[1] = invalid;
    await a.request();
    assert.equal(a.status().status, 'fallback');
    assert.deepEqual(a.lines, ['straight']);
    assert.equal(a.writes.length, 0);
    assert.equal(a.resolve(), null);
  }
});

test('cache requires matching metadata and valid vertices, legacy display has no confirmation authority', async () => {
  for (const mismatch of [{ provider: 'other' }, { routeId: 'other' }, { cacheKey: 'stale' }, { coords: [[1,2], [null,1], [3,4]] }]) {
    const a = setup();
    a.cache = { ok: true, coords: a.coords, provider: 'osrm', routeId: a.id, cacheKey: a.key(), ...mismatch };
    a.fetch = async () => ({ ok: false });
    await a.request();
    assert.equal(a.status().status, 'fallback');
    assert.equal(a.resolve(), null);
  }
  const a = setup();
  a.cache = { ok: true, coords: a.coords };
  await a.request();
  assert.equal(a.status().status, 'ok');
  assert.equal(a.resolve(), null);
  assert.equal(a.urls.length, 0);
});

test('a stale completion leaves the new request busy until its own panel render', async () => {
  const a = setup();
  const old = Promise.withResolvers(), latest = Promise.withResolvers();
  const response = a.fetch;
  const renders = [];
  a.renderRoutePanel = () => renders.push({ status: a.status().status, busy: !!a.state.roadRequestAbort[a.id] });
  a.fetch = () => old.promise;
  const first = a.request();
  await new Promise(setImmediate);
  a.fetch = () => latest.promise;
  const second = a.request();
  await new Promise(setImmediate);
  const current = a.state.roadRequestAbort[a.id];
  assert.ok(current);
  old.resolve(await response('old'));
  await first;
  assert.equal(a.state.roadRequestAbort[a.id], current);
  assert.deepEqual(renders, []);
  latest.resolve(await response('latest'));
  await second;
  assert.equal(a.writes.length, 1);
  assert.deepEqual(renders, [{ status: 'ok', busy: false }]);
});

test('same-key replacement ignores the older response and a partial selection cannot confirm the full route', async () => {
  const a = setup();
  const gate = Promise.withResolvers();
  const original = a.fetch;
  a.fetch = () => gate.promise;
  const first = a.request();
  await new Promise(setImmediate);
  a.fetch = original;
  await a.request();
  gate.reject(Error('stale'));
  await first;
  assert.equal(a.writes.length, 1);
  assert.equal(a.status().status, 'ok');
  a.filter = new Set(a.group.pinIds.slice(1));
  await a.request();
  assert.equal(a.resolve(), null);
});

test('share or share preview cannot read general cache, initiate OSRM, or resolve a previous line', async () => {
  for (const preview of [true, false]) {
    const a = setup();
    await a.request();
    a.state.shareManager.previewing = preview;
    a.state.shareMode = !preview;
    const count = a.reads.length;
    await a.request();
    assert.equal(a.urls.length, 1);
    assert.equal(a.reads.length, count);
    assert.equal(a.status().status, 'fallback');
    assert.equal(a.resolve(), null);
  }
});

test('opening a map uses cache only, explicit editing can refresh stale legacy entries', async () => {
  const a = setup();
  a.state.initializing = true;
  await a.request();
  assert.equal(a.urls.length, 0);
  assert.equal(a.resolve(), null);
  a.state.initializing = false;
  const legacy = a.buildRoadRouteCacheKey(a.group, null, 'osrm', true);
  assert.match(legacy, /^osrm\|road\|false\|tower:35.65860,139.74540>/);
  a.withGAS = async (method, { cacheKey }) => method === 'putRouteCache' ? { ok:true } : cacheKey === legacy
    ? { ok: true, cacheKey, provider: 'osrm', routeId: a.id, coords: a.coords }
    : { ok: false, miss: true };
  await a.request();
  assert.equal(a.status().status, 'ok');
  assert.equal(a.resolve(), null);
  await a.requestRoadRoute(a.id, a.key(), a.getRouteLatLngsForDisplay(a.group), a.group, { clearLayers() {} }, 6, true);
  assert.equal(a.urls.length, 1);
  assert.equal(a.resolve().estimatedSeconds, 1800);
});

test('matching sheet cache works offline, no time inferred, malformed or mismatched input never sent', async () => {
  const a = setup();
  a.cache = { ok: true, cacheKey: a.key(), provider: 'osrm', routeId: a.id, coords: a.coords };
  await a.request();
  assert.equal(a.resolve().estimatedSeconds, undefined);
  assert.equal(a.urls.length + a.writes.length, 0);
  a.cache = null;
  a.pins[0].lat = 139;
  await a.request();
  assert.equal(a.status().status, 'fallback');
  assert.equal(a.urls.length, 0);
  a.pins[0].lat = 35;
  const wrong = a.getRouteLatLngsForDisplay(a.group).reverse();
  await a.requestRoadRoute(a.id, a.key(), wrong, a.group, { clearLayers() {} }, 6);
  assert.equal(a.urls.length, 0);
});

test('failed cache writes never authorize a newly calculated line', async () => {
  const a = setup();
  a.withGAS = async method => method === 'putRouteCache' ? { ok: false, error: 'stale_route' } : { ok:false, miss:true };
  await a.request();
  assert.equal(a.urls.length, 1);
  assert.equal(a.resolve() === null, true);
  assert.equal(Object.keys(a.state.routeCache).length, 0);
});
