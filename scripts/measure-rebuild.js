// Local synthetic benchmark only. Run from the checkout with node scripts/measure-rebuild.js.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const vm = require('node:vm');
const { once } = require('node:events');
const root = path.resolve(__dirname, '..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8');
const bytes = value => value === undefined ? 0 : Buffer.byteLength(JSON.stringify(value));

async function sample(run) {
  const keys = Object.keys(await run(0)).sort();
  assert.ok(keys.length);
  const rows = [];
  for (let i = 1; i <= 13; i++) {
    const row = await run(i);
    assert.deepEqual(Object.keys(row).sort(), keys);
    rows.push(row);
  }
  return Object.fromEntries(keys.map(key => {
    const values = rows.map(row => row[key]).sort((a, b) => a - b);
    assert.ok(values.every(value => Number.isFinite(value) && value >= 0), key);
    return [key, { median: values[6], max: values[12] }];
  }));
}

function traffic(calls, responses) {
  let sent = 0, received = 0;
  for (const { method, payload } of calls) {
    assert.ok(Object.hasOwn(responses, method) && responses[method] !== undefined, method);
    sent += bytes(payload);
    received += bytes(responses[method]);
  }
  return { calls: calls.length, sent, received };
}

function fixture(count) {
  const pins = Array.from({ length: count }, (_, i) => ({
    id: 'pin-' + i, title: 'ピン' + i, lat: 35 + Math.floor(i / 50) / 100,
    lng: 139 + i % 50 / 100, tags: [], links: [], color: '#4caf50', icon: 'default'
  }));
  const groups = Array.from({ length: count / 100 }, (_, i) => ({
    id: 'route-' + i, color: i % 2 ? '#2196f3' : '#4caf50', visible: true, showNumbers: true,
    pinIds: pins.slice(i * 100, (i + 1) * 100).map(pin => pin.id)
  }));
  return { pins, groups };
}

// Reuse the two test harnesses without editing their exports or starting the shared listener.
function harness(file, marker, replacement) {
  const source = read(file);
  assert.equal(source.split(marker).length, 2, file);
  const body = replacement ? source.replace(marker, replacement) + '\nreturn module.exports;'
    : source.slice(0, source.indexOf(marker)) + '\nreturn server;';
  return vm.compileFunction(body,
    ['require', '__dirname', 'module', 'process'], { filename: file })(
    require, path.dirname(path.join(root, file)), {}, { env: { DTP_BROWSER_PORT: '0' } });
}
const { makeHarness, pinRow, validMp3Bytes, MAP_HEADERS } = harness(
  'tests/audio-storage-harness.js', 'api: context.__audioApi,', 'context, api: context.__audioApi,');

function serverFixture(photoPin) {
  const fake = makeHarness({ sheets: {
    map_info: [MAP_HEADERS, ...fixture(20).pins.map((pin, i) =>
      pinRow({ id: pin.id, lat: pin.lat, lng: pin.lng, audioId: i ? '' : 'audio_local_123456' }))],
    tracks: [], track_segments: [], share_links: []
  } });
  const { context, sheets } = fake;
  if (photoPin) {
    sheets.get('map_info').rows.splice(1, 20, pinRow(photoPin));
    fake.addFile(photoPin.fileId, 'local.png', 'image/png', Buffer.from(png, 'base64'), []);
  }
  const props = new Map();
  context.PropertiesService = { getScriptProperties: () => ({
    getProperty: key => props.get(key) ?? null,
    setProperty: (key, value) => props.set(key, value),
    deleteProperty: key => props.delete(key),
    getProperties: () => Object.fromEntries(props)
  }) };
  for (const name of ['tracks', 'track_segments', 'share_links']) {
    sheets.get(name).rows.push(vm.runInContext(name.toUpperCase() + '_HEADERS', context));
  }
  fake.addFile('audio_local_123456', 'local.mp3', 'audio/mpeg', validMp3Bytes(4096), [fake.audioFolder.id]);
  const targets = Array.from({ length: 20 }, (_, i) => ({ type: 'gpx-route', id: 'track-' + i }));
  sheets.get('share_links').rows.push(['2026-01-01', 'local', 'local', '', 'or', true, '', '', '', JSON.stringify({ v: 1, targets })]);

  // getValue/setValue already delegate to getValues/setValues. Include header and formula reads.
  let stats;
  for (const [name, sheet] of sheets) {
    const getRange = sheet.getRange.bind(sheet);
    sheet.getRange = (...args) => {
      const range = getRange(...args);
      for (const method of ['getValues', 'getFormulas', 'setValues']) {
        const original = range[method].bind(range);
        range[method] = (...values) => {
          const result = original(...values);
          const writing = method === 'setValues';
          const n = writing ? values[0].length : result.length;
          stats[writing ? 'writes' : 'reads'] += n;
          if (name === 'track_segments') stats[writing ? 'segmentWrites' : 'segmentReads'] += n;
          return result;
        };
      }
      return range;
    };
    const append = sheet.appendRow.bind(sheet);
    sheet.appendRow = row => {
      append(row);
      stats.writes++;
      if (name === 'track_segments') stats.segmentWrites++;
    };
  }
  const restore = context.trackFromStoredRows_;
  context.trackFromStoredRows_ = (...args) => {
    stats.restores++;
    return restore(...args);
  };
  function measure(requests, check) {
    stats = { reads: 0, writes: 0, segmentReads: 0, segmentWrites: 0, restores: 0,
      calls: requests.length, sent: 0, received: 0, ms: 0 };
    for (const { method, payload } of requests) {
      const start = performance.now();
      const result = context[method](payload);
      stats.ms += performance.now() - start;
      assert.equal(result.ok, true, method);
      check?.(result);
      stats.sent += bytes(payload);
      stats.received += bytes(result);
    }
    return stats;
  }
  return { measure, context, sheets };
}

function measureServer() {
  const { measure, sheets } = serverFixture();
  const save = measure(Array.from({ length: 20 }, (_, i) => ({
    method: 'saveTrackBundle', payload: {
      __editToken: 'synthetic', trackId: 'track-' + i, revisionId: 'rev-' + i,
      name: '合成' + i, color: '#2196f3', sourceType: 'gpx', sourceName: 'local.gpx',
      visible: true, lineStyle: 'solid', lineWidth: 4,
      segments: [{ index: 0, points: [35, 35.001].map(lat => ({ lat, lng: 139, time: '', elevation: null })) }]
    }
  })));
  assert.equal(sheets.get('track_segments').getLastRow(), 21);
  const read = measure([{ method: 'getTracks' }], result => {
    assert.equal(result.tracks.length, 20);
    assert.equal(result.warnings.length, 0);
  });
  const view = measure([{ method: 'getSharedViewData', payload: 'local' }], result => assert.equal(result.routes.length, 20));
  const shared = measure([{ method: 'getSharedPinAudioData', payload: { shareToken: 'local', pinId: 'pin-0' } }],
    result => assert.equal(result.byteLength, 4096));
  return { save, read, view, shared };
}

module.exports = { sample, traffic, fixture, measureServer };

// Executed in the existing map-edit page (real Leaflet, clustering and app functions).
function routeLookup({ pins, groups }) {
  const { state } = window.__productionEdit;
  state.pins = pins;
  state.routeGroups = groups;
  const entries = pins.map(pin => ({ pin, displayOrder: null }));
  const start = performance.now();
  // Count the first lookup's aggregation as part of the same map/list render.
  const render = { entries };
  const map = pins.map(pin => getRouteNumberDisplayForPin(pin.id, render));
  const list = pins.map(pin => getRouteNumberDisplayForPin(pin.id, render));
  const ms = performance.now() - start;
  for (const values of [map, list]) {
    if (!values.every((v, i) => v?.number === i % 100 + 1 && v.color === groups[Math.floor(i / 100)].color)) {
      throw new Error('Route numbering mismatch');
    }
  }
  // Untimed correctness probes: overlap, hidden routes and share preview.
  const first = groups[0], second = groups[1];
  second.pinIds[1] = pins[0].id;
  const check = (number, color) => {
    const value = getRouteNumberDisplayForPin(pins[0].id);
    if (value?.number !== number || value?.color !== color) throw new Error('Route selection mismatch');
  };
  check(1, first.color);
  first.visible = false;
  check(2, second.color);
  first.visible = true;
  state.shareManager.previewing = true;
  state.shareManager.routeTargets = [{ type: 'pin-route', id: second.id }];
  check(2, second.color);
  state.shareManager.previewing = false;
  return { ms };
}

async function startup(responses) {
  const { state, initializeApp } = window.__productionEdit;
  const gas = window.__gasMock;
  gas.clear();
  const methods = ['getMapData', 'getRouteGroups', 'getTracks', 'getAppSettings'];
  for (const method of methods) gas.enqueue(method, { defer: method });
  for (const method of ['ensureMediaDriveStructure', 'getAudioVendorBundle']) {
    gas.enqueue(method, { response: responses[method] });
  }
  const counts = { earlyMap: 0, earlyPanel: 0, earlyMarkers: 0, earlyItems: 0,
    readyMap: 0, readyPanel: 0, readyMarkers: 0, readyItems: 0 };
  function wrap(object, name, label) {
    const fn = object[name];
    if (typeof fn !== 'function') throw new Error(name);
    object[name] = function(...args) {
      counts[(state.initializing ? 'early' : 'ready') + label]++;
      return fn.apply(this, args);
    };
  }
  wrap(window, 'renderPins', 'Map');
  wrap(window, 'renderSidePanel', 'Panel');
  wrap(window, 'buildListItem', 'Items');
  wrap(L, 'marker', 'Markers');
  const button = document.getElementById('pin-add-btn');
  state.initializing = true;
  const start = performance.now();
  const pending = initializeApp();
  if (gas.calls.length !== 4 || !methods.every(m => gas.calls.some(c => c.method === m))) {
    throw new Error('Initial requests did not start together');
  }
  for (const method of methods.slice(0, 3)) gas.resolve(method, responses[method]);
  await new Promise(resolve => setTimeout(resolve, 0));
  const earlyMs = performance.now() - start;
  if (!button.disabled || document.querySelectorAll('#side-placed .list-item').length !== 300) {
    throw new Error('Early display or edit gate failed');
  }
  gas.resolve('getAppSettings', responses.getAppSettings);
  await pending;
  const ready = performance.now();
  if (button.disabled || Object.keys(state.markers).length !== 300 ||
      state.routeGroups.length !== 3 || document.querySelectorAll('#side-placed .list-item').length !== 300) {
    throw new Error('Not ready');
  }
  const nav = performance.getEntriesByType('navigation')[0];
  const assets = [nav, ...performance.getEntriesByType('resource').filter(r => r.name.startsWith(location.origin + '/'))];
  const background = gas.calls.slice(4);
  const vendorCalls = background.filter(c => c.method === 'getAudioVendorBundle').length;
  const firstUse = performance.now();
  await window.__productionEdit.loadAudioVendorBundle();
  const waitMs = performance.now() - firstUse;
  const extra = gas.calls.slice(4 + background.length);
  return {
    counts: { ...counts, ms: ready - start, earlyMs, loadMs: nav.loadEventEnd, totalMs: ready,
      httpRequests: assets.length, httpBytes: assets.reduce((sum, r) => sum + r.encodedBodySize, 0) },
    initial: gas.calls.slice(0, 4), background, vendorCalls, waitMs, extra
  };
}

async function transition({ pin, photo }) {
  async function decoded(image) {
    if (!image.src) {
      await new Promise((resolve, reject) => {
        const timeout = setTimeout(() => reject(new Error('Missing photo source')), 5000);
        const observer = new MutationObserver(() => {
          if (!image.src) return;
          observer.disconnect();
          clearTimeout(timeout);
          resolve();
        });
        observer.observe(image, { attributes: true, attributeFilter: ['src'] });
      });
    }
    await image.decode();
  }
  const api = window.__productionEdit;
  const gas = window.__gasMock;
  gas.clear();
  for (let i = 0; i < 2; i++) gas.enqueue('getPinPhotoData', { response: photo });
  gas.enqueue('getPinDriveMeta', { response: { ok: true, folderUrl: '' } });
  api.state.pins = [pin];
  api.state.routeGroups = [];
  api.map.setView([pin.lat, pin.lng], 15);
  api.renderPins();
  const start = performance.now();
  api.focusPin(pin);
  await decoded(document.querySelector('.dtp-pin-photo img'));
  const popupMs = performance.now() - start;
  document.querySelector('.dtp-info-toggle').click();
  const detail = performance.now();
  document.querySelector('.dtp-pin-more').click();
  await decoded(document.getElementById('pin-detail-image'));
  return { popupMs, detailMs: performance.now() - detail, calls: gas.calls };
}

async function bulk(pins) {
  const { state } = window.__productionEdit;
  const gas = window.__gasMock;
  gas.clear();
  state.pins = pins;
  state.selectedPinIds = new Set(pins.map(p => p.id));
  const updatedAt = '2026-12-28T00:00:00.000Z';
  const updated = pins.map(({ id }) => ({ id, updatedAt }));
  gas.enqueue('bulkUnplacePins', { response: { ok: true, updated, failedIds: [] } });
  const start = performance.now();
  await bulkUnplaceSelectedPins();
  const ms = performance.now() - start;
  if (gas.calls.length !== 1 || gas.calls[0].method !== 'bulkUnplacePins' || state.selectedPinIds.size ||
      pins.some(p => p.lat != null || p.lng != null || p.updatedAt !== updatedAt)) throw new Error('Unplace failed');
  return { ms, calls: gas.calls };
}

async function audio(bundle) {
  const api = window.__productionEdit;
  const gas = window.__gasMock;
  gas.clear();
  gas.enqueue('getAudioVendorBundle', { response: bundle });
  const start = performance.now();
  await api.loadAudioVendorBundle();
  return { ms: performance.now() - start, calls: gas.calls };
}

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=';

async function browserRound(page, origin, bundle) {
  const data = fixture(300);
  const responses = {
    getMapData: data.pins, getRouteGroups: data.groups, getTracks: { ok: true, tracks: [] },
    getAppSettings: { ok: true }, ensureMediaDriveStructure: { ok: true }, getAudioVendorBundle: bundle
  };
  await page.goto(origin + '/map-edit');
  const { counts, initial, background, vendorCalls, waitMs, extra } = await page.evaluate(startup, responses);
  assert.equal(vendorCalls, 0);
  assert.deepEqual(extra.map(call => call.method), ['getAudioVendorBundle']);

  const result = {
    startup: { ...counts, ...traffic(initial, responses) },
    background: { vendorCalls, ...traffic(background, responses) },
    audioAfterInit: { ms: waitMs, ...traffic(extra, responses) }
  };
  await page.reload();
  const cold = await page.evaluate(audio, bundle);
  result.audioCold = { ms: cold.ms, ...traffic(cold.calls, responses) };
  const photo = { ok: true, mimeType: 'image/png', base64: png, byteLength: Buffer.from(png, 'base64').length };
  const pin = { ...data.pins[0], fileId: 'local_photo_123456', imageUrl: 'data:image/png;base64,' + png };
  const { popupMs, detailMs, calls } = await page.evaluate(transition, { pin, photo });
  assert.deepEqual(calls.map(call => call.method), ['getPinPhotoData', 'getPinDriveMeta']);
  result.photo = { popupMs, detailMs, photoCalls: calls.filter(c => c.method === 'getPinPhotoData').length,
    ...serverFixture(pin).measure(calls) };
  await page.reload();
  const { measure, sheets } = serverFixture();
  const rows = sheets.get('map_info').rows;
  const selected = fixture(20).pins.map((pin, i) => {
    assert.equal(pin.id, rows[i + 1][8]);
    return { ...pin, updatedAt: rows[i + 1][13] };
  });
  const unplace = await page.evaluate(bulk, selected);
  result.unplace = { clientMs: unplace.ms, ...measure(unplace.calls, response => {
    assert.equal(response.failedIds.length, 0);
    assert.equal(response.updated.length, selected.length);
    response.updated.forEach(({ id, updatedAt }, i) => {
      assert.equal(id, selected[i].id);
      assert.notEqual(updatedAt, selected[i].updatedAt);
      assert.equal(updatedAt, rows[i + 1][13]);
    });
  }) };
  assert.ok(rows.slice(1).every(row => row[3] === '' && row[4] === ''));
  for (const count of [300, 1000, 2000]) {
    result['routes' + count] = await page.evaluate(routeLookup, fixture(count));
  }
  return result;
}

async function main() {
  const server = harness('tests/browser/harness-server.js', 'server.listen(');
  server.listen(0, '127.0.0.1');
  let browser;
  try {
    await once(server, 'listening');
    const origin = 'http://127.0.0.1:' + server.address().port;
    const { chromium } = require('@playwright/test');
    browser = await chromium.launch({ args: ['--disable-background-networking', '--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE 127.0.0.1'] });
    const context = await browser.newContext({ viewport: { width: 1280, height: 800 }, serviceWorkers: 'block' });
    await context.route('**/*', route => {
      const request = route.request();
      if (new URL(request.url()).origin === origin) return route.continue();
      if (request.resourceType() === 'image') return route.fulfill({ contentType: 'image/png', body: Buffer.from(png, 'base64') });
      return route.abort();
    });
    const page = await context.newPage();
    const errors = [];
    page.on('pageerror', error => errors.push(error.name));
    const api = serverFixture().context;
    api.HtmlService.createHtmlOutputFromFile = () => ({ getContent: () => read('index.html').replaceAll('\r\n', '\n') });
    const bundle = api.getAudioVendorBundle({ __editToken: 'synthetic' });
    const files = ['Code.js', 'index.html', 'shared.html', 'appsscript.json'];
    if (fs.existsSync(path.join(root, 'style.html'))) files.push('style.html');
    const sizes = Object.fromEntries(files.map(file => [file, Buffer.byteLength(read(file).replaceAll('\r\n', '\n'))]));
    console.log(os.platform(), os.release(), os.cpus()[0].model, process.version, browser.version(), sizes,
      'vendor bytes', Buffer.byteLength(bundle.source));
    const timings = {};
    const summary = await sample(async round => {
      const metrics = { ...measureServer(), ...await browserRound(page, origin, bundle) };
      assert.deepEqual(errors, []);
      const flat = Object.fromEntries(Object.entries(metrics).flatMap(([name, row]) =>
        Object.entries(row).map(([key, value]) => [name + '.' + key, value])));
      if (round) for (const [key, value] of Object.entries(flat)) {
        if (/(\.ms|Ms)$/.test(key)) (timings[key] ??= []).push(+value.toFixed(3));
      }
      return flat;
    });
    console.log('metric median max [timings in ms, in run order]');
    for (const [key, { median, max }] of Object.entries(summary)) {
      console.log(key, +median.toFixed(3), +max.toFixed(3), timings[key]?.join(',') ?? '');
    }
  } finally {
    try { await browser?.close(); } finally { server.close(); }
  }
}

if (require.main === module) main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
