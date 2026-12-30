const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const { glassRoute } = require('./fixtures/glass-route');

const source = name => fs.readFileSync(path.join(__dirname, '../src/client', name + '.js'), 'utf8');
// Share the existing GPX fixture DOM (the production parser uses DOMParser in the browser).
const fixture = fs.readFileSync(path.join(__dirname, 'gpx-track-interchange-core.test.js'), 'utf8');
const parseXml = vm.runInNewContext(fixture.slice(fixture.indexOf('class TextNode'), fixture.indexOf('function loadCore')) + '\nparseFixtureXml');
const api = {
  PIN_COLORS: [{ hex: '#e53935' }], PIN_ICONS: [{ id: 'default' }],
  DtpI18n: require('./import-i18n-harness')('ja'), crypto, Blob,
  fetch: () => assert.fail('unexpected routing'), withGAS: () => assert.fail('unexpected RPC')
};
vm.runInNewContext([
  source('import-job'), source('pin-interchange'), source('track-geometry'),
  source('track-import').split('function createTrackFileImportAdapter')[0],
  'this.gpx = GpxTrackInterchangeCore; this.geojson = GeoJsonTrackInterchangeCore;'
].join('\n'), api);
if (fs.existsSync(path.join(__dirname, '../src/client/route-export.js'))) {
  vm.runInNewContext(source('route-export'), api);
}
const confirmed = path => ({ ...path, confirmed: true });
const name = 'A & <B> "東京" \'C\'';
const plain = value => JSON.parse(JSON.stringify(value));

for (const format of ['gpx', 'geojson']) {
  function write(path) {
    assert.equal(typeof api.serializePath, 'function');
    return api.serializePath(confirmed(path), format, name);
  }
  const read = text => api[format].buildDraftBatch(text, { sourceName: 'route.' + format, parseXml });

  test(format + ' preserves every turn, segment, repeated visit and optional value without exposing metadata', () => {
    const { tokyo, untimed, roundTrip, imported } = glassRoute().journeys;
    delete tokyo.actual.segments[0][1].time;
    delete tokyo.actual.segments[1][0].elevation;
    for (const path of [tokyo.plan, tokyo.actual, untimed.actual, roundTrip.actual, imported.actual]) {
      const before = structuredClone(path);
      const text = write({ ...path, editToken: 'private', media: 'private', sourceId: 'private' });
      assert.doesNotMatch(text, /private|recorded|estimatedSeconds|sourceId/);
      assert.deepEqual(path, before);
      const timed = path.segments.some(line => line.some(p => p.time));
      if (format === 'gpx') {
        assert.match(text, /<gpx .*version="1.1".*xmlns="http:\/\/www.topografix.com\/GPX\/1\/1"/);
        assert.match(text, /<name>A &amp; &lt;B&gt; &quot;東京&quot; &apos;C&apos;<\/name>/);
        assert.equal(text.includes('<time>'), timed);
        assert.equal(text.match(/<trkseg>/g).length, path.segments.length);
        if (path === tokyo.actual) assert.match(text, /<ele>0<\/ele>/);
      } else {
        const { geometry, properties } = JSON.parse(text).features[0];
        assert.equal(geometry.type, path.segments.length > 1 ? 'MultiLineString' : 'LineString');
        assert.equal(properties.name, name);
        assert.equal('coordTimes' in properties, timed);
        if (path === tokyo.actual) {
          assert.deepEqual(geometry.coordinates[0][0], [139.7454, 35.6586, 0]);
          assert.equal(properties.coordTimes[0][1], null);
        }
      }
      const result = read(text);
      assert.equal(result.drafts.length, 1);
      assert.deepEqual(plain(result.drafts[0].segments.map(s => s.points)), path.segments.map(line =>
        line.map(p => ({ elevation: null, time: '', ...p }))));
    }
  });

  test(format + ' exports all 20,001 vertices before importer compression and preserves both endpoints', () => {
    const path = glassRoute().journeys.tokyo.actual;
    const points = Array.from({ length: 20001 }, (_, i) => ({
      lat: 35, lng: 139 + i / 1000000, time: new Date(1700000000000 + i * 1000).toISOString()
    }));
    const text = write({ ...path, segments: [points] });
    const result = read(text);
    assert.equal(result.stats.sourcePointCount, 20001);
    assert.deepEqual(plain(result.stats.compressionIntervals), [2]);
    assert.equal(result.stats.compressedPointCount, 10000);
    assert.equal(result.stats.pointCount, 10001);
    const reduced = result.drafts[0].segments[0].points;
    for (const i of [0, -1]) assert.deepEqual(plain(reduced.at(i)), { ...points.at(i), elevation: null });
  });

  test(format + ' reimport splits a four hour interruption without adding any vertices', () => {
    const path = glassRoute().journeys.tokyo.actual;
    const points = path.segments[0];
    points[2].time = new Date(Date.parse(points[1].time) + 14400000).toISOString();
    const result = read(write({ ...path, segments: [points] }));
    assert.equal(result.stats.interruptionCount, 1);
    assert.deepEqual(plain(result.drafts.map(d => d.segments[0].points)), [points.slice(0, 2), points.slice(2)]);
  });

  test(format + ' rejects provisional, fallback, corrupt and empty geometry instead of silently joining it', () => {
    assert.equal(typeof api.serializePath, 'function');
    const plan = confirmed(glassRoute().journeys.tokyo.plan);
    const [a, b] = plan.segments[0];
    for (const changes of [{ confirmed: false }, { confirmed: undefined }, { status: 'loading' }, { status: 'fallback' },
      { fallback: true }, { kind: 'unknown' }, { segments: [] }, { segments: [[a,b], []] },
      ...[null, { lat: 139 }, { lng: -181 }, { lat: null }, { lng: '0' }, { time: '2026-02-30T00:00:00Z' },
        { elevation: Infinity }, { elevation: '0' }].map(v => ({ segments: [[a, v && { ...a, ...v }, b]] }))]) {
      assert.throws(() => api.serializePath({ ...plan, ...changes }, format, name));
    }
    assert.throws(() => api.serializePath(plan, 'csv', name));
  });
}

test('GPX uses plain decimals, handles XML controls, and GeoJSON rejects singleton LineStrings', () => {
  const plan = confirmed(glassRoute().journeys.tokyo.plan);
  plan.segments = [[{ lat: -1e-7, lng: 1e-8, elevation: 2e-7 }]];
  assert.equal(typeof api.serializePath, 'function');
  const xml = api.serializePath(plan, 'gpx', 'a\u0001b');
  assert.doesNotMatch(xml, /\u0001/);
  assert.match(xml, /lat="-0.0000001" lon="0.00000001"><ele>0.0000002<\/ele>/);
  assert.throws(() => api.serializePath(plan, 'geojson', name));
});

test('only a direct editor action downloads a confirmed path and revokes the local URL', () => {
  const plan = confirmed(glassRoute().journeys.tokyo.plan);
  const actions = [];
  api.URL = { createObjectURL(blob) { actions.push(blob.type); return 'blob:local'; }, revokeObjectURL(url) { actions.push(url); } };
  api.document = { createElement: () => ({ click() { actions.push(this.download); } }) };
  api.state = { shareManager: {} };
  assert.equal(typeof api.downloadRoutePath, 'function');
  for (const [editor, trusted, preview] of [[false,true,false], [true,false,false], [true,true,true], [true,true,false]]) {
    api.canEdit = () => editor;
    api.state.shareManager.previewing = preview;
    api.downloadRoutePath({ isTrusted: trusted }, plan, 'gpx', name);
  }
  assert.deepEqual(actions, ['application/gpx+xml;charset=utf-8', 'route.gpx', 'blob:local']);
});
