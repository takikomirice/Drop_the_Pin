const test = require('node:test');
const assert = require('node:assert/strict');
const { harness, plain, edit } = require('./journey-harness');

function shared() {
  const h = harness();
  const { api, sheets, pins, request } = h;
  const req = request();
  const receipt = api.saveJourney(req);
  for (const pin of pins.slice(0, 6)) pin.tags = ['allowed'];
  const link = {
    token: 'synthetic-link', label: 'sample', enabled: true, revokedAt: '',
    tags: ['allowed'], tagMode: 'or', colors: [], routeIds: ['tokyo-road'],
    routeTargetsState: 'valid', routeTargets: [{ type: 'pin-route', id: 'tokyo-road' }, { type: 'gpx-route', id: 'split' }]
  };
  const selection = { id: receipt.id, revision: receipt.revision };
  const row = ['2026-10-01', link.label, link.token, 'allowed', 'or', true, '', '', 'tokyo-road',
    JSON.stringify({ v: 1, targets: link.routeTargets })];
  sheets.share_links.rows.push(row);
  function grant() {
    row[9] = api.journeyShareTargetsJson_(link, selection);
  }
  const readShared = (extra = {}) => plain(api.readJourney_(receipt.id, { shareToken: link.token, ...extra }));
  return { ...h, req, receipt, grant, row, readShared, link, selection };
}

test('existing links never acquire a journey, even when all routes are allowed or caller supplies scope', () => {
  const { readShared, api, receipt, link } = shared();
  assert.equal(readShared({ ...link, journey: receipt }), null);
  assert.equal(api.readJourney_(receipt.id, null), null);
  assert.equal(api.readJourney_(receipt.id, { mode: 'viewer', shareToken: 'invalid' }), null);
  assert.equal(api.readJourney_('track:split', { shareToken: link.token }), null);
});

test('explicit grant returns only display geometry and allowed stops, no timing, match or media data', () => {
  const { grant, readShared, journeys, api, link, audit } = shared();
  grant();
  const writes = audit.writes.length;
  const result = readShared();
  assert.deepEqual(result.plan.segments, journeys.tokyo.plan.segments);
  assert.deepEqual(result.actual.segments, journeys.tokyo.actual.segments.map(s => s.map(({ lat, lng }) => ({ lat, lng }))));
  assert.deepEqual(result.stops, journeys.tokyo.stops.map(({ pinId, occurrence }) => ({ pinId, occurrence })));
  assert.doesNotMatch(JSON.stringify(result), /time|elevation|match|pointIndex|segmentIndex|revision|request|token|excluded|audio|photo|compare|estimate|東京/i);
  assert.equal(api.resolveSharedProjection_(link.token).ok, true);
  assert.equal(audit.writes.length, writes);
});

test('server can resolve a grant from a token alone without exposing the internal id', () => {
  const h = shared();
  h.grant();
  assert.deepEqual(plain(h.api.readJourney_('', { shareToken: h.link.token })), h.readShared());
  assert.equal(h.api.readJourney_('different', { shareToken: h.link.token }), null);
});

function taggedLink(tag) {
  const { api, sheets, pins, request } = harness();
  for (const pin of pins.slice(0, 6)) pin.tags = [tag];
  pins[6].tags = ['unrelated'];
  api.buildSharedViewUrl_ = () => '';
  const { id, revision } = api.saveJourney(request());
  const grant = api.createShareLink({
    ...edit, tags: [tag], journey: { id, revision },
    routeTargets: [{ type: 'pin-route', id: 'tokyo-road' }, { type: 'gpx-route', id: 'split' }]
  });
  assert.equal(grant.ok, true);
  const [headers, row] = sheets.share_links.rows;
  const set = (name, value) => { row[headers.indexOf(name)] = value; };
  const read = () => api.getSharedViewData(grant.token);
  const before = read();
  assert.ok(before.journey);
  assert.equal(before.pins.length, 6);
  return { read, set, pins, before };
}

for (const tag of ['2026', '0']) {
  test('an exact numeric tag preserves only the original projection for ' + tag, () => {
    const { read, set, pins, before } = taggedLink(tag);
    set('tags', Number(tag));
    const after = read();
    assert.equal(after.pins.length, 6);
    assert.deepEqual(plain(after.allowedTags), [tag]);
    assert.ok(after.journey);
    assert.deepEqual(plain(after.journey), plain(before.journey));
    pins[0].tags = [];
    assert.equal(read().journey, undefined);
    assert.equal(read().pins.length, 5);
    pins[0].tags = [tag];
    set('revokedAt', 'revoked');
    assert.equal(read().ok, false);
    assert.equal(read().journey, undefined);
  });
}

test('lost leading zeros or changed filters cannot grant a different set of pins or a journey', () => {
  const { read, set, pins } = taggedLink('02026');
  pins[6].tags = ['2026'];
  for (const cell of [2026, '2026', '', false, ['02026'], ' 02026', 0]) {
    set('tags', cell);
    const result = read();
    assert.equal(result.journey, undefined);
    assert.equal(result.pins?.some(pin => pin.id === pins[6].id) ?? false, false);
  }
  // Matching every pin again must not substitute for a matching original scope.
  for (const pin of pins) pin.tags = ['2026'];
  set('tags', 2026);
  assert.equal(read().journey, undefined);
});

test('unsafe, negative, fractional and non-number lookalikes cannot become numeric grants', () => {
  for (const cell of [Number.MAX_SAFE_INTEGER + 1, -1, 1.25, -0, NaN, Infinity, true, ['2026']]) {
    const { read, set } = taggedLink(String(cell));
    set('tags', cell);
    assert.equal(read().journey, undefined);
  }
});

test('an invalid target cannot turn a scoped link with a changed tag into an unfiltered legacy link', () => {
  const { grant, row, pins, api, link } = shared();
  grant();
  pins[6].tags = ['2026'];
  row[3] = 2026;
  const data = JSON.parse(row[9]);
  data.targets = null;
  row[9] = JSON.stringify(data);
  assert.equal(api.getSharedViewData(link.token).ok, false);
});

test('issuing a new grant for a damaged name is refused without appending a link', () => {
  const { api, sheets, selection, link } = shared();
  sheets.journeys.rows[1][2] = 'broken';
  const count = sheets.share_links.rows.length;
  const response = api.createShareLink({ ...edit, routeTargets: link.routeTargets, journey: selection });
  assert.equal(response.errorCode, 'JOURNEY_NOT_SHARED');
  assert.equal(sheets.share_links.rows.length, count);
});

for (const [reason, change] of Object.entries({
  revoked: h => h.row[6] = 'revoked',
  disabled: h => h.row[5] = false,
  uncertain: h => h.row[5] = '',
  deleted: h => h.sheets.share_links.rows.pop(),
  duplicate: h => h.sheets.share_links.rows.push(h.row.slice()),
  noRoute: h => h.row[8] = '__share_no_routes__',
  removedTrack: h => h.sheets.tracks.rows.pop(),
  noTrack: h => { const data = JSON.parse(h.row[9]); data.targets.pop(); h.row[9] = JSON.stringify(data); },
  noPlan: h => { const data = JSON.parse(h.row[9]); data.targets.shift(); h.row[9] = JSON.stringify(data); },
  invalid: h => h.row[9] = '{',
  malformedFilter: h => h.row[4] = 'broken',
  duplicateHeader: h => h.sheets.share_links.rows[0].push('routeTargetsJson'),
  changedCache: h => h.sheets.route_cache.rows[1][2] = '[[35,139],[36,140]]',
  replacedIdentity: h => h.sheets.tracks.rows[1][16] = '2026-12-01',
  missingChunk: h => h.sheets.journey_plans.rows.pop(),
  invalidName: h => h.sheets.journeys.rows[1][2] = 'broken',
  changedColor: h => h.row[7] = '#e53935',
  excludedStop: h => h.pins[0].tags = [],
  extraPin: h => h.sheets.route_pins.rows.push(['tokyo-road', 'excluded', 6]),
  movedPin: h => h.pins[1].lng += 0.01,
  missingPin: h => h.pins.shift(),
  changedTrack: h => h.sheets.track_segments.rows[1][4] = h.sheets.track_segments.rows[1][4].replace('35.6586', '35.6587'),
  anotherVersion: h => h.api.saveJourney(h.update(h.req, h.receipt))
})) {
  test('share fails closed without hints for ' + reason, () => {
    const h = shared();
    h.grant();
    assert.ok(h.readShared());
    change(h);
    assert.equal(h.readShared({ routeTargets: h.link.routeTargets, pinIds: ['tower'] }), null);
  });
}

test('grant creation itself checks the selection and refuses excluded stops outside the underlying routes', () => {
  const h = shared();
  h.selection.revision++;
  assert.throws(h.grant);
  const next = h.update(h.req, h.receipt);
  next.journey.stops.push({ pinId: 'excluded', occurrence: 1, match: 'pending' });
  assert.equal(h.api.saveJourney(next).revision, 2);
  assert.throws(h.grant);
});
