const test = require('node:test');
const assert = require('node:assert/strict');
const { harness, plain, edit } = require('./journey-harness');

function issue(tag, withJourney = false) {
  const { api, pins, sheets, request } = harness();
  for (const pin of pins.slice(0, 6)) pin.tags = [tag];
  Object.assign(pins[6], { tags: ['2026'], imageUrl: 'private-photo', audioId: 'private-audio' });
  pins[0].audioId = 'allowed-audio';
  const audioReads = [];
  api.readPinAudioBlobByPinId_ = id => {
    audioReads.push(id);
    return { getContentType: () => 'audio/mpeg', getBytes: () => new Uint8Array(1024) };
  };
  api.Utilities.base64Encode = bytes => Buffer.from(bytes).toString('base64');
  api.buildSharedViewUrl_ = () => '';
  const input = {
    ...edit, tags: tag ? [tag] : [],
    routeTargets: [{ type: 'pin-route', id: 'tokyo-road' }, { type: 'gpx-route', id: 'split' }]
  };
  if (withJourney) {
    const { id, revision } = api.saveJourney(request());
    input.journey = { id, revision };
  }
  const { ok, token } = api.createShareLink(input);
  assert.equal(ok, true);
  const [headers, row] = sheets.share_links.rows;
  return {
    api, token, row, tags: headers.indexOf('tags'), audioReads,
    selection: JSON.parse(row[headers.indexOf('routeTargetsJson')]),
    view: () => api.getSharedViewData(token),
    audio: pinId => api.getSharedPinAudioData({ shareToken: token, pinId }),
    road: () => api.getSharedRoadRouteCache({ token, routeId: 'tokyo-road' })
  };
}

for (const withJourney of [false, true]) {
  test('appended filters stay literal through list and read, with journey: ' + withJourney, () => {
    for (const tag of ['02026', '2026', '0', 'FALSE', 'true', '1/2', "'001", '+012', '-012', 'trip', '']) {
      const h = issue(tag, withJourney);
      assert.equal(h.row[h.tags], tag);
      assert.equal(Object.hasOwn(h.selection, 'journey'), withJourney);
      const expected = tag ? [tag] : [];
      assert.deepEqual(plain(h.api.listShareLinks(edit).items[0].tags), expected);
      const view = h.view();
      assert.equal(view.ok, true);
      assert.deepEqual(plain(view.allowedTags), expected);
      assert.equal(!!view.journey, withJourney);
      assert.equal(view.pins.length, !tag || tag === '2026' ? 7 : 6);
    }
  });
}

for (const [tag, converted] of [['02026', 2026], ['FALSE', false]]) {
  test('no substituted pins, photos or routes after tag conversion: ' + tag, () => {
    const h = issue(tag);
    const before = h.view();
    assert.equal(before.pins.length, 6);
    assert.ok(before.pins.every(pin => pin.id !== 'excluded'));
    assert.equal(before.routes.length, 2);
    h.row[h.tags] = converted;
    const after = h.view();
    assert.equal(after.ok, false);
    assert.deepEqual(Object.keys(after).sort(), ['error', 'ok']);
    assert.equal(h.row[h.tags], converted);
  });
}

test('coerced tags block out-of-scope audio before reading the blob', () => {
  const h = issue('FALSE');
  assert.equal(h.audio('tower').ok, true);
  h.row[h.tags] = false;
  assert.throws(() => h.audio('excluded'), { code: 'SHARED_PIN_AUDIO_UNAVAILABLE' });
  assert.deepEqual(h.audioReads, ['tower']);
});

test('coerced tags block cached roads even when every route pin now matches', () => {
  const h = issue('FALSE');
  assert.equal(h.road().ok, true);
  h.row[h.tags] = false;
  assert.equal(h.road().ok, false);
  assert.deepEqual(plain(h.road()), { ok: false });
});

test('legacy rows without a scope never infer tags from non-string cells and remain manageable', () => {
  const h = issue('trip');
  h.row.pop(); // No typed route selection or journey grant.
  for (const value of [0, 2026, 1.2, true, false, new Date(), ['trip']]) {
    h.row[h.tags] = value;
    assert.equal(h.view().ok, false);
  }
  assert.equal(h.api.listShareLinks(edit).items.length, 1);
  assert.equal(h.api.setShareLinkEnabled({ ...edit, token: h.token, enabled: false }).ok, true);
  assert.equal(h.api.listShareLinks(edit).items[0].enabled, false);
  assert.equal(h.row[h.tags][0], 'trip');
});

test('legacy text and empty filters keep working, including revocation and reactivation', () => {
  const h = issue('02026');
  h.row.pop();
  assert.equal(h.view().pins.length, 6);
  h.row[h.tags] = '';
  assert.equal(h.view().pins.length, 7);
  for (const enabled of [false, true]) {
    assert.equal(h.api.setShareLinkEnabled({ ...edit, token: h.token, enabled }).ok, true);
    assert.equal(h.view().ok, enabled);
  }
  assert.equal(h.view().journey, undefined);
});

function managed(tag, withJourney = false) {
  const h = issue(tag, withJourney);
  h.api.buildSharedViewUrl_ = () => 'issued';
  const sheet = h.api.openShareLinksSheet_();
  return { ...h, sheet, list: () => h.api.listShareLinks(edit).items };
}

for (const [tag, converted] of [['02026', 2026], ['FALSE', false]]) {
  test('unverified ' + tag + ' stays manageable without a usable link or misleading tags', () => {
    const h = managed(tag);
    h.row[h.tags] = converted;
    assert.equal(h.view().ok, false);
    const [item] = h.list();
    assert.equal(item.scopeUnverified, true);
    assert.equal(item.url, '');
    assert.deepEqual(plain(item.tags), []);
    assert.equal(item.enabled, true);
    assert.equal(item.revokedAt, '');
    assert.ok(item.token === h.token);
    assert.equal(h.row[h.tags], converted);
    assert.equal(h.view().ok, false);

    assert.equal(h.api.setShareLinkEnabled({ ...edit, token: item.token, enabled: false }).ok, true);
    const [stopped] = h.list();
    assert.equal(stopped.scopeUnverified, true);
    assert.equal(stopped.url, '');
    assert.equal(stopped.enabled, false);
    assert.ok(stopped.revokedAt);
    assert.equal(stopped.revokedAt, h.row[h.sheet.rows[0].indexOf('revokedAt')]);
    h.sheet.deleteRow = n => h.sheet.rows.splice(n - 1, 1);
    assert.equal(h.api.deleteShareLink({ ...edit, token: stopped.token }).ok, true);
    assert.equal(h.list().length, 0);
  });
}

test('list preserves ordinary, blank, legacy and disabled links alongside a rejected row', t => {
  const h = managed('trip');
  h.row.pop();
  const add = (label, tags) => h.api.createShareLink({ ...edit, label, tags, routeTargets: [] });
  const disabled = add('disabled', ['trip']);
  h.api.setShareLinkEnabled({ ...edit, token: disabled.token, enabled: false });
  add('converted', ['FALSE']);
  h.sheet.rows.at(-1)[h.tags] = false;
  add('empty', []);
  const read = t.mock.method(h.sheet, 'getDataRange');
  const build = t.mock.method(h.api, 'buildSharedViewUrl_');
  assert.throws(() => h.api.listShareLinks({}), /EDIT_ACCESS_DENIED/);
  assert.equal(read.mock.callCount(), 0);
  const items = h.list();
  assert.equal(read.mock.callCount(), 1);
  assert.equal(build.mock.callCount(), 3);
  assert.equal(items.length, 4);
  const [empty, converted, stopped, legacy] = items;
  assert.equal(converted.scopeUnverified, true);
  assert.deepEqual(plain(empty.tags), []);
  assert.equal(stopped.enabled, false);
  assert.ok(stopped.revokedAt);
  assert.equal(legacy.routeTargetsState, 'invalid');
  assert.deepEqual(plain(legacy.tags), ['trip']);
  for (const item of [empty, stopped, legacy]) {
    assert.equal(Object.hasOwn(item, 'scopeUnverified'), false);
    assert.equal(item.url, 'issued');
  }
});

test('journey management accepts proven numeric tags and rejects a changed scope without projection reads', t => {
  const h = managed('2026', true);
  h.row[h.tags] = 2026;
  assert.ok(h.view().journey);
  const pins = t.mock.method(h.api, 'getMapPinsForShare_');
  const routes = t.mock.method(h.api, 'getRouteGroups');
  const history = t.mock.method(h.api, 'journeyHistory_');
  const [valid] = h.list();
  assert.equal(Object.hasOwn(valid, 'scopeUnverified'), false);
  assert.equal(valid.url, 'issued');
  assert.deepEqual(plain(valid.tags), ['2026']);
  h.row[h.tags] = '2027';
  const [changed] = h.list();
  assert.equal(changed.scopeUnverified, true);
  assert.equal(changed.url, '');
  for (const fn of [pins, routes, history]) assert.equal(fn.mock.callCount(), 0);
  assert.equal(h.view().ok, false);
});

test('a failed scope check isolates a single row and retains the other listing', t => {
  const h = managed('trip', true);
  h.api.createShareLink({ ...edit, tags: ['trip'], routeTargets: [] });
  t.mock.method(h.api.Utilities, 'computeDigest', () => { throw new Error('verification unavailable'); });
  const [ordinary, unverified] = h.list();
  assert.equal(ordinary.url, 'issued');
  assert.equal(Object.hasOwn(ordinary, 'scopeUnverified'), false);
  assert.equal(unverified.scopeUnverified, true);
  assert.equal(unverified.url, '');
});
