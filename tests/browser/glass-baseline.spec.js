const fs = require('node:fs');
const path = require('node:path');
const { test, expect } = require('@playwright/test');
const { glassRoute } = require('../fixtures/glass-route');
const evidence = path.join(__dirname, '.artifacts', 'glass-baseline');
const towerPhoto = process.env.DTP_GLASS_TOWER;

function mockResponses(shared) {
  const { pins, sharedPinIds, journeys: { tokyo } } = glassRoute();
  const photo = towerPhoto ? fs.readFileSync(towerPhoto) :
    Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=', 'base64');
  const mimeType = towerPhoto ? 'image/jpeg' : 'image/png';
  const base64 = photo.toString('base64');
  pins[0].imageUrl = 'data:' + mimeType + ';base64,' + base64;
  const route = {
    type: 'pin-route', id: tokyo.plan.sourceId, routeId: tokyo.plan.sourceId,
    name: tokyo.name, pinIds: sharedPinIds, updatedAt: tokyo.plan.sourceRevision,
    routeMode: 'road', color: '#2265cc'
  };
  const cache = { ok: true, coords: tokyo.plan.segments[0].map(({ lat, lng }) => [lat, lng]) };
  if (shared) return {
    getSharedViewData: { ok: true, pins: pins.filter(pin => sharedPinIds.includes(pin.id)), routes: [route] },
    getSharedRoadRouteCache: cache
  };
  pins[0].fileId = 'tower-photo';
  return {
    getAppSettings: { ok: true }, getMapData: pins, getRouteGroups: [route],
    getTracks: { ok: true, tracks: [] }, ensureMediaDriveStructure: { ok: true },
    getRouteCache: cache, getPinPhotoData: { ok: true, mimeType, base64, byteLength: photo.length }
  };
}

test.use({ trace: 'off', serviceWorkers: 'block', deviceScaleFactor: 1 });

for (const mode of ['edit', 'shared']) {
  for (const width of [1440, 390]) {
    const mobile = width === 390;
    test.describe(mode + ' ' + width, () => {
      test.use({ viewport: { width, height: mobile ? 844 : 900 }, isMobile: mobile, hasTouch: mobile });

      test('Tokyo landmarks and cached route after initialization', async ({ page, baseURL }, testInfo) => {
        await page.route('**/*', route => {
          if (new URL(route.request().url()).origin === baseURL) return route.continue();
          if (route.request().resourceType() !== 'image') return route.abort();
          return route.fulfill({
            contentType: 'image/svg+xml',
            body: '<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256"><rect width="256" height="256" fill="#e6ebeb" stroke="#dce4e4"/></svg>'
          });
        });
        await page.addInitScript(() => {
          localStorage.setItem('dtp.language', 'ja');
          localStorage.setItem('dtp-theme', 'light');
        });
        await page.goto('/map-' + mode);
        const shared = mode === 'shared';
        const result = await page.evaluate(async ({ shared, responses }) => {
          const api = shared ? window.__productionShared : window.__productionEdit;
          for (const [name, response] of Object.entries(responses)) window.__gasMock.enqueue(name, { response });
          if (!shared) {
            api.state.initializing = true;
            api.state.narrowView = matchMedia('(max-width: 640px)').matches;
          }
          const start = performance.now();
          if (shared) await api.initializeSharedView();
          else await api.initializeApp();
          const initialized = performance.now();
          await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
          const end = performance.now();
          const calls = window.__gasMock.calls;
          const counts = {};
          for (const { method } of calls) counts[method] = (counts[method] || 0) + 1;
          const map = shared ? api.ensureSharedMap() : api.map;
          const lines = [];
          const markers = [];
          map.eachLayer(layer => {
            if (layer instanceof L.MarkerClusterGroup) {
              markers.push(...layer.getLayers().map(marker => marker.options.title));
            }
            if (layer instanceof L.Polyline && layer.options.opacity > 0 && !layer.options.interactive) {
              lines.push(layer.getLatLngs().map(({ lat, lng }) => [lat, lng]));
            }
          });
          return {
            titles: api.state.pins.map(pin => pin.title), routes: api.state.routeGroups.map(group => group.name),
            lines, markers, metrics: { start, initialized, end, elapsedMs: end - start, counts, total: calls.length }
          };
        }, { shared, responses: mockResponses(shared) });
        expect(result.titles).toEqual(['東京タワー', '港区役所', '築地本願寺', '歌舞伎座', '日比谷公会堂', '国会議事堂',
          ...(shared ? [] : ['共有対象外'])]);
        expect(result.routes).toEqual(['東京名所巡り']);
        expect(result.markers.sort()).toEqual([...result.titles].sort());
        const { journeys: { tokyo } } = glassRoute();
        const coords = tokyo.plan.segments[0].map(({ lat, lng }) => [lat, lng]);
        expect(result.lines).toEqual([coords]);
        const list = page.locator(shared ? '#shared-list' : '#side-placed');
        for (const title of result.titles) await expect(list).toContainText(title);
        if (shared) await expect(page.locator('body')).not.toContainText('共有対象外');

        const trial = testInfo.repeatEachIndex + 1;
        const prefix = path.join(evidence, mode + '-' + width);
        async function capture(scene) {
          if (towerPhoto && trial === 1) {
            // Let Leaflet finish the tile fade and popup auto-pan outside the timed interval.
            await page.waitForFunction(() => {
              const tiles = [...document.querySelectorAll('.leaflet-tile')];
              return tiles.length && tiles.every(tile => tile.complete && getComputedStyle(tile).opacity === '1')
                && !document.querySelector('.leaflet-pan-anim, .leaflet-zoom-anim');
            });
            await page.screenshot({ path: prefix + '-' + scene + '.png', animations: 'disabled' });
          }
        }
        await expect(page.locator('.leaflet-tile-loaded').first()).toBeVisible();
        if (towerPhoto) fs.mkdirSync(evidence, { recursive: true });
        await capture('startup');
        // Edit starts at country scale. Fit only after the startup measurement.
        await page.evaluate(coords => {
          const map = window.__productionEdit?.map || window.__productionShared.ensureSharedMap();
          map.fitBounds(coords, { paddingTopLeft: [50, 110], paddingBottomRight: [32, 150], animate: false });
        }, coords);
        await expect(page.locator('.leaflet-overlay-pane path:not(.leaflet-interactive)').first()).toBeVisible();
        await expect(page.locator('.leaflet-marker-icon').first()).toBeVisible();
        await capture('route');
        await page.evaluate(([lat, lng]) => {
          const map = window.__productionEdit?.map || window.__productionShared.ensureSharedMap();
          map.setView([lat, lng], 16, { animate: false });
        }, coords[0]);
        await page.locator('.leaflet-marker-icon[title="東京タワー"]').click({ timeout: 5000 });
        await expect(page.locator('.dtp-pin-title')).toHaveText('東京タワー');
        await expect(page.locator('.dtp-pin-card img')).toBeVisible();
        await capture('tower');
        if (towerPhoto) {
          const sample = { mode, width, trial, ...result.metrics };
          fs.writeFileSync(prefix + '-' + trial + '.json', JSON.stringify(sample, null, 2));
        }
      });
    });
  }
}

test('journey examples distinguish repeated visits, gaps and unclassified imports', () => {
  const { pins, journeys } = glassRoute();
  const { roundTrip, untimed, imported, pinsOnly, planOnly, recordedOnly, tokyo } = journeys;
  expect(roundTrip.stops.filter(stop => stop.pinId === 'tower')).toEqual([
    { pinId: 'tower', occurrence: 1, segmentIndex: 0, pointIndex: 0, match: 'time' },
    { pinId: 'tower', occurrence: 2, segmentIndex: 0, pointIndex: 2, match: 'manual' }
  ]);
  expect(untimed.actual.segments.flat().every(point => !('time' in point))).toBe(true);
  expect(untimed.stops).toContainEqual({ pinId: 'tower', occurrence: 1, match: 'pending' });
  expect(imported.actual.kind).toBe('imported');
  expect(imported.actual.segments[0][0].time).toBeDefined();
  expect(imported.plan).toBeUndefined();
  expect(pinsOnly.plan ?? pinsOnly.actual).toBeUndefined();
  expect(pinsOnly.stops[0].pinId).toBe(tokyo.stops[0].pinId);
  expect(planOnly.plan.kind).toBe('plan');
  expect(planOnly.actual).toBeUndefined();
  expect(recordedOnly.plan).toBeUndefined();
  expect(recordedOnly.actual.kind).toBe('recorded');
  expect(tokyo.actual.segments.map(segment => segment.length)).toEqual([3, 3]);
  for (const journey of Object.values(journeys)) {
    for (const path of [journey.plan, journey.actual].filter(Boolean)) {
      for (const point of path.segments.flat()) {
        if (point.time !== undefined) expect(new Date(point.time).toISOString()).toBe(point.time);
      }
    }
    for (const stop of journey.stops) {
      if (stop.match === 'pending') {
        expect(stop).not.toHaveProperty('segmentIndex');
        expect(stop).not.toHaveProperty('pointIndex');
      } else {
        const point = (journey.actual || journey.plan).segments[stop.segmentIndex][stop.pointIndex];
        const pin = pins.find(pin => pin.id === stop.pinId);
        expect(point).toMatchObject({ lat: pin.lat, lng: pin.lng });
      }
    }
  }
});
