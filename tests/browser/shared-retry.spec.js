const { test, expect } = require('@playwright/test');

test.beforeEach(async ({ page }) => {
  await page.addInitScript(() => localStorage.setItem('dtp.language', 'ja'));
});


const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=';
const pin = { id: 'a', title: '旧地点', tags: ['旧分類'], lat: 35, lng: 139, hasAudio: true,
  imageUrl: 'data:image/png;base64,' + png, eventAt: '2025-01-02', timestamp: '2025-01-03' };
const data = { ok: true, pins: [pin, { ...pin, id: 'b', title: '旧終点', lat: 36 }],
  shareLink: { label: '旧地図' }, allowedTags: pin.tags,
  routes: [{ type: 'pin-route', id: 'r', name: '旧経路', routeMode: 'road', pinIds: ['a', 'b'] }] };
const success = { ok: true, pins: [{ ...pin, title: '谷', hasAudio: false }] };
const revoked = { ok: false, error: 'revoked_share_link' };
const load = (page, item) => page.evaluate(item => {
  window.__gasMock.enqueue('getSharedViewData', item);
  return window.__productionShared.initializeSharedView();
}, item);

async function setup(page, blocked = () => false) {
  await page.route('**/*', route => {
    const url = new URL(route.request().url());
    if (url.hostname === '127.0.0.1') return route.continue();
    if (!blocked() && route.request().resourceType() === 'image') {
      return route.fulfill({ contentType: 'image/png', body: Buffer.from(png, 'base64') });
    }
    return route.abort();
  });
  await page.goto('/map-shared');
}

for (const width of [375, 761, 1280]) test('missing Leaflet at shared startup asks for a page reload at ' + width, async ({ page, baseURL }) => {
  const englishOnly = width === 1280;
  const english = 'Could not load the map. Reload the page.';
  await page.setViewportSize({ width, height: 812 });
  let blocked = true;
  let attempts = 0;
  await page.route('**/*', async route => {
    const url = new URL(route.request().url());
    if (url.origin !== baseURL) return route.abort();
    if (url.pathname === '/leaflet.js') {
      attempts++;
      return blocked ? route.abort() : route.continue();
    }
    if (url.pathname !== '/map-shared') return route.continue();
    const response = await route.fetch();
    // Remove the harness's Leaflet stub and restore the page's own boot call.
    const body = (await response.text())
      .replace('<script src="/leaflet.js">', '<script>delete window.L;</script><script src="/leaflet.js">')
      .replace('window.__productionInitializationSuppressed = true;',
        `__gasMock.enqueue('getSharedViewData', { response: ${JSON.stringify(success)} }); window.startup = initializeSharedView();`);
    return route.fulfill({ response, body });
  });
  await page.goto(englishOnly ? '/map-shared?pack=none' : '/map-shared');
  expect(await page.evaluate(() => typeof window.L)).toBe('undefined');
  const note = page.locator('#shared-status-note');
  await expect(note).toHaveText(englishOnly ? english : '地図を読み込めませんでした。ページを再読み込みしてください。');
  await page.evaluate(() => window.startup);
  await expect(note).toBeInViewport({ ratio: 1 });
  const topbar = await page.locator('#shared-topbar').boundingBox();
  const box = await note.boundingBox();
  if (box.x < topbar.x + topbar.width) expect(box.y).toBeGreaterThanOrEqual(topbar.y + topbar.height);
  await expect(note.locator('button')).toHaveCount(0);
  await expect(page.locator('#shared-map-search-bar')).toBeHidden();
  await expect(page.locator('#shared-list .list-item, .shared-play, .leaflet-marker-icon')).toHaveCount(0);
  if (!englishOnly) {
    await page.evaluate(() => DtpI18n.setLanguage('en'));
    await expect(note).toHaveText(english);
  }
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(0);
  expect(attempts).toBe(1);

  blocked = false;
  await page.reload();
  await expect(note).toBeHidden();
  await expect(page.locator('#shared-list .list-title')).toHaveText('谷');
  await expect(page.locator('#shared-map.leaflet-container')).toBeVisible();
  expect(await page.evaluate(() => __gasMock.calls.map(call => call.method))).toEqual(['getSharedViewData']);
  expect(attempts).toBe(2);
});

test('missing routes never fall back to legacy groups, badges or road requests', async ({ page }) => {
  await setup(page);
  const legacy = { ok: true, pins: data.pins, routeGroups: data.routes, allowedRouteIds: ['r'] };
  for (const response of [legacy, { ...legacy, routes: {} }, { ...legacy, routes: [] }]) {
    await load(page, { response });
    await expect(page.locator('#shared-route-list .empty-note')).toHaveText('公開されているルートはありません。');
    await expect(page.locator('#shared-list .list-item')).toHaveCount(2);
    await expect(page.locator('.list-route-number-badge, .map-route-number-badge, .leaflet-overlay-pane path')).toHaveCount(0);
  }
  expect(await page.evaluate(() => __gasMock.calls.map(call => call.method)))
    .toEqual(Array(3).fill('getSharedViewData'));
  expect(await page.evaluate(() => 'allowedRouteIds' in __productionShared.state)).toBe(false);
});

test('only typed routes reach the shared cards and map, even for identical IDs', async ({ page }) => {
  await setup(page);
  const road = data.routes[0];
  const track = { id: road.id, segments: [[{ lat: 35, lng: 139 }, { lat: 36, lng: 139 }]] };
  const routes = [
    { ...road, id: 'other', type: 'other', name: '未知型' },
    { ...road, id: 'missing', type: undefined, name: '型なし' },
    { ...road, id: 'array', type: ['pin-route'], name: '型不正' },
    null,
    { ...track, name: '登山道', type: 'gpx-route' },
    { ...track, name: '散策路', type: 'geojson-route' }
  ];
  await load(page, { response: { ...data, routes, routeGroups: [road], allowedRouteIds: ['r'] } });
  await expect(page.locator('#shared-route-list .route-name')).toHaveText(['登山道', '散策路']);
  await expect(page.locator('.leaflet-overlay-pane path')).toHaveCount(2);
  await expect(page.locator('.map-route-number-badge, .list-route-number-badge')).toHaveCount(0);
  expect(await page.evaluate(() => __gasMock.calls.map(call => call.method))).toEqual(['getSharedViewData']);

  await page.evaluate(() => __gasMock.enqueue('getSharedRoadRouteCache', {
    response: { ok: true, coords: [[35, 139], [36, 139]] }
  }));
  await load(page, { response: { ...data, routes: [road, ...routes] } });
  await expect(page.locator('#shared-route-list .route-name')).toHaveText(['旧経路', '登山道', '散策路']);
  await expect(page.locator('.leaflet-overlay-pane path:not(.shared-route-hit-polyline)')).toHaveCount(3);
  await expect(page.locator('.shared-route-hit-polyline')).toHaveCount(1);
  await expect.poll(() => page.evaluate(() => __productionShared.state.roadRouteCache.r?.ok)).toBe(true);
  expect(await page.evaluate(() => __productionShared.state.routes.map(route => route.type)))
    .toEqual(['pin-route', 'gpx-route', 'geojson-route']);
  expect(await page.evaluate(() => __gasMock.calls.filter(call =>
    call.method === 'getSharedRoadRouteCache').map(call => call.payload.routeId))).toEqual(['r']);
});

for (const [width, height] of [[320, 568], [390, 844], [1440, 900]]) test.describe('shared recovery at ' + width, () => {
  test.use({ viewport: { width, height }, hasTouch: true });
  for (const language of ['ja', 'en']) for (const tilesFirst of [true, false]) {
    test(language + ' keeps zoom clear when retrying ' + (tilesFirst ? 'tiles' : 'data') + ' first', async ({ page }) => {
      let blocked = true;
      await setup(page, () => blocked);
      await page.evaluate(code => DtpI18n.setLanguage(code), language);
      await load(page, { failure: 'offline' });
      const note = page.locator('#shared-status-note');
      const dataRetry = note.getByRole('button');
      const tileRetry = page.locator('.dtp-map-retry');
      const map = page.locator('.dtp-map-toggle');
      const zoom = page.locator('.leaflet-control-zoom a');
      const panel = page.locator('#shared-side-panel');
      await expect(panel).toBeInViewport({ ratio: 1 });
      await expect(zoom).toHaveCount(2);

      async function checkLayout(dataFailed, tilesFailed) {
        await expect(note).toBeVisible({ visible: dataFailed });
        await expect(tileRetry).toBeVisible({ visible: tilesFailed });
        if (dataFailed) {
          await expect(note).toContainText(language === 'ja' ? '通信に失敗しました' : 'Connection failed');
          await expect(dataRetry).toHaveAccessibleName(language === 'ja' ? '再試行' : 'Retry');
        }
        const collisions = await page.evaluate(() => {
          const surfaces = document.querySelectorAll('#shared-status-note, #glass-controls, .dtp-map-retry, ' +
            '.dtp-basemap-status, .leaflet-control-zoom, .leaflet-control-scale, .leaflet-control-attribution, #shared-side-panel');
          const boxes = [...surfaces].filter(el => getComputedStyle(el).clipPath === 'none')
            .map(el => el.getBoundingClientRect()).filter(r => r.width);
          return boxes.filter((r, i) => boxes.slice(0, i).some(b =>
            r.left < b.right && b.left < r.right && r.top < b.bottom && b.top < r.bottom));
        });
        expect(collisions).toEqual([]);
        const targets = page.locator('.leaflet-control-zoom a, #glass-controls button:visible, ' +
          '#shared-status-note button, #shared-mobile-sheet-tabs button:visible');
        const misses = await targets.evaluateAll(buttons => buttons.filter(button => {
          const r = button.getBoundingClientRect();
          return Math.min(r.width, r.height) < 44 || [0.1, 0.5, 0.9].some(y =>
            !button.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height * y)));
        }).map(button => button.id || button.className));
        expect(misses).toEqual([]);
      }

      await checkLayout(true, true);
      for (const button of await zoom.all()) await button.tap({ trial: true });
      for (const tiles of [tilesFirst, !tilesFirst]) {
        if (tiles) {
          blocked = false;
          await tileRetry.press('Enter');
          await expect(map).toHaveAttribute('value', 'osm');
          await expect(map).toBeFocused();
          await expect(page.locator('.leaflet-control-attribution')).toContainText('OpenStreetMap');
        } else {
          await page.evaluate(response => __gasMock.enqueue('getSharedViewData', { response }), success);
          await dataRetry.tap();
          await expect(page.locator('#shared-list .list-title')).toHaveText('谷');
        }
        if (tiles === tilesFirst) await checkLayout(tiles, !tiles);
        else await checkLayout(false, false);
      }
      await load(page, { response: revoked });
      await expect(note).toHaveText(language === 'ja' ? 'この共有リンクは無効です' : 'This shared link is no longer valid');
      await expect(dataRetry).toHaveCount(0);
      expect(await page.pageErrors()).toEqual([]);
    });
  }
});

for (const width of [375, 1280]) test.describe(width + 'px', () => {
  test.use({ viewport: { width, height: 812 }, hasTouch: width === 375 });
  test('retry once while tiles are blocked, then recover tiles independently', async ({ page }) => {
    let blocked = true;
    await setup(page, () => blocked);
    await load(page, { failure: 'internal-failure https://example.invalid/secret' });
    const note = page.locator('#shared-status-note');
    await expect(note).toContainText('通信に失敗しました');
    await expect(page.locator('body')).not.toContainText(/internal-failure|secret/);
    const button = note.getByRole('button', { name: '再試行', exact: true });
    await expect(button).toBeInViewport({ ratio: 1 });
    const tiles = page.locator('.dtp-map-retry');
    await expect(tiles).toBeInViewport({ ratio: 1 });
    await expect(tiles).toContainText(/地図.*失敗/);
    await tiles.click({ trial: true });
    if (width === 375) {
      for (const narrow of [320, 375]) {
        await page.setViewportSize({width:narrow,height:812});
        const box = await tiles.boundingBox();
        expect(box.y + box.height).toBeLessThan((await note.boundingBox()).y);
        await tiles.click({trial:true});
      }
    }
    if (width === 1280) {
      await page.setViewportSize({ width: 375, height: 812 });
      await expect(page.locator('body')).toHaveClass(/shared-narrow-view/);
      await expect(page.locator('#shared-map-search-bar')).toBeHidden();
      await button.click({ trial: true });
      await tiles.click({ trial: true });
      await page.setViewportSize({ width, height: 812 });
    }
    await page.evaluate(() => {
      window.__gasMock.enqueue('getSharedViewData', { defer: 'retry' });
      const retry = document.querySelector('#shared-status-note button');
      retry.addEventListener('click', () => retry.click(), { once: true });
    });
    if (width === 375) await button.tap();
    else { await button.focus(); await page.keyboard.press('Enter'); }
    await expect(note).toContainText('読み込んでいます');
    await expect(page.locator('#shared-map-search-bar')).toBeHidden();
    expect(await page.evaluate(() => window.__gasMock.calls.length)).toBe(2);
    await page.evaluate(result => window.__gasMock.resolve('retry', result), success);
    await expect(note).toBeHidden();
    await expect(page.locator('#shared-list .list-title')).toHaveText('谷');
    await expect(page.locator('.dtp-map-toggle')).toBeVisible();
    await expect(page.locator('.dtp-map-retry')).toBeVisible();
    blocked = false;
    await page.locator('.dtp-map-retry').click();
    await expect(page.locator('.dtp-basemap-status')).toHaveText('通常地図');
    await page.locator('#glass-fold').click();
    await page.locator('#shared-list .list-item').click();
    await expect(page.locator('.dtp-pin-title')).toHaveText('谷');
    expect(await page.pageErrors()).toEqual([]);
  });

  test('recover tiles first without a menu, then clear an empty search', async ({ page }) => {
    let blocked = true;
    await setup(page, () => blocked);
    await load(page, { failure: 'offline' });
    const note = page.locator('#shared-status-note');
    const retry = page.locator('.dtp-map-retry');
    await expect(retry).toBeVisible();
    await expect(page.locator('.dtp-map-toggle')).not.toHaveAttribute('aria-expanded');
    blocked = false;
    if (width === 375) await retry.tap();
    else {
      await page.locator('.dtp-map-toggle').focus();
      await page.keyboard.press('Tab');
      await expect(retry).toBeFocused();
      await page.keyboard.press('Enter');
    }
    await expect(page.locator('.dtp-basemap-status')).toHaveText('通常地図');
    await expect(retry).toBeHidden();
    await expect(note).toContainText('通信に失敗しました');
    expect(await page.evaluate(() => window.__gasMock.calls.length)).toBe(1);
    await page.evaluate(response => window.__gasMock.enqueue('getSharedViewData', { response }), success);
    await note.getByRole('button').click();
    const input = page.locator('#shared-search-input');
    await input.fill('山');
    await expect(page.locator('#shared-list .empty-note')).toHaveText('条件に合うピンがありません。');
    await expect(note).toBeHidden();
    await page.locator('#shared-search-toggle').click();
    await page.locator('#shared-clear-filters').click();
    await expect(input).toHaveValue('');
    await expect(page.locator('#shared-list .list-title')).toHaveText('谷');
    expect(await page.pageErrors()).toEqual([]);
  });

  test('reinitialize clears rendered details, cached audio, routes and late replies', async ({ page }) => {
    await setup(page);
    await page.evaluate(() => {
      window.__gasMock.enqueue('getSharedRoadRouteCache', { defer: 'road' });
      window.__gasMock.enqueue('getSharedPinAudioData', { audioSeed: 1 });
      window.__gasMock.enqueue('getSharedPinAudioData', { defer: 'audio', audioSeed: 2 });
    });
    await load(page, { response: data });
    await expect(page.locator('#shared-route-list .route-name')).toHaveText('旧経路');
    expect(await page.evaluate(() => __gasMock.calls.filter(call =>
      call.method === 'getSharedRoadRouteCache').map(call => call.payload.routeId))).toEqual(['r']);
    await page.evaluate(() => openSharedDetail(window.__productionShared.state.pins[0]));
    await expect(page.locator('#pin-audio-runtime')).toHaveAttribute('src', /^blob:/);
    await page.evaluate(() => {
      openSharedDetail(window.__productionShared.state.pins[1]);
      document.getElementById('shared-detail-image-trigger').click();
    });
    await expect(page.locator('#shared-photo-viewer-overlay')).toHaveClass(/open/);
    await page.evaluate(() => {
      window.__gasMock.enqueue('getSharedViewData', { defer: 'stale' });
      window.staleLoad = window.__productionShared.initializeSharedView();
    });
    await expect(page.locator('#shared-title')).toHaveText('');
    await load(page, { response: revoked });
    await page.evaluate(async result => {
      window.__gasMock.resolve('stale', result);
      window.__gasMock.resolve('audio');
      window.__gasMock.resolve('road', { ok: true, coords: [[35,139],[36,139]] });
      await window.staleLoad;
    }, success);
    await expect(page.locator('#shared-status-note')).toHaveText('この共有リンクは無効です');
    await expect(page.locator('#shared-detail-overlay, #shared-photo-viewer-overlay').filter({ visible: true })).toHaveCount(0);
    await expect(page.locator('body')).not.toContainText(/旧地点|旧終点|旧分類|旧経路|旧地図/);
    await expect(page.locator('.leaflet-marker-icon, .leaflet-overlay-pane path, #shared-detail-image[src], #shared-photo-viewer-image[src], #pin-audio-runtime[src]')).toHaveCount(0);
    expect(await page.evaluate(() => {
      const { pins, routes, allowedTags, shareLabel, roadRouteCache } = window.__productionShared.state;
      return [pins, routes, allowedTags, shareLabel, roadRouteCache];
    })).toEqual([[], [], [], '', {}]);
    await load(page, { response: { ok: true, pins: [pin] } });
    await page.evaluate(() => openSharedDetail(window.__productionShared.state.pins[0]));
    expect(await page.evaluate(() => window.__gasMock.calls.filter(c => c.method === 'getSharedPinAudioData').length)).toBe(3);
    await load(page, { failure: 'offline' });
    await expect(page.locator('.leaflet-marker-icon, #shared-list .list-item')).toHaveCount(0);
    await expect(page.locator('#shared-detail-title')).toHaveText('');
    expect(await page.pageErrors()).toEqual([]);
  });
});

test('late failure cannot replace successful retry, missing token clears without calling GAS', async ({ page }) => {
  await setup(page);
  await page.evaluate(() => {
    window.__gasMock.enqueue('getSharedViewData', { defer: 'old' });
    window.old = window.__productionShared.initializeSharedView();
  });
  await load(page, { response: success });
  await page.evaluate(() => { window.__gasMock.reject('old', 'offline'); return window.old; });
  await expect(page.locator('#shared-status-note')).toBeHidden();
  await page.evaluate(() => {
    window.__productionShared.state.token = '';
    return window.__productionShared.initializeSharedView();
  });
  await expect(page.locator('#shared-status-note')).toHaveText('共有リンクが見つかりません');
  await expect(page.locator('#shared-list .list-item, .leaflet-marker-icon')).toHaveCount(0);
  expect(await page.evaluate(() => window.__gasMock.calls.length)).toBe(2);
});

test('shared detail shows only shared times and no management status', async ({ page }) => {
  await setup(page);
  for (const extra of [{}, { status: '管理中', updatedAt: '2025-01-04' }]) {
    await load(page, { response: { ok: true, pins: [{ ...pin, hasAudio: false, ...extra }] } });
    await page.evaluate(() => openSharedDetail(state.pins[0]));
    await expect(page.locator('#shared-detail-status')).toBeHidden();
    await expect(page.locator('#shared-detail-time')).toContainText('2025-01-02');
    await expect(page.locator('#shared-detail-time')).toContainText('2025-01-03');
    await expect(page.locator('#shared-detail-time')).not.toContainText('更新時刻');
  }
});

test('rail shared help and read-only detail recover without stale actions after revocation',async({page})=>{
  await page.setViewportSize({width:390,height:680});
  await setup(page);
  await load(page,{response:success});
  const help=page.locator('#shared-help-open-btn');
  await help.click();
  await expect(page.locator('#shared-help-close')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(help).toBeFocused();
  await page.evaluate(()=>openSharedDetail(__productionShared.state.pins[0]));
  const detail=page.locator('#shared-detail-overlay');
  await expect(detail.locator('[data-i18n="shared.readOnly"]')).toBeVisible();
  await expect(detail.locator('input,textarea,[contenteditable=true]')).toHaveCount(0);
  await load(page,{response:revoked});
  await expect(detail).toBeHidden();
  await expect(page.locator('#shared-status-note')).toHaveText('この共有リンクは無効です');
  await expect(page.locator('#shared-status-note button')).toHaveCount(0);
  expect(await page.evaluate(()=>__gasMock.calls.map(c=>c.method))).toEqual(['getSharedViewData','getSharedViewData']);
});
