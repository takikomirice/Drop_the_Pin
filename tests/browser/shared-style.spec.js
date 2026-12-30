const { test, expect } = require('@playwright/test');

test.beforeEach(async ({ page }) => {
  await page.addInitScript(() => localStorage.setItem('dtp.language', 'ja'));
});


test.beforeEach(async ({ page }) => {
  const tile = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=', 'base64');
  await page.route('https://**/*', route => route.fulfill({ contentType: 'image/png', body: tile }));
});

for (const width of [375, 1280]) {
  test.describe(width + 'px', () => {
    test.use({ viewport: { width, height: 812 }, hasTouch: width === 375 });
    for (const [name, reply, message] of [
      ['revoked', { response: { ok: false, error: 'revoked_share_link' } }, 'この共有リンクは無効です'],
      ['invalid', { response: { ok: false, error: 'invalid_share_link' } }, '共有リンクが見つかりません'],
      ['offline', { failure: 'offline' }, /通信に失敗しました。.*再試行/],
      ['empty', { response: { ok: true, pins: [] } }, '共有対象のピンがありません。'],
      ['too large', { response: { ok: false, errorCode: 'SHARED_PAYLOAD_TOO_LARGE' } }, '共有データが大きすぎるため表示できません。共有対象を減らしてください。']
    ]) {
      test(name + ' notice is visible and clears after recovery', async ({ page }) => {
        await page.goto('/map-shared');
        const load = item => page.evaluate(item => {
          window.__gasMock.enqueue('getSharedViewData', item);
          return window.__productionShared.initializeSharedView();
        }, item);
        const note = page.locator('#shared-status-note');
        await load(reply);
        await expect(note).toHaveText(message);
        await expect(note).toBeVisible();
        await expect(note).toBeInViewport({ ratio: 1 });
        await expect(page.locator('#shared-map-search-bar')).toBeHidden();
        if (name !== 'offline') await expect(note.getByRole('button')).toHaveCount(0);
        await note.click({ trial: true });
        await load({ response: { ok: true, pins: [{ id: 'a', title: '谷', lat: 35, lng: 139, tags: [] }] } });
        await expect(note).toBeHidden();
        await expect(note).toHaveText('');
        await expect(page.locator('#shared-search-input')).toBeVisible();
        await expect(page.locator('.leaflet-marker-icon').first()).toBeVisible();
      });
    }

    for (const view of ['edit', 'shared']) {
      test(view + ' detail sheet is opaque in both themes', async ({ page }) => {
        if (view === 'edit') await page.route('**/map-edit', async route => {
          const response = await route.fetch();
          await route.fulfill({response, body:(await response.text()).replace('state.narrowView = false;', '')});
        });
        await page.goto('/map-' + view);
        await page.evaluate(() => {
          const pin = { id:'a', title:'観察地点', description:'川沿いの谷', lat:35, lng:139, tags:[], links:[] };
          const api = window.__productionEdit || window.__productionShared;
          api.state.pins = [pin];
          if (window.__productionEdit) api.openPinDetail(pin);
          else {
            __gasMock.enqueue('getSharedViewData', { response: { ok: true, pins: [pin] } });
            return api.initializeSharedView().then(() => api.openSharedDetail(api.state.pins[0]));
          }
        });
        const sheet = page.locator(view === 'edit' ? '#pin-detail-overlay .sheet-body' : '#shared-detail-overlay .sheet-body');
        await expect(sheet).toBeVisible();
        for (const theme of ['light','dark']) {
          await page.evaluate(theme => document.documentElement.dataset.theme = theme, theme);
          expect.soft(await sheet.evaluate(el => getComputedStyle(el).backgroundColor))
            .toBe(theme === 'light' ? 'rgb(255, 255, 255)' : 'rgb(26, 33, 28)');
        }
      });

      test(view + ' shares the theme, map button and attribution', async ({ page }) => {
        await page.goto('/map-' + view);
        if (view === 'shared') await page.evaluate(() => window.__productionShared.renderSharedMap());
        const button = page.locator('.dtp-map-toggle');
        const style = page.locator('head style#common-style');
        await expect(style).toHaveCount(1);
        for (const [theme, foreground, background, custom] of [
          ['light', 'rgb(23, 32, 25)', 'rgb(247, 248, 245)', '#172019'],
          ['dark', 'rgb(237, 242, 246)', 'rgb(17, 23, 19)', '#EDF2F6']
        ]) {
          await page.evaluate(theme => document.documentElement.dataset.theme = theme, theme);
          await expect(page.locator('body')).toHaveCSS('font-size', '16px');
          await expect(page.locator('body')).toHaveCSS('background-color', background);
          await expect(page.locator('body')).toHaveCSS('color', foreground);
          await expect(button).toHaveCSS('color', foreground);
          await expect(button).toHaveCSS('font-size', '13px');
          await expect(button).toBeInViewport({ ratio: 1 });
          const credit = page.locator('.leaflet-control-attribution a', { hasText: 'OpenStreetMap' });
          await expect(credit).toBeInViewport({ ratio: 1 });
          await credit.click({ trial: true });
          await expect(credit).toHaveAttribute('href', 'https://www.openstreetmap.org/copyright');
          const original = await style.textContent();
          const changed = original.replace('--color-text: ' + custom, '--color-text: #17365D');
          await style.evaluate((node, text) => { node.textContent = text; }, changed);
          await expect(button).toHaveCSS('color', 'rgb(23, 54, 93)');
          await style.evaluate((node, text) => { node.textContent = text; }, original);
          await expect(button).toHaveCSS('color', foreground);
        }
        await button.click();
        await expect(button).toHaveAttribute('value', 'japan-terrain');
        const credits = page.locator('.leaflet-control-attribution a', { hasText: '地理院タイル' });
        await expect(credits).toHaveCount(2);
        for (const credit of await credits.all()) {
          await expect(credit).toHaveAttribute('href', 'https://maps.gsi.go.jp/development/ichiran.html');
          await expect(credit).toBeInViewport({ ratio: 1 });
        }
      });
    }
  });
}

test('shared list and markers use one route number table per redraw with projected routes', async ({ page }) => {
  await page.goto('/map-shared');
  const result = await page.evaluate(async () => {
    const api = window.__productionShared;
    const pins = [
      { id: 'a', title: '川', lat: 35, lng: 139, tags: [], timestamp: '2025-01-03' },
      { id: 'b', title: '山', lat: 36, lng: 140, tags: [], timestamp: '2025-01-02' }
    ];
    const groups = [
      { id: 'hidden', visible: false, pinIds: ['a', 'b'] },
      { id: 'off', showNumbers: false, pinIds: ['b'] },
      { id: 'first', color: '#ABCDEF', pinIds: [' a ', '', 'a', 'b'] },
      { id: 'next', color: '#765432', pinIds: ['b', 'a'] }
    ];
    const load = async data => {
      window.__gasMock.enqueue('getSharedViewData', { response: { ok: true, pins, ...data } });
      await api.initializeSharedView();
    };
    const routes = groups.map(group => ({ ...group, type: 'pin-route' }));
    await load({ routes });
    const original = getSharedRouteNumberDisplayForPin;
    const seen = [];
    window.getSharedRouteNumberDisplayForPin = (id, table) => {
      seen.push(table);
      return original(id, table);
    };
    function snapshot() {
      const badges = selector => [...document.querySelectorAll(selector)].map(node =>
        [node.textContent, node.style.getPropertyValue('--route-badge-color').trim()]);
      return { list: badges('.list-route-number-badge'), map: badges('.map-route-number-badge'),
        single: original(' b ') };
    }
    const initial = snapshot();
    const input = document.getElementById('shared-search-input');
    input.value = '山';
    input.dispatchEvent(new Event('input'));
    const filtered = snapshot();
    const shared = seen.length === 2 && !!seen[0] && seen[0] === seen[1];
    document.querySelectorAll('#shared-route-list .route-visibility')[2].click();
    const hidden = snapshot();
    const fresh = seen.length === 4 && seen[2] === seen[3] && seen[0] !== seen[2];
    await load({ routes: [routes[3]], allowedRouteIds: ['first'] });
    const selected = snapshot();
    await load({ routes: [], routeGroups: groups, allowedRouteIds: [] });
    return { initial, filtered, hidden, selected, none: snapshot(), shared, fresh };
  });
  expect(result.initial.list).toEqual([['1', '#abcdef'], ['2', '#abcdef']]);
  expect(result.filtered).toEqual({ list: [['2', '#abcdef']], map: [['2', '#abcdef']], single: { number: 2, color: '#abcdef' } });
  expect(result.hidden).toEqual({ list: [['1', '#765432']], map: [['1', '#765432']], single: { number: 1, color: '#765432' } });
  expect(result.selected.list).toEqual([['2', '#765432'], ['1', '#765432']]);
  expect(result.none).toEqual({ list: [], map: [], single: null });
  expect(result.shared).toBe(true);
  expect(result.fresh).toBe(true);
});
