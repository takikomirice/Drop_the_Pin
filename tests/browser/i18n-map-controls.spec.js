const { test, expect } = require('@playwright/test');

const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=', 'base64');
const pins = [
  { id: 'pin-a', title: '川の音', lat: 35, lng: 139, icon: 'default', hasAudio: true },
  { id: 'pin-b', title: '花壇', lat: 35.005, lng: 139.006, icon: 'default' }
];

async function setup(page, mode = 'shared', language = 'en', withPack = true) {
  await page.addInitScript(lang => localStorage.setItem('dtp.language', lang), language);
  await page.route('https://**/*', route => route.fulfill({contentType: 'image/png', body: png}));
  await page.goto('/map-' + mode + '?media=real' + (withPack ? '' : '&pack=none'));
  await page.evaluate(async pins => {
    if (window.__productionShared) {
      window.__gasMock.enqueue('getSharedViewData', {response: {ok: true, pins}});
      await window.__productionShared.initializeSharedView();
    } else {
      const api = window.__productionEdit;
      api.state.pins = pins;
      api.map.setView([35, 139], 15);
      api.renderPins();
    }
  }, pins);
  await expect(page.locator('.leaflet-marker-icon')).toHaveCount(2);
}

const marker = '.leaflet-marker-icon[title="川の音"]';
const close = '.dtp-stop-close';

async function center(target) {
  return target.evaluate(el => {
    const box = el.getBoundingClientRect();
    const x = box.left + box.width / 2, y = box.top + box.height / 2;
    const hit = document.elementFromPoint(x, y);
    return {x, y, hit: el.contains(hit) ? 'self' : hit?.outerHTML.slice(0, 120)};
  });
}

test.describe('Shared map touch targets', () => {
  test.use({hasTouch: true});
  for (const language of ['en', 'ja']) {
    for (const [width, height] of [[375, 812], [375, 550], [1280, 812]]) {
      test(language + ' initial pins and list at ' + width + 'x' + height, async ({page}) => {
        await page.setViewportSize({width, height});
        await setup(page, 'shared', language);
        const select = page.locator('#language-picker');
        const view = () => page.evaluate(() => {
          const map = window.__productionShared.ensureSharedMap();
          return [map.getCenter(), map.getZoom()];
        });
        const before = await view();
        const pin = page.locator(marker);
        await expect(pin).toBeVisible();
        const point = await center(pin);
        expect(point).toMatchObject({hit: 'self'});
        for (const selector of ['.leaflet-marker-icon[title="花壇"]', '.leaflet-control-zoom-in', '.leaflet-control-zoom-out', '#language-picker', '#shared-search-input', '#shared-search-toggle']) {
          expect(await center(page.locator(selector)), selector).toMatchObject({hit: 'self'});
        }
        await page.touchscreen.tap(point.x, point.y);
        const title = page.locator('.dtp-pin-title');
        await expect(title).toHaveText('川の音');
        await expect(page.locator('.dtp-audio-play')).toHaveAccessibleName(language === 'ja' ? '音声を再生' : 'Play audio');
        expect((await view())[1]).toBe(before[1]);
        await page.locator(close).tap();
        await expect(title).toHaveCount(0);
        await page.locator('#shared-list [data-pin-id="pin-a"]').tap();
        await expect(title).toHaveText('川の音');
        await expect(page.locator('.dtp-audio-play')).toBeFocused();
        // Let Leaflet finish panning to the new popup before switching.
        await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
        await expect(page.locator('.leaflet-pan-anim')).toHaveCount(0);
        const current = await view();
        await select.click();
        expect(await view()).toEqual(current);
        await expect(title).toHaveText('川の音');
        expect((await select.boundingBox()).height).toBeGreaterThanOrEqual(44);
      });
    }

    for (const height of [550, 812]) test(language + ' help opens at the beginning and scrolls by keyboard at ' + height, async ({page}) => {
      await page.setViewportSize({width: 375, height});
      await setup(page, 'shared', language);
      const opener = page.locator('#shared-help-open-btn');
      const sheet = page.locator('#shared-help-overlay .sheet-body');
      for (const key of ['Escape', 'Enter']) {
        await opener.press('Enter');
        await expect(page.locator('#shared-help-close')).toBeFocused();
        expect(await sheet.evaluate(el => el.scrollTop)).toBe(0);
        const intro = page.locator('#shared-help-description');
        await expect(intro).toBeInViewport({ratio: 1});
        expect(await center(intro)).toMatchObject({hit: 'self'});
        await page.keyboard.press('End');
        const last = sheet.locator('section:last-child p');
        await expect(last).toBeInViewport({ratio: 1});
        await expect.poll(async () => (await center(last)).hit).toBe('self');
        await page.keyboard.press(key);
        await expect(opener).toBeFocused();
      }
    });
  }
});

for (const mode of ['shared', 'edit']) {
  test(mode + ' keyboard dismissal returns to the opening marker', async ({page}) => {
    await setup(page, mode);
    const pin = page.locator(marker);
    for (const key of ['Escape', 'Enter']) {
      await pin.press('Enter');
      await expect(page.locator('.dtp-audio-play')).toBeFocused();
      if (key === 'Enter') await page.locator(close).focus();
      await page.keyboard.press(key);
      await expect(page.locator('.dtp-pin-card')).toBeHidden({timeout: 1500});
      await expect(pin).toBeFocused();
    }
  });

  for (const withPack of [true, false]) {
    test(mode + ' map labels with ' + (withPack ? 'language switching' : 'English alone'), async ({page}) => {
      await setup(page, mode, 'en', withPack);
      const pin = page.locator(marker);
      await pin.press('Space');
      const check = async ja => {
        await expect(page.locator('.leaflet-container')).toHaveRole('region');
        await expect(page.locator('.leaflet-container')).toHaveAccessibleName(ja ? '地図' : 'Map');
        for (const [selector, name] of [
          ['.leaflet-control-zoom-in', ja ? '拡大' : 'Zoom in'],
          ['.leaflet-control-zoom-out', ja ? '縮小' : 'Zoom out'],
          [close, ja ? '地点を閉じて地図メニューを表示' : 'Close pin and show map menu']
        ]) {
          await expect(page.locator(selector)).toHaveAccessibleName(name);
          await expect(page.locator(selector)).toHaveAttribute('title', name);
        }
      };
      await check(false);
      if (!withPack) return;
      await page.locator('#language-picker').click();
      await check(true);
      await page.locator(close).click();
      await expect(page.locator(close)).toHaveCount(0);
      await pin.press('Enter');
      await check(true);
      await page.locator('#language-picker').click();
      await check(false);
    });
  }
}

test('shared help, detail and redraw retain their own focus handling', async ({page}) => {
  await setup(page);
  const pin = page.locator(marker);
  const help = page.locator('#shared-help-open-btn');
  await pin.press('Enter');
  await help.press('Enter');
  await page.keyboard.press('Escape');
  await expect(help).toBeFocused();
  await expect(page.locator('.dtp-pin-card')).toBeVisible();
  await page.locator('.dtp-info-toggle').press('Enter');
  await page.locator('.dtp-pin-more').press('Enter');
  await expect(page.locator('#shared-detail-close')).toBeFocused();
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
  await page.keyboard.press('Escape');
  await expect(page.locator('#shared-detail-overlay')).toBeHidden();
  await pin.press('Enter');
  await expect(page.locator('.dtp-audio-play')).toBeFocused();
  await help.focus();
  await page.evaluate(() => window.__productionShared.renderSharedMap());
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
  await expect(help).toBeFocused();
});

test('narrow shared list also initializes without a live map', async ({page}) => {
  await page.setViewportSize({width: 375, height: 812});
  await page.goto('/production-shared');
  await page.evaluate(async pins => {
    window.__gasMock.enqueue('getSharedViewData', {response: {ok: true, pins}});
    await window.__productionShared.initializeSharedView();
  }, pins);
  await expect(page.locator('#shared-list .list-item')).toHaveCount(2);
});
