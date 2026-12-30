const { test, expect } = require('@playwright/test');
const { startExample } = require('./journey-example');

async function openList(page, baseURL, mode, width) {
  await page.setViewportSize({ width, height: 844 });
  await startExample(page, baseURL, { mode, language: mode === 'shared' ? 'ja' : 'en' });
  const panel = page.locator('#side-panel, #shared-side-panel');
  if (await panel.getAttribute('aria-hidden') === 'true') {
    await page.locator('#panel-toggle, #shared-panel-toggle').click();
    await panel.evaluate(el => Promise.all(el.getAnimations().map(animation => animation.finished)));
  }
  await expect(panel).toBeInViewport({ ratio: 1 });
  const box = await panel.boundingBox();
  const mobile = width <= 760;
  expect(Math.abs(box.x - (mobile ? 0 : 20))).toBeLessThanOrEqual(1);
  expect(Math.abs(box.width - (mobile ? width : Math.max(338, Math.min(width * .27, 396))))).toBeLessThanOrEqual(1);
  return box;
}

// Exercise the frame independently of each feature's file picker, network and save flow.
for (const width of [760, 1440]) {
  for (const mode of ['edit', 'shared']) {
    test(mode + ' uses the list frame for every non-photo sheet at ' + width, async ({ page, baseURL }) => {
      const list = await openList(page, baseURL, mode, width);
      const { count, failures } = await page.evaluate(list => {
        const shared = !!window.__productionShared;
        const open = shared ? openSharedSurface : openOverlay;
        const close = shared ? closeSharedSurface : closeOverlay;
        const failures = [];
        const overlays = document.querySelectorAll('.sheet-overlay:not(.photo-viewer-overlay)');
        for (const overlay of overlays) {
          open(overlay.id);
          const box = overlay.querySelector('.sheet-body').getBoundingClientRect();
          if (Math.abs(box.left - list.x) > 1 || Math.abs(box.right - list.x - list.width) > 1 ||
              Math.abs(innerWidth <= 760 ? box.bottom - innerHeight : box.top - 20) > 1) {
            failures.push([overlay.id, box.left, box.right, box.top, box.bottom]);
          }
          close(overlay.id);
        }
        return { count: overlays.length, failures };
      }, list);
      expect(count).toBe(mode === 'edit' ? 28 : 2);
      expect(failures).toEqual([]);
    });
  }
}

async function checkFrame(page, id, list) {
  const sheet = page.locator('#' + id + '-overlay > .sheet-body');
  await expect(sheet).toBeVisible();
  const box = await sheet.boundingBox();
  const { width, height } = page.viewportSize();
  expect.soft(Math.abs(box.x - list.x), id + ' left').toBeLessThanOrEqual(1);
  expect.soft(Math.abs(box.x + box.width - list.x - list.width), id + ' right').toBeLessThanOrEqual(1);
  expect.soft(Math.abs(width <= 760 ? box.y + box.height - height : box.y - 20), id + ' anchor').toBeLessThanOrEqual(1);
  await expect(sheet).toHaveCSS('box-sizing', 'border-box');
  await expect(page.locator('.sheet-overlay:visible')).toHaveCount(1);
  await expect(page.locator('#side-panel, #shared-side-panel')).toBeHidden();
  if (width <= 760) {
    const credit = await page.locator('.leaflet-control-attribution').boundingBox();
    expect(credit.y + credit.height).toBeLessThanOrEqual(box.y + 1);
  }
}

async function mapView(page) {
  return page.evaluate(() => {
    const map = window.__productionEdit?.map || __productionShared.ensureSharedMap();
    return [map.getCenter().lat, map.getCenter().lng, map.getZoom()];
  });
}

for (const width of [320, 390, 760, 761, 1024, 1280, 1440, 1920]) {
  for (const mode of ['edit', 'shared']) {
    test(mode + ' switches panels without shifting the list edges at ' + width, async ({ page, baseURL }) => {
      const list = await openList(page, baseURL, mode, width);
      // Initial panel layout calls invalidateSize asynchronously. Leaflet then
      // reports the projected pixel center instead of the original setView value.
      if (mode === 'edit') await page.waitForFunction(() => {
        const map = __productionEdit.map;
        return map.getCenter().equals(map.containerPointToLatLng(map.getSize().divideBy(2)));
      });
      const view = await mapView(page);
      const shared = mode === 'shared';
      const opener = page.locator(shared ? '#shared-help-open-btn' : '#more-menu-toggle');
      await opener.click();
      if (!shared) await page.locator('#help-open-btn').click();
      await checkFrame(page, shared ? 'shared-help' : 'help', list);
      await page.keyboard.press('Tab');
      await expect(page.locator('.sheet-overlay.open :focus')).toHaveCount(1);
      await page.keyboard.press('Escape');
      await expect(opener).toBeFocused();
      await expect(page.locator('.sheet-overlay:visible')).toHaveCount(0);
      const add = page.locator('#pin-add-btn');
      if (shared || width <= 640) {
        await expect(add).toBeHidden();
        await expect(page.locator('#share-open-btn')).toBeHidden();
      } else {
        await add.click();
        await checkFrame(page, 'add-menu', list);
        await page.locator('#add-single-pin-button').click();
        await checkFrame(page, 'upload', list);
        const preview = await page.locator('#upload-preview-mode').boundingBox();
        const options = await page.locator('#upload-overlay .glass-form-options').boundingBox();
        expect(preview.x + preview.width <= options.x || preview.y + preview.height <= options.y).toBe(true);
        const title = page.locator('#upload-title');
        await title.fill('Draft');
        await page.keyboard.press('Escape');
        await checkFrame(page, 'app-confirmation', list);
        const back = page.locator('#app-confirmation-cancel');
        await expect(back).toBeFocused();
        await expect(title).toBeHidden();
        await title.evaluate(el => el.focus());
        await expect(back).toBeFocused();
        await page.keyboard.press('Shift+Tab');
        await expect(page.locator('#app-confirmation-confirm')).toBeFocused();
        await page.keyboard.press('Escape');
        await expect(title).toBeFocused();
        await expect(title).toHaveValue('Draft');
        await checkFrame(page, 'upload', list);
        await page.keyboard.press('Escape');
        await page.locator('#app-confirmation-confirm').click();
        await expect(add).toBeFocused();
      }
      expect(await mapView(page)).toEqual(view);
      await expect(page.locator('#side-panel, #shared-side-panel')).toHaveCSS('visibility', 'visible');
    });
  }
}
