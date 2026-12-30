const { test, expect } = require('@playwright/test');
const { startExample } = require('./journey-example');
const { wavFilePayload } = require('./audio-fixtures');

async function reviewPins(page) {
  if (!await page.locator('#data-overlay').isVisible()) await page.locator('#data-toggle').click();
  await page.locator('#geojson-file-input').setInputFiles({
    name: 'pins.geojson', mimeType: 'application/geo+json',
    buffer: Buffer.from(JSON.stringify({
      type: 'FeatureCollection',
      features: ['First', 'Second', 'Third'].map((title, i) => ({
        type: 'Feature', properties: { title }, geometry: { type: 'Point', coordinates: [139 + i, 35] }
      }))
    }))
  });
  await expect(page.locator('#import-preview-overlay')).toBeVisible();
}

for (const [width, height, deviceScaleFactor, language, theme] of [
  [1024, 480, 1, 'en', 'dark'], [720, 450, 2, 'ja', 'light'],
  [761, 390, 1, 'ja', 'dark'], [760, 480, 1, 'en', 'light']
]) {
  test.describe(language + ' ' + theme + ' ' + width, () => {
    test.use({ viewport: { width, height }, deviceScaleFactor });
    test.beforeEach(async ({ page, baseURL }) => {
      await startExample(page, baseURL, { language, theme });
    });

    test('import list, editor and footer remain usable', async ({ page }) => {
      await reviewPins(page);
      await expect(page.locator('#import-preview-title')).toBeInViewport({ ratio: 1 });
      const content = page.locator('#import-preview-sheet .dialog-scroll-content');
      expect(await content.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
      for (const selector of ['.import-preview-list-pane', '#import-preview-editor']) {
        expect(await page.locator(selector).evaluate(el => el.clientHeight), selector).toBeGreaterThan(120);
      }
      await page.locator('.import-preview-item').nth(1).click();
      const title = page.locator('#import-preview-edit-title');
      await expect(title).toHaveValue('Second');
      await title.click();
      await title.fill('Updated');
      await expect(title).toBeInViewport({ ratio: 1 });
      await expect(page.locator('#import-preview-primary')).toBeInViewport({ ratio: 1 });
      await expect(page.locator('#import-preview-discard')).toBeInViewport({ ratio: 1 });
      await page.locator('#import-preview-discard').click();
      await reviewPins(page);
      await expect(page.locator('#import-preview-title')).toBeInViewport({ ratio: 1 });
    });

    test('all five import filters fit without overlap or horizontal scrolling', async ({ page }) => {
      await reviewPins(page);
      const labels = page.locator('.import-preview-count span');
      await expect(labels).toHaveCount(5);
      expect(await labels.evaluateAll(nodes => nodes.filter(el =>
        el.scrollWidth > el.clientWidth || el.parentElement.scrollWidth > el.parentElement.clientWidth
      ).map(el => el.textContent))).toEqual([]);
      expect(await page.locator('.import-preview-counts').evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
    });

    test('route import editor and overview scroll together above the actions', async ({ page }) => {
      await page.evaluate(() => openTrackDisplaySettingsEditor(state.tracks[0].id));
      const grid = page.locator('.route-preview-grid');
      await expect(grid).toBeVisible();
      for (const selector of ['.route-preview-editor', '.route-preview-summary']) {
        expect(await grid.locator(selector).evaluate(el => el.scrollHeight - el.clientHeight), selector).toBe(0);
      }
      await grid.evaluate(el => { el.scrollTop = el.scrollHeight; });
      await expect(page.locator('#track-import-preview-elevation')).toBeInViewport();
      await expect(page.locator('#track-import-preview-save')).toBeInViewport({ ratio: 1 });
    });

    test('upload header masks fields on scroll', async ({ page }) => {
      await page.evaluate(() => openUploadModal());
      const sheet = page.locator('#upload-overlay > .sheet-body');
      const content = sheet.locator('.dialog-scroll-content');
      expect(await content.evaluate(el => { el.scrollTop = 140; return el.scrollTop; })).toBeGreaterThan(0);
      const header = await sheet.locator('.single-pin-header').boundingBox();
      expect((await content.boundingBox()).y).toBeGreaterThanOrEqual(header.y + header.height);
      await expect(sheet.locator('.single-pin-header')).toHaveCSS('background-color', /^rgb\(/, { timeout: 500 });
    });

    test('rename focus ring fits the scrolling region', async ({ page }) => {
      await page.keyboard.press('Tab');
      await page.evaluate(() => openRouteEditOverlay(state.routeGroups[0].id));
      const rename = page.locator('#route-edit-name-action');
      await expect(rename).toBeFocused();
      const space = await rename.evaluate(button => {
        const scroller = button.closest('.dialog-scroll-content');
        const r = button.getBoundingClientRect(), s = scroller.getBoundingClientRect();
        const style = getComputedStyle(button);
        return { width: parseFloat(style.outlineWidth), offset: parseFloat(style.outlineOffset),
          gap: Math.min(r.left - s.left, s.left + scroller.clientWidth - r.right, r.top - s.top, s.bottom - r.bottom) };
      });
      expect(space.width).toBeGreaterThan(0);
      expect(space.gap).toBeGreaterThanOrEqual(space.width + space.offset);
    });

    test('detail and location dialogs are named by their visible headings', async ({ page }) => {
      await page.evaluate(() => openPinDetail(state.pins[0]));
      const detail = page.locator('#pin-detail-overlay');
      await expect.soft(detail).toHaveAccessibleName(await detail.locator('.sheet-title').innerText(), { timeout: 500 });
      await page.evaluate(() => { closePinDetail(); openLocationChoice('Test', () => {}, () => {}); });
      const choice = page.locator('#location-choice-overlay');
      await expect(choice).toHaveAccessibleName(await choice.locator('.sheet-title').innerText(), { timeout: 500 });
    });

    test('short audio error uses the readable message color for its retry icon', async ({ page }) => {
      await page.evaluate(async () => {
        const source = await (await fetch('/audio-vendor.js')).text();
        __gasMock.enqueue('getAudioVendorBundle', { response: { version: '1.50.8', source } });
        openPinDetail(state.pins[0]);
      });
      await page.locator('#pin-detail-audio-replace:visible, #pin-detail-audio-add:visible').first().click();
      await page.locator('#pin-audio-source-local').click();
      await page.locator('#pin-audio-attach-file-input').setInputFiles(wavFilePayload({ durationSeconds: 1 }));
      await expect(page.locator('[data-hae-editor]')).toBeVisible();
      await page.evaluate(() => HemisphereAudioEditor.setImportMode(false));
      await page.locator('#hae-audio-file').setInputFiles(wavFilePayload({ durationSeconds: 0.2 }));
      const error = page.locator('[data-hae-error]');
      await expect(error).toBeVisible();
      const messageColor = await error.evaluate(el => getComputedStyle(el).color);
      await expect(error.locator('[data-hae-error-choose]')).toHaveCSS('color', messageColor, { timeout: 500 });
    });
  });
}
