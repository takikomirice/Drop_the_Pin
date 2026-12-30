const { test, expect } = require('@playwright/test');

test.use({ viewport: { width: 1280, height: 812 } });

async function start(page, baseURL, language, viewer = false) {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
  await page.goto(viewer ? '/map-edit?viewer' : '/map-edit');
  await page.evaluate(async () => {
    const api = __productionEdit;
    api.map.setView([35, 139], 14);
    __gasMock.enqueue('getMapData', { response: [{ id: 'sample', title: 'Original', tags: [], links: [],
      lat: 35, lng: 139, icon: 'default', color: '#e53935', status: 'pending' }] });
    __gasMock.enqueue('getAppSettings', { response: { ok: true } });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    __gasMock.enqueue('getRootFolderContents', { response: { folders: [] } });
    __gasMock.enqueue('listInputPresets', { response: { ok: true, presets: [] } });
    await api.initializeApp();
  });
  if (language === 'ja') await page.locator('#language-picker').click();
  await expect(page.locator('html')).toHaveAttribute('lang', language);
}

for (const language of ['en', 'ja']) {
  for (const viewer of [false, true]) {
    test(language + (viewer ? ' viewer' : ' editor') + ' reads Help from start to end and returns to More', async ({ page, baseURL }) => {
      await start(page, baseURL, language, viewer);
      const more = page.locator('#more-menu-toggle');
      const content = page.locator('#help-overlay .dialog-scroll-content');
      for (const key of ['Enter', 'Escape']) {
        await more.press('Enter');
        await page.keyboard.press('ArrowDown');
        if (!viewer) await page.keyboard.press('ArrowDown');
        await expect(page.locator('#help-open-btn')).toBeFocused();
        await page.keyboard.press('Enter');
        await expect(content).toBeFocused();
        expect(await content.evaluate(el => el.scrollTop)).toBe(0);
        await page.keyboard.press('PageDown');
        await expect.poll(() => content.evaluate(el => el.scrollTop)).toBeGreaterThan(0);
        await page.keyboard.press('End');
        await expect.poll(() => content.evaluate(el => el.scrollHeight - el.scrollTop - el.clientHeight)).toBeLessThanOrEqual(1);
        await page.keyboard.press('Tab');
        await expect(page.locator('#help-close')).toBeFocused();
        await page.keyboard.press(key);
        await expect(more).toBeFocused();
        await expect(more).toHaveAttribute('aria-expanded', 'false');
      }
    });
  }

  test(language + ' Settings returns to More on close and Escape', async ({ page, baseURL }) => {
    await start(page, baseURL, language);
    const more = page.locator('#more-menu-toggle');
    for (const key of ['Enter', 'Escape']) {
      await more.press('Enter');
      await page.keyboard.press('Tab');
      await expect(page.locator('#settings-toggle')).toBeFocused();
      await page.keyboard.press('Enter');
      await expect(page.locator('#settings-cancel')).toBeFocused();
      await page.keyboard.press(key);
      await expect(more).toBeFocused();
    }
  });

  test(language + ' More fits and navigates visible actions with arrows, Tab and Escape', async ({ page, baseURL }) => {
    await start(page, baseURL, language);
    const more = page.locator('#more-menu-toggle');
    const menu = page.locator('#more-menu');
    for (const width of [1280, 375, 320]) {
      await page.setViewportSize({ width, height: 812 });
      await more.press('Enter');
      const items = menu.getByRole('menuitem');
      await expect(items).toHaveCount(width === 1280 ? 3 : 1);
      const box = await menu.boundingBox();
      expect(box.x).toBeGreaterThanOrEqual(0);
      expect(box.x + box.width).toBeLessThanOrEqual(width);
      expect(await menu.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
      await page.keyboard.press('ArrowDown');
      await expect(items.first()).toBeFocused();
      await page.keyboard.press('ArrowUp');
      await expect(items.last()).toBeFocused();
      await page.keyboard.press('ArrowDown');
      await expect(items.first()).toBeFocused();
      if (width === 1280) {
        await page.keyboard.press('Tab');
        await expect(items.nth(1)).toBeFocused();
      } else {
        await expect(items.first()).toHaveId('help-open-btn');
        await expect(page.locator('#theme-toggle')).toBeVisible();
      }
      await page.keyboard.press('Escape');
      await expect(more).toBeFocused();
      await expect(menu).toBeHidden();
      await more.press('Enter');
      await items.last().press('Tab');
      await expect(menu).toBeHidden();
      if (width === 1280) await expect(page.locator('#edit-toggle')).toBeFocused();
      await more.press('Enter');
      await items.first().press('Shift+Tab');
      await expect(more).toBeFocused();
      await expect(menu).toBeHidden();
    }
  });

  test(language + ' pin row actions use the pin title as the dialog name', async ({ page, baseURL }) => {
    await start(page, baseURL, language);
    const row = page.locator('#side-placed .pin-row-menu-btn');
    await row.press('Enter');
    await expect(page.locator('#pin-menu-overlay')).toHaveAccessibleName('Original');
    await page.keyboard.press('Escape');
    await expect(row).toBeFocused();
  });

  test(language + ' Escape leaves docked details intact when closing More or Help', async ({ page, baseURL }) => {
    await start(page, baseURL, language);
    const detail = page.locator('#pin-detail-overlay');
    await page.locator('#side-placed .pin-row-menu-btn').press('Enter');
    await page.locator('#pin-menu-detail').press('Enter');
    await expect(detail).toBeVisible();
    const more = page.locator('#more-menu-toggle');
    await more.press('ArrowDown');
    await expect(page.locator('#settings-toggle')).toBeFocused();
    await page.keyboard.press('Escape');
    await expect(more).toBeFocused();
    await expect(detail).toBeVisible();
    await more.press('Enter');
    await page.locator('#help-open-btn').press('Enter');
    await page.keyboard.press('Escape');
    await expect(more).toBeFocused();
    await expect(detail).toBeVisible();
  });

  for (const kind of ['upload', 'edit']) {
    test(language + ' ' + kind + ' keeps input on Enter or Escape and discards only by explicit choice', async ({ page, baseURL }) => {
      await start(page, baseURL, language);
      if (kind === 'upload') {
        await page.locator('#pin-add-btn').press('Enter');
        await page.locator('#add-single-pin-button').press('Enter');
      } else {
        await page.locator('#side-placed .pin-row-menu-btn').press('Enter');
        await page.locator('#pin-menu-edit').press('Enter');
      }
      const title = page.locator('#' + kind + '-title');
      const status = page.locator('#' + kind + '-status');
      const back = page.locator('#app-confirmation-cancel');
      const discard = page.locator('#app-confirmation-confirm');
      if (kind === 'edit') await page.locator('#edit-details summary').press('Enter');
      await status.selectOption('done');
      await title.fill('Draft 観察');
      await title.evaluate(el => el.setSelectionRange(1, 4));
      for (const key of ['Enter', 'Escape']) {
        await page.keyboard.press('Escape');
        await expect(back).toHaveText(language === 'ja' ? '編集に戻る' : 'Back to editing');
        await expect(back).toBeFocused();
        await page.keyboard.press(key);
        await expect(title).toBeFocused();
        await expect(title).toHaveValue('Draft 観察');
        expect(await title.evaluate(el => [el.selectionStart, el.selectionEnd])).toEqual([1, 4]);
        await expect(status).toHaveValue('done');
      }
      await page.keyboard.press('Escape');
      await page.keyboard.press('Shift+Tab');
      await expect(discard).toBeFocused();
      await page.keyboard.press('Enter');
      await expect(page.locator('#' + kind + '-overlay')).toBeHidden();
      await expect(discard).toBeHidden();
      expect(await page.evaluate(() => __gasMock.calls.filter(c => ['saveMapData', 'updatePinDetails'].includes(c.method)))).toEqual([]);
      await page.evaluate(() => { window.result = requestAppConfirmation({ message: 'Continue?', danger: true }); });
      await expect(back).toBeFocused();
      await page.keyboard.press('Shift+Tab');
      await expect(discard).toBeFocused();
      await page.keyboard.press('Enter');
      expect(await page.evaluate(() => window.result)).toBe(true);
    });
  }
}

test('a failed placement returns focus to Place for a keyboard retry', async ({ page, baseURL }) => {
  await start(page, baseURL, 'en');
  await page.locator('#pin-add-btn').press('Enter');
  await page.locator('#add-single-pin-button').press('Enter');
  await page.locator('#upload-title').fill('New');
  await page.locator('#upload-submit').press('Enter');
  const place = page.locator('#placement-confirm');
  await expect(place).toBeFocused();
  await page.evaluate(() => __gasMock.enqueue('saveMapData', { failure: 'lost' }));
  await page.keyboard.press('Enter');
  await expect(page.locator('#app-notification-close')).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(place).toBeFocused();
  expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'saveMapData').length)).toBe(1);
});
