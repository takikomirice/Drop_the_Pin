const { test, expect } = require('@playwright/test');

test.use({ locale: 'ja-JP' });
test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});

for (const url of ['/map-edit', '/map-edit?viewer']) {
  test(url + ' switches in place, persists only the code and works without a pack', async ({ page }) => {
    await page.goto(url);
    await page.evaluate(() => {
      __productionEdit.renderAccessMode();
      __productionEdit.map.setView([35, 139], 14);
      window.changes = [];
      document.addEventListener('dtp:languagechange', () => changes.push(document.documentElement.lang));
      DtpI18n.setLanguage('en');
    });
    const select = page.locator('#language-picker');
    await expect(select).toHaveAccessibleName(/English.*日本語/);
    await expect(select).toHaveAttribute('value', 'en');
    await expect(page.locator('#glass-controls select')).toHaveCount(0);
    await select.click();
    await expect(select).toBeFocused();
    await expect(page.locator('#help-open-btn')).toContainText('使い方');
    await page.evaluate(() => DtpI18n.setLanguage('ja'));
    expect(await page.evaluate(() => [changes, __productionEdit.map.getZoom(), localStorage.getItem('dtp.language'), __gasMock.calls])).toEqual([['ja'], 14, 'ja', []]);
    await page.reload();
    await expect(select).toHaveAttribute('value', 'ja');
    await page.goto(url + (url.includes('?') ? '&' : '?') + 'pack=none');
    await expect(select).toBeHidden();
    await expect(page.locator('#help-open-btn')).toContainText('Help');
  });
}

test('language stays usable on narrow screens when storage is blocked', async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 720 });
  await page.addInitScript(() => Object.defineProperty(window, 'localStorage', { get() { throw Error(); } }));
  await page.goto('/map-edit');
  await page.evaluate(() => __productionEdit.renderAccessMode());
  await page.locator('#language-picker').click();
  await expect(page.locator('html')).toHaveAttribute('lang', 'ja');
  expect(await page.locator('#topbar').evaluate(el => el.scrollWidth <= el.clientWidth)).toBe(true);
});

test('preview and draft keep their state and user text through a round trip', async ({ page }) => {
  await page.goto('/map-edit');
  await page.evaluate(() => {
    __productionEdit.renderAccessMode();
    __productionEdit.map.setView([35, 139], 14);
  });
  await page.locator('#edit-toggle').click();
  const picker = page.locator('#language-picker');
  await expect(page.locator('#edit-toggle')).toHaveText('Back to editing');
  await picker.click();
  await expect(page.locator('#edit-toggle')).toHaveText('編集に戻る');
  await picker.click();
  await expect(page.locator('body')).toHaveClass(/preview-mode/);
  await page.locator('#edit-toggle').click();
  await page.evaluate(() => {
    __gasMock.enqueue('getRootFolderContents', { response: { folders: [] } });
    __gasMock.enqueue('listInputPresets', { response: { ok: true, presets: [] } });
    openUploadModal();
  });
  await page.locator('#upload-title').fill('完了 <test>');
  await page.locator('#upload-status').selectOption('done');
  const input = page.locator('#upload-desc');
  await input.fill('保存');
  const calls = await page.evaluate(() => __gasMock.calls.length);
  for (const language of ['ja', 'en']) {
    await page.evaluate(lang => DtpI18n.setLanguage(lang), language);
    await expect(input).toBeFocused();
    await expect(input).toHaveValue('保存');
    await expect(page.locator('#upload-title')).toHaveValue('完了 <test>');
    await expect(page.locator('#upload-status')).toHaveValue('done');
    await expect(page.locator('#upload-status option:checked')).toHaveText(language === 'ja' ? '完了' : 'Done');
    expect(await page.evaluate(() => [__gasMock.calls.length, __productionEdit.map.getZoom()])).toEqual([calls, 14]);
  }
});

test('English alone keeps presets, dialogs and draft controls usable', async ({ page }) => {
  await page.goto('/production-edit?pack=none');
  const summary = await page.evaluate(() => {
    __productionEdit.renderAccessMode();
    openUploadModal();
    return getInputPresetSummary({colorMode:'set',color:'#e53935',iconMode:'set',icon:'photo',
      tagsMode:'set',tags:['赤','保留'],statusMode:'set',status:'done'});
  });
  expect(summary).toBe('Color: Red / Icon: Photo / Tags: 赤, 保留 / Status: Done');
  await expect(page.locator('#upload-overlay .language-picker, #edit-overlay .language-picker')).toHaveCount(0);
  await expect(page.locator('#upload-title')).toBeFocused();
  await page.locator('#upload-title').fill('保存');
  await page.keyboard.press('Escape');
  await expect(page.locator('#app-confirmation-title')).toHaveText('Discard your input?');
  await page.locator('#app-confirmation-cancel').click();
  await expect(page.locator('#upload-title')).toHaveValue('保存');
});

test('keeps the active import busy and restores focus after rebuilding the list', async ({ page }) => {
  await page.goto('/map-edit');
  await page.evaluate(() => {
    const api = __productionEdit;
    api.state.pins = [{id: 'pin', title: '観察', lat:35, lng:139, tags:[], links:[], icon:'default', color:'#e53935'}];
    api.renderAccessMode();
    renderSidePanel();
    api.state.csvInterchange.loading = true;
    renderCsvInterchangeBusy(true);
  });
  const row = page.locator('#side-placed .list-item[data-pin-id="pin"]');
  await row.focus();
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(row).toBeFocused();
  await expect(page.locator('#csv-import-button')).toBeDisabled();
  await expect(page.locator('#csv-import-button')).toHaveText('CSV取込準備中...');
  await page.evaluate(() => {
    __productionEdit.state.csvInterchange.loading = false;
    __productionEdit.state.geoJsonInterchange.loading = true;
    DtpI18n.setLanguage('en');
  });
  await expect(page.locator('#geojson-import-button')).toBeDisabled();
  await expect(page.locator('#geojson-import-button')).toHaveText('Preparing GeoJSON import...');
  expect(await page.evaluate(() => __gasMock.calls)).toEqual([]);
});

for (const [language, width] of [['en', 1280], ['ja', 700]]) {
  for (const kind of ['upload', 'edit']) {
    test(language + ' changes language inside the ' + kind + ' dialog and retries once', async ({ page }) => {
      const adding = kind === 'upload';
      const method = adding ? 'saveMapData' : 'updatePinDetails';
      await page.setViewportSize({ width, height: 768 });
      await page.goto('/map-edit');
      await page.evaluate(async ({ adding, method }) => {
        const api = __productionEdit;
        api.map.setView([35, 139], 14);
        const pins = adding ? [] : [{ id: 'sample', title: 'Original', tags: [], links: [],
          lat: 35, lng: 139, icon: 'default', color: '#e53935' }];
        __gasMock.enqueue('getMapData', { response: pins });
        __gasMock.enqueue('getAppSettings', { response: { ok: true } });
        __gasMock.enqueue('getRouteGroups', { response: [] });
        __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
        __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
        __gasMock.enqueue('getRootFolderContents', { response: { folders: [] } });
        __gasMock.enqueue('listInputPresets', { response: { ok: true, presets: [] } });
        __gasMock.enqueue(method, { failure: 'private stack' });
        __gasMock.enqueue(method, { response: { ok: true, id: 'sample', updatedAt: 'saved',
          permissions: { canEdit: true, canDelete: true, canDuplicate: true } } });
        await api.initializeApp();
      }, { adding, method });
      const top = page.locator('#language-picker');
      if (language === 'ja') await top.click();
      if (width < 900) await page.locator('#panel-toggle').click();
      const opener = page.locator(adding ? '#pin-add-btn' : '#side-placed .list-item');
      if (adding) {
        await opener.click();
        await page.locator('#add-single-pin-button').click();
      } else {
        await opener.click();
        await opener.click({ button: 'right' });
        await page.locator('#pin-menu-edit').click();
      }
      const dialog = page.locator('#' + kind + '-overlay');
      const picker = dialog.locator('.language-picker');
      const title = page.locator('#' + kind + '-title');
      const status = page.locator('#' + kind + '-status');
      const save = page.locator(adding ? '#upload-submit' : '#edit-save');
      await expect(title).toBeFocused();
      await expect(dialog.locator('.dtp-map-toggle, .dtp-map-retry')).toHaveCount(0);
      await expect(picker).toBeVisible();
      await expect(picker).toHaveAttribute('value', language);
      await title.fill('Draft 観察');
      if (kind === 'edit') await page.locator('#edit-details summary').press('Enter');
      await status.selectOption('done');
      if (adding) await page.locator('#upload-save-unplaced').click();
      const description = page.locator('#' + kind + '-desc');
      await description.fill('Keep this');
      const snapshot = () => page.evaluate(() => {
        const { map, state } = __productionEdit;
        return [map.getCenter(), map.getZoom(), [...state.selectedPinIds], __gasMock.calls.length];
      });
      const before = await snapshot();
      const requests = [];
      page.on('request', request => requests.push(request.url()));
      await page.evaluate(() => {
        window.changes = [];
        document.addEventListener('dtp:languagechange', () => changes.push(document.documentElement.lang));
      });
      await title.click();
      if (!adding) await reverseEditorNavigation(page);
      for (const action of ['.glass-full', '.glass-theme']) {
        await page.keyboard.press('Shift+Tab');
        await expect(dialog.locator(action)).toBeFocused();
      }
      await page.keyboard.press('Shift+Tab');
      await expect(picker).toBeFocused();
      if (!adding) {
        await page.keyboard.press('Shift+Tab');
        await expect(page.locator('#edit-cancel')).toBeFocused();
        await page.keyboard.press('Tab');
        await expect(picker).toBeFocused();
      }
      if (adding) {
        await page.keyboard.press('Shift+Tab');
        const preview = page.locator(adding ? '#upload-preview-mode' : '#edit-preview');
        await expect(preview).toBeFocused();
        await page.keyboard.press('Shift+Tab');
        await expect(page.locator(adding ? '#upload-submit' : '#edit-cancel')).toBeFocused();
        await page.keyboard.press('Tab');
        await expect(preview).toBeFocused();
        await page.keyboard.press('Tab');
        await expect(picker).toBeFocused();
      }
      const other = language === 'ja' ? 'en' : 'ja';
      for (const next of [other, language]) {
        if (next === other) await page.keyboard.press('Space');
        else await picker.click();
        await expect(picker).toBeFocused();
        await expect(picker).toHaveAttribute('value', next);
        await expect(top).toHaveAttribute('value', next);
        expect(await top.evaluate(el => !!el.closest('[inert]'))).toBe(true);
        await expect(title).toHaveValue('Draft 観察');
        await expect(description).toHaveValue('Keep this');
        await expect(status).toHaveValue('done');
        await expect(status.locator('option:checked')).toHaveText(next === 'ja' ? '完了' : 'Done');
        if (adding) await expect(page.locator('#upload-save-unplaced')).toHaveAttribute('aria-pressed', 'true');
        const heading = await dialog.locator('.sheet-title').boundingBox();
        const box = await picker.boundingBox();
        expect(heading.x + heading.width).toBeLessThanOrEqual(box.x);
        expect(box.x + box.width).toBeLessThanOrEqual(width);
        await expect(save).toBeInViewport({ ratio: 1 });
        expect(await snapshot()).toEqual(before);
      }
      expect(requests).toEqual([]);
      expect(await page.evaluate(() => changes)).toEqual([other, language]);
      if (!adding) {
        await checkEditDisplayEscape(page, 'Draft 観察');
        await expect(description).toHaveValue('Keep this');
        await expect(status).toHaveValue('done');
        await expect(picker).toHaveAttribute('value', language);
      }
      await page.keyboard.press('Escape');
      await expect(page.locator('#app-confirmation-cancel')).toBeVisible();
      await page.keyboard.press('Escape');
      await expect(adding ? picker : title).toBeFocused();
      await save.click();
      const messages = Object.fromEntries(require('../../src/i18n/edit.' + language + '.json'));
      await expect(page.locator('#app-notification-message')).toHaveText(messages['edit.draftSaveRetry']);
      await page.keyboard.press('Escape');
      await expect(title).toHaveValue('Draft 観察');
      await expect(picker).toBeEnabled();
      await save.click();
      await expect(dialog).toBeHidden();
      await expect(opener).toBeFocused();
      const calls = await page.evaluate(method => __gasMock.calls.filter(c => c.method === method), method);
      expect(calls).toHaveLength(2);
      if (adding) {
        expect(calls[0].payload.requestId).toBeTruthy();
        expect(calls[1].payload.requestId).toBe(calls[0].payload.requestId);
      }
      expect(await page.evaluate(() => __productionEdit.state.pins.map(p => [p.title, p.description, p.status])))
        .toEqual([['Draft 観察', 'Keep this', 'done']]);
    });
  }
}

test('the selected photo survives language changes in the dialog', async ({ page }) => {
  await page.goto('/map-edit');
  await page.evaluate(() => {
    __productionEdit.renderAccessMode();
    openUploadModal();
  });
  const chooser = page.waitForEvent('filechooser');
  await page.locator('#file-drop').click();
  await (await chooser).setFiles({
    name: 'sample.png', mimeType: 'image/png',
    buffer: Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64')
  });
  const preview = page.locator('#upload-preview');
  await expect(preview).toBeVisible();
  const url = await preview.getAttribute('src');
  const picker = page.locator('#upload-overlay').locator('.language-picker');
  await expect(picker).toBeVisible();
  for (const lang of ['ja', 'en']) {
    await picker.click();
    await expect(picker).toHaveAttribute('value', lang);
    await expect(preview).toHaveAttribute('src', url);
    await expect(page.locator('#upload-title')).toHaveValue('sample');
    expect(await page.evaluate(() => __productionEdit.state.upload.uploadFile.name)).toBe('sample.png');
  }
});

test('a language-only change lets Escape return to the rebuilt pin menu button without a discard prompt', async ({ page }) => {
  await page.goto('/map-edit');
  await page.evaluate(() => {
    const api = __productionEdit;
    api.state.pins = [{ id: 'sample', title: 'Original', lat: 35, lng: 139, tags: [], links: [], icon: 'default', color: '#e53935' }];
    api.renderAccessMode();
    renderSidePanel();
  });
  const menu = page.locator('#side-placed .pin-row-menu-btn');
  await menu.click();
  await page.locator('#pin-menu-edit').click();
  await expect(page.locator('#edit-title')).toBeFocused();
  await reverseEditorNavigation(page);
  for (const action of ['.glass-full', '.glass-theme']) {
    await page.keyboard.press('Shift+Tab');
    await expect(page.locator('#edit-overlay ' + action)).toBeFocused();
  }
  await page.keyboard.press('Shift+Tab');
  await page.keyboard.press('Enter');
  await expect(page.locator('html')).toHaveAttribute('lang', 'ja');
  await checkEditDisplayEscape(page, 'Original');
  await page.keyboard.press('Escape');
  await expect(page.locator('#app-confirmation-overlay')).toBeHidden();
  await expect(page.locator('#edit-overlay')).toBeHidden();
  await expect(menu).toBeFocused();
  await expect(page.locator('#language-picker')).toHaveAttribute('value', 'ja');
});

async function checkEditDisplayEscape(page, value) {
  const fold = page.locator('#edit-fold');
  const title = page.locator('#edit-title');
  await expect(page.locator('#edit-options .language-picker')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.locator('#edit-options')).toBeHidden();
  await expect(fold).toHaveAttribute('aria-expanded', 'false');
  await expect(fold).toBeFocused();
  await expect(page.locator('#app-confirmation-overlay')).toBeHidden();
  await expect(page.locator('#edit-overlay')).toBeVisible();
  await expect(title).toHaveValue(value);
  await page.keyboard.press('Space');
  await expect(fold).toHaveAttribute('aria-expanded', 'true');
  await expect(page.locator('#edit-options .language-picker')).toBeFocused();
  await title.focus();
  await expect(title).toBeFocused();
}

// The editor's separate display toolbar follows the form in DOM order.
async function reverseEditorNavigation(page) {
  for (const id of ['edit-routes', 'edit-pins', 'edit-preview', 'edit-fold']) {
    await page.keyboard.press('Shift+Tab');
    await expect(page.locator('#' + id)).toBeFocused();
  }
}

test('the language button cycles in two presses without a menu', async ({page}) => {
  await page.goto('/production-edit');
  const button = page.locator('#glass-options button.language-picker');
  await expect(button).toHaveAccessibleName(/English.*日本語/);
  await button.press('Enter');
  await expect(button).toHaveAccessibleName(/日本語.*English/);
  await button.press('Space');
  await expect(button).toHaveAttribute('value', 'en');
  await expect(button).toBeFocused();
});
