const { test, expect } = require('@playwright/test');

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
  await page.addInitScript(() => { window.__rawPermissions = true; });
});

async function openMap(page, width = 1440, language = 'ja', role = 'student') {
  await page.setViewportSize({ width, height: width === 320 ? 568 : 844 });
  await page.goto('/map-edit');
  await page.evaluate(async ({ language, role }) => {
    DtpI18n.setLanguage(language);
    const api = __productionEdit;
    api.state.narrowView = innerWidth <= 640;
    document.body.classList.toggle('narrow-view', api.state.narrowView);
    const manager = role !== 'student';
    const ids = ['mine', 'other', 'unknown'];
    const pins = ids.map((id, i) => ({
      id, title: id, lat: 35 + i * .05, lng: 139, status: 'in_progress', tags: [], links: [],
      updatedAt: 'v1', icon: 'default', color: '#22643d',
      permissions: id === 'unknown' ? undefined : { canEdit: manager || id === 'mine' }
    }));
    __gasMock.clear();
    pins.push({ id: 'unplaced', title: 'Unplaced', lat: null, lng: null, permissions: { canEdit: false } });
    __gasMock.enqueue('getAppSettings', { response: { ok: true, permissions: {
      canCreatePin: true, canManageMembers: role === 'admin', canManageMap: manager, canChangeSettings: role === 'legacy'
    } } });
    __gasMock.enqueue('getMapData', { response: pins });
    __gasMock.enqueue('getRouteGroups', { response: [
      { id: 'r', name: 'Atlas', color: '#287A4B', pinIds: ids, visible: true, showNumbers: true, showLine: true }
    ] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    await api.initializeApp();
  }, { language, role });
}

async function selectPin(page, id) {
  await page.evaluate(id => __productionEdit.focusPin(getPinById(id)), id);
  await expect(page.locator('.dtp-pin-title')).toHaveText(id);
}

for (const role of ['student', 'admin']) {
  test(role + ' sees edit and management status only for authorized pins', async ({ page }) => {
    await openMap(page, 1440, 'en', role);
    for (const id of ['other', 'unknown', 'mine']) {
      const editable = id === 'mine' || (role === 'admin' && id === 'other');
      await selectPin(page, id);
      await expect(page.locator('.dtp-pin-edit')).toHaveCount(editable ? 1 : 0);
      await page.locator('.dtp-info-toggle').click();
      expect((await page.locator('.dtp-pin-info').innerText()).includes('In progress')).toBe(editable);
      await page.locator('.dtp-pin-more').click();
      await expect(page.locator('#pin-detail-overlay')).toBeVisible();
      expect(await page.locator('#pin-detail-status').isVisible()).toBe(editable);
      await page.keyboard.press('Escape');
    }
  });

  test(role + ' route action follows permissions across languages', async ({ page }) => {
    await openMap(page, 1440, 'ja', role);
    await selectPin(page, 'mine');
    await page.locator('.dtp-pin-edit').click();
    const action = page.locator('#edit-routes');
    await expect(action).toHaveText(role === 'admin' ? 'ルート編集' : 'ルート一覧');
    await page.locator('#edit-overlay .language-picker').click();
    await expect(action).toHaveText(role === 'admin' ? 'Edit routes' : 'Route list');
    await action.press('Enter');
    if (role === 'admin') await expect(page.locator('#route-edit-overlay')).toBeVisible();
    else {
      await expect(page.locator('#route-list')).toBeFocused();
      await expect(page.locator('#route-edit-overlay')).toBeHidden();
    }
  });
}

test('read-only rows open details without a menu, editable rows name their menu', async ({ page }) => {
  await openMap(page);
  const row = id => page.locator('#side-placed .pin-list-row[data-pin-id="' + id + '"]');
  await expect(row('mine').locator('.pin-row-menu-btn')).toHaveAccessibleDescription('mine');
  for (const id of ['other', 'unknown']) {
    await expect(row(id).locator('.pin-row-menu-btn')).toHaveCount(0);
    const item = row(id).locator('.list-item');
    await item.dispatchEvent('contextmenu');
    await expect(page.locator('#pin-menu-overlay')).toBeHidden();
    await item.press('Enter');
    await expect(page.locator('.dtp-pin-title')).toHaveText(id);
    await page.locator('.dtp-stop-close').click();
  }
  await page.locator('#pin-tab-unplaced').click();
  await expect(page.locator('#side-unplaced .pin-row-menu-btn')).toHaveCount(0);
  await page.locator('#side-unplaced .list-item').press('Enter');
  await expect(page.locator('#pin-detail-overlay')).toBeVisible();
});

for (const width of [320, 390, 1440]) for (const role of ['student', 'legacy']) {
  test(role + ' selection shows only a real address warning at ' + width, async ({ page }) => {
    await openMap(page, width, 'ja', role);
    if (width === 1440) await page.locator('#edit-toggle').click();
    const search = page.locator('#map-search-input');
    await expect(search).toBeVisible();
    await selectPin(page, 'mine');
    await expect(search).toBeHidden();
    if (role === 'legacy') await expect(page.locator('#edit-address-warning')).toBeInViewport();
    else {
      await expect(page.locator('#map-search-bar')).toHaveJSProperty('offsetHeight', 0);
      if (width === 1440) {
        const panel = page.locator('.dtp-stop-panel');
        const playable = await panel.evaluate(el => el.classList.contains('dtp-playable'));
        await expect(panel).toHaveCSS('padding-top', playable ? '227px' : '148px');
      }
    }
    await page.locator('.dtp-stop-close').click();
    await expect(search).toBeVisible();
  });
}

// The alert passes pointer events through, so a successful click alone can miss an obscured control.
async function expectClearOfAlert(page, selectors) {
  const banner = page.locator('#member-access-error');
  await expect(banner).toBeInViewport({ ratio: 1 });
  const areas = await banner.evaluate((el, selectors) => {
    const a = el.getBoundingClientRect();
    return Object.fromEntries(selectors.map(selector => {
      const b = document.querySelector(selector).getBoundingClientRect();
      return [selector, Math.max(0, Math.min(a.right, b.right) - Math.max(a.left, b.left))
        * Math.max(0, Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top))];
    }));
  }, selectors);
  expect(areas).toEqual(Object.fromEntries(selectors.map(selector => [selector, 0])));
}

async function cycleDisplay(page, bar, language) {
  await bar.locator('.language-picker').click();
  await expect(page.locator('#member-access-error')).toContainText(language === 'ja' ? /Copy.*reload/ : /控え.*再読み込み/);
  await bar.locator('.glass-theme').click();
  await expect(page.locator('html')).toHaveAttribute('data-appearance', 'light');
  const full = bar.locator('.glass-full');
  await full.click();
  await expect(full).toHaveAttribute('aria-pressed', 'true');
  await expectClearOfAlert(page, ['.sheet-overlay.open .sheet-body', '.sheet-overlay.open .glass-form-options']);
  await full.click();
  await expect(full).toHaveAttribute('aria-pressed', 'false');
}

for (const language of ['ja', 'en']) {
  for (const width of [320, 390]) test('expiry leaves map controls usable at ' + width + ' ' + language, async ({ page }) => {
    await openMap(page, width, language);
    await page.evaluate(() => expireEditAccess());
    const alert = page.locator('#member-access-error');
    await expect(alert).toHaveRole('alert');
    await expect(alert).toContainText(language === 'ja' ? /控え.*再読み込み/ : /Copy.*reload/);
    const controls = page.locator('#glass-controls');
    await expectClearOfAlert(page, ['#glass-controls', '#map-search-bar', '.leaflet-control-zoom', '#side-panel', '.dtp-map-retry']);
    for (const selector of ['.dtp-map-toggle', '#language-picker', '.glass-theme', '.glass-full', '#glass-fold']) {
      const button = controls.locator(selector);
      await expect(button).toBeInViewport({ ratio: 1 });
      await button.click({ trial: true });
    }
    // First account for the offline retry button, then let the next background load locally.
    await expect(controls.locator('.dtp-map-retry')).toBeVisible();
    await page.route('https://**/*', route => route.fulfill({ contentType: 'image/svg+xml',
      body: '<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256"/>' }));
    await controls.locator('.dtp-map-toggle').click();
    await expect(controls.locator('.dtp-map-toggle')).toHaveAttribute('value', 'japan-terrain');
    await page.locator('#language-picker').click();
    await expect(alert).toContainText(language === 'ja' ? /Copy.*reload/ : /控え.*再読み込み/);
    await page.locator('#theme-toggle').click();
    await controls.locator('.glass-full').click();
    await page.locator('#glass-restore').click();
    await page.locator('#glass-fold').click();
    await expect(page.locator('#glass-options')).toBeHidden();
    await page.locator('#glass-fold').click();
    await expectClearOfAlert(page, ['#glass-controls', '#map-search-bar', '.leaflet-control-zoom', '#side-panel']);
    await page.locator('#map-search-toggle').click();
    await expect(page.locator('#map-search-expanded')).toBeVisible();
    await expectClearOfAlert(page, ['#map-search-bar']);
    await page.locator('#map-filter-clear-btn').click({ trial: true, timeout: 3000 });
    await page.locator('#map-search-toggle').click();
    await page.locator('#mobile-sheet-route-tab').click();
    await expect(page.locator('#mobile-sheet-route-tab')).toHaveAttribute('aria-selected', 'true');
    await expectClearOfAlert(page, ['#side-panel', '.leaflet-control-zoom', '.leaflet-control-attribution']);
  });

  for (const width of [641, 760, 761, 900, 1440]) test('expiry clears new pin controls at ' + width + ' ' + language, async ({ page }) => {
    await openMap(page, width, language);
    await page.evaluate(() => {
      __gasMock.enqueue('listInputPresets', { response: { ok: true, presets: [] } });
      openUploadModal();
    });
    const title = page.locator('#upload-title');
    await title.fill('Draft');
    const calls = await page.evaluate(() => { expireEditAccess(); return __gasMock.calls.length; });
    const overlay = page.locator('#upload-overlay');
    const clear = () => expectClearOfAlert(page, ['#upload-overlay .single-pin-header', '#upload-title-heading',
      '#upload-preview-mode', '#upload-overlay .glass-form-options', '#upload-title', '#upload-submit', '#upload-cancel']);
    await clear();
    await expect(overlay).toHaveAccessibleDescription(await page.locator('#member-access-error').innerText());
    await cycleDisplay(page, overlay, language);
    if (width === 641) {
      for (const [width, height] of [[320, 568], [390, 844]]) {
        await page.setViewportSize({ width, height });
        await expect(overlay).toBeHidden();
        await expectClearOfAlert(page, ['#glass-controls', '#map-search-bar']);
      }
      await page.setViewportSize({ width, height: 360 });
      await expect(overlay).toBeVisible();
      await overlay.locator('.language-picker').click();
    }
    await clear();
    await expect(title).toHaveJSProperty('readOnly', true);
    await title.click();
    await title.press('Control+a');
    expect(await title.evaluate(el => el.value.slice(el.selectionStart, el.selectionEnd))).toBe('Draft');
    await expect(page.locator('#upload-submit')).toBeDisabled();
    await page.locator('#upload-cancel').click();
    await expectClearOfAlert(page, ['#app-confirmation-overlay .sheet-body']);
    await page.locator('#app-confirmation-confirm').click();
    await expect(overlay).toBeHidden();
    await expectClearOfAlert(page, ['#glass-controls', '#map-search-bar', '#side-panel', '.leaflet-control-zoom']);
    expect(await page.evaluate(() => [canEdit(), __gasMock.calls.length])).toEqual([false, calls]);
  });
}

for (const width of [641, 760, 761, 900, 1440]) for (const language of ['ja', 'en']) {
  test('expiry keeps controls clear at ' + width + ' ' + language, async ({ page }) => {
    await openMap(page, width, language);
    await page.evaluate(() => {
      __productionEdit.openPinEditor(getPinById('mine'));
      __gasMock.enqueue('updatePinDetails', { failure: 'EDIT_ACCESS_DENIED' });
    });
    const title = page.locator('#edit-title');
    await title.fill('Draft');
    await page.locator('#edit-save').click();
    const banner = page.locator('#member-access-error');
    await expect(banner).toContainText(language === 'ja' ? /控え.*再読み込み/ : /Copy.*reload/);
    await expect(banner).toBeInViewport({ ratio: 1 });
    const clear = selector => page.locator(selector).evaluate(el => {
      const a = el.getBoundingClientRect();
      const b = document.querySelector('#member-access-error').getBoundingClientRect();
      return a.right <= b.left || b.right <= a.left || a.bottom <= b.top || b.bottom <= a.top;
    });
    const ok = page.locator('#app-notification-close');
    await expect(ok).toBeVisible();
    expect(await clear('#app-notification-close')).toBe(true);
    await ok.click();
    await expect(page.locator('#edit-overlay')).toHaveAccessibleDescription(await banner.innerText());
    for (const id of ['#edit-save', '#edit-cancel', '#edit-title']) expect(await clear(id)).toBe(true);
    await expect(title).toHaveValue('Draft');
    await expect(title).toBeVisible();
    await title.press('Control+a');
    expect(await title.evaluate(el => el.selectionEnd - el.selectionStart)).toBe(5);
    if (width === 641) {
      for (const narrow of [320, 390]) {
        await page.setViewportSize({ width: narrow, height: 568 });
        await expect(banner).toBeInViewport({ ratio: 1 });
        await expect(page.locator('#edit-save')).toBeHidden();
        await expect(title).toHaveValue('Draft');
      }
    }
  });
}

test('help distinguishes member access and legacy links in both languages', async ({ page }) => {
  await openMap(page);
  await page.locator('#more-menu-toggle').click();
  await page.locator('#help-open-btn').click();
  const help = page.locator('#help-overlay .help-content');
  await expect(help).toContainText(/メンバー方式.*通常URL.*本人.*閲覧.*旧方式.*EDIT_URL/s);
  await page.evaluate(() => DtpI18n.setLanguage('en'));
  await expect(help).toContainText(/member.*regular URL.*identif.*read.only.*legacy.*EDIT_URL/is);
});

for (const language of ['ja', 'en']) {
  test('expired draft remains copyable after resizing during notice ' + language, async ({ page }) => {
    await openMap(page, 641, language);
    await page.evaluate(() => {
      __productionEdit.openPinEditor(getPinById('mine'));
      __gasMock.enqueue('updatePinDetails', { failure: 'EDIT_ACCESS_DENIED' });
    });
    const fold = page.locator('#edit-fold');
    await fold.click();
    await expect(fold).toHaveAttribute('aria-expanded', 'false');
    const title = page.locator('#edit-title');
    const save = page.locator('#edit-save');
    await title.fill('Draft');
    await page.locator('#edit-desc').fill('Notes');
    await save.click();
    const ok = page.locator('#app-notification-close');
    await expect(ok).toBeVisible();
    const calls = () => page.evaluate(() => __gasMock.calls.map(c => c.method));
    const before = await calls();
    expect(before.filter(method => method === 'updatePinDetails')).toHaveLength(1);
    for (const width of [320, 390, 641]) {
      await page.setViewportSize({ width, height: width === 641 ? 844 : 568 });
      await expect.poll(() => page.evaluate(() => state.narrowView)).toBe(width <= 640);
      await expect(ok).toBeInViewport();
      await expectClearOfAlert(page, ['#app-notification-overlay .sheet-body', '#app-notification-close']);
      await expect(save).toBeDisabled();
    }
    await ok.click();
    await expect(title).toBeVisible();
    await expect(fold).toBeEnabled();
    await fold.click();
    await expect(fold).toHaveAttribute('aria-expanded', 'true');
    await expect(page.locator('#edit-options .language-picker')).toBeFocused();
    await cycleDisplay(page, page.locator('#edit-display'), language);
    await page.setViewportSize({ width: 641, height: 360 });
    await expectClearOfAlert(page, ['#edit-display', '#edit-overlay .sheet-body']);
    for (const [field, value] of [[title, 'Draft'], [page.locator('#edit-desc'), 'Notes']]) {
      await expect(field).toHaveValue(value);
      await expect(field).toHaveJSProperty('readOnly', true);
      await field.evaluate(el => el.addEventListener('copy', event => {
        event.preventDefault();
        el.dataset.copied = el.value.slice(el.selectionStart, el.selectionEnd);
      }, { once: true }));
      await field.press('Control+a');
      await field.press('Control+c');
      await expect(field).toHaveAttribute('data-copied', value);
    }
    await save.dispatchEvent('click');
    await expect(save).toBeDisabled();
    expect(await page.evaluate(() => canEdit())).toBe(false);
    await page.locator('#edit-cancel').click();
    await page.locator('#app-confirmation-cancel').click();
    await expect(title).toHaveValue('Draft');
    await page.locator('#edit-cancel').click();
    await page.locator('#app-confirmation-confirm').click();
    await expect(page.locator('#edit-overlay')).toBeHidden();
    await expect.poll(() => page.evaluate(() => state.editDraft)).toBeNull();
    expect(await calls()).toEqual(before);
  });
}

test('pin outage keeps all management locked until a verified retry completes', async ({ page }) => {
  await page.addInitScript(() => { window.__rawPermissions = true; });
  await page.goto('/production-edit');
  await page.evaluate(async () => {
    __gasMock.enqueue('getAppSettings', { response: { ok: true, permissions: {
      canCreatePin: true, canManageMembers: true, canManageMap: true, canChangeSettings: true
    } } });
    __gasMock.enqueue('getMapData', { response: null });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    await initializeApp();
    __gasMock.enqueue('getMapData', { defer: 'retry' });
  });
  const locked = () => page.evaluate(() => [
    canEdit(), canManageMap(), canEditRouteControls(), !document.getElementById('member-open').hidden,
    __gasMock.calls.some(c => c.method === 'ensureMediaDriveStructure')
  ]);
  await page.keyboard.press('Escape');
  expect(await locked()).toEqual([false, false, false, false, false]);
  await page.locator('#startup-load-retry').click();
  expect(await locked()).toEqual([false, false, false, false, false]);
  await page.evaluate(() => __gasMock.resolve('retry', []));
  await expect(page.locator('#pin-add-btn')).toBeEnabled();
  expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'getMapData')
    .map(c => !!c.payload?.__editToken))).toEqual([true, true]);
});

test('settings retry alone offers no management and honors the returned role', async ({ page }) => {
  await page.addInitScript(() => { window.__rawPermissions = true; });
  await page.goto('/production-edit');
  await page.evaluate(async () => {
    __gasMock.enqueue('getAppSettings', { response: { ok: false } });
    __gasMock.enqueue('getMapData', { response: [] });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    await initializeApp();
    __gasMock.enqueue('getAppSettings', { response: { ok: true, permissions: { canCreatePin: true } } });
  });
  await expect(page.locator('#member-access-error')).toBeHidden();
  await expect(page.locator('#pin-add-btn')).toBeDisabled();
  await page.locator('#more-menu-toggle').click();
  await expect(page.locator('#settings-toggle')).toBeVisible();
  await page.locator('#settings-toggle').click();
  for (const id of ['settings-save', 'input-presets-manage', 'resume-pin-cleanup']) {
    await expect(page.locator('#' + id)).toBeHidden();
  }
  await page.locator('#settings-load-retry').click();
  await expect(page.locator('#settings-overlay')).toBeHidden();
  await expect(page.locator('#pin-add-btn')).toBeEnabled();
  expect(await page.evaluate(() => [canManageMap(), canChangeSettings(), ...__gasMock.calls
    .filter(c => c.method === 'getAppSettings').map(c => !!c.payload?.__editToken)]))
    .toEqual([false, false, true, true]);
});

test('late settings cannot reopen access or offer another read after pin denial', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(async () => {
    __gasMock.enqueue('getAppSettings', { defer: 'settings' });
    __gasMock.enqueue('getMapData', { failure: 'Error: EDIT_ACCESS_DENIED' });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    window.pending = initializeApp();
  });
  await expect(page.locator('#member-access-error')).toBeVisible();
  await page.evaluate(async () => {
    __gasMock.resolve('settings', { ok: true, permissions: {
      canCreatePin: true, canManageMembers: true, canManageMap: true, canChangeSettings: true
    } });
    await window.pending;
  });
  await page.keyboard.press('Escape');
  await expect(page.locator('#pin-add-btn')).toBeDisabled();
  await expect(page.locator('#startup-load-retry')).toBeHidden();
  await page.setViewportSize({ width: 390, height: 844 });
  await expect(page.locator('#mobile-sheet-retry')).toBeHidden();
  expect(await page.evaluate(() => [canEdit(), canManageMap(), state.permissions,
    __gasMock.calls.length])).toEqual([false, false, null, 4]);
});

test('expired new pin keeps selectable text without another preset or save request', async ({ page }) => {
  await openMap(page, 641);
  await page.evaluate(() => openUploadModal());
  const field = page.locator('#upload-desc');
  await field.fill('Notes');
  const count = await page.evaluate(() => {
    expireEditAccess();
    refreshUploadFormState();
    return __gasMock.calls.length;
  });
  await page.setViewportSize({ width: 320, height: 568 });
  await expect(field).toBeHidden();
  await page.setViewportSize({ width: 641, height: 844 });
  await expect(field).toBeVisible();
  await expect(field).toHaveJSProperty('readOnly', true);
  await field.press('Control+a');
  expect(await field.evaluate(el => el.value.slice(el.selectionStart, el.selectionEnd))).toBe('Notes');
  await expect(page.locator('#upload-submit')).toBeDisabled();
  await page.locator('#upload-cancel').click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#upload-overlay')).toBeHidden();
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(count);
});
