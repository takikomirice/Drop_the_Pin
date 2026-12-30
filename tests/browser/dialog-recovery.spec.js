const { test, expect } = require('@playwright/test');
const { startExample } = require('./journey-example');

const pin = { id: 'a', title: 'Harbour', lat: 35, lng: 139, tags: [], links: [], updatedAt: 'old' };
const other = { ...pin, id: 'b', title: 'Bridge', lat: 35.01 };
const calls = page => page.evaluate(() => __gasMock.calls.map(c => c.method));
const language = (page, code) => page.evaluate(code => DtpI18n.setLanguage(code), code);

async function edit(page) {
  await page.goto('/map-edit');
  await page.evaluate(pins => {
    state.pins = pins;
    renderAccessMode();
    map.setView([35, 139], 15);
    renderSidePanel(renderPins());
  }, [pin, other]);
}

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});

test.afterEach(async ({ page }) => {
  expect(await page.evaluate(() => [__runtime.pageErrors, __runtime.unhandledRejections])).toEqual([[], []]);
});

test('duplicate and draft discard show the subject, keep the draft and return to the calling control', async ({ page }) => {
  await edit(page);
  await page.evaluate(() => {
    state.pins[1].lat = 35;
    openPinEditor(state.pins[1]);
  });
  const title = page.locator('#edit-title');
  await title.fill(pin.title);
  await page.locator('#edit-save').click();
  const warning = page.locator('#dup-warning-overlay');
  await expect(warning).toContainText('Harbour');
  await expect(warning).toContainText(/1.*unchanged/);
  await expect(page.locator('#dup-cancel-btn')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.locator('#edit-save')).toBeFocused();
  await title.press('Escape');
  await expect(page.locator('#app-confirmation-message')).toContainText('Harbour');
  await language(page, 'ja');
  await expect(page.locator('#app-confirmation-message')).toContainText('1件');
  await expect(page.locator('#app-confirmation-cancel')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(title).toBeFocused();
  await expect(title).toHaveValue('Harbour');
  expect(await calls(page)).not.toContain('updatePinDetails');
});

test('cancel single deletion from the row, then focus a surviving pin after removal', async ({ page }) => {
  await page.emulateMedia({ reducedMotion: 'reduce' });
  await edit(page);
  const menu = page.locator('#side-placed [data-pin-id="a"] .pin-row-menu-btn');
  await menu.click();
  await page.locator('#pin-menu-delete').click();
  await expect(page.locator('#delete-overlay')).toContainText('Harbour');
  await expect(page.locator('#delete-overlay')).toContainText('cannot be undone');
  await expect(page.locator('#delete-cancel')).toBeFocused();
  await language(page, 'ja');
  await page.keyboard.press('Escape');
  await expect(menu).toBeFocused();
  expect(await calls(page)).not.toContain('deletePin');
  await menu.click();
  await page.locator('#pin-menu-delete').click();
  await page.evaluate(() => __gasMock.enqueue('deletePin', { response: { ok: true } }));
  await page.locator('#delete-confirm').click();
  await expect(page.locator('#side-placed [data-pin-id="b"] .list-item')).toBeFocused();
});

test('partial deletion names failures separately and retries only cleanup for the confirmed deletion', async ({ page }) => {
  await edit(page);
  await page.evaluate(() => {
    state.selectedPinIds = new Set(['a', 'b']);
    updateBulkBar();
    __gasMock.enqueue('bulkDeletePins', { response: { ok: true, failedIds: ['b'],
      cleanupRequired: true, cleanupPendingIds: ['a', 'a', 'b', 'unrelated'] } });
    __gasMock.enqueue('resumePinCleanup', { failure: 'private' });
  });
  const remove = page.locator('#bulk-delete-btn');
  await remove.click();
  await expect(page.locator('#delete-overlay')).toContainText('Bridge');
  await expect(page.locator('#delete-message')).toContainText('2');
  await page.keyboard.press('Escape');
  await expect(remove).toBeFocused();
  await remove.click();
  await page.locator('#delete-confirm').click();
  const message = page.locator('#app-notification-message');
  await expect(message).toContainText('Bridge');
  await expect(message).not.toContainText('Harbour');
  await page.keyboard.press('Escape');
  await expect(page.locator('#app-confirmation-cancel')).toBeFocused();
  await language(page, 'ja');
  await expect(page.locator('#app-confirmation-message')).toContainText('Harbour');
  await expect(page.locator('#app-confirmation-message')).not.toContainText('Bridge');
  await page.locator('#app-confirmation-confirm').click();
  await expect(message).toContainText('設定');
  await page.keyboard.press('Escape');
  expect(await page.evaluate(() => state.pins.map(p => p.id))).toEqual(['b']);
  expect(await page.evaluate(() => __gasMock.calls.filter(c => /Delete|Cleanup/.test(c.method))
    .map(c => [c.method, c.payload.ids]))).toEqual([['bulkDeletePins', ['a', 'b']], ['resumePinCleanup', ['a']]]);
  await expect(page.locator('#side-placed [data-pin-id="b"] .list-item')).toBeFocused();
});

test('notice queue retains focus through translation and rejects a competing confirmation', async ({ page }) => {
  await edit(page);
  await page.evaluate(() => {
    openPinEditor(state.pins[0]);
    document.getElementById('edit-desc').focus();
    window.answers = [];
    showAppNotification('First');
    requestAppConfirmation({ get message() { return DtpI18n.t('edit.cleanupWarning'); } })
      .then(ok => answers.push(ok));
    requestAppConfirmation('Ignored').then(ok => answers.push(ok));
    showAppNotification('Last');
  });
  await expect(page.locator('#app-notification-message')).toHaveText('First');
  await page.keyboard.press('Enter');
  await expect(page.locator('#app-confirmation-cancel')).toBeFocused();
  await language(page, 'ja');
  await expect(page.locator('#app-confirmation-message')).toContainText('未処理の記録');
  await page.keyboard.press('Enter');
  await expect(page.locator('#app-notification-message')).toHaveText('Last');
  await page.keyboard.press('Escape');
  await expect(page.locator('#edit-desc')).toBeFocused();
  expect(await page.evaluate(() => answers)).toEqual([false, false]);
  await page.evaluate(() => showTransientHint('Done'));
  await expect(page.locator('#hint-bar')).toHaveRole('status');
  await page.keyboard.press('Tab');
  await expect(page.locator('#edit-overlay :focus')).toHaveCount(1);
  await expect(page.locator('#hint-bar')).toBeHidden();
  await expect(page.locator('#edit-overlay :focus')).toHaveCount(1);
});

test('startup retries missing settings alongside pins after an outage', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(async pin => {
    state.initializing = true;
    for (const method of ['getAppSettings', 'getMapData', 'getRouteGroups', 'getTracks']) {
      for (let i = 0; i <= GAS_RETRY_MAX; i++) __gasMock.enqueue(method, { failure: 'offline' });
    }
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    await initializeApp();
    __gasMock.enqueue('getMapData', { response: [pin] });
    __gasMock.enqueue('getAppSettings', { response: { ok: true, rootFolderId: 'folder', renameFileWithTitle: true } });
  }, pin);
  await page.keyboard.press('Escape');
  await page.locator('#startup-load-retry').click();
  await expect(page.locator('#side-placed .list-item')).toBeFocused();
  expect(await page.evaluate(() => state.appSettings)).toMatchObject({ rootFolderId: 'folder', renameFileWithTitle: true });
  await page.evaluate(() => {
    openSettingsModal();
    __gasMock.enqueue('updateAppSettings', { response: { ok: true, renameFileWithTitle: true } });
  });
  await expect(page.locator('#rename-sync-toggle')).toHaveAttribute('aria-pressed', 'true');
  await page.locator('#settings-save').click();
  expect(await page.evaluate(() => __gasMock.calls.find(c => c.method === 'updateAppSettings').payload.renameFileWithTitle)).toBe(true);
});

test('settings cannot save defaults before or during an independent retry', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(async () => {
    state.initializing = true;
    __gasMock.enqueue('getAppSettings', { response: { ok: false } });
    __gasMock.enqueue('getMapData', { response: [] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    await initializeApp();
    openSettingsModal();
    __gasMock.enqueue('getAppSettings', { defer: 'settings' });
  });
  const save = page.locator('#settings-save');
  await expect(save).toBeDisabled();
  const retry = page.locator('#settings-load-retry');
  await retry.click();
  await retry.dispatchEvent('click');
  await expect(page.locator('#settings-loading')).toBeVisible();
  await page.keyboard.press('Escape');
  await page.evaluate(() => openSettingsModal());
  await expect(retry).toBeDisabled();
  await expect(save).toBeDisabled();
  await expect(page.locator('#rename-sync-toggle')).toBeDisabled();
  await page.evaluate(() => saveAppSettings());
  expect(await calls(page)).not.toContain('updateAppSettings');
  expect((await calls(page)).filter(m => m === 'getAppSettings')).toHaveLength(2);
  expect(await page.evaluate(() => canEdit())).toBe(false);
  await page.evaluate(() => __gasMock.resolve('settings', { ok: true, renameFileWithTitle: true,
    permissions: { canCreatePin: true, canManageMap: true, canChangeSettings: true } }));
  await expect(save).toBeVisible();
  await expect(save).toBeEnabled();
  await expect(page.locator('#rename-sync-toggle')).toHaveAttribute('aria-pressed', 'true');
});

test('startup retries just pins, disallows duplicate reads and restores the list', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(async () => {
    state.initializing = true;
    __gasMock.enqueue('getAppSettings', { response: { ok: true } });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    for (let i = 0; i <= GAS_RETRY_MAX; i++) __gasMock.enqueue('getMapData', { failure: 'offline' });
    __gasMock.enqueue('getMapData', { defer: 'pins' });
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    await initializeApp();
  });
  await language(page, 'ja');
  await expect(page.locator('#app-notification-message')).toContainText('ピン');
  await page.keyboard.press('Escape');
  const retry = page.locator('#startup-load-retry');
  await expect(retry).toBeFocused();
  const reads = (await calls(page)).filter(m => m === 'getMapData').length;
  await page.evaluate(() => { state.positionSavesPending = 1; });
  await retry.click();
  expect((await calls(page)).filter(m => m === 'getMapData')).toHaveLength(reads);
  await page.evaluate(() => { state.positionSavesPending = 0; });
  await retry.click();
  await retry.dispatchEvent('click');
  await page.evaluate(pin => __gasMock.resolve('pins', [pin]), pin);
  await expect(page.locator('#startup-load-status')).toBeHidden();
  await expect(page.locator('#side-placed .list-item')).toBeFocused();
  expect((await calls(page)).filter(m => m === 'getMapData')).toHaveLength(reads + 1);
  expect((await calls(page)).filter(m => m.startsWith('get') && m !== 'getMapData').sort())
    .toEqual(['getAppSettings', 'getRouteGroups', 'getTracks']);
});

test('retry restores the original filtered list without exposing unrelated pins', async ({ page }) => {
  await page.goto('/production-edit?view=share&tags=walk');
  await page.evaluate(pins => {
    state.viewLoadError = 'pins';
    enterShareMode(parseShareParams());
    renderMobileSheetState();
    __gasMock.enqueue('getMapData', { response: pins });
  }, [{ ...pin, tags: ['walk'] }, other]);
  await page.locator('#startup-load-retry').click();
  await expect(page.locator('#side-placed .list-item')).toHaveCount(1);
  await expect(page.locator('#side-placed')).toContainText('Harbour');
  await expect(page.locator('#share-empty-msg')).toBeHidden();
  expect(await page.evaluate(() => [getBasePins().map(p => p.id), canEdit()])).toEqual([['a'], false]);
});

test('shared temporary failure allows retry, a revoked link clears access and has no retry', async ({ page }) => {
  await page.goto('/map-shared');
  await page.evaluate(async () => {
    __gasMock.enqueue('getSharedViewData', { failure: 'offline' });
    __gasMock.enqueue('getSharedViewData', { response: { ok: false, error: 'revoked_share_link' } });
    await initializeSharedView();
  });
  await page.locator('#shared-status-note button').click();
  await expect(page.locator('#shared-status-note button')).toHaveCount(0);
  await expect(page.locator('#shared-list .list-item')).toHaveCount(0);
  expect(await calls(page)).toEqual(['getSharedViewData', 'getSharedViewData']);
});

for (const conflict of [false, true]) test('compare latest pin while retaining draft after ' +
    (conflict ? 'conflict' : 'lost reply'), async ({ page }) => {
  await edit(page);
  await page.evaluate(({ pin, conflict }) => {
    openPinEditor(state.pins[0]);
    __gasMock.enqueue('updatePinDetails', conflict
      ? { response: { ok: false, errorCode: 'PIN_UPDATE_CONFLICT' } } : { failure: 'private' });
    __gasMock.enqueue('getMapData', { response: [{ ...pin, description: 'Latest note', updatedAt: 'new' }] });
  }, { pin, conflict });
  await page.locator('#edit-desc').fill('My note');
  await page.locator('#edit-save').click();
  await expect(page.locator('#app-notification-message')).toContainText(conflict ? 'elsewhere' : 'save result');
  await expect(page.locator('#app-notification-close')).toBeFocused();
  await page.locator('#app-notification-compare').click();
  await expect(page.locator('#app-notification-message')).toContainText('Latest note');
  await language(page, 'ja');
  await expect(page.locator('#app-notification-message')).toContainText('My note');
  await page.keyboard.press('Escape');
  await expect(page.locator('#edit-desc')).toHaveValue('My note');
  expect(await page.evaluate(() => state.pinEditExpectedUpdatedAt)).toBe('old');
  expect((await calls(page)).filter(m => ['getMapData','updatePinDetails'].includes(m)))
    .toEqual(['updatePinDetails', 'getMapData']);
});

test('journey discard is cancellable in the common panel, including when changing selection', async ({ page, baseURL }) => {
  const h = await startExample(page, baseURL, { language: 'en' });
  await page.locator('#journey-open').click();
  const choice = page.locator('#journey-choice');
  await choice.selectOption(h.id);
  await expect(page.locator('#journey-revision')).toHaveText('v1');
  const name = page.locator('#journey-name');
  await name.fill('Local');
  await choice.selectOption('');
  const back = page.locator('#app-confirmation-cancel');
  await expect(back).toBeFocused();
  await language(page, 'ja');
  await expect(page.locator('#app-confirmation-message')).toContainText('Local');
  await page.keyboard.press('Escape');
  await expect(choice).toHaveValue(h.id);
  await expect(name).toHaveValue('Local');
  await page.locator('#journey-close').click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#journey-open')).toBeFocused();
});

test('drive and device selectors retain their target and restore pin detail', async ({ page }) => {
  await edit(page);
  await page.evaluate(() => {
    __gasMock.enqueue('listDriveMediaInbox', { response: { ok: true, items: [{ id: 'f', name: 'Clip.mp3' }] } });
    openPinDetail(state.pins[0]);
  });
  await page.locator('#pin-detail-audio-add').click();
  const drive = page.locator('#pin-audio-source-drive');
  await drive.click();
  await expect(page.locator('#audio-drive-import-overlay')).toContainText('Harbour');
  await page.getByRole('radio').check();
  await language(page, 'ja');
  await expect(page.getByRole('radio')).toBeChecked();
  await page.keyboard.press('Escape');
  await expect(drive).toBeFocused();
  await expect(page.locator('#pin-audio-source-target')).toContainText('Harbour');
  await page.keyboard.press('Escape');
  await expect(page.locator('#pin-detail-audio-add')).toBeFocused();
  await page.locator('#pin-detail-photo-add').click();
  await page.keyboard.press('Escape');
  await expect(page.locator('#pin-detail-photo-add')).toBeFocused();
  expect(await calls(page)).not.toContain('saveImportAudioItem');
});

test.describe('touch', () => {
  test.use({ hasTouch: true, viewport: { width: 390, height: 700 } });
  test('tap photo, switch appearance and language, return without changing the selected pin', async ({ page }) => {
    await page.goto('/map-shared');
    await page.evaluate(async pin => {
      pin.imageUrl = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=';
      __gasMock.enqueue('getSharedViewData', { response: { ok: true, pins: [pin] } });
      await initializeSharedView();
      openSharedDetail(state.pins[0]);
    }, pin);
    const trigger = page.locator('#shared-detail-image-trigger');
    await trigger.tap();
    await page.locator('#shared-photo-viewer-in').tap();
    const theme = await page.locator('html').getAttribute('data-theme');
    await page.emulateMedia({ colorScheme: theme === 'light' ? 'dark' : 'light' });
    await expect(page.locator('html')).not.toHaveAttribute('data-theme', theme);
    await language(page, 'ja');
    await expect(page.locator('#shared-photo-viewer-scale')).toHaveText('150%');
    await page.locator('#shared-photo-viewer-close').tap();
    await expect(trigger).toBeFocused();
    await expect(page.locator('#shared-detail-title')).toHaveText(pin.title);
    expect(await calls(page)).toEqual(['getSharedViewData']);
  });
});

test('audio removal names the pin, cancels safely and never retries an unknown result', async ({ page }) => {
  await edit(page);
  await page.evaluate(() => {
    state.pins[0].hasAudio = true;
    __gasMock.enqueue('getPinAudioData', { audioSeed: 1 });
    __gasMock.enqueue('removePinAudio', { failure: 'private' });
    openPinDetail(state.pins[0]);
  });
  const button = page.locator('#pin-detail-audio-delete');
  await button.click();
  await expect(page.locator('#app-confirmation-cancel')).toBeFocused();
  await expect(page.locator('#app-confirmation-message')).toContainText('Harbour');
  await page.keyboard.press('Escape');
  await expect(button).toBeFocused();
  expect(await calls(page)).not.toContain('removePinAudio');
  await button.click();
  await page.locator('#app-confirmation-confirm').click();
  await language(page, 'ja');
  await expect(page.locator('#app-notification-message')).toContainText('再読み込み');
  await page.keyboard.press('Escape');
  await expect(button).toBeFocused();
  expect((await calls(page)).filter(m => m === 'removePinAudio')).toHaveLength(1);
  expect(await page.evaluate(() => state.pins[0].hasAudio)).toBe(true);
});

test('changed route sources need explicit consent for a journey save', async ({ page, baseURL }) => {
  const h = await startExample(page, baseURL, { language: 'en' });
  await page.evaluate(() => {
    const fetch = fetchJourney;
    fetchJourney = async id => {
      const value = await fetch(id);
      return id ? { ...value, stopsChanged: true } : value;
    };
  });
  await page.locator('#journey-open').click();
  await page.locator('#journey-choice').selectOption(h.id);
  await expect(page.locator('#journey-revision')).toHaveText('v1');
  await page.locator('#journey-name').fill('New name');
  await page.locator('#journey-save').click();
  await expect(page.locator('#app-confirmation-message')).toContainText('omitted');
  await expect(page.locator('#app-confirmation-cancel')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.locator('#journey-save')).toBeFocused();
  expect(h.read(h.id).revision).toBe(1);
  await page.locator('#journey-save').click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#journey-revision')).toHaveText('v2');
  expect(h.read(h.id).name).toBe('New name');
});

for (const method of ['saveRouteGroup','deleteRouteGroup','setRoutePins','updateRoutesOrder',
  'updateTracksOrder','deleteTrack','refresh']) {
  test(method + ' distinguishes failed updates from completed deletion and returns to the route', async ({ page }) => {
    await edit(page);
    await page.evaluate(method => {
      state.routeGroups = [{ id: 'plan', name: 'Planned walk', pinIds: ['a', 'b'] }];
      state.tracks = [{ id: 'track', sourceType: 'gpx', name: 'Recorded walk', segments: [[{ lat: 35, lng: 139 }, { lat: 35.01, lng: 139 }]] }];
      setRouteDockExpanded(true);
      renderRoutePanel();
      if (method === 'refresh') {
        state.trackLayers.track = { remove() { throw Error('private'); } };
        __gasMock.enqueue('deleteTrack', { response: { ok: true, deleted: true } });
      } else __gasMock.enqueue(method, { failure: 'private' });
      switch (method) {
        case 'saveRouteGroup': return saveRouteGroupQueued('plan', { ...state.routeGroups[0], name: 'Changed' }, state.routeGroups[0]);
        case 'deleteRouteGroup': deleteRouteGroupFromUi('plan'); break;
        case 'setRoutePins': return saveRoutePinsQueued('plan', { pinIds: ['a'] }, state.routeGroups[0]);
        case 'updateRoutesOrder': return saveRoutesOrder(['plan'], state.routeGroups.slice());
        case 'updateTracksOrder': return saveTracksOrder(['track'], state.tracks.slice());
        default: deleteTrackFromUi('track');
      }
    }, method);
    const track = ['deleteTrack', 'updateTracksOrder', 'refresh'].includes(method);
    if (method.startsWith('delete') || method === 'refresh') {
      await expect(page.locator('#app-confirmation-cancel')).toBeFocused();
      await language(page, 'ja');
      await expect(page.locator('#app-confirmation-message')).toContainText('削除');
      await language(page, 'en');
      await page.locator('#app-confirmation-confirm').click();
    }
    const note = page.locator('#app-notification-message');
    await expect(note).toContainText(method === 'refresh' ? /deleted.*display/ : /reload/i);
    await expect(note).not.toContainText('private');
    await page.keyboard.press('Escape');
    await expect(page.locator((track ? '[data-track-id="track"]' : '[data-route-id="plan"]') + ' .route-summary')).toBeFocused();
    expect((await calls(page)).filter(m => m === (method === 'refresh' ? 'deleteTrack' : method))).toHaveLength(1);
  });
}

for (const clear of [false, true]) {
  test('legacy status comparison distinguishes ' + (clear ? 'explicit clear' : 'omission'), async ({ page }) => {
    await edit(page);
    await page.evaluate(() => {
      state.pins[0].status = 'legacy';
      openPinEditor(state.pins[0]);
      __gasMock.enqueue('updatePinDetails', { response: { ok: false, errorCode: 'PIN_UPDATE_CONFLICT' } });
      __gasMock.enqueue('getMapData', { response: [{ ...state.pins[0], updatedAt: 'new' }] });
    });
    if (clear) {
      await page.locator('#edit-details summary').click();
      await page.locator('#edit-status').selectOption('');
    }
    await page.locator('#edit-desc').fill('My note');
    await page.locator('#edit-save').click();
    await page.locator('#app-notification-compare').click();
    const message = page.locator('#app-notification-message');
    await expect(message).toContainText('My note');
    expect(await page.evaluate(() => 'status' in __gasMock.calls.find(c => c.method === 'updatePinDetails').payload)).toBe(clear);
    if (clear) await expect(message).toContainText('Status · —');
    else await expect(message).not.toContainText('Status ·');
  });
}

for (const code of ['lost', 'TRACK_METADATA_UPDATE_FAILED', 'TRACK_STORAGE_BUSY', 'incomplete success']) {
  test('track settings retry only after confirmed non-write: ' + code, async ({ page }) => {
    await edit(page);
    await page.evaluate(code => {
      state.tracks = [{ id: 'track', sourceType: 'gpx', name: 'Walk', segments: [] }];
      setRouteDockExpanded(true);
      renderRoutePanel();
      openTrackDisplaySettingsEditor('track');
      const response = code === 'incomplete success' ? { ok: true } : { ok: false, errorCode: code, retryable: true };
      __gasMock.enqueue('updateTrackDisplaySettings', code === 'lost' ? { failure: 'lost' } : { response });
      __gasMock.enqueue('updateTrackDisplaySettings', { failure: 'lost' });
    }, code);
    const name = page.locator('#track-import-preview-name');
    await name.fill('Mine');
    await page.locator('#track-import-preview-save').click();
    const retry = page.locator('#track-import-preview-retry');
    const error = page.locator('#track-import-preview-error');
    await expect(error).toBeVisible();
    if (code === 'TRACK_STORAGE_BUSY') await retry.click();
    await expect(retry).toBeHidden();
    await expect(error).toContainText(/reload/i);
    await expect(name).toHaveValue('Mine');
    await page.evaluate(() => Promise.all([retryTrackDisplaySettings(), saveTrackDisplaySettings(), submitTrackDisplaySettings()]));
    await page.locator('#track-import-preview-discard').click();
    expect(await page.evaluate(() => openTrackDisplaySettingsEditor('track'))).toBe(false);
    expect((await calls(page)).filter(m => m === 'updateTrackDisplaySettings')).toHaveLength(code === 'TRACK_STORAGE_BUSY' ? 2 : 1);
  });
}

test('track settings keep the submitted draft and localize the non-retryable error in place', async ({ page }) => {
  await edit(page);
  await page.evaluate(() => {
    state.tracks = [{ id: 'track', sourceType: 'gpx', name: 'Recorded walk', segments: [] }];
    setRouteDockExpanded(true);
    renderRoutePanel();
    openTrackDisplaySettingsEditor('track');
    __gasMock.enqueue('updateTrackDisplaySettings', {
      response: { ok: false, errorCode: 'TRACK_STORAGE_CORRUPTED', retryable: false }
    });
  });
  const name = page.locator('#track-import-preview-name');
  await name.fill('Walk draft');
  await page.locator('#track-import-preview-save').click();
  const error = page.locator('#track-import-preview-error');
  await expect(error).toContainText('administrator');
  await language(page, 'ja');
  await expect(error).toContainText('管理者');
  await expect(name).toHaveValue('Walk draft');
  await expect(page.locator('#track-import-preview-retry')).toBeHidden();
  await page.locator('#track-import-preview-discard').click();
  await expect(page.locator('#track-import-preview-overlay')).not.toHaveClass(/open/);
  expect((await calls(page)).filter(m => m === 'updateTrackDisplaySettings')).toHaveLength(1);
});

test('preset deletion returns to the same action on cancel and the next preset on success', async ({ page }) => {
  await edit(page);
  await page.evaluate(() => {
    const presets = ['Visit', 'Review'].map(name => ({ presetId: name, name, enabled: true, tagsMode: 'clear' }));
    __gasMock.enqueue('listInputPresets', { response: { ok: true, presets } });
    __gasMock.enqueue('deleteInputPreset', { response: { ok: true, presets: presets.slice(1) } });
    return openInputPresetManager();
  });
  const remove = page.locator('[data-preset-id="Visit"] .danger-btn');
  await remove.click();
  await expect(page.locator('#app-confirmation-cancel')).toBeFocused();
  await language(page, 'ja');
  await expect(page.locator('#app-confirmation-message')).toContainText('Visit');
  await page.keyboard.press('Escape');
  await expect(remove).toBeFocused();
  expect(await calls(page)).not.toContain('deleteInputPreset');
  await remove.click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(remove).toHaveCount(0);
  await expect(page.locator('[data-preset-id="Review"] button:focus')).toHaveCount(1);
  expect((await calls(page)).filter(m => m === 'deleteInputPreset')).toHaveLength(1);
});
