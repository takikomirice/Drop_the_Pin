const { test, expect } = require('@playwright/test');

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=';
const pin = { id: 'photo', title: 'Park', lat: 35, lng: 139, tags: [], links: [],
  imageUrl: 'data:image/png;base64,' + png, fileId: 'test-photo' };

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});

for (const edit of [false, true]) {
  test('zoom, pan, fit and return to ' + (edit ? 'edited draft' : 'pin detail'), async ({ page }) => {
    await page.goto('/production-edit');
    await page.evaluate(({ pin, png, edit }) => {
      state.pins = [pin];
      __gasMock.enqueue('getPinPhotoData', { response: {
        ok: true, mimeType: 'image/png', byteLength: atob(png).length, base64: png
      } });
      if (edit) openPinEditor(pin);
      else openPinDetail(pin);
    }, { pin, png, edit });
    const trigger = page.locator(edit ? '#edit-photo' : '#pin-detail-image-trigger');
    if (edit) await page.locator('#edit-title').fill('Unsaved');
    await trigger.click();
    const image = page.locator('#photo-viewer-image');
    const scale = page.locator('#photo-viewer-scale');
    await expect(scale).toHaveText('100%');
    await page.getByRole('button', { name: 'Zoom in', exact: true }).click();
    await expect(scale).toHaveText('150%');
    const before = await image.boundingBox();
    await page.mouse.move(before.x + before.width / 2, before.y + before.height / 2);
    await page.mouse.down();
    await page.mouse.move(before.x + before.width / 2, before.y + before.height / 2 + 45);
    await page.mouse.up();
    expect((await image.boundingBox()).y - before.y).toBeCloseTo(45);
    await page.keyboard.press('ArrowUp');
    expect((await image.boundingBox()).y).toBeLessThan(before.y + 45);
    await page.evaluate(() => DtpI18n.setLanguage('ja'));
    await page.locator('#photo-viewer-fit').click();
    await expect(scale).toHaveText('100%');
    await page.keyboard.press('Escape');
    await expect(trigger).toBeFocused();
    if (edit) await expect(page.locator('#edit-title')).toHaveValue('Unsaved');
    await expect(image).not.toHaveAttribute('src', /.+/);
  });
}

test('failed image retries the same source and resets zoom on reopen', async ({ page }) => {
  await page.goto('/production-edit');
  let reads = 0;
  await page.route('**/photo.png', route => ++reads <= 2 ? route.abort() :
    route.fulfill({ contentType: 'image/png', body: Buffer.from(png, 'base64') }));
  await page.evaluate(() => {
    openUploadModal();
    const trigger = document.getElementById('upload-preview-trigger');
    updatePhotoViewerTrigger(trigger, trigger.querySelector('img'), { title: 'Image', sourceUrl: '/photo.png' });
  });
  const trigger = page.locator('#upload-preview-trigger');
  await expect.poll(() => reads).toBe(1);
  await trigger.click();
  await expect(page.locator('#photo-viewer-status')).not.toBeEmpty();
  const retry = page.locator('#photo-viewer-retry');
  await expect(retry).toBeVisible();
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(page.locator('#photo-viewer-status')).toHaveText('写真を表示できませんでした');
  await expect(retry).toHaveText('写真を再読み込み');
  await retry.click();
  await expect(retry).toBeHidden();
  await expect(page.locator('#photo-viewer-status')).toBeEmpty();
  await page.keyboard.press('=');
  await expect(page.locator('#photo-viewer-scale')).toHaveText('150%');
  await page.locator('#photo-viewer-close').click();
  await trigger.click();
  await expect(page.locator('#photo-viewer-scale')).toHaveText('100%');
});

test('read-only map uses the supplied image without an editor photo request', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 700 });
  await page.goto('/map-edit?viewer');
  await page.evaluate(pin => {
    state.pins = [pin];
    __productionEdit.map.setView([35, 139], 15);
    __productionEdit.renderPins();
  }, pin);
  await page.locator('.leaflet-marker-icon').first().click();
  const trigger = page.locator('.dtp-pin-photo');
  await trigger.click();
  await expect(page.locator('#photo-viewer-image')).toHaveAttribute('src', pin.imageUrl);
  await expect(page.locator('#photo-viewer-fit')).toBeInViewport({ ratio: 1 });
  await page.keyboard.press('=');
  await page.locator('#photo-viewer-out').click();
  await expect(page.locator('#photo-viewer-scale')).toHaveText('100%');
  await page.keyboard.press('=');
  await expect(page.locator('#photo-viewer-scale')).toHaveText('150%');
  await page.keyboard.press('Escape');
  await expect(trigger).toBeFocused();
  expect(await page.evaluate(() => __gasMock.calls.some(call => call.method === 'getPinPhotoData'))).toBe(false);
});

test('numeric shared photo IDs match only the loaded pin and URL until revocation', async ({ page }) => {
  await page.goto('/map-shared');
  await page.evaluate(async pin => {
    __gasMock.enqueue('getSharedViewData', { response: { ok: true, pins: [pin] } });
    await initializeSharedView();
    openSharedDetail(state.pins[0]);
  }, { ...pin, id: 123 });
  await page.locator('#shared-detail-image-trigger').click();
  const viewer = page.locator('#shared-photo-viewer-overlay');
  await expect(viewer).toBeVisible();
  expect(await page.evaluate(() => {
    const url = state.pins[0].imageUrl;
    return [sharedPhotoAllowed(state, '0123', url), sharedPhotoAllowed(state, '123', '/other.png'),
      sharedPhotoAllowed({ ...state, status: 'loading' }, '123', url)];
  })).toEqual([false, false, false]);
  await page.evaluate(async () => {
    __gasMock.enqueue('getSharedViewData', { response: { ok: false, error: 'revoked_share_link' } });
    await initializeSharedView();
  });
  await expect(viewer).toBeHidden();
  await expect(page.locator('#shared-photo-viewer-image')).not.toHaveAttribute('src', /.+/);
  expect(await page.evaluate(() => state.pins)).toEqual([]);
});

test('shared detail and retry require the current shared pin and its photo (N3 binding)', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 700 });
  await page.goto('/map-shared');
  await page.evaluate(async pin => {
    __gasMock.enqueue('getSharedViewData', { response: { ok: true, pins: [pin] } });
    await __productionShared.initializeSharedView();
    openSharedDetail(state.pins[0]);
  }, pin);
  const trigger = page.locator('#shared-detail-image-trigger');
  await trigger.click();
  await expect(page.locator('#shared-photo-viewer-scale')).toHaveText('100%');
  await page.locator('#shared-photo-viewer-in').click();
  await expect(page.locator('#shared-photo-viewer-scale')).toHaveText('150%');
  await page.keyboard.press('Escape');
  await expect(trigger).toBeFocused();
  expect(await page.evaluate(() => openSharedPhotoViewer('/not-shared.png', 'Other',
    document.getElementById('shared-detail-image-trigger')))).toBe(false);
  await expect(page.locator('#shared-photo-viewer-image')).not.toHaveAttribute('src', /.+/);
  expect(await page.evaluate(() => [
    openSharedDetail({ ...state.pins[0], imageUrl: '/other.png' }),
    openSharedDetail({ ...state.pins[0], id: 'other' })
  ])).toEqual([false, false]);
  await expect(page.locator('#shared-detail-image')).toHaveAttribute('src', pin.imageUrl);
  expect(await page.evaluate(url => [
    sharedPhotoAllowed(state, 'photo', url),
    sharedPhotoAllowed(state, 'other', url),
    sharedPhotoAllowed(state, 'photo', url + 'x'),
    sharedPhotoAllowed({ ...state, token: '' }, 'photo', url),
    sharedPhotoAllowed({ ...state, status: 'error' }, 'photo', url)
  ], pin.imageUrl)).toEqual([true, false, false, false, false]);
  let reads = 0;
  await page.route('**/shared-test.png', route => { reads++; return route.abort(); });
  await page.evaluate(() => {
    state.pins[0].imageUrl = '/shared-test.png';
    openSharedDetail(state.pins[0]);
  });
  await trigger.click();
  const retry = page.locator('#shared-photo-viewer-retry');
  await expect(retry).toBeVisible();
  expect(reads).toBeGreaterThan(0);
  const before = await page.evaluate(() => {
    state.pins = [];
    return sharedPhotoViewerState.requestToken;
  });
  await retry.click();
  expect(await page.evaluate(() => sharedPhotoViewerState.requestToken)).toBe(before);
  await page.evaluate(() => clearSharedView('invalid_share_link'));
  await expect(page.locator('#shared-photo-viewer-overlay')).toBeHidden();
  await expect(page.locator('#shared-photo-viewer-image')).not.toHaveAttribute('src', /.+/);
  expect(await page.evaluate(() => __gasMock.calls.map(call => call.method))).toEqual(['getSharedViewData']);
});

test('cancel location choice returns to the audio draft and never saves', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(() => {
    audioPinImportWorkflow.start({
      sourceFileName: 'test.mp3',
      operation: { mediaKind: 'audio', operationMode: 'create-pin', sourceKind: 'local',
        selectionLimit: 1, jobId: 'job', itemId: 'item', idempotencyKey: 'job:item' },
      editorResult: { blob: new Blob(['sample'], { type: 'audio/mpeg' }) }
    });
  });
  await page.locator('#upload-title').fill('Voice note');
  await page.locator('#upload-submit').click();
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(page.locator('#location-choice-message')).toContainText('音声');
  await page.keyboard.press('Escape');
  await expect(page.locator('#upload-title')).toHaveValue('Voice note');
  await expect(page.locator('#upload-submit')).toBeFocused();
  expect(await page.evaluate(() => __gasMock.calls.some(call => call.method === 'saveImportAudioItem'))).toBe(false);
});

test('nearby names default to cancel and cannot save after edit access changes', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(pin => {
    state.pins = [pin, { ...pin, id: 'far', lat: 36 }];
    openUploadModal();
    window.proceeded = 0;
    checkDupsThenRun(' park ', 35, 139, null, () => window.proceeded++);
  }, pin);
  await expect(page.locator('#dup-warning-list .section-card')).toHaveCount(1);
  await expect(page.locator('#dup-cancel-btn')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.locator('#upload-overlay')).toBeVisible();
  await page.evaluate(() => {
    checkDupsThenRun('Park', 35, 139, null, () => window.proceeded++);
    state.narrowView = true;
    document.getElementById('dup-save-anyway').click();
  });
  expect(await page.evaluate(() => window.proceeded)).toBe(0);
});

for (const shared of [false, true]) {
  test('late load preserves zoom and pan within one ' + (shared ? 'shared' : 'edit') + ' photo request', async ({ page }) => {
    await page.goto(shared ? '/map-shared' : '/production-edit');
    await page.evaluate(async ({ shared, pin }) => {
      if (shared) {
        __gasMock.enqueue('getSharedViewData', { response: { ok: true, pins: [pin] } });
        await __productionShared.initializeSharedView();
        openSharedDetail(state.pins[0]);
      } else {
        openUploadModal();
        const trigger = document.getElementById('upload-preview-trigger');
        updatePhotoViewerTrigger(trigger, trigger.querySelector('img'), { title: pin.title, sourceUrl: pin.imageUrl });
      }
    }, { shared, pin });
    const trigger = page.locator(shared ? '#shared-detail-image-trigger' : '#upload-preview-trigger');
    const prefix = shared ? '#shared-photo-viewer-' : '#photo-viewer-';
    const image = page.locator(prefix + 'image');
    const scale = page.locator(prefix + 'scale');
    await trigger.click();
    await expect(scale).toBeVisible();
    await page.keyboard.press('=');
    await page.keyboard.press('ArrowDown');
    const transform = await image.evaluate(el => el.style.transform);
    expect(transform).toContain('48px');
    // Deliver the pending load after the cached image is already interactive.
    await image.dispatchEvent('load');
    await expect(scale).toHaveText('150%', { timeout: 500 });
    expect(await image.evaluate(el => el.style.transform)).toBe(transform);
    await page.keyboard.press('Escape');
    await trigger.click();
    await expect(scale).toBeVisible();
    await expect(scale).toHaveText('100%');
    expect(await image.evaluate(el => el.style.transform)).toBe('');
    if (!shared) {
      await page.keyboard.press('=');
      await trigger.evaluate((el, url) => openPhotoViewer(url, 'Second', el), pin.imageUrl + '#second');
      await expect(image).toHaveAttribute('src', pin.imageUrl + '#second');
      await expect(scale).toBeVisible();
      await expect(scale).toHaveText('100%');
    }
  });
}
