const { test, expect } = require('@playwright/test');

test.beforeEach(async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(() => {
    // The harness replaces exif-js. Keep its cached tags separate from the
    // actual JPEG bytes so the browser decoder can also be tested without EXIF.
    const tags = new WeakMap();
    EXIF.getTag = (file, key) => tags.get(file)?.[key];
    window.makePhoto = async (orientation, { raw = false, white = false, scale = 1 } = {}) => {
      const canvas = document.createElement('canvas');
      const w = canvas.width = 400 * scale;
      const h = canvas.height = 300 * scale;
      const ctx = canvas.getContext('2d');
      ['#f00', '#0f0', '#00f', '#ff0'].forEach((color, i) => {
        ctx.fillStyle = white ? '#fff' : color;
        ctx.fillRect((i % 2) * w / 2, Math.floor(i / 2) * h / 2, w / 2, h / 2);
      });
      const jpeg = await new Promise(resolve => canvas.toBlob(resolve, 'image/jpeg', 0.95));
      // APP1, little-endian TIFF, one SHORT entry (IFD0 Orientation).
      const app1 = new Uint8Array([
        0xff, 0xe1, 0, 34, 69, 120, 105, 102, 0, 0,
        73, 73, 42, 0, 8, 0, 0, 0, 1, 0,
        0x12, 1, 3, 0, 1, 0, 0, 0, orientation, 0, 0, 0, 0, 0, 0, 0
      ]);
      // Also exercise an EXIF segment after another JPEG header segment.
      const comment = new Uint8Array([0xff, 0xfe, 0, 4, 65, 66]);
      const parts = orientation && !raw
        ? [jpeg.slice(0, 2), orientation === 7 ? comment : '', app1, jpeg.slice(2)] : [jpeg];
      const file = new File(parts, 'photo-' + orientation + '.jpg', { type: 'image/jpeg' });
      tags.set(file, {
        Orientation: orientation || undefined, GPSLatitude: 35, GPSLongitude: 139,
        DateTimeOriginal: '2025:04:03 12:34:56'
      });
      return file;
    };

    window.inspectPhoto = async url => {
      const image = new Image();
      image.src = url;
      await image.decode();
      const canvas = document.createElement('canvas');
      const width = canvas.width = image.naturalWidth;
      const height = canvas.height = image.naturalHeight;
      const ctx = canvas.getContext('2d');
      ctx.drawImage(image, 0, 0);
      const { data } = ctx.getImageData(0, 0, width, height);
      let black = 0;
      for (let i = 0; i < data.length; i += 4) {
        if (Math.max(data[i], data[i + 1], data[i + 2]) < 32) black++;
      }
      function color(x, y) {
        const i = 4 * (y * width + x);
        const bits = (data[i] > 128 ? 4 : 0) + (data[i + 1] > 128 ? 2 : 0) + (data[i + 2] > 128 ? 1 : 0);
        return 'KBG?R?YW'[bits];
      }
      const corners = color(5, 5) + color(width - 6, 5) + color(5, height - 6) + color(width - 6, height - 6);
      return { width, height, corners, blackFraction: black / (width * height) };
    };
  });
});

// Top left, top right, bottom left, bottom right, independently of the decoder.
const corners = ['RGBY', 'RGBY', 'GRYB', 'YBGR', 'BYRG', 'RBGY', 'BRYG', 'YGBR', 'GYRB'];
function expected(orientation, scale = 1) {
  return {
    width: (orientation >= 5 ? 300 : 400) * scale,
    height: (orientation >= 5 ? 400 : 300) * scale,
    corners: corners[orientation], blackFraction: 0
  };
}

for (const raw of [false, true]) {
  test(raw ? 'cached EXIF with unrotated pixels' : 'native JPEG decoding, untagged and EXIF 1–8', async ({ page }) => {
    for (let orientation = 0; orientation <= 8; orientation++) {
      const result = await page.evaluate(async ({ orientation, raw }) => {
        const file = await makePhoto(orientation, { raw });
        return inspectPhoto(await resizeWithOrientation(file, 1920));
      }, { orientation, raw });
      expect.soft(result, 'Orientation ' + orientation).toEqual(expected(orientation));
    }
  });
}

test('orientation 6 keeps all white pixels and matches the native preview', async ({ page }) => {
  const result = await page.evaluate(async () => {
    const file = await makePhoto(6, { white: true });
    const preview = await inspectPhoto(URL.createObjectURL(file));
    const saved = await inspectPhoto(await resizeWithOrientation(file, 1920));
    return { preview, saved };
  });
  expect(result.preview).toEqual({ ...expected(6), corners: 'WWWW' });
  expect(result.saved).toEqual(result.preview);
});

test('decoding a broken JPEG rejects and releases its temporary URL', async ({ page }) => {
  const result = await page.evaluate(async () => {
    const file = new File([new Uint8Array([0xff, 0xd8, 0xff, 0xe1, 0xff, 0xff])], 'broken.jpg');
    EXIF.getTag = () => 6;
    const created = URL.createObjectURL.bind(URL);
    const revoked = URL.revokeObjectURL.bind(URL);
    const active = new Set();
    URL.createObjectURL = blob => {
      const url = created(blob);
      active.add(url);
      return url;
    };
    URL.revokeObjectURL = url => {
      active.delete(url);
      revoked(url);
    };
    const rejected = await resizeWithOrientation(file, 1920).then(() => false, () => true);
    return { rejected, active: active.size };
  });
  expect(result).toEqual({ rejected: true, active: 0 });
});

test('short photo import keeps the list, editor and matching pane readable', async ({ page }) => {
  await page.setViewportSize({ width: 1024, height: 480 });
  await page.evaluate(async () => {
    const defaults = { targetFolderId: 'test-folder', tags: [], color: '#e53935', icon: 'default', status: '' };
    await startPhotoImportFromFiles([await makePhoto(6), await makePhoto(2)], defaults);
  });
  const panes = page.locator('.import-preview-layout > :visible');
  await expect(panes).toHaveCount(3);
  const heights = await panes.evaluateAll(nodes => nodes.map(el => el.clientHeight));
  expect(Math.min(...heights)).toBeGreaterThan(120);
  await page.locator('#import-preview-list button').nth(1).click();
  await page.locator('#import-preview-edit-title').fill('Second');
  await page.locator('#import-preview-image-trigger').click();
  await page.keyboard.press('Escape');
  await expect(page.locator('#import-preview-edit-title')).toHaveValue('Second');
});

for (const entry of ['single', 'multiple', 'attach']) {
  test(entry + ' photo returns from zoom without losing selection or metadata', async ({ page }) => {
    await page.evaluate(async entry => {
      const first = await makePhoto(6);
      const defaults = { targetFolderId: 'test-folder', tags: [], color: '#e53935', icon: 'default', status: '' };
      if (entry === 'single') {
        openUploadModal();
        await handleUploadPhotoSelected({ target: { files: [first] } });
      } else if (entry === 'multiple') {
        await startPhotoImportFromFiles([first, await makePhoto(2)], defaults);
      } else {
        const pin = { ...defaults, id: 'target', title: 'Existing', hasAudio: true };
        state.pins = [pin];
        openPinPhotoSource(pin);
        await startPinPhotoAttachFromFiles([first], defaults);
      }
    }, entry);
    const title = page.locator(entry === 'single' ? '#upload-title' : '#import-preview-edit-title');
    if (entry === 'multiple') {
      const second = page.locator('#import-preview-list button').nth(1);
      await second.click();
      await expect(second).toBeFocused();
    }
    if (entry === 'attach') await expect(title).toBeDisabled();
    else await title.fill('Local changes');
    const value = await title.inputValue();
    const trigger = page.locator(entry === 'single' ? '#upload-preview-trigger' : '#import-preview-image-trigger');
    await trigger.click();
    await expect(page.locator('#photo-viewer-scale')).toHaveText('100%');
    await page.keyboard.press('=');
    await page.evaluate(() => DtpI18n.setLanguage('ja'));
    await expect(page.locator('#photo-viewer-scale')).toHaveText('150%');
    await page.keyboard.press('Escape');
    await expect(trigger).toBeFocused();
    await expect(title).toHaveValue(value);
    if (entry === 'attach') {
      expect(await page.evaluate(() => state.pins[0].hasAudio)).toBe(true);
      await page.evaluate(() => __gasMock.enqueue('getPinAudioData', { audioSeed: 1 }));
      await page.keyboard.press('Escape');
      await expect(page.locator('#pin-detail-title')).toHaveText('Existing');
      await expect(page.locator('#pin-detail-photo-add')).toBeFocused();
      expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'saveImportPhotoItem'))).toHaveLength(0);
    }
    if (entry === 'multiple') {
      await page.locator('#import-preview-delete').click();
      await expect(page.locator('#import-preview-list button')).toHaveCount(1);
      await expect(title).not.toHaveValue(value);
    }
  });

  test(entry + ' saves oriented JPEGs with original GPS and time', async ({ page }) => {
    const saved = await page.evaluate(async entry => {
      const first = await makePhoto(6, { scale: 5 });
      const defaults = { targetFolderId: 'test-folder', tags: [], color: '#e53935', icon: 'default', status: '' };
      const pin = { ...defaults, id: 'target', title: 'Test', updatedAt: '2025-04-01T00:00:00Z' };
      for (const id of ['target', 'other']) {
        window.__gasMock.enqueue('saveImportPhotoItem', { response: { ok: true, pin: { ...pin, id } } });
      }
      if (entry === 'single') {
        await handleUploadPhotoSelected({ target: { files: [first] } });
        await saveNewPin(getUploadDraft(), { lat: state.upload.lat, lng: state.upload.lng });
      } else if (entry === 'multiple') {
        await startPhotoImportFromFiles([first, await makePhoto(2)], defaults);
        await state.multiPhotoImport.controller.start();
      } else {
        state.pins = [pin];
        openPinPhotoSource(pin);
        await startPinPhotoAttachFromFiles([first], defaults, { sourceDriveFileIds: ['synthetic-source'] });
        await state.pinPhotoAttach.controller.start();
      }
      const calls = window.__gasMock.calls.filter(call => call.method === 'saveImportPhotoItem');
      return Promise.all(calls.map(async ({ payload }) => ({
        image: await inspectPhoto(payload.base64), filename: payload.filename,
        lat: payload.lat, lng: payload.lng, time: payload.eventAt,
        target: payload.targetPinId, source: payload.sourceDriveFileId, mode: payload.operationMode
      })));
    }, entry);
    expect(saved.map(item => item.filename).sort()).toEqual(
      entry === 'multiple' ? ['photo-2.jpg', 'photo-6.jpg'] : ['photo-6.jpg']
    );
    for (const item of saved) {
      expect(item).toMatchObject({ lat: 35, lng: 139, time: '2025-04-03T12:34' });
      expect(item.image).toEqual(item.filename === 'photo-2.jpg' ? expected(2) : expected(6, 4.8));
    }
    if (entry === 'attach') {
      expect(saved[0]).toMatchObject({ target: 'target', source: 'synthetic-source', mode: 'attach-existing-pin' });
      await page.keyboard.press('Escape');
      await expect(page.locator('#pin-detail-title')).toHaveText('Test');
      expect(await page.evaluate(() => state.shownPinId)).toBe('target');
    }
  });
}

test('partial import keeps the saved photo and retries the failed item with its original key', async ({ page }) => {
  await page.evaluate(async () => {
    const defaults = { targetFolderId: 'test-folder', tags: [], color: '#e53935', icon: 'default', status: '' };
    const pin = { ...defaults, id: 'one', title: 'Test', updatedAt: '2025-04-01T00:00:00Z' };
    __gasMock.enqueue('saveImportPhotoItem', { response: { ok: true, pin } });
    __gasMock.enqueue('saveImportPhotoItem', { response: { ok: false, errorCode: 'IMPORT_MAP_ROW_FAILED', retryable: true } });
    __gasMock.enqueue('saveImportPhotoItem', { response: { ok: true, pin: { ...pin, id: 'two' } } });
    await startPhotoImportFromFiles([await makePhoto(6), await makePhoto(2)], defaults);
    await state.multiPhotoImport.controller.start();
    DtpI18n.setLanguage('ja');
  });
  const ids = () => page.evaluate(() => state.pins.map(p => p.id).sort());
  expect(await ids()).toEqual(['one']);
  await page.locator('#import-preview-retry').click();
  await expect.poll(ids).toEqual(['one', 'two']);
  const saves = await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'saveImportPhotoItem')
    .map(({ payload }) => [payload.filename, payload.idempotencyKey]));
  expect(saves.map(item => item[0])).toEqual(['photo-6.jpg', 'photo-2.jpg', 'photo-2.jpg']);
  expect(saves[1][1]).toBeTruthy();
  expect(saves[2]).toEqual(saves[1]);
});
