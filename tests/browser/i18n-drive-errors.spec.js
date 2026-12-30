const { test, expect } = require('@playwright/test');
const language = require('../import-i18n-harness');

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
  await page.goto('/production-edit');
});

async function checkTranslation(page, selector, id) {
  const calls = await page.evaluate(() => __gasMock.calls.length);
  for (const lang of ['ja', 'en', 'ja']) {
    await page.evaluate(lang => DtpI18n.setLanguage(lang), lang);
    const expected = language(lang).t(id);
    expect(expected).not.toBe(id);
    expect(await page.locator(selector).textContent()).toBe(expected);
    expect(await page.evaluate(() => __gasMock.calls.length)).toBe(calls);
  }
}

test('media setup explains each failure and clears the banner on recovery', async ({ page }) => {
  for (const [errorCode, id] of [
    ['DRIVE_MEDIA_ACCESS_DENIED', 'edit.reopenEditor'],
    ['DRIVE_MEDIA_ROOT_MISSING', 'import.drive.storageMissing'],
    ['DRIVE_MEDIA_STRUCTURE_AMBIGUOUS', 'import.drive.storageDuplicates'],
    ['DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT', 'import.drive.storageConflict'],
    ['DRIVE_MEDIA_STRUCTURE_PARENT_INVALID', 'import.drive.storageParent'],
    ['DRIVE_MEDIA_STRUCTURE_FAILED', 'import.drive.storageCreate'],
    ['constructor', 'edit.couldNotPrepareDriveMediaStorage']
  ]) {
    const ok = await page.evaluate(errorCode => {
      __gasMock.enqueue('ensureMediaDriveStructure', { defer: 'setup',
        response: { ok: false, errorCode, error: 'PRIVATE_RESPONSE' } });
      const pending = bootstrapMediaDriveStructure();
      DtpI18n.setLanguage('ja');
      __gasMock.resolve('setup');
      return pending;
    }, errorCode);
    expect(ok).toBe(false);
    await expect(page.locator('#settings-media-drive-banner')).toHaveJSProperty('hidden', false);
    await checkTranslation(page, '#settings-media-drive-banner', id);
  }
  expect(await page.evaluate(() => {
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    return bootstrapMediaDriveStructure();
  })).toBe(true);
  await page.evaluate(() => DtpI18n.setLanguage('en'));
  await expect(page.locator('#settings-media-drive-banner')).toHaveJSProperty('hidden', true);
  await expect(page.locator('#settings-media-drive-banner')).toBeEmpty();
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(8);
});

test('legacy, incomplete and rejected setup calls show only local guidance', async ({ page }) => {
  for (const item of [{ response: { error: 'PRIVATE_ERROR' } }, { response: null },
    { response: {} }, { failure: 'PRIVATE_EXCEPTION' }]) {
    expect(await page.evaluate(item => {
      __gasMock.enqueue('ensureMediaDriveStructure', item);
      return bootstrapMediaDriveStructure();
    }, item)).toBe(false);
    await checkTranslation(page, '#settings-media-drive-banner', 'edit.couldNotPrepareDriveMediaStorage');
  }
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(4);
});

test('root configuration errors use the current language even during a pending read', async ({ page }) => {
  expect(await page.evaluate(() => {
    __gasMock.enqueue('getRootFolderContents', { defer: 'root', response: {
      items: [], errorCode: 'DRIVE_FOLDER_MISSING', error: 'PRIVATE_CONFIG'
    } });
    const pending = loadUploadFolder(null, true, []);
    DtpI18n.setLanguage('ja');
    __gasMock.resolve('root');
    return pending;
  })).toBe(false);
  await checkTranslation(page, '#folder-list', 'import.drive.storageMissing');
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(1);
});

test('failed navigation preserves the last confirmed destination until a successful retry', async ({ page }) => {
  const root = { folderId: 'root', folderUrl: 'https://drive.google.com/drive/folders/root',
    folderName: 'Root name', items: [{ type: 'folder', id: 'child', name: 'Child' }] };
  const child = { folderId: 'child', folderUrl: 'https://drive.google.com/drive/folders/child',
    folderName: 'Child', items: [] };
  expect(await page.evaluate(root => {
    __gasMock.enqueue('getRootFolderContents', { response: root });
    return loadUploadFolder(null, true, []);
  }, root)).toBe(true);
  const failures = [
    { ...child, errorCode: 'DRIVE_IMPORT_FOLDER_READ_FAILED', error: 'PRIVATE_MESSAGE' },
    { ...child, error: 'PRIVATE_LEGACY' },
    { ...child, errorCode: 'PRIVATE_CODE' },
    { ...child, ok: false },
    { ...child, items: [null] },
    { ...child, items: undefined },
    { ...child, folderId: 'wrong-destination' },
    { ...child, folderUrl: '' },
    { items: [] }, null
  ];
  for (const response of failures.concat(child)) {
    const ok = await page.evaluate(response => {
      __gasMock.enqueue('navigateToFolder', { response });
      return loadUploadFolder('child', false, [{ id: 'child', name: 'Child' }]);
    }, response);
    expect(ok).toBe(response === child);
    if (!ok) {
      await checkTranslation(page, '#folder-list', 'import.drive.destination');
      await expect(page.locator('#folder-breadcrumb')).toHaveText(root.folderName);
      await expect(page.locator('#current-drive-link')).toHaveAttribute('href', root.folderUrl);
      expect(await page.evaluate(() => currentFolderIdOrRoot())).toBe(root.folderId);
    }
  }
  await expect(page.locator('#folder-breadcrumb')).toHaveText(child.folderName);
  await expect(page.locator('#current-drive-link')).toHaveAttribute('href', child.folderUrl);
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(failures.length + 2);
});

test('a delayed setup failure cannot replace a newer success', async ({ page }) => {
  await page.evaluate(async () => {
    __gasMock.enqueue('ensureMediaDriveStructure', { defer: 'old', response: { error: 'PRIVATE_OLD' } });
    const pending = bootstrapMediaDriveStructure();
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    await bootstrapMediaDriveStructure();
    __gasMock.resolve('old');
    await pending;
    DtpI18n.setLanguage('ja');
  });
  expect(await page.locator('#settings-media-drive-banner').textContent()).toBe('');
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(2);
});

test('rejected folder reads keep the retry policy and hide exception details', async ({ page }) => {
  await page.clock.install();
  for (const [failure, id, attempts] of [
    ['PRIVATE_EXCEPTION', 'import.drive.destination', 5],
    ['private EDIT_ACCESS_DENIED', 'import.drive.destination', 5],
    ['Error: EDIT_ACCESS_DENIED', 'edit.reopenEditor', 1]
  ]) {
    await page.evaluate(failure => {
      __gasMock.clear();
      for (let i = 0; i < 5; i++) __gasMock.enqueue('getRootFolderContents', { failure });
      window.folderRead = loadUploadFolder(null, true, []);
    }, failure);
    await page.clock.runFor(21000);
    expect(await page.evaluate(() => window.folderRead)).toBe(false);
    await checkTranslation(page, '#folder-list', id);
    expect(await page.evaluate(() => __gasMock.calls.length)).toBe(attempts);
  }
  await page.evaluate(() => loadUploadFolder(null, true, []));
  expect(await page.evaluate(() => [__productionEdit.state.accessExpired, __gasMock.calls.length])).toEqual([true, 1]);
});

test('an outstanding folder retry stops when a different request loses edit access', async ({ page }) => {
  await page.clock.install();
  await page.evaluate(async () => {
    __gasMock.enqueue('getRootFolderContents', { failure: 'temporary' });
    window.folderRead = loadUploadFolder(null, true, []);
    __gasMock.enqueue('getAppSettings', { failure: 'EDIT_ACCESS_DENIED' });
    await loadAppSettings().catch(() => {});
  });
  await page.clock.runFor(21000);
  expect(await page.evaluate(() => window.folderRead)).toBe(false);
  expect(await page.evaluate(() => __gasMock.calls.map(c => c.method))).toEqual(['getRootFolderContents', 'getAppSettings']);
  await checkTranslation(page, '#folder-list', 'edit.reopenEditor');
});
