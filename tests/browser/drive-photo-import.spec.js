const { test, expect } = require('@playwright/test');
const { descriptor } = require('../drive-photo-import-client-harness');

const photos = Array.from({ length: 20 }, (_, index) => descriptor({
  id: 'photo_inbox_' + index, name: '観察写真' + index + '.jpg'
}));
const inbox = {
  ok: true, folder: { id: '', name: '取込Inbox', isRoot: true },
  parent: null, folders: [], photos, ignoredUnsupportedFileCount: 0,
  counts: { folders: 0, photos: photos.length }
};

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
  await page.addInitScript(() => localStorage.setItem('dtp.language', 'ja'));
  await page.goto('/production-edit');
});

test('cancel preparation returns to the same attachment target without writing', async ({ page }) => {
  await page.evaluate(async () => {
    const pin = { id: 'target', title: 'Site', hasAudio: true };
    state.pins = [pin];
    openPinPhotoSource(pin);
    const file = new File(['synthetic'], 'sample.jpg', { type: 'image/jpeg' });
    const pending = startPinPhotoAttachFromFiles([file], {
      targetFolderId: 'folder', tags: [], color: '#e53935', icon: 'default', status: ''
    });
    await Promise.resolve(); // The workflow schedules builder.start in a microtask.
    document.getElementById('multi-photo-preparation-cancel').click();
    await pending;
  });
  await expect(page.locator('#pin-photo-source-target')).toContainText('Site');
  await expect(page.locator('#pin-photo-source-overlay')).toBeVisible();
  await expect(page.locator('#multi-photo-preparation-overlay')).toBeHidden();
  expect(await page.evaluate(() => __gasMock.calls)).toEqual([]);
});

test('invalid photo defaults let the user return to the add menu without writing', async ({ page }) => {
  const code = await page.evaluate(async () => {
    const file = new File(['synthetic'], 'sample.jpg', { type: 'image/jpeg' });
    return startPhotoImportFromFiles([file], { targetFolderId: 'folder', color: 'invalid' })
      .then(() => null, error => error.code);
  });
  expect(code).toBe('MULTI_PHOTO_PREPARATION_FAILED');
  await expect(page.locator('#multi-photo-preparation-error')).toBeVisible();
  await page.locator('#multi-photo-preparation-back').click();
  await expect(page.locator('#add-menu-overlay')).toBeVisible();
  await expect(page.locator('#multi-photo-preparation-overlay')).toBeHidden();
  expect(await page.evaluate(() => __gasMock.calls)).toEqual([]);
});

test('Drive Inbox can be reopened after a failure and Escape returns to the add menu', async ({ page }) => {
  await page.evaluate(response => {
    __gasMock.enqueue('listDrivePhotoImportFolder', {
      response: { ok: false, errorCode: 'DRIVE_IMPORT_FOLDER_READ_FAILED' }
    });
    __gasMock.enqueue('listDrivePhotoImportFolder', { response });
    openAddMenu();
  }, inbox);
  const open = page.locator('#drive-photo-import-button');
  const picker = page.locator('#drive-photo-import-overlay');
  await open.click();
  await expect(picker.getByRole('alert')).toContainText('もう一度開いてください');
  await expect(picker.locator('#drive-photo-import-photo-empty')).toBeHidden();
  await page.locator('#drive-photo-import-cancel').click();
  await open.click();
  await expect(picker.getByRole('alert')).toBeHidden();
  const list = picker.locator('#drive-photo-import-photo-list');
  await expect(list.getByRole('checkbox')).toHaveCount(photos.length);
  await list.getByRole('checkbox').first().check();
  await expect(page.locator('#drive-photo-import-confirm')).toBeEnabled();
  await page.keyboard.press('Escape');
  await expect(picker).toBeHidden();
  await expect(open).toBeEnabled();
  await expect(open).toBeVisible();
  const request = { method: 'listDrivePhotoImportFolder', payload: {
    folderId: '', __editToken: 'edit-token-browser-test'
  } };
  expect(await page.evaluate(() => __gasMock.calls)).toEqual([request, request]);
});

test('short Drive dialog scrolls the photos and returns to the existing pin source', async ({ page }) => {
  await page.setViewportSize({ width: 844, height: 390 });
  await page.evaluate(response => {
    __gasMock.enqueue('listDrivePhotoImportFolder', {
      response: { ok: false, errorCode: 'DRIVE_IMPORT_ACCESS_DENIED' }
    });
    __gasMock.enqueue('listDrivePhotoImportFolder', { response });
    const pin = { id: 'pin-1', title: '観察地点', permissions: { canEdit: true } };
    __productionEdit.state.pins = [pin];
    openPinPhotoSource(pin);
  }, inbox);
  const open = page.locator('#pin-photo-source-drive');
  await open.click();
  await expect(page.locator('#drive-photo-import-error')).toHaveText('Drive写真の取込権限を確認してください。');
  await expect(page.locator('#pin-photo-source-overlay')).toBeHidden();
  await page.locator('#drive-photo-import-cancel').click();
  await open.click();
  const list = page.locator('#drive-photo-import-photo-list');
  await expect(list.getByRole('checkbox')).toHaveCount(photos.length);
  await expect(page.locator('#drive-photo-import-folder-list, #drive-photo-import-parent')).toHaveCount(0);
  await list.getByRole('checkbox').last().check();
  expect(await list.evaluate(el => el.scrollTop)).toBeGreaterThan(0);
  await expect(page.locator('#drive-photo-import-confirm')).toBeInViewport({ ratio: 1 });
  await page.locator('#drive-photo-import-cancel').click();
  await expect(page.locator('#drive-photo-import-overlay')).toBeHidden();
  await expect(page.locator('#pin-photo-source-target')).toContainText('観察地点');
  await expect(open).toBeVisible();
});

test('missing and denied pin permissions cannot start a photo attachment', async ({ page }) => {
  expect(await page.evaluate(() => [
    openPinPhotoSource({ id: 'unclassified' }),
    openPinPhotoSource({ id: 'denied', permissions: { canEdit: false } }),
    __gasMock.calls.length
  ])).toEqual([false, false, 0]);
  await expect(page.locator('#pin-photo-source-overlay')).toBeHidden();
});
