const { test, expect } = require('@playwright/test');
const { descriptor } = require('../drive-photo-import-client-harness');
const language = require('../import-i18n-harness');

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
  await page.goto('/production-edit');
});

async function switchTo(page, code) {
  await page.evaluate(lang => DtpI18n.setLanguage(lang), code);
}

for (const [errorCode, retryable, id] of [
  ['IMPORT_RECEIPT_CORRUPTED', false, 'import.history.help'],
  ['IMPORT_ITEM_IN_PROGRESS', true, 'import.save.busy'],
  ['IMPORT_MAP_ROW_FAILED', true, 'import.save.pinRetry'],
  ['PRIVATE_CODE', false, 'import.save.pin'],
  [null, true, 'import.preview.unknown']
]) {
  test('pin failure stays localized and preserves the draft for ' + (errorCode || 'response loss'), async ({ page }) => {
    await page.evaluate(({ errorCode, retryable }) => {
      const job = CsvPinInterchangeCore.buildImportJob('schemaVersion,title,status\n1,Sample,完了');
      const calls = window.attempts = [];
      const processor = ImportPinItemProcessor.create({
        callGAS: async (method, payload) => {
          calls.push({ method, payload });
          if (calls.length > 1) return { ok: true, deduplicated: true, pin: { id: 'same' } };
          if (!errorCode) throw new Error('PRIVATE_STACK');
          return { ok: false, errorCode, retryable, error: 'PRIVATE_RESPONSE', messageId: 'PRIVATE_ID' };
        }
      });
      const flow = ImportFlowController.create({ processItem: processor.processItem });
      flow.open({ job, completionKind: 'pin', closePolicy: 'discard-only', loadInputPresets: () => [] });
    }, { errorCode, retryable });
    const title = page.locator('#import-preview-edit-title');
    await title.fill('入力 <b>Sample');
    await title.blur();
    await page.locator('#import-preview-primary').click();
    const retry = page.locator('#import-preview-retry');
    for (const lang of ['en', 'ja', 'en']) {
      await switchTo(page, lang);
      await expect(page.locator('#import-preview-list')).not.toContainText('PRIVATE_');
      await expect(page.locator('#import-preview-list')).toContainText(language(lang).t(id));
      await expect(title).toHaveValue('入力 <b>Sample');
      await expect(retry).toBeEnabled({ enabled: retryable });
      expect(await page.evaluate(() => attempts.length)).toBe(1);
    }
    if (retryable) {
      await retry.click();
      await expect(page.locator('#import-preview-completion-message')).toHaveText('Saved 1 pin');
      const attempts = await page.evaluate(() => window.attempts);
      expect(attempts).toHaveLength(2);
      expect(attempts[1]).toEqual(attempts[0]);
      expect(attempts[0].payload).toMatchObject({ title: '入力 <b>Sample', status: 'done' });
    }
  });
}

async function openDrive(page, item) {
  await page.evaluate(item => {
    __gasMock.enqueue('listDrivePhotoImportFolder', item);
    openAddMenu();
  }, item);
  await page.locator('#drive-photo-import-button').click();
}

test('only the virtual Drive inbox is translated during loading and after selection', async ({ page }) => {
  const source = page.locator('#drive-photo-import-source-name');
  const response = {
    ok: true, folder: { id: '', name: 'Import inbox', isRoot: true },
    parent: null, folders: [], photos: [descriptor({ name: 'Import inbox.jpg' })],
    ignoredUnsupportedFileCount: 0, counts: { folders: 0, photos: 1 }
  };
  await openDrive(page, { defer: 'inbox', response });
  expect.soft(await source.textContent()).toBe('Import inbox');
  await switchTo(page, 'ja');
  await expect(source).toHaveText('取込待ち');
  await page.evaluate(() => __gasMock.resolve('inbox'));
  const photo = page.locator('#drive-photo-import-photo-list input');
  await photo.check();
  expect.soft(await source.textContent()).toBe('取込待ち');
  await switchTo(page, 'en');
  await expect(source).toHaveText('Import inbox');
  await switchTo(page, 'ja');
  await expect(source).toHaveText('取込待ち');
  await expect(photo).toBeChecked();
  await expect(photo).toHaveAccessibleName('Import inbox.jpgを選択');
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(1);

  for (const folder of [
    { id: 'folder_123456789', name: 'Import inbox', isRoot: true },
    { id: '', name: '<b>Import inbox', isRoot: true }
  ]) {
    await page.locator('#drive-photo-import-cancel').click();
    await openDrive(page, { response: { ...response, folder } });
    await expect(source).toHaveText(folder.name);
    await switchTo(page, 'en');
    await expect(source).toHaveText(folder.name);
    await switchTo(page, 'ja');
    await expect(source).toHaveText(folder.name);
    await expect(source.locator('b')).toHaveCount(0);
  }
});

test('Drive failures show only translated guidance without reloading', async ({ page }) => {
  await page.clock.install();
  for (const [item, id] of [
    [{ response: { ok: false, errorCode: 'DRIVE_IMPORT_FOLDER_READ_FAILED', error: 'PRIVATE' } }, 'import.drive.list'],
    [{ response: { ok: false, errorCode: 'PRIVATE_CODE', error: 'PRIVATE' } }, 'import.drive.response'],
    [{ failure: 'PRIVATE_STACK' }, 'import.drive.response']
  ]) {
    await openDrive(page, item);
    if (item.failure) {
      // The read wrapper retries transport errors four times with backoff and jitter.
      await page.evaluate(item => {
        for (let i = 0; i < 4; i++) __gasMock.enqueue('listDrivePhotoImportFolder', item);
      }, item);
      for (let i = 0; i < 4; i++) await page.clock.fastForward(10000);
    }
    for (const lang of ['en', 'ja', 'en']) {
      await switchTo(page, lang);
      await expect(page.locator('#drive-photo-import-error')).toHaveText(language(lang).t(id));
      await expect(page.locator('#drive-photo-import-overlay')).not.toContainText('PRIVATE');
    }
    await page.locator('#drive-photo-import-cancel').click();
  }
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(7);
});
