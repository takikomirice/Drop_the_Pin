const { test, expect } = require('@playwright/test');
const language = require('../import-i18n-harness');

for (const [code, id] of [
  ['IDEMPOTENCY_PAYLOAD_CONFLICT', 'import.save.photoConflict'],
  ['DRIVE_PHOTO_RECOVERY_REQUIRED', 'import.save.photoRecovery']
]) {
  test('Drive recovery keeps the draft and editor in both languages for ' + code, async ({ page, baseURL }) => {
    await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
      ? route.continue() : route.abort());
    await page.goto('/production-edit');
    await page.evaluate(code => {
      const job = ImportJobCore.createJob({ id: 'job', sourceType: 'multi-photo', items: [{
        id: 'item', sourceType: 'photo', sourceRef: 'sample.jpg', title: 'Draft',
        runtime: { uploadFile: { name: 'sample.jpg' }, sourceDriveFileId: 'fixture_source_12345' }
      }] });
      __gasMock.enqueue('saveImportPhotoItem', { response: {
        ok: false, errorCode: code, retryable: false, error: 'PRIVATE_RESPONSE'
      } });
      const processor = ImportPhotoItemProcessor.create({
        resizePhoto: async () => 'data:image/jpeg;base64,/9j/'
      });
      const flow = ImportFlowController.create({ processItem: processor.processItem });
      flow.open({ job, completionKind: 'photo', closePolicy: 'discard-only', loadInputPresets: () => [] });
    }, code);
    await page.locator('#import-preview-primary').click();
    const list = page.locator('#import-preview-list');
    for (const lang of ['ja', 'en']) {
      await page.evaluate(lang => DtpI18n.setLanguage(lang), lang);
      await expect(list).toContainText(language(lang).t(id));
      await expect(list).not.toContainText('PRIVATE_RESPONSE');
      await expect(page.locator('#import-preview-edit-title')).toHaveValue('Draft');
      await expect(page.locator('#import-preview-retry')).toBeDisabled();
      await expect(page.locator('#member-access-error')).toBeHidden();
      expect(await page.evaluate(() => [Boolean(__productionEdit.state.accessExpired),
        __gasMock.calls.filter(c => c.method === 'saveImportPhotoItem').length])).toEqual([false, 1]);
    }
  });
}
