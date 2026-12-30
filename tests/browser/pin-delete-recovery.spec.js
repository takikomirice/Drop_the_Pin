const { test, expect } = require('@playwright/test');

for (const errorCode of ['IMPORT_RECEIPT_SHEET_MISSING', 'IMPORT_RECEIPT_CORRUPTED']) {
  test('settings stops cleanup and explains how to restore history for ' + errorCode, async ({page}) => {
    await page.goto('/production-edit');
    await page.evaluate(() => DtpI18n.setLanguage('ja'));
    await page.evaluate(errorCode => __gasMock.enqueue('resumePinCleanup', {
      response: {ok:false, errorCode, error:'internal error'}
    }), errorCode);
    await openSettings(page);
    await page.locator('#resume-pin-cleanup').click();
    await page.locator('#app-confirmation-confirm').click();
    const message = page.locator('#app-notification-message');
    await expect(message).toContainText(/操作を止めて.*管理者.*復元/);
    await expect(message).not.toContainText(/再開してください|internal/);
    await expect(page.locator('#resume-pin-cleanup')).toBeEnabled();
    expect(await page.evaluate(() => __productionEdit.hasPendingMutationWork())).toBe(false);
  });
}

test('cleanup retry stays within the confirmed deletion even on unexpected pending IDs', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(() => {
    state.pins = [{ id: 'deleted', title: 'Park', fileId: 'photo', tags: [], links: [] }];
    __gasMock.enqueue('deletePin', { response: { ok: true, cleanupRequired: true,
      cleanupPendingIds: ['unrelated', 'deleted', 'deleted'] } });
    __gasMock.enqueue('resumePinCleanup', { response: { ok: true, pendingCount: 1, completedCount: 0, skippedCount: 0 } });
    confirmSinglePinDeletion(state.pins[0]);
  });
  await page.locator('#delete-confirm').click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#app-notification-overlay')).toBeVisible();
  expect(await page.evaluate(() => __gasMock.calls.map(c => [c.method, c.payload.ids]))).toEqual([
    ['deletePin', undefined], ['resumePinCleanup', ['deleted']]
  ]);
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(page.locator('#app-notification-message')).toContainText('1件');
});

async function openSettings(page) {
  await page.evaluate(() => window.__productionEdit.renderAccessMode());
  await page.locator('#more-menu-toggle').click();
  await page.locator('#settings-toggle').click();
}

test('settings resumes only on confirmation, prevents duplicate calls and explains skipped pins', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.reload();
  await openSettings(page);
  const button = page.locator('#resume-pin-cleanup');
  await expect(button).toBeVisible();
  const calls = () => page.evaluate(() => window.__gasMock.calls.filter(call =>
    ['resumePinCleanup', 'bulkDeletePins', 'deletePin'].includes(call.method)));
  await button.click();
  await page.locator('#app-confirmation-cancel').click();
  expect(await calls()).toEqual([]);
  await page.evaluate(() => window.__gasMock.enqueue('resumePinCleanup', { defer: 'cleanup' }));
  await button.click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(button).toBeDisabled();
  await button.dispatchEvent('click');
  const requests = await calls();
  expect(requests.map(call => call.method)).toEqual(['resumePinCleanup']);
  expect(requests[0].payload.allPending).toBe(true);
  expect(requests[0].payload.__editToken).toBeTruthy();
  await page.evaluate(() => window.__gasMock.resolve('cleanup', {
    ok: true, completedCount: 2, pendingCount: 1, skippedCount: 3
  }));
  const message = page.locator('#app-notification-message');
  await expect(message).toContainText('2件');
  await expect(message).toContainText('1件');
  await expect(message).toContainText('3件');
  await expect(message).toContainText('再読み込み');
  await expect(button).toBeEnabled();
});

test('missing recovery function never falls back to deletion on an older server', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(() => window.__gasMock.enqueue('resumePinCleanup', { defer: 'old-server' }));
  await openSettings(page);
  await expect(page.locator('#resume-pin-cleanup')).toBeVisible();
  await page.locator('#resume-pin-cleanup').click();
  await page.locator('#app-confirmation-confirm').click();
  await page.evaluate(() => window.__gasMock.reject('old-server', 'function not found'));
  await expect(page.locator('#app-notification-message')).toContainText('設定');
  expect(await page.evaluate(() => window.__gasMock.calls.filter(call =>
    ['resumePinCleanup', 'bulkDeletePins', 'deletePin'].includes(call.method)).map(call => call.method)))
    .toEqual(['resumePinCleanup']);
});

test('leaving edit mode during confirmation cancels recovery', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await openSettings(page);
  await page.locator('#resume-pin-cleanup').click();
  await page.evaluate(() => { window.__productionEdit.state.previewMode = true; });
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#resume-pin-cleanup')).toBeEnabled();
  expect(await page.evaluate(() => window.__gasMock.calls.some(call => call.method === 'resumePinCleanup'))).toBe(false);
});

test('cleanup locks its opener and rechecks management permission after confirmation', async ({ page }) => {
  await page.goto('/production-edit');
  await openSettings(page);
  const button = page.locator('#resume-pin-cleanup');
  await button.click();
  await expect(button).toBeDisabled();
  await button.dispatchEvent('click');
  await page.evaluate(() => { state.permissions = { canCreatePin: true }; });
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#app-confirmation-overlay')).toBeHidden();
  expect(await page.evaluate(() => __gasMock.calls.some(c => c.method === 'resumePinCleanup'))).toBe(false);
});
