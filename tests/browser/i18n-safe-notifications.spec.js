const { test, expect } = require('@playwright/test');

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
  await page.goto('/production-edit');
  await page.evaluate(() => __productionEdit.renderAccessMode());
});

test('only opening a new route chooses a localized name', async ({ page }) => {
  const input = page.locator('#route-name-input');
  await page.evaluate(() => createRouteGroup());
  await expect(input).toHaveValue('New route');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(input).toHaveValue('New route');
  await page.locator('#route-name-cancel').click();
  await page.evaluate(() => createRouteGroup());
  await expect(input).toHaveValue('新しいルート');
  await input.fill('Draft 途中');
  await page.evaluate(() => DtpI18n.setLanguage('en'));
  await expect(input).toHaveValue('Draft 途中');
  await page.locator('#route-name-cancel').click();
  await page.evaluate(() => {
    DtpI18n.setLanguage('ja');
    __productionEdit.state.routeGroups = [{ id: 'r', name: 'New route', pinIds: [] }];
    editRouteGroupName('r');
  });
  await expect(input).toHaveValue('New route');
  await page.evaluate(() => DtpI18n.setLanguage('en'));
  await expect(input).toHaveValue('New route');
});

const secret = 'Exception /private/fake.gs?token=hidden-test';
const guidance = {
  saveRouteGroup: [/confirm.*route.*saved.*Reload.*check/i, /ルート.*保存.*確認できません.*再読み込み.*確認/],
  deleteRouteGroup: [/confirm.*route.*deleted.*Reload.*check/i, /ルート.*削除.*確認できません.*再読み込み.*確認/],
  updateAppSettings: [/confirm.*settings.*saved.*Reload.*check/i, /設定.*保存.*確認できません.*再読み込み.*確認/],
  createShareLink: [/confirm.*link.*created.*reopen.*check/i, /共有リンク.*作成.*確認できません.*開き直し.*確認/],
  setShareLinkEnabled: [/confirm.*link.*updated.*reopen.*check/i, /共有リンク.*更新.*確認できません.*開き直し.*確認/],
  deleteShareLink: [/confirm.*link.*deleted.*reopen.*check/i, /共有リンク.*削除.*確認できません.*開き直し.*確認/],
  listShareLinks: [/load share links.*reopen/i, /共有リンク一覧.*失敗.*開き直し/]
};

for (const [i, language] of ['en', 'ja'].entries()) {
  for (const method of Object.keys(guidance)) {
    for (const failure of ['result', 'exception']) {
      test(language + ' ' + method + ' hides unsafe ' + failure + ' and explains recovery', async ({ page }) => {
        const attempts = method === 'listShareLinks' && failure === 'exception' ? 5 : 1;
        if (attempts > 1) await page.clock.install();
        await page.evaluate(async ({ language, method, failure, secret, attempts }) => {
          DtpI18n.setLanguage(language);
          for (let n = 0; n < attempts; n++) {
            __gasMock.enqueue(method, failure === 'exception'
              ? { failure: secret } : { response: { ok: false, error: secret, errorCode: 'UNKNOWN' } });
          }
          const state = __productionEdit.state;
          if (method === 'updateAppSettings') {
            __gasMock.enqueue('getAppSettings', { response: { ok: true, renameFileWithTitle: false } });
            await loadAppSettings();
            openSettingsModal();
            toggleRenameSyncDraft();
            return saveAppSettings();
          }
          if (method === 'saveRouteGroup' || method === 'deleteRouteGroup') {
            const original = { id: 'r', name: 'Original', pinIds: [] };
            state.routeGroups = [original];
            if (method === 'saveRouteGroup') {
              state.routeGroups = [{ ...original, name: 'Changed' }];
              return saveRouteGroupQueued('r', state.routeGroups[0], original);
            }
            deleteRouteGroupFromUi('r');
            return;
          }
          if (method !== 'listShareLinks') {
            __gasMock.enqueue('listShareLinks', { response: { ok: true, items: [{ token: 'fixture', enabled: false }] } });
          }
          openShareDialog();
        }, { language, method, failure, secret, attempts });
        if (attempts > 1) await page.clock.runFor(21000);
        if (method === 'createShareLink') {
          await page.locator('#share-link-label').fill('My draft');
          await page.locator('#share-create-btn').click();
          await expect(page.locator('#share-link-label')).toHaveValue('My draft');
        }
        if (method === 'setShareLinkEnabled') await page.locator('#share-links-list [data-action="toggle"]').click();
        if (method === 'deleteShareLink') await page.locator('#share-links-list [data-action="delete"]').click();
        if (method.startsWith('delete')) await page.locator('#app-confirmation-confirm').click();

        const message = page.locator(method === 'createShareLink'
          ? '#share-overlay [data-dialog-validation-summary]' : '#app-notification-overlay');
        await expect(message).toBeVisible();
        expect(await page.locator('body').innerText()).not.toMatch(/hidden-test|\/private\/|fake\.gs|Exception|No tracks yet/);
        expect((await message.innerText()).replace(/\s+/g, ' ')).toMatch(guidance[method][i]);
        expect(await page.evaluate(method => __gasMock.calls.filter(call => call.method === method).length, method)).toBe(attempts);
        expect(await page.evaluate(() => {
          const state = __productionEdit.state;
          return [state.shareManager.mutationPending, state.shareManager.loading, Object.keys(state.routeSaving)];
        })).toEqual([false, false, []]);
        if (method.endsWith('RouteGroup')) {
          expect(await page.evaluate(() => __productionEdit.state.routeGroups.map(group => group.name))).toEqual(['Original']);
        }
        if (method === 'updateAppSettings') await expect(page.locator('#settings-save')).toBeEnabled();
      });
    }
  }

  test(language + ' uses the sharing limit advice only for the dedicated code', async ({ page }) => {
    await page.evaluate(({ language, secret }) => {
      DtpI18n.setLanguage(language);
      __gasMock.enqueue('listShareLinks', { response: { ok: true, items: [] } });
      __gasMock.enqueue('createShareLink', { response: { ok: false, errorCode: 'SHARED_PAYLOAD_TOO_LARGE', error: secret } });
      openShareDialog();
    }, { language, secret });
    await page.locator('#share-create-btn').click();
    const summary = page.locator('#share-overlay [data-dialog-validation-summary]');
    await expect(summary).toContainText(i ? '共有対象を減らしてください' : 'Share fewer items');
    await expect(summary).not.toContainText('hidden-test');
  });
}

for (const [i, language] of ['en', 'ja'].entries()) {
  for (const [code, advice] of [
    ['SHARE_ROUTE_TARGETS_INVALID', ['Select the routes to share again.', '共有するルートを選び直してください。']],
    ['SPREADSHEET_MUTATION_BUSY', ['Another update is in progress. Try again shortly.', '別の更新処理を実行中です。少し待ってから再試行してください。']]
  ]) {
    test(language + ' retries sharing after ' + code + ' with the selected routes', async ({ page }) => {
      if (language === 'ja') await page.locator('#language-picker').click();
      await page.evaluate(({ code, secret }) => {
        __productionEdit.state.routeGroups = [{ id: 'r', name: 'Route', pinIds: [] }];
        __gasMock.enqueue('listShareLinks', { response: { ok: true, items: [] } });
        __gasMock.enqueue('createShareLink', { response: { ok: false, errorCode: code, error: secret } });
        __gasMock.enqueue('createShareLink', { response: { ok: true } });
        __gasMock.enqueue('listShareLinks', { response: { ok: true, items: [] } });
        openShareDialog();
      }, { code, secret });
      const label = page.locator('#share-link-label');
      const route = page.locator('#share-route-options button');
      const create = page.locator('#share-create-btn');
      const summary = page.locator('#share-overlay [data-dialog-validation-summary]');
      await label.fill('Draft 共有');
      await route.click();
      await create.click();
      await expect(summary).toContainText(advice[i]);
      await expect(page.locator('body')).not.toContainText('hidden-test');
      await expect(label).toHaveValue('Draft 共有');
      await expect(route).toHaveAttribute('aria-pressed', 'true');
      await expect(create).toBeEnabled();
      if (code === 'SHARE_ROUTE_TARGETS_INVALID') await route.click();
      await create.click();
      await expect(label).toHaveValue('');
      await expect(summary).toBeHidden();
      const targets = [{ type: 'pin-route', id: 'r' }];
      expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'createShareLink')
        .map(c => [c.payload.label, c.payload.routeTargets]))).toEqual([
        ['Draft 共有', targets], ['Draft 共有', code === 'SHARE_ROUTE_TARGETS_INVALID' ? [] : targets]
      ]);
    });
  }
}
