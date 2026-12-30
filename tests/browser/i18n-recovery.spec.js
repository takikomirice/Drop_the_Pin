const { test, expect } = require('@playwright/test');

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});

const subjects = {
  duplicatePin: [/copy/i, /複製/],
  setRoutePins: [/pins.*route/i, /ルート.*ピン/],
  updateRoutesOrder: [/route order/i, /ルート.*順/]
};

for (const [i, language] of ['en', 'ja'].entries()) {
  for (const method of Object.keys(subjects)) {
    for (const failure of ['exception', 'result']) {
      test(`${language} ${method} recovers from a private ${failure} without resending`, async ({ page }) => {
        await page.goto('/production-edit');
        const pending = await page.evaluate(({ language, method }) => {
          __productionEdit.renderAccessMode();
          DtpI18n.setLanguage(language);
          const { state } = __productionEdit;
          state.pins = [
            { id: 'p', title: '観察', tags: [], links: [], lat: 35, lng: 139 },
            { id: 'q', title: '記録', tags: [], links: [], lat: 36, lng: 140 }
          ];
          state.copiedPinSourceId = 'p';
          state.routeGroups = [{ id: 'a', name: '朝', pinIds: ['p'] }, { id: 'b', name: '夜', pinIds: [] }];
          __gasMock.enqueue(method, { defer: 'save' });
          if (method === 'duplicatePin') {
            duplicatePinFromSource('p', 'unplaced');
            duplicatePinFromSource('p', 'unplaced');
            return state.duplicateSaving;
          }
          if (method === 'setRoutePins') {
            updateRoutePinsOptimistic('a', []);
            flushPendingRouteSave('a');
            updateRoutePinsOptimistic('a', ['q']);
            flushPendingRouteSave('a');
            return state.routeSaving.a && !!state.routePendingSave.a && state.routeGroups[0].pinIds[0] === 'q';
          }
          updateRoutesOrderOptimistic(['b', 'a']);
          updateRoutesOrderOptimistic(['a', 'b']);
          return state.routeOrderSaving && state.routeGroups[0].id === 'b';
        }, { language, method });
        expect(pending).toBe(true);
        await page.evaluate(failure => {
          const secret = 'Exception /private/fake.gs?token=hidden-test';
          if (failure === 'exception') __gasMock.reject('save', secret);
          else __gasMock.resolve('save', { ok: false, error: secret });
        }, failure);
        const message = page.locator('#app-notification-message');
        await expect(message).toBeVisible();
        expect(await page.evaluate(() => {
          const { state } = __productionEdit;
          return {
            calls: __gasMock.calls.map(call => call.method),
            pins: state.pins.map(pin => [pin.id, pin.title]), source: state.copiedPinSourceId,
            routes: state.routeGroups.map(group => [group.id, group.pinIds]),
            busy: [state.duplicateSaving, state.routeOrderSaving, Object.keys(state.routeSaving), Object.keys(state.routePendingSave)]
          };
        })).toEqual({
          calls: [method], pins: [['p', '観察'], ['q', '記録']], source: 'p',
          routes: [['a', ['p']], ['b', []]], busy: [false, false, [], []]
        });
        expect(await page.locator('body').innerText()).not.toMatch(/hidden-test|\/private\/|fake\.gs|Exception|\{error\}|\{message\}/);
        const text = await message.innerText();
        expect(text).toMatch(subjects[method][i]);
        expect(text).toMatch(i ? /再読み込み.*確認/ : /reload.*check/i);
        await page.evaluate(lang => DtpI18n.setLanguage(lang), i ? 'en' : 'ja');
        expect(await message.innerText()).toMatch(subjects[method][1 - i]);
        expect(await page.locator('#app-notification-title').innerText()).toMatch(i ? /confirm/ : /確認できません/);
        expect(await page.evaluate(() => __gasMock.calls.length)).toBe(1);
      });
    }
  }
}

test('a missing duplicate source clears the clipboard without adding a pin', async ({ page }) => {
  await page.goto('/production-edit');
  expect(await page.evaluate(async () => {
    __productionEdit.renderAccessMode();
    const { state } = __productionEdit;
    state.pins = [{ id: 'p', title: '観察' }];
    state.copiedPinSourceId = 'p';
    __gasMock.enqueue('duplicatePin', { response: { ok: false, error: 'pin_not_found' } });
    await duplicatePinFromSource('p', 'unplaced');
    return [state.pins.length, state.copiedPinSourceId, state.duplicateSaving];
  })).toEqual([1, null, false]);
  await expect(page.locator('#app-notification-overlay')).toBeHidden();
});

test.describe('narrow shared toolbar with failed tiles', () => {
  test.use({ viewport: { width: 375, height: 812 }, hasTouch: true, colorScheme: 'light' });
  for (const lang of ['en', 'ja']) {
    test(lang + ' keeps the theme, map button and retry reachable', async ({ page }) => {
      await page.goto('/map-shared');
      await page.evaluate(() => __productionShared.renderSharedMap());
      const language = page.locator('#language-picker');
      const map = page.locator('.dtp-map-toggle');
      const retry = page.locator('.dtp-map-retry');
      const theme = page.locator('#theme-toggle');
      const ja = lang === 'ja';
      await expect(retry).toBeVisible();
      if (ja) await language.click();
      await expect(theme).toHaveAccessibleName(ja ? '端末に合わせる。ライトモードに切替' : 'System theme. Switch to light mode');
      await expect(theme).toBeInViewport({ ratio: 1 });
      await theme.tap();
      await expect(theme).toHaveAccessibleName(ja ? 'ライトモード。ダークモードに切替' : 'Light mode. Switch to dark mode');
      await language.focus();
      for (const id of ['#theme-toggle', '.glass-full', '#glass-fold']) {
        await page.keyboard.press('Tab');
        await expect(page.locator('#glass-controls ' + id)).toBeFocused();
      }
      await page.keyboard.press('Enter');
      await expect(map).toBeHidden();
      await page.keyboard.press('Space');
      await expect(map).toBeFocused();
      await page.keyboard.press('Tab');
      await expect(retry).toBeFocused();
      await page.route('https://tile.openstreetmap.org/**', route => route.fulfill({
        contentType: 'image/png',
        body: Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=', 'base64')
      }));
      if (ja) await retry.tap();
      else await page.keyboard.press('Enter');
      await expect(page.locator('.dtp-basemap-status')).toHaveText(ja ? '通常地図' : 'Standard map');
      await expect(retry).toBeHidden();
      if (!ja) await expect(map).toBeFocused();
      await expect(theme).toBeInViewport({ ratio: 1 });
    });
  }
});
