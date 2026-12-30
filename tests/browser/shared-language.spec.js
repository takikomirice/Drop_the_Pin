const { test, expect } = require('@playwright/test');

test('shared language is browser-local and preserves the search and retry state', async ({ page, browser }) => {
  await page.goto('/production-shared');
  const languages = page.locator('#language-picker');
  await expect(languages).toHaveAttribute('value', 'en');
  await expect(languages).toHaveAccessibleName(/English.*日本語/);
  await page.evaluate(async () => {
    window.__gasMock.enqueue('getSharedViewData', { failure: 'offline' });
    await window.__productionShared.initializeSharedView();
  });
  await expect(page.getByRole('button', { name: 'Retry' })).toBeVisible();
  const search = page.locator('#shared-search-input');
  await languages.click();
  await expect(languages).toBeFocused();
  await expect(page.getByRole('button', { name: '再試行' })).toBeVisible();
  expect(await page.evaluate(() => window.__gasMock.calls.length)).toBe(1);
  await page.evaluate(() => window.__gasMock.enqueue('getSharedViewData', { response: {
    ok: true, pins: [{ id: 'a', title: '旅行', tags: [] }]
  } }));
  await page.getByRole('button', { name: '再試行' }).click();
  await expect(search).toHaveAccessibleName('ピン・タグ・場所を検索');
  await search.fill('旅行');
  await languages.click();
  await expect(search).toHaveValue('旅行');
  await expect(page.locator('#shared-list .list-title')).toHaveText('旅行');
  await languages.click();
  expect(await page.evaluate(() => window.__gasMock.calls.length)).toBe(2);
  await page.reload();
  await expect(languages).toHaveAttribute('value', 'ja');
  const visitor = await browser.newPage({ locale: 'ja-JP' });
  try {
    await visitor.goto(page.url());
    await expect(visitor.locator('#language-picker')).toHaveAttribute('value', 'en');
    expect(await visitor.evaluate(() => DtpI18n.t('edit.audio.title'))).toBe('edit.audio.title');
    await expect(visitor.locator('#audio-editor-overlay')).toHaveCount(0);
  } finally { await visitor.close(); }
  await page.goto('/production-shared?pack=none');
  await expect(page.locator('#language-picker')).toBeHidden();
  await expect(search).toHaveAttribute('aria-label', 'Search pins, tags or places');
});

test('standalone audio editor uses the page dictionary and supports English alone', async ({ page }) => {
  await page.goto('/editor');
  const title = page.locator('#hae-editor-title');
  await expect(title).toHaveText('Edit audio');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(title).toHaveText('音声を編集');
  await page.goto('/editor?pack=none');
  await expect(title).toHaveText('Edit audio');
});

test('language changes keep open routes, user text and zoom without interpreting markup', async ({ page }) => {
  await page.route('https://**/*', route => route.abort());
  await page.goto('/map-shared');
  const title = '<em>音声を再生</em>';
  const markup = '<img src=x onerror=alert(1)>';
  await page.evaluate(async ({ title, markup }) => {
    const api = window.__productionShared;
    window.__gasMock.enqueue('getSharedViewData', { response: {
      ok: true, pins: [{ id: 'a', title, lat: 35, lng: 139, tags: [] }],
      routes: [{ type: 'pin-route', id: 'r', name: title, pinIds: ['a'] }]
    } });
    await api.initializeSharedView();
    DtpI18n.pack.messages['shared.details'] = markup + ' {title}';
    DtpI18n.pack.messages['common.map.noDescription'] = markup;
    document.querySelector('.route-summary').click();
    api.openSharedDetail(api.state.pins[0]);
  }, { title, markup });
  const detail = page.locator('#shared-detail-description');
  await expect(detail).toHaveText('No description.');
  const zoom = () => page.evaluate(() => window.__productionShared.ensureSharedMap().getZoom());
  const before = await zoom();
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(page.locator('.route-summary')).toHaveAttribute('aria-expanded', 'true');
  await expect(page.locator('.route-name')).toHaveText(title);
  await expect(page.locator('#shared-detail-title')).toHaveText(title);
  await expect(page.locator('#shared-list .list-item')).toHaveAttribute('aria-label', markup + ' ' + title);
  await expect(detail).toHaveText(markup);
  await expect(detail.locator('img')).toHaveCount(0);
  await expect(page.locator('.dtp-map-toggle')).toHaveAccessibleName(/地図.*陰影起伏図/);
  await page.evaluate(() => DtpI18n.setLanguage('en'));
  await expect(detail).toHaveText('No description.');
  await expect(page.locator('.dtp-map-toggle')).toHaveAccessibleName(/map.*Shaded relief/i);
  expect(await zoom()).toBe(before);
  expect(await page.evaluate(() => window.__gasMock.calls.length)).toBe(1);
});

test('audio retry works without a pack and does not expose editor messages', async ({ page }) => {
  await page.goto('/shared?pack=none');
  await page.evaluate(() => window.__gasMock.enqueue('getSharedPinAudioData', { failure: 'offline' }));
  await page.locator('[data-open-pin="pin-a"]').click();
  await expect(page.locator('#pin-audio-player-status')).toHaveText('Could not play audio');
  await page.evaluate(() => window.__gasMock.enqueue('getSharedPinAudioData', { audioSeed: 5 }));
  await page.getByRole('button', { name: 'Retry' }).click();
  await expect(page.locator('#pin-audio-runtime')).toBeVisible();
  expect(await page.evaluate(() => [DtpI18n.pack, DtpI18n.t('edit.audio.title'), window.__gasMock.calls.length]))
    .toEqual([null, 'edit.audio.title', 2]);
});

test('audio editor keeps the focused time field and selection while changing languages', async ({ page }) => {
  await page.goto('/editor?mock=warning');
  await page.locator('#editor-trigger').click();
  const start = page.locator('[data-hae-start-time]');
  await start.fill('1.7');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(start).toBeFocused();
  await expect(start).toHaveValue('1.7');
  await expect(start).toHaveAccessibleName('開始時刻');
  await expect(page.locator('[data-hae-warning]')).toContainText('スマートフォン');
  await page.evaluate(() => DtpI18n.setLanguage('en'));
  await expect(start).toHaveValue('1.7');
  await expect(start).toHaveAccessibleName('Start time');
  await expect(page.locator('[data-hae-warning]')).toContainText('phones');
});

test('the language button cycles in two presses without a menu', async ({page}) => {
  await page.goto('/production-shared');
  const button = page.locator('#glass-options button.language-picker');
  await expect(button).toHaveAccessibleName(/English.*日本語/);
  await button.press('Enter');
  await expect(button).toHaveAccessibleName(/日本語.*English/);
  await button.press('Space');
  await expect(button).toHaveAttribute('value', 'en');
  await expect(button).toBeFocused();
});
