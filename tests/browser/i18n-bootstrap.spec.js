const { test, expect } = require('@playwright/test');

test.use({ locale: 'ja-JP' });

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});

async function openPopup(page, url) {
  await page.goto(url);
  await page.evaluate(() => {
    const api = window.__productionShared || window.__productionEdit;
    api.state.pins = [{
      id: 'sample', title: '完了', lat: 35, lng: 139, color: '#22643d', icon: 'default',
      status: 'in_progress', tags: [], links: [], hasAudio: true
    }];
    if (window.__productionShared) api.renderSharedMap();
    else {
      api.renderAccessMode();
      api.map.setView([35, 139], 15);
      api.renderPins();
    }
  });
  await page.locator('.leaflet-marker-icon').first().click();
  await expect(page.locator('.dtp-pin-card')).toBeVisible();
}

for (const mode of ['edit', 'shared']) {
  test(mode + ' starts in English, remembers Japanese and falls back when the pack is removed', async ({ page }) => {
    const url = '/map-' + mode;
    const play = page.locator('.dtp-audio-play');
    const requests = [];
    page.on('request', request => {
      if (['fetch', 'xhr'].includes(request.resourceType())) requests.push(request.url());
    });
    await openPopup(page, url);
    await expect(play).toHaveAccessibleName('Play audio');
    await expect(play).toHaveText('Play audio');
    expect(await page.evaluate(() => document.documentElement.lang)).toBe('en');
    await page.evaluate(() => DtpI18n.setLanguage('ja'));
    await expect(play).toHaveAccessibleName('音声を再生');
    await expect(play).toHaveText('音声を再生');
    expect(await page.evaluate(() => __gasMock.calls)).toEqual([]);
    await openPopup(page, url);
    await expect(play).toHaveText('音声を再生');
    expect(await page.evaluate(() => document.documentElement.lang)).toBe('ja');
    await openPopup(page, url + '?pack=none');
    await expect(play).toHaveAccessibleName('Play audio');
    expect(await page.evaluate(() => [document.documentElement.lang, DtpI18n.pack])).toEqual(['en', null]);
    expect(await page.evaluate(() => __gasMock.calls)).toEqual([]);
    expect(requests).toEqual([]);
  });
}

for (const url of ['/map-edit?viewer', '/map-shared']) {
  test(url + ' excludes editor secrets and private messages', async ({ page }) => {
    await openPopup(page, url + (url.includes('?') ? '&' : '?') + 'scope=edit');
    await expect(page.locator('[data-dtp-audio-editor-boundary]')).toHaveCount(0);
    expect(await page.evaluate(() => window.__EDIT_TOKEN__ || '')).toBe('');
    const ids = await page.evaluate(() => Object.keys(DtpI18n.pack.messages));
    expect(ids).toContain('audio.play');
    expect(ids.filter(id => /^(edit|import|server)\./.test(id))).toEqual([]);
    expect(ids.includes('view.status.done')).toBe(url.includes('viewer'));
    await expect(page.locator('.dtp-audio-play')).toHaveAccessibleName('Play audio');
    expect(await page.evaluate(() => window.__VIEWER_AUDIO_TOKEN__ || '')).toBe(
      url.includes('viewer') ? 'viewer-audio-browser-test' : '');
  });
}

test('status options retain IDs across language changes and new pins start pending', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(() => {
    __productionEdit.renderAccessMode();
    openUploadModal();
  });
  await expect(page.locator('#upload-status')).toHaveValue('pending');
  const options = page.locator('#map-status-filter, #upload-status, #edit-status, #bulk-status-select, #input-preset-status');
  await expect(options).toHaveCount(5);
  for (const select of await options.all()) {
    expect(await select.evaluate(el => Array.from(el.options, option => option.value).slice(-4)))
      .toEqual(['pending', 'in_progress', 'done', 'on_hold']);
    await expect(select.locator('option[value="in_progress"]')).toHaveText('In progress');
  }
  await page.locator('#upload-status').selectOption('on_hold');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(page.locator('#upload-status')).toHaveValue('on_hold');
  for (const select of await options.all()) {
    await expect(select.locator('option[value="in_progress"]')).toHaveText('対応中');
  }
});

test('import preview and preset summaries use the selected language for legacy status data', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(() => {
    const job = ImportJobCore.createJob({ id: 'preview', items: [{ id: 'item', title: '完了', status: '完了' }] });
    ImportPreviewUI.open({ job, loadInputPresets: async () => [], getInputPresets: () => [] });
  });
  const select = page.locator('#import-preview-edit-status');
  const summary = () => page.evaluate(() => getInputPresetSummary({ statusMode: 'set', status: 'done' }));
  await expect(select).toHaveValue('done');
  await expect(select.locator('option:checked')).toHaveText('Done');
  expect(await summary()).toBe('Status: Done');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(select).toHaveValue('done');
  await expect(select.locator('option:checked')).toHaveText('完了');
  expect(await summary()).toBe('状態: 完了');
});
