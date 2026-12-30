const { test, expect } = require('@playwright/test');

const tile = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=', 'base64');
const title = '完了 <img src=x onerror="window.injected=1">';
const pin = {
  id: 'sample', title, lat: 35, lng: 139, status: 'done', tags: [], links: [],
  icon: 'default', color: '#22643d', hasAudio: true
};

test.use({ locale: 'ja-JP' });
test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});

async function openMap(page, mode, width, packed, offline = false) {
  if (!offline) await page.route('https://tile.openstreetmap.org/**', route =>
    route.fulfill({ contentType: 'image/png', body: tile }));
  // Enter preview before narrowing. The production mobile layout suspends editing.
  await page.setViewportSize({ width: 1280, height: 800 });
  const query = new URLSearchParams();
  if (!packed) query.set('pack', 'none');
  if (mode === 'viewer') query.set('viewer', '1');
  await page.goto((mode === 'shared' ? '/map-shared?' : '/map-edit?') + query);
  await page.evaluate(pin => {
    const api = window.__productionShared || window.__productionEdit;
    api.state.pins = [pin];
    if (window.__productionShared) api.renderSharedMap();
    else {
      api.renderAccessMode();
      api.map.setView([pin.lat, pin.lng], 15);
      api.renderPins();
      renderSidePanel();
    }
  }, pin);
  if (mode === 'preview') {
    await page.locator('#edit-toggle').click();
    await expect(page.locator('body')).toHaveClass(/preview-mode/);
  }
  if (width === 375) {
    await page.setViewportSize({ width, height: 800 });
    await expect(page.locator('body')).toHaveClass(/\bnarrow-view\b/);
  }
}

async function checkToolbar(page, packed, ja) {
  const select = page.locator('#language-picker');
  const toggle = page.locator('.dtp-map-toggle');
  await expect(toggle).toHaveAccessibleName(ja ? /通常地図.*陰影起伏図/ : /Standard map.*Shaded relief/);
  await toggle.focus();
  if (packed) {
    await expect(select).toHaveAccessibleName(ja ? /日本語.*English/ : /English.*日本語/);
    await expect(select).toHaveAttribute('value', ja ? 'ja' : 'en');
    await page.keyboard.press('Tab');
    await expect(select).toBeFocused();
  } else {
    await expect(select).toBeHidden();
  }
  for (const id of ['#theme-toggle', '.glass-full', '#glass-fold']) {
    await page.keyboard.press('Tab');
    await expect(page.locator('#glass-controls ' + id)).toBeFocused();
  }
  await page.keyboard.press('Enter');
  await expect(toggle).toBeHidden();
  await page.keyboard.press('Space');
  await expect(toggle).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.locator('#glass-fold')).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(toggle).toBeFocused();
  await checkBounds(page);
}

async function checkBounds(page) {
  const bar = page.locator('#topbar, #shared-topbar');
  const problems = await bar.evaluate(el => {
    const controls = [...el.querySelectorAll('button, select')].filter(node => node.getClientRects().length);
    return controls.flatMap((node, index) => {
      const box = node.getBoundingClientRect();
      const overlaps = controls.slice(0, index).some(other => {
        const r = other.getBoundingClientRect();
        return box.left < r.right && r.left < box.right && box.top < r.bottom && r.top < box.bottom;
      });
      // The dock toggle is a fixed-position child outside the header.
      const clipped = box.left < 0 || box.right > innerWidth || box.top < 0 || box.bottom > innerHeight
        || node.scrollWidth > node.clientWidth + 1 || node.scrollHeight > node.clientHeight + 1;
      return clipped || overlaps ? [{ control: node.id || node.className, clipped, overlaps, right: box.right }] : [];
    });
  });
  expect.soft(problems).toEqual([]);
}

for (const width of [375, 1280]) {
  for (const mode of ['edit', 'preview', 'viewer', 'shared']) {
    for (const packed of [false, true]) {
      test([mode, width, packed ? 'English to Japanese' : 'English alone'].join(' '), async ({ page }) => {
        const errors = [];
        page.on('pageerror', error => errors.push(error.message));
        await openMap(page, mode, width, packed);
        const select = page.locator('#language-picker');
        for (const lang of packed ? ['en', 'ja'] : ['en']) {
          const ja = lang === 'ja';
          if (ja) {
            await select.click();
            await expect(select).toBeFocused();
          }
          await expect(page.locator('html')).toHaveAttribute('lang', lang);
          await checkToolbar(page, packed, ja);
          const ui = (await page.locator('body').innerText()).replaceAll(title, '');
          expect.soft(ui).not.toMatch(/\b(?:common|view|edit|import|shared|audio|pins|server)\.[\w.]+|\{\w+\}/);
          if (!ja) expect.soft(ui).not.toMatch(/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u);
          if (mode === 'shared') {
            await expect(page.locator('#shared-help-open-btn')).toHaveAccessibleName(ja ? '使い方' : 'Help');
          } else if (mode !== 'preview') {
            await expect(page.locator('#more-menu-toggle')).toHaveAccessibleName(ja ? 'その他の操作' : 'More actions');
          }
          if (width === 1280 && (mode === 'edit' || mode === 'preview')) {
            const label = mode === 'edit' ? (ja ? 'プレビュー' : 'Preview') : (ja ? '編集に戻る' : 'Back to editing');
            await expect(page.locator('#edit-toggle')).toHaveAccessibleName(label);
          }
          if (width === 1280 && mode === 'edit') {
            await expect(page.locator('#share-open-btn')).toHaveAccessibleName(ja ? '共有リンク管理' : 'Manage share links');
            await expect(page.locator('#data-toggle')).toHaveAccessibleName(ja ? 'データ管理' : 'Manage data');
          }
          if (mode !== 'shared') {
            await expect(page.locator('#side-unplaced .empty-note')).toHaveText(ja ? '未配置ピンはありません。' : 'No unplaced pins.');
          }
          const marker = page.locator('.leaflet-marker-icon');
          await marker.hover();
          const tooltip = page.locator('.leaflet-tooltip');
          await expect(tooltip).toBeVisible();
          expect.soft(await tooltip.textContent(), 'Marker tooltip treats the title as text').toBe(title);
          expect.soft(await tooltip.locator('img').count()).toBe(0);
          await marker.click();
          const card = page.locator('.dtp-pin-card');
          await expect(card.locator('.dtp-pin-title')).toHaveText(title);
          await expect(card.locator('img[onerror]')).toHaveCount(0);
          const play = card.getByRole('button', { name: ja ? '音声を再生' : 'Play audio', exact: true });
          await expect(play).toBeVisible();
          await expect(card.locator('audio')).toHaveCount(0);
          await page.locator('.dtp-stop-close').click();
          await expect(card).toHaveCount(0);
        }
        expect(errors).toEqual([]);
        expect(await page.evaluate(() => [window.injected, __gasMock.calls])).toEqual([undefined, []]);
      });
    }
  }
}

for (const mode of ['edit', 'shared']) {
  test(mode + ' keeps the narrow toolbar usable when tiles fail', async ({ page }) => {
    await openMap(page, mode, 375, true, true);
    const retry = page.locator('.dtp-map-retry');
    await expect(retry).toBeVisible();
    await expect(retry).toHaveAccessibleName('Map failed to load Retry');
    await checkBounds(page);
    await page.locator('#language-picker').click();
    await expect(retry).toHaveAccessibleName('地図読込失敗 再試行');
    await checkBounds(page);
  });
}

for (const variant of ['none', 'en', 'ja']) {
  test('import preview preserves text and localizes palette and status for ' + variant, async ({ page }) => {
    await page.goto(variant === 'none' ? '/production-edit?pack=none' : '/production-edit');
    const ja = variant === 'ja';
    if (ja) await page.locator('#language-picker').click();
    await page.evaluate(title => {
      const job = ImportJobCore.createJob({ id: 'preview', items: [{ id: 'item', title, status: '完了' }] });
      ImportPreviewUI.open({ job, loadInputPresets: async () => [], getInputPresets: () => [] });
    }, title);
    await expect(page.locator('#import-preview-edit-title')).toHaveValue(title);
    await expect(page.locator('#import-preview-list')).toContainText(title);
    await expect(page.locator('#import-preview-list img[onerror]')).toHaveCount(0);
    await expect(page.locator('#import-preview-edit-color [data-pin-color="#ff5722"]')).toHaveAccessibleName(ja ? '朱' : 'Deep orange');
    await expect(page.locator('#import-preview-edit-icon [data-pin-icon="warning"]')).toHaveAccessibleName(ja ? '注意' : 'Warning');
    await expect(page.locator('#import-preview-edit-status')).toHaveValue('done');
    await expect(page.locator('#import-preview-edit-status option:checked')).toHaveText(ja ? '完了' : 'Done');
    expect(await page.evaluate(() => window.injected)).toBeUndefined();
  });
}

for (const lang of ['en', 'ja']) {
  test('route save failures give localized guidance without exception text in ' + lang, async ({ page }) => {
    await page.goto('/production-edit');
    if (lang === 'ja') await page.locator('#language-picker').click();
    await page.evaluate(() => {
      __gasMock.enqueue('saveRouteGroup', { failure: 'internal-only-marker' });
      return saveRouteGroupQueued('sample', { id: 'sample', name: '観察' }, null);
    });
    const message = page.locator('#app-notification-message');
    await expect(message).toBeVisible();
    expect(await message.innerText()).not.toMatch(/internal-only-marker|No tracks yet|\{error\}/);
    await expect(message).toContainText(lang === 'ja' ? /[ぁ-んァ-ン一-龥]/ : /[A-Za-z]/);
  });
}
