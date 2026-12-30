const { test, expect } = require('@playwright/test');

const title = 'Point <b>北</b> & "South"';
const pin = { id: 'p', title, lat: 35, lng: 139, tags: [], links: [],
  color: '#22643d', icon: 'default', updatedAt: 'before' };

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
  await page.goto('/map-edit');
  await page.evaluate(pin => {
    const { state, map, renderAccessMode } = __productionEdit;
    state.pins = [pin];
    renderAccessMode();
    map.setView([35, 139], 15);
    renderSidePanel(renderPins());
  }, pin);
});

test.afterEach(async ({ page }) => {
  expect(await page.evaluate(() => [__runtime.pageErrors, __runtime.unhandledRejections])).toEqual([[], []]);
});

for (const method of ['movePin', 'unplacePin']) {
  test(method + ' distinguishes reload, wait and retry without exposing server details', async ({ page }) => {
    const placing = method === 'movePin';
    if (placing) await page.evaluate(() => beginPlacement({ mode: 'existing', pinId: 'p' }));
    for (const [code, en, ja] of [
      ['PIN_UPDATE_CONFLICT', /reload/, /再読み込み/],
      ['SPREADSHEET_MUTATION_BUSY', /shortly/, /少し待って/],
      ['UNKNOWN', /Retry if the location/, /位置が変わっていなければ再試行/],
      [null, /Retry if the location/, /位置が変わっていなければ再試行/]
    ]) {
      await page.evaluate(({ method, code }) => {
        const error = 'private stack';
        __gasMock.enqueue(method, code ? { response: { ok: false, errorCode: code, error } } : { failure: error });
        if (method === 'unplacePin') __productionEdit.state.contextPinId = 'p';
        document.getElementById(method === 'movePin' ? 'placement-confirm' : 'pin-menu-unplace').click();
      }, { method, code });
      const message = page.locator('#app-notification-message');
      await expect(message).toBeVisible();
      for (const [language, expected] of [['en', en], ['ja', ja]]) {
        await page.evaluate(lang => DtpI18n.setLanguage(lang), language);
        const text = await message.textContent();
        expect.soft(text, String(code)).toMatch(expected);
        expect(text).not.toContain('private');
      }
      await page.locator('#app-notification-close').click();
      if (placing) await expect(page.locator('#placement-confirm')).toBeEnabled();
      expect(await page.evaluate(() => __productionEdit.state.pins[0])).toMatchObject(pin);
    }
  });
}

for (const source of ['marker', 'list']) {
  test(source + ' deletion describes only attached media across language changes and cancels safely', async ({ page }) => {
    await page.evaluate(() => setupDndDropTargets());
    for (const [photo, audio] of [[false, false], [true, false], [false, true], [true, true]]) {
      await page.evaluate(({ source, photo, audio }) => {
        const { state } = __productionEdit;
        Object.assign(state.pins[0], { fileId: photo ? 'photo' : '', hasAudio: audio });
        const zone = document.getElementById('dnd-delete-zone');
        if (source === 'marker') {
          const marker = state.markers.p;
          marker.fire('dragstart');
          const rect = zone.getBoundingClientRect();
          state.pointerX = rect.left + rect.width / 2;
          state.pointerY = rect.top + rect.height / 2;
          marker.setLatLng([36, 140]).fire('dragend');
        } else {
          state.draggedPinId = 'p';
          zone.dispatchEvent(new DragEvent('drop'));
        }
      }, { source, photo, audio });
      const message = page.locator('#delete-message');
      await expect(message).toBeVisible();
      for (const lang of ['ja', 'en']) {
        await page.evaluate(lang => DtpI18n.setLanguage(lang), lang);
        const text = await message.textContent();
        expect(text).toMatch(lang === 'ja' ? /削除/ : /delet/i);
        expect(text.includes(lang === 'ja' ? '写真' : 'photo')).toBe(photo);
        expect.soft(text.includes(lang === 'ja' ? '音声' : 'audio'), text).toBe(audio);
        expect(text.includes(lang === 'ja' ? 'ゴミ箱' : 'trash')).toBe(photo || audio);
      }
      await page.locator('#delete-cancel').click();
      await expect(message).toBeHidden();
      expect(await page.evaluate(() => {
        const { state } = __productionEdit;
        return [state.contextPinId, state.pins.length, state.markers.p.getLatLng(), __gasMock.calls.length];
      })).toEqual([null, 1, { lat: 35, lng: 139 }, 0]);
    }
  });
}

test('temporary markers identify placement and keep keyboard movement across languages', async ({ page }) => {
  for (const mode of ['existing', 'new']) {
    await page.evaluate(({ mode, pin }) => beginPlacement(mode === 'existing'
      ? { mode, pinId: pin.id } : { mode, draft: pin }), { mode, pin });
    const marker = page.locator('.leaflet-marker-icon').last();
    const confirm = page.locator('#placement-confirm');
    for (const [lang, label] of [['ja', '配置中のピン：'], ['en', 'Placing pin: ']]) {
      await page.evaluate(lang => DtpI18n.setLanguage(lang), lang);
      await expect(marker).toHaveAccessibleName(label + title);
      await expect(confirm).toBeFocused();
      const before = await page.evaluate(() => __productionEdit.state.placement.marker.getLatLng().lng);
      await page.keyboard.press('ArrowRight');
      expect(await page.evaluate(() => __productionEdit.state.placement.marker.getLatLng().lng)).toBeGreaterThan(before);
    }
    await page.locator('#placement-cancel').click();
    await expect(page.locator('.leaflet-marker-icon')).toHaveCount(1);
  }
});

test('row controls keep action names and describe their own title after redraw', async ({ page }) => {
  await page.evaluate(() => {
    const { state } = __productionEdit;
    state.pins.push({ ...state.pins[0], id: 'other', title: '' });
    renderSidePanel();
  });
  for (const [lang, drag, menu, fallback] of [
    ['ja', 'ピンを並べ替え', 'ピンのメニューを開く', '(無題)'],
    ['en', 'Reorder pins', 'Open pin menu', '(Untitled)']
  ]) {
    await page.evaluate(lang => DtpI18n.setLanguage(lang), lang);
    for (const [id, description] of [['p', title], ['other', fallback]]) {
      const row = page.locator('#side-placed .pin-list-row[data-pin-id="' + id + '"]');
      await expect(row.locator('.list-title b')).toHaveCount(0);
      for (const name of [drag, menu]) {
        await expect(row.getByRole('button', { name, exact: true })).toHaveAccessibleDescription(description);
      }
    }
  }
  const row = page.locator('#side-placed .pin-list-row[data-pin-id="p"]');
  await row.locator('.pin-drag-handle').press('Enter');
  await row.locator('.pin-row-menu-btn').press('Enter');
  await expect(page.locator('#pin-menu-overlay')).toBeVisible();
  expect(await page.evaluate(() => [__productionEdit.state.contextPinId, __productionEdit.state.selectedPinIds.size])).toEqual(['p', 0]);
  await page.keyboard.press('Escape');
  await expect(row.locator('.pin-row-menu-btn')).toBeFocused();
});

test('a cancelled bulk warning cannot replace a single pin warning on language change', async ({ page }) => {
  await page.evaluate(() => {
    const { state } = __productionEdit;
    state.pins[0].hasAudio = true;
    state.selectedPinIds.add('p');
    requestBulkDelete();
  });
  const message = page.locator('#delete-message');
  await expect(message).toContainText('photos and audio');
  await page.locator('#delete-cancel').click();
  await page.evaluate(() => {
    const { state } = __productionEdit;
    state.selectedPinIds.clear();
    state.contextPinId = 'p';
    document.getElementById('pin-menu-delete').click();
  });
  await expect(message).toHaveText(await page.evaluate(() => DtpI18n.t('edit.deleteWithAudio')));
  for (const lang of ['ja', 'en']) {
    const expected = await page.evaluate(lang => {
      DtpI18n.setLanguage(lang);
      return DtpI18n.t('edit.deleteWithAudio');
    }, lang);
    expect(await message.textContent()).toBe(expected);
  }
  await page.locator('#delete-cancel').click();
  expect(await page.evaluate(() => __gasMock.calls.filter(c => /delete/i.test(c.method)))).toEqual([]);
});
