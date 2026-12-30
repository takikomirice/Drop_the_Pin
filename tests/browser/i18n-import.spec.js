const { test, expect } = require('@playwright/test');

async function setLanguage(page, code) {
  await page.evaluate(language => DtpI18n.setLanguage(language), code);
}

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});

for (const suffix of ['', '?pack=none']) {
  test('CSV preview preserves edits and retries only the failed pin ' + suffix, async ({ page }) => {
    await page.goto('/production-edit' + suffix);
    await page.evaluate(() => {
      const job = CsvPinInterchangeCore.buildImportJob('schemaVersion,title,status\n1,写真,完了\n1,<b>test</b>,保留');
      const calls = window.attempts = [];
      window.flow = ImportFlowController.create({
        concurrency: 1,
        processItem: async item => {
          calls.push(item.status);
          if (calls.length === 1) await new Promise(resolve => { window.resumeFirst = resolve; });
          if (calls.length === 2) throw Object.assign(new Error('temporary'), { retryable: true });
        }
      });
      flow.open({ job, completionKind: 'pin', closePolicy: 'discard-only', loadInputPresets: () => [] });
    });
    const field = page.locator('#import-preview-edit-title');
    const message = page.locator('#import-preview-completion-message');
    await expect(page.locator('#import-preview-job-status')).toHaveText('Preparing');
    await expect(page.locator('#import-preview-list b')).toHaveCount(0);
    await field.fill('入力中');
    await setLanguage(page, 'ja');
    await expect(field).toBeFocused();
    await expect(field).toHaveValue('入力中');
    await expect(page.locator('#import-preview-job-status')).toHaveText(suffix ? 'Preparing' : '準備中');
    await page.evaluate(() => { window.pending = flow.start(); });
    await expect.poll(() => page.evaluate(() => attempts.length)).toBe(1);
    await setLanguage(page, 'en');
    await expect(page.locator('#import-preview-job-status')).toHaveText('Processing');
    await page.evaluate(async () => { resumeFirst(); await pending; });
    await expect(message).toContainText('Succeeded: 1, failed: 1');
    await setLanguage(page, 'ja');
    await expect(message).toContainText(suffix ? 'Only failed items' : '失敗した項目だけ再試行できます');
    await page.evaluate(() => flow.retryFailed());
    await expect(message).toHaveText(suffix ? 'Saved 2 pins' : '2件のピンを登録しました');
    await setLanguage(page, 'en');
    await expect(message).toHaveText('Saved 2 pins');
    expect(await page.evaluate(() => attempts)).toEqual(['done', 'on_hold', 'on_hold']);
  });

  test('GPX route metadata and resumed saves survive language changes ' + suffix, async ({ page }) => {
    await page.goto('/production-edit' + suffix);
    await page.evaluate(async () => {
      const xml = '<gpx version="1.1" xmlns="http://www.topografix.com/GPX/1/1"><trk><trkseg>'
        + ['00:00:00', '00:00:05', '04:00:05', '04:00:10'].map((time, i) =>
          '<trkpt lat="35.' + i + '" lon="139.1"><time>2026-07-20T' + time + 'Z</time></trkpt>').join('')
        + '</trkseg></trk></gpx>';
      const calls = window.saves = [];
      const notified = window.notified = [];
      window.routes = TrackFileImportUI.create({
        state: {}, adapters: [GpxTrackImportAdapter], documentApi: document,
        canUse: () => true, isSettingsOpen: () => true,
        callGAS: async (method, payload) => {
          if (method !== 'saveTrackBundle') throw new Error(method);
          calls.push(payload);
          if (calls.length === 2) return { ok: false, errorCode: 'TRACK_STORAGE_BUSY' };
          return { ok: true, deduplicated: calls.length === 3, track: { ...payload, orderIndex: 0 } };
        },
        onSaved: track => notified.push(track.name)
      });
      await routes.forKind('gpx').handleFileSelected({ target: { files: [new File([xml], '縦走.gpx')] } });
    });
    const name = page.locator('#track-import-preview-name');
    const stats = page.locator('#track-import-preview-stats');
    await expect(stats).toContainText('Interruptions: 1');
    await name.fill('山歩き');
    await setLanguage(page, 'ja');
    await expect(name).toBeFocused();
    await expect(name).toHaveValue('山歩き');
    await expect(stats).toContainText(suffix ? 'Routes: 2' : '生成ルート 2件');
    expect(await page.evaluate(() => routes.save())).toBe(false);
    await expect(page.locator('#track-import-preview-error')).toContainText(suffix ? 'Already saved: 1' : '1件は保存済みです');
    await setLanguage(page, 'en');
    await expect(page.locator('#track-import-preview-error')).toContainText('Stopped at route 2 of 2');
    expect(await page.evaluate(() => routes.retry())).toBe(true);
    await setLanguage(page, 'ja');
    const result = await page.evaluate(() => ({ saves, notified }));
    expect(result.saves).toHaveLength(3);
    expect(result.saves[1]).toEqual(result.saves[2]);
    expect(result.saves[0].segments[0].points[0].lng).toBe(139.1);
    expect(result.notified).toEqual(['山歩き(1/2)', '山歩き(2/2)']);
  });
}

test('viewer gets translated route labels and escaped route names without import messages', async ({ page }) => {
  await page.goto('/production-edit?viewer');
  const popup = () => page.evaluate(() => buildRouteInfoPopup({ name: '<img>道路' },
    { distanceLabel: '1 m', methodLabel: 'GPS', pointCount: 1, fallback: true }).outerHTML);
  expect(await popup()).toContain('1 point');
  await setLanguage(page, 'ja');
  expect(await popup()).toContain('1地点');
  expect(await popup()).toContain('&lt;img&gt;道路');
  expect(await page.evaluate(() => DtpI18n.t('import.preview.start'))).toBe('import.preview.start');
});

test('Drive selection, focus and file names survive a language change without another request', async ({ page }) => {
  const { descriptor } = require('../drive-photo-import-client-harness');
  await page.goto('/production-edit');
  await page.evaluate(photo => {
    __gasMock.enqueue('listDrivePhotoImportFolder', {
      response: { ok: true, folder: { id: '', name: '写真', isRoot: true },
        parent: null, folders: [], photos: [photo], ignoredUnsupportedFileCount: 0,
        counts: { folders: 0, photos: 1 } }
    });
    openAddMenu();
  }, descriptor({ name: '<b>観察.jpg' }));
  await page.locator('#drive-photo-import-button').click();
  const checkbox = page.locator('#drive-photo-import-photo-list input');
  await checkbox.check();
  await checkbox.focus();
  await expect(checkbox).toHaveAccessibleName('Select <b>観察.jpg');
  await setLanguage(page, 'ja');
  await expect(checkbox).toHaveAccessibleName('<b>観察.jpgを選択');
  await expect(checkbox).toBeFocused();
  await expect(checkbox).toBeChecked();
  await expect(page.locator('#drive-photo-import-photo-list b')).toHaveCount(0);
  await setLanguage(page, 'en');
  await expect(page.locator('#drive-photo-import-confirm')).toHaveText('Load 1 photo');
  expect(await page.evaluate(() => __gasMock.calls.length)).toBe(1);
});

test('failed rows and file errors refresh without repeating operations', async ({ page }) => {
  await page.goto('/production-edit');
  await page.evaluate(async () => {
    const job = CsvPinInterchangeCore.buildImportJob('schemaVersion,title,status\n1,写真,unknown');
    ImportPreviewUI.open({ job, loadInputPresets: () => [] });
    window.notifications = [];
    const file = new File(['bad'], 'invalid.txt');
    const ui = GeoJsonInterchangeUI.create({
      state: {}, documentApi: document, canUse: () => true, isSettingsOpen: () => true,
      onError: message => { notifications.push(message); setGeoJsonOperationError(message); }
    });
    await ui.importFile(file);
  });
  const row = page.locator('#import-preview-item-error');
  const file = page.locator('#geojson-operation-error');
  await expect(row).toContainText('CSV row 2: Check the status.');
  await expect(file).toHaveText('Select a GeoJSON or JSON file.');
  const calls = await page.evaluate(() => notifications.length);
  await setLanguage(page, 'ja');
  await expect(row).toContainText('CSV 2行目: 状態を確認してください。');
  await expect(file).toHaveText('GeoJSONまたはJSONファイルを選択してください。');
  await setLanguage(page, 'en');
  await expect(row).toContainText('CSV row 2: Check the status.');
  expect(await page.evaluate(() => notifications.length)).toBe(calls);
});

test('an open Leaflet route popup changes language without resetting zoom or requesting data', async ({ page }) => {
  await page.goto('/map-edit?viewer');
  await page.evaluate(() => {
    const viewerMap = __productionEdit.map;
    viewerMap.setView([35, 139], 13);
    const layer = L.layerGroup().addTo(viewerMap);
    attachRouteInfoHitPolyline(layer, [[35, 139], [35.01, 139.01]], { name: '散歩', routeMode: 'road' },
      { pointCount: 2, distanceLabel: '1 km', fallback: true });
    layer.getLayers()[0].openPopup([35, 139]);
  });
  const popup = page.locator('.route-info-popup-body');
  await expect(popup).toContainText('2 points');
  await setLanguage(page, 'ja');
  await expect(popup).toContainText('2地点');
  await expect(popup).toContainText('道路取得失敗');
  await setLanguage(page, 'en');
  await expect(popup).toContainText('Road routing failed');
  expect(await page.evaluate(() => [__productionEdit.map.getZoom(), __gasMock.calls.length])).toEqual([13, 0]);
});
