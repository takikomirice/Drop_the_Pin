const {test, expect} = require('@playwright/test');
const {glassRoute} = require('../fixtures/glass-route');

test.use({colorScheme: 'light', viewport: {width: 1440, height: 900}});
test.beforeEach(async ({page, baseURL}) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.fulfill({contentType:'image/svg+xml',
      body:'<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256"><rect width="256" height="256" fill="#e6ebeb" stroke="#dce4e4"/></svg>'}));
});

async function open(page, mode, query = '') {
  await page.goto('/map-' + mode + query);
  const {pins, sharedPinIds} = glassRoute();
  await page.evaluate(async pins => {
    if (window.__productionShared) {
      __gasMock.enqueue('getSharedViewData', {response:{ok:true, pins}});
      await __productionShared.initializeSharedView();
    } else {
      const api = __productionEdit;
      api.state.narrowView = matchMedia('(max-width: 640px)').matches;
      api.state.pins = pins;
      api.map.setView([35,139], 14);
      api.renderAccessMode();
      api.renderPins();
      renderSidePanel();
    }
  }, pins.filter(pin => sharedPinIds.includes(pin.id)));
}

for (const mode of ['edit', 'shared']) {
  test(mode + ' follows the system only until explicitly set, including after reload', async ({page}) => {
    await open(page, mode);
    const root = page.locator('html');
    await page.emulateMedia({colorScheme:'dark'});
    await expect(root).toHaveAttribute('data-theme', 'dark');
    const theme = page.locator('#glass-options .glass-theme');
    await theme.click();
    await expect(root).toHaveAttribute('data-theme', 'light');
    await theme.click();
    await page.emulateMedia({colorScheme:'light'});
    await open(page, mode);
    await expect(root).toHaveAttribute('data-theme', 'dark');
    await theme.click();
    await expect(root).toHaveAttribute('data-theme', 'light');
    await page.emulateMedia({colorScheme:'dark'});
    await expect(root).toHaveAttribute('data-theme', 'dark');
    await expect(page.locator('.dtp-osm').first()).toHaveCSS('filter', /invert/);
  });

  test(mode + ' keyboard, fixed circle, English only and fullscreen rejection', async ({page}) => {
    await page.addInitScript(() => { Element.prototype.requestFullscreen = () => Promise.reject(Error()); });
    await open(page, mode, '?pack=none');
    const fold = page.locator('#glass-fold');
    await expect(fold).toBeVisible();
    await expect(page.locator('#language-picker')).toBeHidden();
    const before = await fold.boundingBox();
    await fold.press('Enter');
    await expect(page.locator('#glass-options')).toBeHidden();
    expect(await fold.boundingBox()).toEqual(before);
    await fold.press('Space');
    await expect(page.locator('.dtp-map-toggle')).toBeFocused();
    await page.keyboard.press('Escape');
    await expect(fold).toBeFocused();
    await expect(fold).toHaveAttribute('aria-expanded','false');
    await fold.click();
    await page.evaluate(() => {
      const map = window.__productionEdit?.map || __productionShared.ensureSharedMap();
      window.mapClicks = 0;
      map.on('click', () => window.mapClicks++);
    });
    const full = page.locator('#glass-options .glass-full');
    await full.click();
    await expect(full).toHaveAttribute('aria-pressed','true');
    await expect(page.locator('#side-panel, #shared-side-panel')).toBeHidden();
    await page.keyboard.press('Escape');
    await expect(full).toHaveAttribute('aria-pressed','false');
    await expect(page.locator('#side-panel, #shared-side-panel')).toBeVisible();
    await expect(full).toBeFocused();
    await full.click();
    await page.locator('#glass-restore').click();
    await expect(full).toHaveAttribute('aria-pressed','false');
    expect(await page.evaluate(() => window.mapClicks)).toBe(0);
  });

  for (const width of [1440, 390]) test(mode + ' glass frame and map credits at ' + width, async ({page}) => {
    const mobile = width === 390;
    await page.setViewportSize({width, height:mobile ? 844 : 900});
    await open(page, mode);
    const panel = page.locator('#side-panel, #shared-side-panel');
    await expect.poll(async () => Math.round((await panel.boundingBox()).x)).toBe(mobile ? 0 : 20);
    const box = await panel.boundingBox();
    expect(Math.abs(box.y - (mobile ? 490 : 20))).toBeLessThan(8);
    expect(Math.abs(box.width - 389)).toBeLessThan(8);
    const fold = page.locator('#glass-fold');
    const spot = await fold.boundingBox();
    expect(spot.x).toBeCloseTo(mobile ? 332 : 1372, 0);
    expect(spot.y).toBeCloseTo(mobile ? 89 : 20, 0);
    await fold.click();
    expect(await fold.boundingBox()).toEqual(spot);
    await fold.click();
    for (const selector of ['#language-picker','.glass-theme','.glass-full','#glass-fold','.dtp-map-toggle',
      '.leaflet-control-zoom-in','.leaflet-control-zoom-out','.leaflet-control-attribution a','.leaflet-control-scale']) {
      const item = page.locator(selector).first();
      await expect(item).toBeInViewport({ratio:1});
      const rect = await item.boundingBox();
      if (mobile) expect(rect.y + rect.height).toBeLessThanOrEqual(box.y + 1);
      else expect(rect.x).toBeGreaterThan(box.x + box.width);
    }
    await expect(panel).toHaveCSS('backdrop-filter',/blur\(5px\)/);
    await page.emulateMedia({colorScheme:'dark'});
    await expect(panel).toHaveCSS('backdrop-filter',/blur\(7px\)/);
    if (mobile && mode === 'shared') {
      const contrast = await page.locator('.dtp-cluster').first().evaluate(el => {
        const css = getComputedStyle(el);
        const luminance = rgb => rgb.match(/\d+/g).map(channel => Number(channel) / 255)
          .map(v => v <= .04045 ? v / 12.92 : ((v + .055) / 1.055) ** 2.4)
          .reduce((sum,v,i) => sum + v * [.2126,.7152,.0722][i], 0);
        const a = luminance(css.color), b = luminance(css.backgroundColor);
        return (Math.max(a,b) + .05) / (Math.min(a,b) + .05);
      });
      expect(contrast).toBeGreaterThanOrEqual(4.5);
    }
    await page.emulateMedia({forcedColors:'active'});
    await expect(panel).toHaveCSS('backdrop-filter','none');
  });
}

test('layout and permissions are independent, and an upload survives display changes', async ({page}) => {
  await page.setViewportSize({width:761, height:844});
  await open(page,'edit');
  await page.locator('#panel-toggle').click();
  const panel = page.locator('#side-panel');
  await expect.poll(async () => (await panel.boundingBox()).x).toBe(20);
  await page.setViewportSize({width:760,height:844});
  await expect.poll(async () => (await panel.boundingBox()).width).toBe(760);
  await page.setViewportSize({width:641,height:844});
  await expect(page.locator('#share-open-btn')).toBeVisible();
  expect(await page.evaluate(() => [canEdit(), canEditRouteControls()])).toEqual([true,true]);
  await page.evaluate(() => {
    document.documentElement.requestFullscreen = undefined;
    __productionEdit.state.selectedPinIds.add('tower');
    __gasMock.enqueue('listInputPresets',{response:{ok:true,presets:[]}});
    __gasMock.enqueue('getRootFolderContents',{response:{ok:true,folders:[]}});
    openUploadModal();
  });
  await page.locator('#upload-title').fill('draft');
  await page.locator('#file-input').setInputFiles({name:'tower.png',mimeType:'image/png',
    buffer:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=', 'base64')});
  const snapshot = () => page.evaluate(() => {
    const {map,state} = __productionEdit;
    return [map.getCenter(),map.getZoom(),[...state.selectedPinIds],state.upload.originalFile.name];
  });
  const before = await snapshot();
  const dialog = page.locator('#upload-overlay');
  await dialog.locator('.language-picker').click();
  await dialog.locator('.glass-theme').click();
  await dialog.locator('.glass-full').click();
  await dialog.locator('.glass-full').click();
  expect(await snapshot()).toEqual(before);
  await dialog.locator('#upload-preview-mode').click({timeout:2500});
  await expect(dialog).toBeHidden();
  await page.locator('#edit-toggle').click();
  await expect(dialog).toBeVisible();
  expect(await snapshot()).toEqual(before);
  await page.setViewportSize({width:640,height:844});
  await expect(dialog).toBeHidden();
  await expect(page.locator('#share-open-btn')).toBeHidden();
  expect(await page.evaluate(() => [canEdit(), canEditRouteControls()])).toEqual([false,true]);
  await page.setViewportSize({width:641,height:844});
  await expect(page.locator('#upload-title')).toHaveValue('draft');
  await expect(page.locator('#upload-submit')).toBeInViewport();
  expect((await snapshot())[3]).toBe('tower.png');
});

test('edit address warning and preview never sit behind floating buttons', async ({page}) => {
  await open(page, 'edit');
  for (const width of [1440,1280,1024,761,760,641,640,390,320]) {
    await page.setViewportSize({width, height:844});
    for (const lang of ['ja','en']) {
      await page.evaluate(lang => DtpI18n.setLanguage(lang), lang);
      if (width > 640) {
        await page.locator('#edit-toggle').click({trial:true});
        const preview = await page.locator('#edit-toggle').boundingBox();
        const bar = await page.locator('#topbar').boundingBox();
        expect(preview.x + preview.width).toBeLessThanOrEqual(bar.x + bar.width);
      } else {
        const warning = page.locator('#edit-address-warning');
        await expect(warning).toBeInViewport({ratio:1});
        const rect = await warning.boundingBox();
        expect(rect.y + rect.height).toBeLessThan((await page.locator('#glass-controls').boundingBox()).y);
      }
    }
  }
});

for (const mode of ['edit','shared']) test(mode + ' cycles the display buttons at 320px', async ({page}) => {
  await page.setViewportSize({width:320, height:568});
  await open(page, mode);
  const controls = page.locator('#glass-controls');
  await expect(controls.locator('select, [aria-haspopup]')).toHaveCount(0);
  const buttons = controls.locator('button:visible');
  await expect(buttons).toHaveCount(5);
  for (const [index, selector] of ['.dtp-map-toggle','#language-picker','.glass-theme','.glass-full','#glass-fold'].entries()) {
    const button = controls.locator(selector);
    expect(await buttons.nth(index).evaluate((el, selector) => el.matches(selector), selector)).toBe(true);
    const box = await button.boundingBox();
    expect(Math.min(box.width, box.height)).toBeGreaterThanOrEqual(44);
    await button.click({trial:true});
  }
  const map = controls.locator('.dtp-map-toggle');
  await expect(map).toHaveAttribute('value', 'osm');
  await map.press('Enter');
  await expect(map).toHaveAttribute('value', 'japan-terrain');
  await expect(map).toHaveAccessibleName(/Shaded relief.*Standard map/);
  await map.press('Space');
  await expect(map).toHaveAttribute('value', 'osm');
  await page.keyboard.press('Tab');
  await expect(controls.locator('#language-picker')).toBeFocused();
  await page.keyboard.press('Space');
  await expect(map).toHaveAccessibleName(/通常地図.*陰影起伏図/);
  await page.keyboard.press('Enter');
  await expect(map).toHaveAccessibleName(/Standard map.*Shaded relief/);
  await controls.locator('.glass-full').click();
  const restore = page.locator('#glass-restore');
  await expect(restore).toBeVisible();
  const box = await restore.boundingBox();
  expect(box.x + box.width).toBeLessThan((await controls.boundingBox()).x);
  await restore.click();
  await expect(restore).toBeHidden();
  await expect(controls.locator('.glass-full')).toBeFocused();
});
