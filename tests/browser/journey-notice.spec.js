const { test, expect } = require('@playwright/test');
const { startExample } = require('./journey-example');
const fs = require('node:fs');
const path = require('node:path');

test.use({ trace: 'off', serviceWorkers: 'block' });

async function openJourney(page, baseURL, options) {
  const h = await startExample(page, baseURL, options);
  const by = key => page.locator('#journey-' + key);
  const width = page.viewportSize().width;
  if (width === 641) await page.locator('#panel-toggle').click();
  if (width === 390) await page.locator('#mobile-sheet-route-tab').click();
  await by('open').click();
  await by('choice').selectOption(h.id);
  await expect(by('revision')).toHaveText('v1');
  const bottom = () => by('panel').evaluate(p => { p.scrollTop = p.scrollHeight; });
  return { h, by, bottom };
}

async function protectedExit(page) {
  return page.evaluate(() => !window.dispatchEvent(new Event('beforeunload', { cancelable:true })));
}

async function measure(page, key, name) {
  const metrics = await page.locator('#journey-panel').evaluate((panel, key) => {
    const header = panel.querySelector('header').getBoundingClientRect();
    const footer = panel.querySelector('footer').getBoundingClientRect();
    const rect = el => {
      const { top, bottom, left, right, width, height } = el.getBoundingClientRect();
      const hit = [top + 1, top + height / 2, bottom - 1].every(y =>
        el.contains(document.elementFromPoint(left + width / 2, y)));
      return { top, bottom, left, right, hit };
    };
    const controls = [...panel.querySelectorAll('header button,footer button')]
      .filter(el => !el.hidden).map(el => ({ id:el.id, ...rect(el) }));
    return {
      start:header.bottom, end:footer.top, controls, scroll:panel.scrollTop,
      available:panel.clientHeight - header.height - footer.height,
      overflow:panel.scrollWidth - panel.clientWidth, width:innerWidth,
      notice:key && rect(panel.querySelector('#journey-' + key))
    };
  }, key);
  const dir = process.env.DTP_NOTICE_OUTPUT;
  if (dir) {
    fs.mkdirSync(dir, { recursive:true });
    fs.writeFileSync(path.join(dir, name + '.json'), JSON.stringify(metrics));
    await page.screenshot({ path:path.join(dir, name + '.png'), animations:'disabled' });
  }
  expect(metrics.overflow).toBe(0);
  for (const button of metrics.controls) {
    expect(button.hit, button.id).toBe(true);
    expect(button.left).toBeGreaterThanOrEqual(0);
    expect(button.right).toBeLessThanOrEqual(metrics.width);
  }
  if (key) {
    const { notice } = metrics;
    expect.soft(notice.top, key).toBeGreaterThanOrEqual(metrics.start);
    expect.soft(notice.bottom, key).toBeLessThanOrEqual(metrics.end);
    expect.soft(notice.hit, key).toBe(true);
  }
  return metrics;
}

for (const language of ['ja','en']) for (const theme of ['light','dark']) for (const width of [1440,641,390]) {
  const name = [language, theme, width].join('-');
  test('full journey notices remain between sticky controls ' + name, async ({ page, baseURL }) => {
    await page.setViewportSize({ width, height:width === 1440 ? 900 : 844 });
    const edit = width > 640;
    const { h, by, bottom } = await openJourney(page, baseURL, { language, theme, mode:edit?'edit':'viewer' });
    await bottom();
    const initial = await measure(page, '', name + '-bottom');
    if (edit) {
      expect(initial.scroll).toBeGreaterThan(0);
      h.audit.before = w => { if (w.name === 'journey_stops') throw Error('interrupted'); };
      await by('save').click();
      await expect(by('save')).toHaveText(language === 'ja' ? '同じ内容で再送' : 'Resend unchanged');
      await expect(by('status')).toHaveRole('status');
      await expect(by('status')).toContainText(language === 'ja' ? '保存結果が不明' : 'Save unverified');
      await expect(by('inputs')).toHaveJSProperty('disabled', true);
      await expect(by('name')).toBeDisabled();
      expect(await protectedExit(page)).toBe(true);
      const failed = await measure(page, 'status', name + '-retry');
      expect(failed.available).toBe(initial.available);
      h.audit.before = null;
    } else {
      await expect(by('save')).toBeHidden();
      await expect(by('editor')).toBeHidden();
    }
    expect(h.api.saveJourney({ ...h.request(), requestId:'second' }).ok).toBe(true);
    h.sheets.journeys.rows.at(-1)[2] = 'broken';
    await bottom();
    await by('reload').click();
    if (edit) await page.locator('#app-confirmation-confirm').click();
    await expect(by('reload')).toBeEnabled();
    await expect(by('warning')).toContainText(language === 'ja' ? 'バックアップ' : 'backup');
    await expect(by('warning')).toBeVisible();
    await expect(by('warning')).toHaveRole('status');
    const loaded = await measure(page, 'warning', name + '-warning');
    expect(loaded.available).toBe(initial.available);
    expect(await protectedExit(page)).toBe(false);
    await expect(by('choice')).toHaveValue(h.id);
    await expect(by('choice').locator('option:disabled[value=""]')).toHaveCount(edit ? 1 : 2);
  });
}

test('a keyboard retry keeps the action reachable and a conflict reveals its explanation', async ({ page, baseURL }) => {
  const { h, by, bottom } = await openJourney(page, baseURL, { language:'en' });
  await by('point').fill('2');
  await by('manual').click();
  h.audit.before = w => { if (w.name === 'journey_stops') throw Error('interrupted'); };
  await bottom();
  await by('save').press('Enter');
  await expect(by('save')).toHaveText('Resend unchanged');
  await expect(by('save')).toBeEnabled();
  expect.soft(await by('save').evaluate(el => document.activeElement === el)).toBe(true);
  h.audit.before = null;
  await by('save').press('Enter');
  await expect(by('revision')).toHaveText('v2');
  expect(await protectedExit(page)).toBe(false);
  expect(h.read(h.id).stops[0]).toMatchObject({ match:'manual', pointIndex:1 });
  expect(h.api.saveJourney(h.update(h.request(), {id:h.id, revision:2})).ok).toBe(true);
  await bottom();
  await by('save').press('Enter');
  await expect(by('status')).toContainText('Changed elsewhere');
  await measure(page, 'status', 'conflict');
  await expect(by('point')).toBeEnabled();
  expect(await protectedExit(page)).toBe(false);
  await bottom();
  await by('offset').fill('+09:00');
  await expect(by('offset')).toBeFocused();
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(by('offset')).toHaveValue('+09:00');
  await expect(by('offset')).toBeFocused();
  expect(await by('panel').evaluate(panel => panel.scrollTop)).toBeGreaterThan(0);
});

test('an ordinary reload preserves scroll and does not steal focus after a pending save', async ({ page, baseURL }) => {
  const { by, bottom } = await openJourney(page, baseURL, { language:'ja' });
  await bottom();
  const scroll = () => by('panel').evaluate(panel => panel.scrollTop);
  const start = await scroll();
  expect(start).toBeGreaterThan(0);
  await by('reload').press('Enter');
  await expect(by('reload')).toBeEnabled();
  await expect(by('reload')).toBeFocused();
  expect(await scroll()).toBe(start);
  await page.evaluate(() => {
    const original = window.journeyServer;
    window.journeyServer = (method, data) => new Promise(resolve => {
      window.completeSave = () => {
        window.journeyServer = original;
        resolve(original(method, data));
      };
    });
  });
  await by('save').press('Enter');
  await page.waitForFunction(() => !!window.completeSave);
  await expect(by('reload')).toBeDisabled();
  expect(await protectedExit(page)).toBe(true);
  // The export row disappears during the request, reducing the scroll range.
  const pendingBottom = await by('panel').evaluate(p => p.scrollHeight - p.clientHeight);
  expect(await scroll()).toBe(Math.min(start, pendingBottom));
  await page.locator('#glass-fold').focus();
  await expect(page.locator('#glass-fold')).toBeFocused();
  await page.evaluate(() => window.completeSave());
  await expect(by('revision')).toHaveText('v2');
  await expect(page.locator('#glass-fold')).toBeFocused();
  expect(await protectedExit(page)).toBe(false);
  expect(await scroll()).toBeGreaterThanOrEqual(Math.min(start, pendingBottom));
});
