const { test, expect } = require('@playwright/test');
const path = require('node:path');

test.use({ trace: 'off', screenshot: 'off', serviceWorkers: 'block' });
const output = process.env.DTP_SCOPE_OUTPUT;
const messages = {
  en: { warning: /cannot open.*sharing settings.*original.*new link/i, disable: 'Disable', remove: 'Delete', stopped: 'Disabled (sharing stopped)' },
  ja: { warning: /共有条件を確認できないため.*開けません.*元の条件.*再発行/, disable: '無効化する', remove: '削除', stopped: '無効（共有停止中）' }
};

async function openList(page, baseURL, width, theme, englishOnly = false) {
  await page.setViewportSize({width, height: 900});
  await page.emulateMedia({colorScheme: theme});
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL ? route.continue() : route.abort());
  await page.goto('/production-edit' + (englishOnly ? '?pack=none' : ''));
  await page.evaluate(() => {
    const api = __productionEdit;
    api.state.initializing = false;
    api.state.narrowView = matchMedia('(max-width:640px)').matches;
    api.renderAccessMode();
    api.state.routeGroups = [{id:'park', name:'Park', pinIds:[]}];
    const link = (label, token, extra) => ({
      label, token, enabled:true, createdAt:'2026-12-29T00:00:00Z',
      url:'https://script.google.com/macros/s/example/exec?view=shared&token=' + token,
      routeTargetsState:'valid', routeTargets:[{type:'pin-route', id:'park'}],
      colors:['#e53935'], tags:['trip'], ...extra
    });
    const active = link('Morning', 'row-a', {scopeUnverified:true, tags:['2026']});
    const stopped = link('Evening', 'row-b', {scopeUnverified:true, tags:[], url:'', enabled:false});
    const revoked = link('Weekend', 'row-c', {scopeUnverified:true, revokedAt:'2026-12-29'});
    const valid = link('Museum', 'row-d');
    const list = items => __gasMock.enqueue('listShareLinks', {response:{ok:true,items}});
    list([active, stopped, revoked, valid]);
    __gasMock.enqueue('setShareLinkEnabled', {response:{ok:true}});
    list([{...active, enabled:false, url:''}, stopped, revoked, valid]);
    __gasMock.enqueue('deleteShareLink', {response:{ok:true}});
    list([stopped, revoked, valid]);
    window.copiedValid = false;
    Object.defineProperty(navigator, 'clipboard', {value:{writeText:async text => { window.copiedValid = text === valid.url; }}});
  });
  await page.locator('#share-open-btn').click();
  const rows = page.locator('#share-links-list .share-link-item');
  await expect(rows).toHaveCount(4);
  return rows;
}

async function capture(page, name) {
  if (!output) return;
  const list = page.locator('#share-links-list');
  await list.evaluate(el => el.scrollIntoView({block:'start'}));
  await page.screenshot({path:path.join(output, name + '.png'), animations:'disabled',
    mask:[page.locator('.share-link-url')], maskColor:'#777'});
}

async function checkRows(rows, lang) {
  const {warning, disable, remove, stopped} = messages[lang];
  for (const i of [0, 1, 2]) {
    const row = rows.nth(i);
    const result = await row.evaluate(el => ({
      url: !!el.dataset.url || /https?:/.test(el.textContent),
      scope: !!el.querySelector('.share-link-tags,.share-link-routes,.color-chip') || /Park|#2026|#trip|\b(OR|AND)\b/.test(el.textContent),
      enabled: /Enabled|有効/.test(el.textContent),
      actions: [...el.querySelectorAll('button')].map(b => b.textContent.trim()),
      overflow: el.scrollWidth > el.clientWidth
    }));
    expect.soft(result).toEqual({url:false, scope:false, enabled:false,
      actions:i === 0 ? [disable, remove] : [remove], overflow:false});
    expect.soft(await row.evaluate(el=>el.querySelector('.share-link-warning')?.textContent || '')).toMatch(warning);
    if (i) expect.soft(await row.locator('.share-link-meta').textContent()).toContain(stopped);
  }
  const normal = rows.nth(3);
  await expect(normal.locator('.share-link-meta')).toContainText(lang === 'ja' ? '有効' : 'Enabled');
  await expect(normal.locator('.share-link-tags')).toHaveText('#trip');
  await expect(normal.locator('.share-link-routes')).toContainText('Park');
  await expect(normal.locator('[data-action=toggle]')).toHaveAttribute('aria-pressed', 'true');
  await expect(normal.locator('[data-action=copy]')).toBeEnabled();
  await expect(normal.locator('[data-action=qr]')).toBeEnabled();
}

for (const theme of ['light','dark']) for (const width of [1440,641]) {
  test('unverified and valid links remain distinct during translation ' + theme + ' ' + width, async ({page,baseURL}) => {
    const rows = await openList(page,baseURL,width,theme);
    await expect(page.locator('html')).toHaveAttribute('data-theme', theme);
    await expect(page.locator('html')).toHaveAttribute('lang','en');
    for (const lang of ['en','ja','en']) {
      await page.evaluate(code => DtpI18n.setLanguage(code),lang);
      await capture(page, lang + '-' + theme + '-' + width);
      await checkRows(rows,lang);
    }
    expect(await page.evaluate(()=>__gasMock.calls.map(c=>c.method))).toEqual(['listShareLinks']);
  });
}

test('English only: disable, cancel and delete by keyboard without reactivation', async ({page,baseURL}) => {
  const rows = await openList(page,baseURL,641,'light',true);
  await expect(page.locator('#language-picker')).toBeHidden();
  const first = rows.first();
  const disable = first.getByRole('button',{name:'Disable',exact:true});
  await disable.press('Enter');
  await expect(page.locator('#app-confirmation-cancel')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(disable).toBeFocused();
  await page.keyboard.press('Space');
  await page.locator('#app-confirmation-confirm').press('Enter');
  await expect(first.locator('.share-link-meta')).toContainText(messages.en.stopped);
  await expect(first.locator('.share-link-warning')).toHaveText(messages.en.warning);
  await expect(first.locator('button')).toHaveCount(1);
  await expect(first.locator('button')).toBeFocused();
  await capture(page, 'disabled');
  await first.getByRole('button',{name:'Delete',exact:true}).press('Enter');
  await page.locator('#app-confirmation-confirm').press('Enter');
  await expect(rows).toHaveCount(3);
  await expect(first.locator('.share-link-title')).toHaveText('Evening');
  await expect(first.locator('button')).toBeFocused();
  await capture(page, 'deleted');
  expect(await page.evaluate(()=>__gasMock.calls.filter(c=>c.method!=='listShareLinks').map(({method,payload})=>[
    method, payload.token==='row-a', !!payload.__editToken, payload.enabled ?? null
  ]))).toEqual([['setShareLinkEnabled',true,true,false],['deleteShareLink',true,true,null]]);
});

test('valid issued link still supports keyboard copy and QR in a mixed list', async ({page,baseURL})=>{
  const rows = await openList(page,baseURL,1440,'dark');
  const normal = rows.last();
  await normal.locator('[data-action=copy]').press('Enter');
  expect(await page.evaluate(()=>window.copiedValid)).toBe(true);
  await normal.locator('[data-action=qr]').press('Space');
  await expect(page.locator('#share-qr-code svg')).toBeVisible();
  expect(await normal.evaluate(el=>document.querySelector('#share-qr-url').textContent===el.dataset.url)).toBe(true);
});

test('rail preview counts pins independently from lines and QR returns to its issued row',async({page,baseURL})=>{
  const rows=await openList(page,baseURL,1024,'light',true);
  await page.evaluate(()=>{
    __productionEdit.state.pins=['park','lake'].map((id,i)=>({id,title:id,tags:[id],color:'#e53935',lat:35+i,lng:139}));
    updateShareFilterPreview();
  });
  const scope=page.locator('#share-scope-counts');
  await expect(scope).toHaveText('Pins 2 Routes 0');
  await page.locator('#share-tag-chips button').first().click();
  await expect(scope).toHaveText('Pins 1 Routes 0');
  await expect(page.locator('#share-tag-chips button').first()).toBeFocused();
  await expect(page.locator('#share-tag-chips button').first()).toHaveAttribute('aria-pressed','true');
  await page.locator('#share-route-all-btn').click();
  await expect(scope).toHaveText('Pins 1 Routes 1');
  await page.locator('#share-links-jump').click();
  await expect(page.locator('#share-links-title')).toBeFocused();
  const qr=rows.last().locator('[data-action=qr]');
  await qr.click();
  await expect(page.locator('#share-qr-code svg')).toBeInViewport();
  await page.keyboard.press('Escape');
  await expect(qr).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.locator('#share-open-btn')).toBeFocused();
  expect(await page.evaluate(()=>__gasMock.calls.map(c=>c.method))).toEqual(['listShareLinks']);
});
