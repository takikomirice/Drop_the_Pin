const {test,expect}=require('@playwright/test');
const pin={id:'startup-pin',title:'読み込んだピン',lat:35,lng:139,tags:[],links:[],fileId:'',imageUrl:'',hasAudio:false};
const methods=['getAppSettings','getMapData','getRouteGroups','getTracks'];
async function begin(page) {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(methods=>{
    window.__gasMock.clear();
    for(const method of methods) window.__gasMock.enqueue(method,{defer:method});
    window.__gasMock.enqueue('ensureMediaDriveStructure',{response:{ok:true}});
    window.__productionEdit.state.initializing=true;
    window.__startupPromise=window.__productionEdit.initializeApp();
  },methods);
}
test('startup requests independent data together and gates editing until all settle',async({page})=>{
  await begin(page);
  expect(await page.evaluate(()=>window.__gasMock.calls.map(c=>c.method).sort())).toEqual([...methods].sort());
  await expect(page.locator('#startup-load-status')).toBeVisible();
  await expect(page.locator('#pin-add-btn')).toBeDisabled();
  await page.evaluate(pin=>{
    window.__gasMock.resolve('getTracks',{ok:true,tracks:[]});
    window.__gasMock.resolve('getMapData',[pin]);
    window.__gasMock.resolve('getRouteGroups',[]);
  },pin);
  await expect(page.getByRole('button',{name:'読み込んだピンの詳細を表示',exact:true})).toBeVisible();
  expect(await page.evaluate(()=>window.__productionEdit.state.initializing)).toBe(true);
  await expect(page.locator('#pin-add-btn')).toBeDisabled();
  await page.evaluate(async()=>{window.__gasMock.resolve('getAppSettings',{ok:true});await window.__startupPromise;});
  await expect(page.locator('#startup-load-status')).toBeHidden();
  await expect(page.locator('#pin-add-btn')).toBeEnabled();
  expect(await page.evaluate(()=>window.__runtime.unhandledRejections)).toEqual([]);
});
test('parallel startup handles independent failures and exposes a persistent pin retry',async({page})=>{
  await begin(page);
  expect(await page.evaluate(()=>window.__gasMock.calls.map(c=>c.method).sort())).toEqual([...methods].sort());
  await page.evaluate(async()=>{
    for(const method of ['getAppSettings','getMapData','getRouteGroups','getTracks']) window.__gasMock.reject(method,'permission denied');
    await window.__startupPromise;
  });
  await expect(page.locator('#startup-load-status')).toContainText('読み込めませんでした');
  await expect(page.locator('#startup-load-retry')).toBeVisible();
  await expect(page.locator('#route-load-error')).toBeVisible();
  await expect(page.locator('#track-load-error')).toBeVisible();
  expect(await page.evaluate(()=>window.__runtime.unhandledRejections)).toEqual([]);
});

test('startup reuses early markers and rows and enables editing only after the last response', async ({page}) => {
  await begin(page);
  await page.evaluate(pin => {
    const counts = window.counts = {};
    for (const [owner, name] of [[L,'marker'],[window,'buildListItem'],[window,'renderPins'],[window,'renderSidePanel']]) {
      const original = owner[name];
      counts[name] = 0;
      owner[name] = function(...args) {
        counts[name]++;
        return original.apply(this, args);
      };
    }
    __gasMock.resolve('getMapData',[pin, {...pin,id:'other',lat:null,lng:null}]);
    __gasMock.resolve('getRouteGroups',[]);
    __gasMock.resolve('getAppSettings',{ok:true});
  },pin);
  const row = page.locator('#side-placed .list-item');
  await expect(row).toBeVisible();
  const expected = {marker:1,buildListItem:2,renderPins:1,renderSidePanel:1};
  expect(await page.evaluate(() => counts)).toEqual(expected);
  await expect.soft(row).toBeDisabled();
  await expect(page.locator('.pin-row-menu-btn')).toHaveCount(0);
  await page.evaluate(async () => {
    __gasMock.resolve('getTracks',{ok:true,tracks:[]});
    await window.__startupPromise;
  });
  expect(await page.evaluate(() => counts)).toEqual(expected);
  await expect(page.locator('.pin-row-menu-btn')).toHaveCount(2);
  await expect(page.locator('.pin-drag-handle')).toHaveCount(2);
  await expect(page.locator('#side-unplaced .list-item')).toBeEnabled();
  await row.click();
  await expect(row).toHaveAttribute('aria-pressed','true');
  await page.locator('#side-placed .pin-row-menu-btn').click();
  await expect(page.locator('#pin-menu-overlay')).toHaveClass(/open/);
});

test('switching to a narrow viewport while loading leaves only browsing controls',async({page})=>{
  await begin(page);
  await page.evaluate(pin=>{
    __gasMock.resolve('getMapData',[pin]);
    __gasMock.resolve('getRouteGroups',[]);
    __gasMock.resolve('getTracks',{ok:true,tracks:[]});
  },pin);
  await expect(page.locator('#side-placed .list-item')).toBeDisabled();
  await page.setViewportSize({width:375,height:800});
  await expect(page.locator('body')).toHaveClass(/narrow-view/);
  await page.evaluate(async()=>{
    __gasMock.resolve('getAppSettings',{ok:true});
    await window.__startupPromise;
  });
  await expect(page.locator('#mobile-pin-list .list-item')).toBeEnabled();
  await expect(page.locator('.pin-drag-handle, .pin-row-menu-btn')).toHaveCount(0);
  await expect(page.locator('#pin-add-btn')).toBeDisabled();
});
