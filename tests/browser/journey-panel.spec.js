const { test, expect } = require('@playwright/test');
const { startExample } = require('./journey-example');
const vm = require('node:vm');
test.use({ trace:'off', viewport:{width:1440,height:900}, serviceWorkers:'block' });

const panel = page => id => page.locator('#journey-'+id);
async function edit(page,baseURL) {
  const h=await startExample(page,baseURL,{language:'en'});
  const by=panel(page);
  await by('open').click();
  await by('choice').selectOption(h.id);
  await expect(by('revision')).toHaveText('v1');
  return {h,by};
}
async function save(by,revision) {
  await by('save').click();
  await expect(by('revision')).toHaveText('v'+revision);
  await by('reload').click();
  await expect(by('choice')).toBeEnabled();
}

test('removing the earlier visit preserves the later match and allows immediate correction',async({page,baseURL})=>{
  const {h,by}=await edit(page,baseURL);
  await by('pins').selectOption('tower');
  await by('add').click();
  await by('segment').fill('2');
  await by('point').fill('1');
  await by('manual').click();
  await save(by,2);
  await by('stops').selectOption('0');
  await by('remove').click();
  await by('stops').selectOption('5');
  await expect(by('manual')).toBeVisible();
  await expect(by('segment')).toHaveValue('2');
  await expect(by('point')).toHaveValue('1');
  await save(by,3);
  expect(h.read(h.id).stops.at(-1)).toEqual({pinId:'tower',occurrence:1,match:'manual',segmentIndex:1,pointIndex:0});
  await by('add').click();
  await by('stops').selectOption('5');
  await by('remove').click();
  await by('point').fill('2');
  await by('manual').click();
  await save(by,4);
  expect(h.read(h.id).stops.at(-1)).toMatchObject({occurrence:1,match:'manual',pointIndex:1});
});

test('unchecking and restoring the same recording preserves five matches, saving without it clears them',async({page,baseURL})=>{
  const {h,by}=await edit(page,baseURL);
  await by('clear').click();
  await by('stops').selectOption('1');
  await by('manual').click();
  await save(by,2);
  const before=h.read(h.id).stops;
  expect(before.filter(s=>s.match!=='pending')).toHaveLength(5);
  await by('recorded').uncheck();
  await expect(by('manual')).toBeHidden();
  await by('recorded').check();
  await save(by,3);
  expect(h.read(h.id).stops).toEqual(before);
  await by('recorded').uncheck();
  await save(by,4);
  await by('recorded').check();
  await save(by,5);
  expect(h.read(h.id).stops.every(s=>s.match==='pending')).toBe(true);
});

for(const placed of [true,false]) test('local event time needs explicit offset and acceptance, placed='+placed,async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{language:'en'});
  const by=panel(page);
  const pt=h.read(h.id).actual.segments[0][0];
  const row=Array(16).fill('');
  row[8]='tower';
  row[12]=pt.time.slice(0,19);
  if(placed){row[3]=pt.lat;row[4]=pt.lng;}
  const pin=vm.runInContext('row=>toClientPin_(PinData.rowToPin(row))',h.api)(row);
  await page.evaluate(pin=>Object.assign(__productionEdit.state.pins[0],pin),pin);
  await by('open').click();
  await by('choice').selectOption(h.id);
  await by('clear').click();
  const suggestions=by('suggestions');
  await expect(suggestions.locator('option')).toHaveCount(placed?1:0);
  await expect(by('offset')).toHaveValue('');
  expect(await by('wall').evaluate(el=>el.getClientRects().length)).toBe(1);
  for(const invalid of ['+14:01','-00:00','Z','+00:001']){
    await by('offset').fill(invalid);
    await expect(by('offset')).toHaveAttribute('aria-invalid','true');
    await expect(suggestions).not.toContainText('By time');
  }
  await by('offset').fill('+00:00');
  await expect(suggestions).toContainText('By time');
  if(placed) await expect(suggestions).toContainText('By location');
  await expect(by('clear')).toBeDisabled();
  await by('use').click();
  await save(by,2);
  expect(h.read(h.id).stops[0].match).toBe('time');
  await expect(by('offset')).toHaveValue('');
  await by('offset').fill('+01:00');
  await expect(by('clear')).toBeEnabled();
  await by('clear').click();
  await by('stops').selectOption('1');
  await by('stops').selectOption('0');
  await expect(by('offset')).toHaveValue('');
  await save(by,3);
  expect(h.read(h.id).stops[0].match).toBe('pending');
  expect(await page.evaluate(()=>__productionEdit.state.pins[0].eventAt)).toBe(pin.eventAt);
});

for(const language of ['en','ja']){
  const ja=language==='ja';
  test('viewer selects saved or standalone routes without creation or inferred arrivals '+language,async({page,baseURL})=>{
    const h=await startExample(page,baseURL,{mode:'viewer',language});
    const by=panel(page);
    await by('open').click();
    await expect(by('choice')).toBeVisible();
    await expect(by('choice')).not.toContainText(ja?'旅行を作成':'New journey');
    await expect(by('guide')).toContainText(ja?'保存済み':'saved');
    await expect(by('summary')).toBeHidden();
    await by('choice').selectOption(h.id);
    await by('mode').selectOption('both');
    await by('target').selectOption('actual');
    await by('play').click();
    await expect(page.locator('#play-stamp')).toBeVisible();
    await page.locator('#play-back').click();
    await by('choice').selectOption('track:split');
    await expect(by('guide')).toContainText(ja?'単独':'standalone');
    await by('play').click();
    await expect(page.locator('#play-pause')).toBeVisible();
    await expect(page.locator('#play-stamp')).toBeHidden();
  });
  test('distinct action and selection names '+language,async({page,baseURL})=>{
    const h=await startExample(page,baseURL,{language});
    const by=panel(page);
    await by('open').click();
    await by('choice').selectOption(h.id);
    await by('mode').selectOption('both');
    for(const [field,action] of [['target','play'],['pins','add'],['suggestions','use']]){
      await expect(by(field)).toHaveAccessibleName(/.+/);
      await expect.soft(by(field)).not.toHaveAccessibleName((await by(action).innerText()).trim());
    }
  });
  test('readable elapsed time, estimates and signed differences '+language,async({page,baseURL})=>{
    const h=await startExample(page,baseURL,{language,mode:'viewer'});
    const get=h.api.getJourney;
    h.api.getJourney=data=>{
      const value=get(data);
      if(value.plan) value.plan.estimatedSeconds=3661;
      return value;
    };
    const by=panel(page);
    await by('open').click();
    await by('choice').selectOption(h.id);
    await expect(by('summary')).toContainText(ja?'28分':'28 min');
    await expect(by('summary')).toContainText(ja?'1時間1分1秒':'1 h 1 min 1 s');
    await expect(by('summary')).toContainText(ja?'−33分1秒':'−33 min 1 s');
  });
}

test('empty viewer has a recovery path and no blank editor',async({page,baseURL})=>{
  await startExample(page,baseURL,{mode:'viewer',empty:true,language:'en'});
  const by=panel(page);
  await by('open').click();
  await expect(by('guide')).toContainText('No saved journeys');
  await expect(by('choice')).toBeHidden();
  await expect(by('reload')).toBeEnabled();
});

test('unreadable names cannot be opened or shared, other journeys still load',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{language:'en'});
  const get=h.api.getJourney;
  h.api.getJourney=data=>data.id?get(data):[{id:'bad',revision:1,name:'',storageError:true},...get(data)];
  const by=panel(page);
  await by('open').click();
  await expect(by('choice').locator('option:disabled')).toHaveCount(1);
  await expect(by('panel')).toContainText('backup');
  await by('choice').selectOption(h.id);
  await expect(by('revision')).toHaveText('v1');
  await by('close').click();
  await page.locator('#share-open-btn').click();
  await page.locator('#share-journey-load').click();
  await expect(page.locator('#share-journey option:disabled')).toHaveCount(1);
  await expect(page.locator('#share-overlay')).toContainText('backup');
  await page.locator('#share-journey').selectOption(h.id);
  await expect(page.locator('#share-journey')).toHaveValue(h.id);
});

test('save state covers response and retry, ends on success, reload or close',async({page,baseURL})=>{
  const {h,by}=await edit(page,baseURL);
  const pending=()=>page.evaluate(()=>__productionEdit.state.journeySavePending);
  expect.soft(await pending()).toBe(false);
  h.audit.before=w=>{if(w.name==='journey_stops') throw Error('synthetic interruption');};
  await page.evaluate(()=>{
    const old=window.journeyServer;
    window.journeyServer=(method,data)=>method==='saveJourney'?new Promise(resolve=>{
      window.resumeSave=()=>{window.journeyServer=old;resolve(old(method,data));};
    }):old(method,data);
  });
  await by('save').click();
  await page.waitForFunction(()=>!!window.resumeSave);
  expect.soft(await pending()).toBe(true);
  await page.evaluate(()=>window.resumeSave());
  await expect(by('save')).toHaveText('Resend unchanged');
  expect.soft(await pending()).toBe(true);
  h.audit.before=null;
  await save(by,2);
  expect.soft(await pending()).toBe(false);
  h.audit.before=w=>{if(w.name==='journey_stops') throw Error('synthetic interruption');};
  for(const action of ['reload','close']){
    await by('save').click();
    await expect(by('save')).toHaveText('Resend unchanged');
    await by(action).click();
    await page.locator('#app-confirmation-confirm').click();
    if(action==='reload') await expect(by('choice')).toBeEnabled();
    expect.soft(await pending()).toBe(false);
  }
});

test('a new share session clears an earlier name warning',async({page,baseURL})=>{
  await startExample(page,baseURL,{language:'en'});
  await page.evaluate(()=>__gasMock.enqueue('getJourney',{response:[{id:'bad',name:'',revision:1,storageError:true}]}));
  await page.locator('#share-open-btn').click();
  await page.locator('#share-journey-load').click();
  const warning=page.locator('#share-overlay').getByText(/journey name could not be read/);
  await expect(warning).toBeVisible();
  await page.locator('#share-close').click();
  await page.locator('#share-open-btn').click();
  await expect(warning).toBeHidden();
});

test('viewer without saved journeys can still select standalone routes and change language',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{mode:'viewer',language:'en'});
  const get=h.api.getJourney;
  h.api.getJourney=data=>data.id?get(data):[];
  const by=panel(page);
  await by('open').click();
  await expect(by('guide')).toContainText('No saved journeys');
  await page.evaluate(()=>DtpI18n.setLanguage('ja'));
  await expect(by('choice').locator('option').first()).toHaveText('旅行・経路を選択');
  await expect(by('guide')).toContainText('単独経路');
  await by('choice').selectOption('pin-route:tokyo-road');
  await by('play').click();
  await expect(page.locator('#play-pause')).toBeVisible();
  await expect(page.locator('#play-stamp')).toBeHidden();
});

for(const replace of ['revision','recording']) test('a different '+replace+' cannot inherit suspended matches',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{language:'en'});
  const by=panel(page);
  const id=replace==='revision'?'split':'other';
  if(replace==='recording'){
    h.track({...h.journeys.tokyo.actual,sourceId:id},'rev2');
    await page.evaluate(tracks=>{__productionEdit.state.tracks=tracks;},h.api.getTracks().tracks);
  }
  await by('open').click();
  await by('choice').selectOption(h.id);
  await by('manual').click();
  await by('recorded').uncheck();
  if(replace==='revision'){
    h.sheets.tracks.rows.length=1;
    h.track({...h.journeys.tokyo.actual,sourceId:id},'rev2');
  }
  await by('actual').selectOption('');
  await expect(by('recorded')).toBeHidden();
  await by('actual').selectOption('track:'+id);
  await by('recorded').check();
  await expect(by('manual')).toBeHidden();
  await save(by,2);
  const saved=h.read(h.id);
  expect(saved.actual.sourceId).toBe(id);
  expect(saved.stops.every(s=>s.match==='pending')).toBe(true);
});
