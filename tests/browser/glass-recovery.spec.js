const {test, expect} = require('@playwright/test');
const {startExample} = require('./journey-example');
const fs = require('node:fs');
const path = require('node:path');
test.use({trace:'off',serviceWorkers:'block',deviceScaleFactor:1});

const tower = '.leaflet-marker-icon[title="東京タワー"]';
const full = '#glass-options .glass-full';
const credit = '.leaflet-control-attribution';
const output = process.env.DTP_RECOVERY_OUTPUT;
const language = process.env.DTP_RECOVERY_LANGUAGE || 'en';
const theme = process.env.DTP_RECOVERY_THEME || 'dark';

async function open(page, baseURL, mode, width=1440, height=width===390?844:900) {
  await page.setViewportSize({width,height});
  return startExample(page,baseURL,{mode,language,theme});
}

async function selectTower(page) {
  await page.evaluate(()=>{
    const {map,state}=__productionEdit;
    map.fitBounds(state.pins.map(p=>[p.lat,p.lng]),{...mapExperience.fitPadding(),animate:false});
  });
  await page.locator(tower).click();
  await expect(page.locator('.dtp-stop-panel')).toBeVisible();
}

async function inspect(page, name, selectors) {
  await page.waitForTimeout(320); // let the bottom sheet finish its slide
  const metrics = await page.evaluate(selectors=>Object.fromEntries(selectors.map(css=>{
    const el=document.querySelector(css);
    if (!el) return [css,null];
    const r=el.getBoundingClientRect(), style=getComputedStyle(el);
    const hit=x=>el.contains(document.elementFromPoint(r.x+x*r.width,r.y+r.height/2));
    return [css,{box:[r.x,r.y,r.width,r.height],hit:hit(.5),edges:hit(.06)&&hit(.94),
      blur:style.backdropFilter,bg:style.backgroundColor,visible:el.checkVisibility({visibilityProperty:true})}];
  })),selectors);
  if(output) {
    fs.mkdirSync(output,{recursive:true});
    fs.writeFileSync(path.join(output,name+'.json'),JSON.stringify(metrics,null,2));
    await page.screenshot({path:path.join(output,name+'.png'),animations:'disabled'});
  }
  return metrics;
}

function fallback(page, denied=false) {
  return page.evaluate(denied=>{
    document.documentElement.requestFullscreen=denied?()=>Promise.reject(new Error()):undefined;
  },denied);
}

for(const width of [1440,390]) test('selected preview warning and controls '+width,async({page,baseURL})=>{
  await open(page,baseURL,'edit',width);
  await selectTower(page);
  if(width>640) await page.locator('#edit-toggle').click();
  const warning='#edit-address-warning';
  const boxes=await inspect(page,'preview-'+width,[warning,'.dtp-start','.dtp-stop-close',credit]);
  for(const key of Object.keys(boxes)) expect.soft(boxes[key].hit,key).toBe(true);
  expect(boxes[warning].edges).toBe(true);
  expect(await page.locator(warning).evaluate(el=>el.scrollWidth<=el.clientWidth && el.scrollHeight<=el.clientHeight)).toBe(true);
  await page.keyboard.press('Tab');
  await page.locator('.dtp-start').focus();
  expect(await page.locator('.dtp-start').evaluate(el=>getComputedStyle(el).outlineStyle)).not.toBe('none');
});

for(const kind of ['selection','journey','native']) test('widen and restore '+kind,async({page,baseURL})=>{
  await open(page,baseURL,'viewer',kind==='selection'?390:1440);
  if(kind!=='native') await fallback(page,kind==='selection');
  const panel=kind==='journey'?'#journey-panel':'.dtp-stop-panel';
  if(kind==='journey') await page.locator('#journey-open').click();
  else await selectTower(page);
  await expect(page.locator(panel)).toBeVisible();
  const view=()=>page.evaluate(()=>{
    const map=__productionEdit.map;
    return [map.getZoom(),...Object.values(map.getCenter()).map(v=>v.toFixed(6))];
  });
  const selectors=[panel,'.dtp-stop-heading','#glass-restore',full,credit];
  await inspect(page,kind+'-before',selectors);
  // Sample immediately before the click, after the initial panel resize has settled.
  const before=await view();
  await page.locator(full).click();
  await expect(page.locator('body')).toHaveClass(/glass-wide/);
  if(kind==='native') expect(await page.evaluate(()=>!!document.fullscreenElement)).toBe(true);
  const boxes=await inspect(page,kind+'-wide',selectors);
  expect.soft(boxes[panel].visible).toBe(false);
  expect.soft(boxes['.dtp-stop-heading']?.visible).toBeFalsy();
  for(const css of ['#glass-restore',full,credit]) expect.soft(boxes[css].hit,css).toBe(true);
  await page.locator('#glass-restore').click({timeout:2000});
  await expect(page.locator(panel)).toBeVisible();
  await expect(page.locator(full)).toBeFocused();
  expect(await view()).toEqual(before);
  await inspect(page,kind+'-restored',selectors);
});

for(const mode of ['viewer','shared']) test('expanded sheets leave map controls reachable '+mode,async({page,baseURL})=>{
  await open(page,baseURL,mode,390);
  const shared=mode==='shared';
  if(!shared) await page.evaluate(()=>{
    const {map,state}=__productionEdit;
    map.fitBounds(state.pins.map(p=>[p.lat,p.lng]),{...mapExperience.fitPadding(),animate:false});
  });
  await page.locator(shared?'#shared-mobile-routes-tab':'#mobile-sheet-route-tab').click();
  async function check(name,panel) {
    const keys=['.leaflet-control-zoom-in','.leaflet-control-zoom-out',credit,full];
    const boxes=await inspect(page,name,[panel,...keys]);
    for(const css of keys) expect.soft(boxes[css].hit,name+css).toBe(true);
    const [,top,,height]=boxes[credit].box;
    expect.soft(Math.abs(top+height-boxes[panel].box[1])).toBeLessThanOrEqual(2);
  }
  await check(mode+'-routes',shared?'#shared-side-panel':'#side-panel');
  if(!shared){
    await page.locator('#journey-open').click();
    await check('journey-mobile','#journey-panel');
  }
  await page.setViewportSize({width:844,height:390});
  const keys=['.leaflet-control-zoom-in','.leaflet-control-zoom-out',credit,full];
  const boxes=await inspect(page,mode+'-landscape',keys);
  for(const css of keys) expect.soft(boxes[css].hit,css).toBe(true);
});

for(const playing of [false,true]) test('background markers stay inactive during '+(playing?'playback':'journey'),async({page,baseURL})=>{
  const h=await open(page,baseURL,'viewer');
  await page.locator('#journey-open').click();
  await page.locator('#journey-choice').selectOption(h.id);
  await page.locator('#journey-mode').selectOption('actual');
  if(playing){
    await page.locator('#journey-play').click();
    await page.locator('#play-pause').click();
    await page.locator('#play-seek').fill('5000');
    await expect(page.locator('#play-stamp img')).toBeVisible();
  }
  const marker=page.locator(tower);
  await page.locator('#map').focus();
  await page.keyboard.press('Tab');
  expect.soft(await page.evaluate(()=>!!document.activeElement.closest('.leaflet-marker-pane'))).toBe(false);
  await marker.focus();
  expect.soft(await marker.evaluate(el=>el===document.activeElement)).toBe(false);
  const box=await marker.boundingBox();
  await page.mouse.click(box.x+box.width/2,box.y+box.height/2);
  for(const key of ['Enter',' ']) await marker.dispatchEvent('keydown',{key,bubbles:true});
  await marker.dispatchEvent('click',{bubbles:true});
  await inspect(page,playing?'playing-marker':'journey-marker',[tower,'.dtp-stop-panel','#journey-panel','#play-stamp']);
  expect.soft(await page.locator('.dtp-stop-panel').count()).toBe(0);
  if(playing){
    expect.soft(await page.locator('#play-stamp img').count()).toBe(1);
    await page.locator('#play-back').click({timeout:2000});
  }
  await page.locator('#journey-close').click();
  await marker.focus();
  await expect(marker).toBeFocused();
  await page.keyboard.press('Space');
  await expect(page.locator('.dtp-stop-panel')).toBeVisible();
});

test('playback Escape, speed, time and audio without a photo',async({page,baseURL})=>{
  const h=await open(page,baseURL,'viewer',390);
  await fallback(page);
  await page.evaluate(()=>{
    Object.assign(__productionEdit.state.pins[0],{fileId:'',imageUrl:''});
    __gasMock.enqueue('getViewerPinAudioData',{audioSeed:1});
  });
  await page.locator('#mobile-sheet-route-tab').click();
  await page.locator('#journey-open').click();
  await page.locator('#journey-choice').selectOption(h.id);
  await page.locator('#journey-mode').selectOption('actual');
  await page.locator('#journey-play').click();
  await page.locator('#play-pause').click();
  await page.locator('#play-seek').fill('5000');
  const mapButton=page.locator('.dtp-map-toggle');
  for(const background of ['japan-terrain','osm']){
    await mapButton.click();
    await expect(mapButton).toHaveAttribute('value',background);
    await page.locator('#language-picker').click();
    await expect(page.locator('#play-seek')).toHaveValue('5000');
  }
  const audio='#play-stamp .dtp-audio-play';
  await expect(page.locator(audio)).toBeVisible();
  const metrics=await inspect(page,'audio-only',[audio,'#play-stamp .dtp-pin-card','#play-controls','#play-stamp','#play-back']);
  expect.soft(metrics[audio].box[2]).toBeGreaterThan(300);
  await page.locator(audio).click();
  await expect(page.locator('#play-stamp audio')).toBeVisible();
  expect.soft((await page.locator('#play-stamp audio').boundingBox()).width).toBeGreaterThan(280);
  await inspect(page,'audio-open',['#play-stamp audio']);
  expect.soft(await page.locator('#play-time').ariaSnapshot()).not.toContain('status');
  const speed=page.locator('#play-speed');
  for(const value of ['1×','1.5×','2×']){
    const label=await page.evaluate(()=>DtpI18n.t('common.playback.speed'));
    expect.soft(await speed.getAttribute('aria-label')).toBe(label+' '+value);
    await speed.click();
    await page.locator('#language-picker').click();
  }
  await page.locator(full).click();
  const wide=await inspect(page,'play-wide',['#glass-restore','#play-back','#play-stamp','#play-pause',full,credit]);
  for(const css of ['#glass-restore','#play-pause',full,credit]) expect.soft(wide[css].hit,css).toBe(true);
  await page.locator('#play-seek').press('Escape');
  await inspect(page,'play-restored',['#play-controls','#glass-restore',full]);
  expect.soft(await page.locator('.glass-wide').count()).toBe(0);
  expect(await page.locator('#play-controls').count()).toBe(1);
  await page.locator('#theme-toggle').press('Escape');
  await expect(page.locator('#glass-fold')).toBeFocused();
  await expect(page.locator('#glass-options')).toBeHidden();
  await expect(page.locator('#play-controls')).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(page.locator('#journey-play')).toBeFocused();
});

test('edit disclosure and full screen preserve draft and photo',async({page,baseURL})=>{
  await open(page,baseURL,'edit');
  await fallback(page,true);
  await selectTower(page);
  expect.soft(await page.locator('.dtp-start').evaluate(el=>getComputedStyle(el).boxShadow)).not.toContain('inset');
  await page.locator('.dtp-pin-edit').click();
  await expect(page.locator('#edit-photo img')).toBeVisible();
  await page.locator('#edit-title').fill('draft');
  const bar='#edit-options .glass-full', sheet='#edit-overlay .sheet-body';
  const selectors=[bar,sheet,'#edit-save','#edit-number','#edit-display',credit];
  const initial=await inspect(page,'edit',selectors);
  expect.soft(initial['#edit-number'].bg).toBe(theme==='dark'?'rgb(255, 153, 121)':'rgb(177, 76, 53)');
  await page.locator(bar).click();
  const wide=await inspect(page,'edit-wide',selectors);
  expect.soft(wide[sheet].box[2]).toBeGreaterThan(initial[sheet].box[2]);
  for(const key of [bar,'#edit-save']) expect.soft(wide[key].hit,key).toBe(true);
  await page.locator(bar).press('Escape');
  expect.soft(await page.locator('.glass-wide').count()).toBe(0);
  await expect(page.locator('#edit-title')).toHaveValue('draft');
  await expect(page.locator('#edit-photo img')).toBeVisible();
  const fold=page.locator('#edit-fold');
  await fold.click();
  await fold.press('Space');
  expect.soft(await page.locator('#edit-options .language-picker').evaluate(el=>el===document.activeElement)).toBe(true);
  await page.locator('#edit-options .glass-theme').press('Escape');
  await inspect(page,'edit-folded',selectors);
  await expect(fold).toHaveAttribute('aria-expanded','false');
  await expect(fold).toBeFocused();
  await expect(page.locator('#edit-title')).toHaveValue('draft');
});

test('edit photo loading, failure and retry',async({page,baseURL})=>{
  await open(page,baseURL,'edit');
  await page.evaluate(()=>{
    __gasMock.clear();
    const [header,base64]=__productionEdit.state.pins[0].imageUrl.split(',');
    __gasMock.enqueue('getPinPhotoData',{defer:'first'});
    __gasMock.enqueue('getPinPhotoData',{response:{ok:true,base64,byteLength:atob(base64).length,mimeType:header.slice(5,-7)}});
  });
  await page.evaluate(()=>__productionEdit.openPinEditor(__productionEdit.state.pins[0]));
  const photo=page.locator('#edit-photo');
  for(const state of ['loadingPhoto','retryPhoto']){
    if(state==='retryPhoto') await page.evaluate(()=>__gasMock.resolve('first',{ok:false}));
    await inspect(page,state,['#edit-photo','#edit-photo img']);
    expect.soft(await photo.locator('img').isVisible()).toBe(false);
    const message=await page.evaluate(state=>DtpI18n.t('common.map.'+state),state);
    expect.soft(await photo.innerText()).toContain(message);
    expect.soft(await photo.getAttribute('aria-label')).toBe(message);
  }
  await photo.click();
  await expect(photo).toBeEnabled();
  expect(await page.evaluate(()=>__gasMock.calls.filter(c=>c.method==='getPinPhotoData').length)).toBe(2);
  await expect.poll(()=>photo.locator('img').evaluate(el=>el.naturalWidth)).toBeGreaterThan(0);
  await inspect(page,'photo-ready',['#edit-photo','#edit-photo img']);
});

test('materials use one blur and solid accessibility fallbacks',async({page,baseURL})=>{
  const h=await open(page,baseURL,'edit');
  async function check(name,keys) {
    const normal=await inspect(page,name+'-normal',keys);
    for(const key of keys) expect.soft(normal[key].blur,key).toContain('blur('+(key==='#play-controls'?13:theme==='dark'?7:5)+'px)');
    for(const mode of ['forced','reduced','slow','unsupported']){
      // Chromium has no slow-display or unsupported-filter switch. Change only
      // the relevant media/supports query, keeping the shipped rule bodies.
      if(mode==='forced') await page.emulateMedia({forcedColors:'active'});
      else await page.evaluate(mode=>{
        const style=document.getElementById('common-style');
        window.originalStyle=style.textContent;
        const query=mode==='slow'?/\(update:\s*slow\)/g:/\(prefers-reduced-transparency:\s*reduce\)/g;
        style.textContent=mode==='unsupported'?style.textContent.replace(/@supports [^{]*backdrop-filter[^{]*\{/g,'@supports (display:unsupported) {'):style.textContent.replace(query,'(min-width:1px)');
      },mode);
      const solid=await inspect(page,name+'-'+mode,keys);
      for(const key of keys) {
        expect.soft(solid[key].blur,key+mode).toBe('none');
        expect.soft(solid[key].bg,key+mode).toMatch(/^rgb\(/);
      }
      if(mode==='forced') await page.emulateMedia({forcedColors:'none'});
      else await page.evaluate(()=>{document.getElementById('common-style').textContent=window.originalStyle;});
    }
  }
  await selectTower(page);
  await page.locator('.dtp-pin-edit').click();
  await check('material-edit',['#edit-display']);
  await page.locator('#edit-cancel').click();
  await page.locator('.dtp-stop-close').click();
  await page.locator('#journey-open').click();
  await page.locator('#journey-choice').selectOption(h.id);
  await page.locator('#journey-mode').selectOption('actual');
  await check('material-journey',['#journey-panel']);
  await page.locator('#journey-play').click();
  await page.locator('#play-pause').click();
  await page.locator('#play-seek').fill('5000');
  await check('material-play',['#play-controls','#play-back','#play-stamp']);
});

test('Escape inside display controls takes priority over playback',async({page,baseURL})=>{
  await open(page,baseURL,'viewer');
  await selectTower(page);
  await page.locator('.dtp-start').click();
  await page.locator('#theme-toggle').press('Escape');
  await inspect(page,'play-folded',['#glass-options','#play-pause']);
  expect.soft(await page.locator('#play-controls').count()).toBe(1);
  await expect(page.locator('#glass-fold')).toBeFocused();
  await expect(page.locator('#glass-fold')).toHaveAttribute('aria-expanded','false');
});

test('an undecodable edit photo offers a retry',async({page,baseURL})=>{
  await open(page,baseURL,'edit');
  await page.evaluate(()=>{
    __gasMock.clear();
    __gasMock.enqueue('getPinPhotoData',{defer:'broken'});
  });
  await page.evaluate(()=>__productionEdit.openPinEditor(__productionEdit.state.pins[0]));
  await page.evaluate(()=>__gasMock.resolve('broken',{ok:true,base64:'AAAA',byteLength:3,mimeType:'image/jpeg'}));
  await inspect(page,'broken',['#edit-photo','#edit-photo img']);
  await expect(page.locator('#edit-photo')).toBeEnabled();
  await expect(page.locator('#edit-photo img')).toBeHidden();
  await expect(page.locator('#edit-photo')).toHaveAccessibleName(await page.evaluate(()=>DtpI18n.t('common.map.retryPhoto')));
});

test('641px editor enlarges without covering attribution or the exit',async({page,baseURL})=>{
  await open(page,baseURL,'edit',641,844);
  await fallback(page);
  await page.evaluate(()=>__productionEdit.openPinEditor(__productionEdit.state.pins[0]));
  const sheet='#edit-overlay .sheet-body', button='#edit-options .glass-full';
  const height=(await page.locator(sheet).boundingBox()).height;
  await page.locator('#edit-title').fill('draft');
  await page.locator(button).click();
  const boxes=await inspect(page,'compact-edit-wide',[sheet,button,'#edit-save',credit]);
  expect.soft(boxes[sheet].box[3]).toBeGreaterThan(height);
  // The map is inert behind this dialog. Check its visible credit by geometry.
  const [,y,,h]=boxes[credit].box;
  const [,top,,buttonHeight]=boxes[button].box;
  expect.soft(y+h).toBeLessThanOrEqual(boxes[sheet].box[1]);
  expect.soft(y).toBeGreaterThanOrEqual(top+buttonHeight);
  expect.soft(boxes[button].hit).toBe(true);
  expect.soft(boxes['#edit-save'].hit).toBe(true);
  await page.locator('#edit-title').press('Escape');
  await expect(page.locator(button)).toBeFocused();
  await expect(page.locator('#edit-title')).toHaveValue('draft');
});

test('wide map keeps the selected stop on background clicks and native exit',async({page,baseURL})=>{
  await open(page,baseURL,'viewer');
  await selectTower(page);
  await page.locator(full).click();
  await expect(page.locator('body')).toHaveClass(/glass-wide/);
  await page.mouse.click(500,185);
  await page.evaluate(()=>document.exitFullscreen());
  await expect(page.locator('body')).not.toHaveClass(/glass-wide/);
  await expect(page.locator('.dtp-stop-panel')).toBeVisible();
  await expect(page.locator('.dtp-current-marker')).toHaveAttribute('title','東京タワー');
});

for (const mode of ['viewer','edit']) test('map retry clears ' + (mode==='edit'?'the edit warning':'the arrival card') + ' at 320px', async ({page,baseURL}) => {
  const h=await open(page,baseURL,mode,320,568);
  if (mode==='edit') {
    await page.evaluate(()=>__productionEdit.focusPin(__productionEdit.state.pins[0]));
    await expect(page.locator('.dtp-stop-panel')).toBeVisible();
  } else {
    await page.locator('#mobile-sheet-route-tab').click();
    await page.locator('#journey-open').click();
    await page.locator('#journey-choice').selectOption(h.id);
    await page.locator('#journey-mode').selectOption('actual');
    await page.locator('#journey-play').click();
    await page.locator('#play-pause').click();
    await page.locator('#play-seek').fill('5000');
  }
  await page.route('https://cyberjapandata.gsi.go.jp/**',route=>route.abort());
  await page.locator('.dtp-map-toggle').click();
  const retry=page.locator('.dtp-map-retry');
  await retry.click({trial:true});
  const box=await retry.boundingBox();
  const surface=await page.locator(mode==='edit'?'#edit-address-warning':'#play-stamp').boundingBox();
  expect(box.y+box.height<=surface.y || surface.y+surface.height<=box.y).toBe(true);
  await page.unroute('https://cyberjapandata.gsi.go.jp/**');
  await retry.click();
  await expect(page.locator('.dtp-map-toggle')).toHaveAttribute('value','japan-terrain');
  if(mode==='viewer') await expect(page.locator('#play-seek')).toHaveValue('5000');
  else await expect(page.locator('.dtp-pin-title')).toHaveText('東京タワー');
});
