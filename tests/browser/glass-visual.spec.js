const { test, expect } = require('@playwright/test');
const { startExample } = require('./journey-example');
const fs=require('node:fs');
const path=require('node:path');
const folder=process.env.DTP_GLASS_OUTPUT;
test.use({trace:'off',deviceScaleFactor:1,serviceWorkers:'block'});
for(const language of ['ja','en']) for(const width of [1440,390]) for(const theme of ['dark','light']) test.describe(language+' '+theme+' '+width,()=>{
  const mobile=width===390;
  test.use({viewport:{width,height:mobile?844:900},isMobile:mobile,hasTouch:mobile});
  test('selected stop, playback at five seconds and edit access',async({page,baseURL})=>{
    const errors=[];
    page.on('pageerror',e=>errors.push(e.name));
    const h=await startExample(page,baseURL,{mode:'viewer',theme,language});
    async function capture(scene,selectors){
      await page.waitForTimeout(320);
      const boxes=await page.evaluate(selectors=>Object.fromEntries(Object.entries(selectors).map(([key,css])=>{
        const {x,y,width,height}=document.querySelector(css).getBoundingClientRect();
        return [key,[x,y,width,height].map(Math.round)];
      })),{...selectors,settings:scene==='edit-desktop'?'#edit-display':'#glass-controls',fold:scene==='edit-desktop'?'#edit-fold':'#glass-fold',credit:'.leaflet-control-attribution'});
      if(scene==='edit-desktop'){
        const y=await page.locator('#edit-list-nav').evaluate(el=>Math.round(el.getBoundingClientRect().bottom));
        boxes.editPane=[boxes.side[0],y,boxes.side[2],boxes.side[1]+boxes.side[3]-y];
      }
      if(!mobile && scene!=='playback'){
        boxes.zoom=await page.locator('.leaflet-control-zoom').evaluate(el=>{
          const {x,y,width,height}=el.getBoundingClientRect();
          return [x,y,width,height].map(Math.round);
        });
      }
      const dir=folder && (language==='ja'?folder:path.join(folder,language));
      if(dir) fs.mkdirSync(dir,{recursive:true});
      const filename=dir && path.join(dir,theme+'-'+scene);
      if(filename) await page.screenshot({path:filename+'.png',animations:'disabled'});
      const before=boxes.fold;
      const fold=page.locator(scene==='edit-desktop'?'#edit-fold':'#glass-fold');
      await fold.click();
      boxes.folded=Object.values(await fold.boundingBox()).map(Math.round);
      await fold.click();
      boxes.folded.forEach((v,i)=>expect.soft(Math.abs(v-before[i])).toBeLessThanOrEqual(1));
      const playback=scene.endsWith('playback');
      const expected=mobile?{
        settings:[156,playback?14:89,220,44],fold:[332,playback?14:89,44,44],
        credit:[170,playback?824:470,220,20],
        ...(playback?{controls:[14,686,362,134],back:[14,14,123,44],stamp:[14,68,362,117]}
          :{side:[12,12,366,67],card:[0,490,390,354]})
      }:{
        settings:playback?[1176,24,240,48]:scene==='edit-desktop'?[1228,20,192,48]:[1180,20,240,48],
        fold:playback?[1368,24,48,48]:[1372,20,48,48],credit:[1166,875,274,25],
        ...(playback?{controls:[325,780,790,87],back:[24,24,143,48],stamp:[24,94,300,305]}
          :{side:[20,20,389,846],zoom:[1372,761,46,92]}),
        ...(scene==='edit-desktop'?{editPane:[20,225,389,639],photo:[42,493,345,160]}:{})
      };
      for(const [name,box] of Object.entries(expected))
        box.forEach((v,i)=>expect.soft(Math.abs(boxes[name][i]-v),scene+' '+name+' '+i).toBeLessThanOrEqual(8));
      if(filename) fs.writeFileSync(filename+'.json',JSON.stringify({boxes,metrics:h.metrics}));
      return boxes;
    }
    async function choose(){
      await page.evaluate(()=>{
        const api=__productionEdit;
        api.map.fitBounds(api.state.pins.map(p=>[p.lat,p.lng]),{...mapExperience.fitPadding(),animate:false});
      });
      await page.locator('.leaflet-marker-icon[title="東京タワー"]').click();
      await expect(page.locator('.dtp-pin-photo img')).toBeVisible();
    }
    await choose();
    await expect(page.locator('.leaflet-marker-icon[title]')).toHaveCount(6);
    const view=await capture(mobile?'mobile':'desktop',{...(mobile?{side:'.dtp-stop-heading',card:'.dtp-stop-panel'}:{side:'.dtp-stop-panel'}),photo:'.dtp-pin-photo',audio:'.dtp-audio-play',heading:'.dtp-stop-heading',start:'.dtp-start'});
    await expect(page.locator('.dtp-start')).toBeVisible();
    const box=await page.locator('.dtp-start').boundingBox();
    for(const [values,expected] of [[Object.values(box),mobile?[257,25,109,40]:[43,178,343,46]],[view.photo,mobile?[18,556,354,214]:[83,312,306,187]]])
      values.forEach((v,i)=>expect.soft(Math.abs(v-expected[i])).toBeLessThanOrEqual(8));
    await page.evaluate(()=>{
      const map=__productionEdit.map;
      const center=map.getCenter(), zoom=map.getZoom();
      window.restoredView=()=>map.getCenter().equals(center,1e-6)&&map.getZoom()===zoom;
    });
    await page.locator('.dtp-start').click();
    await page.locator('#play-back').click();
    await expect(page.locator('.dtp-start')).toBeFocused();
    expect(await page.evaluate(()=>restoredView())).toBe(true);
    await page.locator('.dtp-stop-close').click();
    if(mobile) await page.locator('#mobile-sheet-route-tab').click();
    await page.locator('#journey-open').click();
    await page.locator('#journey-choice').selectOption(h.id);
    await page.locator('#journey-mode').selectOption('actual');
    await page.locator('#journey-play').click();
    await page.locator('#play-pause').click();
    await page.locator('#play-seek').fill('5000');
    await expect(page.locator('#play-stamp img')).toBeVisible();
    await expect(page.locator('.play-head.leaflet-marker-icon')).toBeInViewport();
    await expect(page.locator('.dtp-current-marker')).toBeVisible();
    await capture(mobile?'mobile-playback':'playback',{back:'#play-back',stamp:'#play-stamp',controls:'#play-controls'});
    await page.locator('#play-back').click();
    await page.unrouteAll({behavior:'wait'});
    const edit=await page.context().newPage();
    const previous=page;
    page=edit;
    page.on('pageerror',e=>errors.push(e.name));
    await startExample(page,baseURL,{theme,language});
    await choose();
    if(!mobile){
      await page.locator('.dtp-pin-edit').click();
      await expect(page.locator('#edit-photo img')).toBeVisible();
    }else {
      await expect(page.locator('.dtp-pin-edit')).toHaveCount(0);
      await expect(page.locator('#edit-address-warning')).toBeVisible();
      const obscured=await page.locator('.leaflet-marker-icon .map-route-number-badge').evaluateAll(badges=>{
        const warning=document.getElementById('edit-address-warning').getBoundingClientRect();
        return badges.filter(badge=>{
          const r=badge.getBoundingClientRect();
          return r.left < warning.right && r.right > warning.left && r.top < warning.bottom && r.bottom > warning.top;
        }).length;
      });
      expect(obscured).toBe(0);
    }
    await capture(mobile?'edit-mobile':'edit-desktop',mobile?{side:'.dtp-stop-heading',card:'.dtp-stop-panel'}:{side:'#edit-overlay .sheet-body',photo:'#edit-photo'});
    if(!mobile){
      await page.locator('#edit-next').click();
      await expect(page.locator('#edit-title')).toHaveValue('港区役所');
      await page.locator('#edit-previous').click();
      await expect(page.locator('#edit-title')).toHaveValue('東京タワー');
    }
    expect(errors).toEqual([]);
    await previous.close();
  });
});

for(const language of ['en','ja']) test('keyboard, compact, landscape and blur fallback '+language,async({page,baseURL})=>{
  test.setTimeout(60000);
  const h=await startExample(page,baseURL,{mode:'viewer',language});
  await page.addStyleTag({content:'* {backdrop-filter:none!important}'});
  await page.locator('#journey-open').focus();
  await page.keyboard.press('Enter');
  await page.locator('#journey-choice').selectOption(h.id);
  await page.locator('#journey-mode').selectOption('both');
  const samples=[];
  for(const [width,height] of [[320,720],[375,812],[760,844],[761,844],[1280,800],[844,390],[640,400]]){
    await page.setViewportSize({width,height});
    await page.waitForTimeout(160);
    const play=page.locator('#journey-play');
    expect.soft(await play.evaluate(el=>{
      const text=document.createRange();
      text.selectNodeContents(el);
      return text.getClientRects().length;
    })).toBe(1);
    await play.focus();
    await page.keyboard.press('Enter');
    await page.locator('#play-pause').click();
    const measured=await page.evaluate(()=>{
      const ids=['play-back','play-pause','play-prev','play-next','play-speed','play-seek','glass-fold'];
      const unobstructed=ids.every(id=>{
        const node=document.getElementById(id);
        const r=node.getBoundingClientRect();
        return r.left>=0 && r.right<=innerWidth+1 && r.top>=0 && r.bottom<=innerHeight+1
          && node.contains(document.elementFromPoint(r.left+r.width/2,r.top+r.height/2));
      });
      return {width:innerWidth,height:innerHeight,overflow:document.documentElement.scrollWidth-innerWidth,unobstructed};
    });
    samples.push(measured);
    expect.soft(measured).toEqual({width,height,overflow:0,unobstructed:true});
    await page.keyboard.press('Escape');
    await expect(page.locator('#journey-play')).toBeFocused();
    expect.soft(await page.locator('#journey-panel').evaluate(node=>node.scrollWidth-node.clientWidth)).toBe(0);
  }
  if(folder) fs.writeFileSync(path.join(folder,'widths-'+language+'.json'),JSON.stringify(samples));
});

test.describe('200% layout on a 1280 by 800 display',()=>{
  test.use({viewport:{width:640,height:400},deviceScaleFactor:2});
  test('journey playback controls fit a 640 by 400 CSS viewport',async({page,baseURL})=>{
    const h=await startExample(page,baseURL,{mode:'viewer',language:'en'});
    await page.locator('#mobile-sheet-route-tab').click();
    await page.locator('#journey-open').click();
    await page.locator('#journey-choice').selectOption(h.id);
    await page.locator('#journey-play').click();
    await page.locator('#play-pause').click();
    await expect(page.locator('#play-seek')).toBeInViewport({ratio:1});
    await page.locator('#play-back').click();
    await expect(page.locator('#journey-choice')).toBeVisible();
  });
});

for (const width of [641,760]) test('shared list opens clear of search and allows playback at '+width,async({page,baseURL})=>{
  await page.setViewportSize({width,height:844});
  await startExample(page,baseURL,{mode:'shared',language:width===641?'ja':'en'});
  const button=page.locator('#shared-panel-toggle');
  await expect(button).toBeVisible();
  expect(await button.evaluate(el=>{
    const r=el.getBoundingClientRect();
    return el.contains(document.elementFromPoint(r.left+r.width/2,r.top+r.height/2));
  })).toBe(true);
  await button.click();
  await expect(button).toHaveAttribute('aria-expanded','true');
  await page.locator('#shared-route-dock-toggle').click();
  await page.locator('.shared-play').first().click();
  await page.locator('#play-back').click();
  await button.click();
  await expect(button).toHaveAttribute('aria-expanded','false');
});
