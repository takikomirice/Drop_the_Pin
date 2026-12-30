// The actual client key and the server's sheet reader must agree.
const {test}=require('node:test');
const assert=require('node:assert/strict');
const {readFileSync}=require('node:fs');
const vm=require('node:vm');
const {harness}=require('./journey-harness');
function setup() {
  const h=harness();
  const group=h.api.getRouteGroups()[0];
  const client={getPinById:id=>h.pins.find(pin=>pin.id===id)};
  vm.runInNewContext(readFileSync(require.resolve('../src/client/route-display.js'),'utf8').split('// @dtp ordering')[0],client);
  const key=legacy=>client.buildRoadRouteCacheKey(group,null,'osrm',legacy);
  const cache=h.sheets.route_cache.rows[1];
  const canUse=()=>{
    if (!h.read('pin-route:tokyo-road')?.plan) return false;
    const receipt=h.api.saveJourney(h.request());
    return !!(receipt.ok && h.read(receipt.id)?.plan);
  };
  return {key,cache,canUse};
}
test('exact current client key allows confirmation',()=>{
  const {key,cache,canUse}=setup();
  cache[0]=key(false);
  assert.equal(canUse(),true);
});
test('legacy display key must never allow confirmation',()=>{
  const {key,cache,canUse}=setup();
  cache[0]=key(true);
  assert.equal(canUse(),false);
});
test('cache isolates identical routes, rejects expiry and malformed points',()=>{
  const h=harness(), row=h.sheets.route_cache.rows[1];
  const lookup=()=>h.api.getRouteCache({cacheKey:row[0],routeId:'tokyo-road'});
  h.sheets.route_cache.rows.splice(1,0,[row[0],'other',row[2],'osrm','','']);
  assert.equal(lookup().routeId,'tokyo-road');
  assert.ok(h.read('pin-route:tokyo-road'));
  row[5]='2000-01-01';
  assert.equal(lookup().ok,false);
  row[5]='';
  row[2]='[[1,2],[null,2],[3,4]]';
  assert.equal(lookup().ok,false);
});
test('general journey read requires a separate viewer grant or edit access',()=>{
  const h=harness(), receipt=h.api.saveJourney(h.request());
  for (const payload of [{}, {shareToken:'x'},{viewerAudioToken:'x'},{mode:'viewer'}])
    assert.throws(()=>h.api.getJourney(payload),/DENIED/);
  assert.equal(h.api.getJourney({...h.request(),id:receipt.id}).revision,1);
  assert.equal(h.api.getJourney({__editToken:'synthetic'}).length,1);
});
test('new link explicitly grants exactly one journey revision',()=>{
  const h=harness(), req=h.request(), receipt=h.api.saveJourney(req);
  h.api.buildSharedViewUrl_=()=> '';
  const link={__editToken:'synthetic',routeTargets:[{type:'pin-route',id:'tokyo-road'},{type:'gpx-route',id:'split'}]};
  const old=h.api.createShareLink(link);
  const selection={id:receipt.id,revision:receipt.revision};
  assert.equal(h.api.createShareLink({...link,routeTargets:[],journey:selection}).errorCode,'JOURNEY_NOT_SHARED');
  const grant=h.api.createShareLink({...link,journey:selection});
  const read=()=>h.api.getSharedViewData(grant.token).journey;
  assert.equal(h.api.getSharedViewData(old.token).journey,undefined);
  assert.deepEqual(Object.keys(read()).sort(),['actual','plan','stops']);
  assert.deepEqual(Object.keys(read().stops[0]).sort(),['occurrence','pinId']);
  assert.ok(h.api.saveJourney(h.update(req,receipt)).ok);
  assert.equal(read(),undefined);
});

test('profile is optional on legacy rows, preserved by old clients and never overwrites a custom column',()=>{
  const {api,sheets,audit}=harness();
  const group=api.getRouteGroups()[0];
  const write=patch=>api.saveRouteGroup({...group,__editToken:'synthetic',...patch});
  assert.equal(group.profile,undefined);
  assert.equal(audit.writes.length,0);
  assert.equal(write({profile:'walking'}).ok,false);
  assert.equal(write({profile:'sailing',routeMode:'straight'}).ok,false);
  assert.equal(audit.writes.length,0);
  sheets.routes.rows[0][14]='custom';
  assert.equal(write({profile:'cycling',routeMode:'straight'}).ok,false);
  assert.equal(sheets.routes.rows[0][14],'custom');
  sheets.routes.rows[0].pop();
  assert.equal(write({profile:'cycling',routeMode:'straight'}).ok,true);
  assert.equal(write({routeMode:'straight',name:'Renamed'}).ok,true);
  assert.equal(api.getRouteGroups()[0].profile,'cycling');
  assert.equal(api.getJourney({__editToken:'synthetic',id:'pin-route:tokyo-road'}).plan.profile,'cycling');
  assert.equal(audit.locked,false);
});

test('cache changes require explicit reconfirmation and do not replace a previously fixed line',()=>{
  const h=harness();
  const first=h.api.saveJourney(h.request());
  const original=h.read(first.id);
  const row=h.sheets.route_cache.rows[1];
  const oldLine=row[2];
  const different=JSON.parse(oldLine);
  different[1][0]+=0.000001;
  row[2]=JSON.stringify(different);
  const latest=h.read('pin-route:tokyo-road');
  assert.notEqual(latest.plan.sourceRevision,original.plan.sourceRevision);
  const renamed=h.update(h.request(),first);
  renamed.journey.plan=h.ref(original.plan);
  renamed.journey.name='Rename only';
  const saved=h.api.saveJourney(renamed);
  assert.equal(saved.ok,true);
  assert.equal(h.read(first.id).plan.sourceRevision,original.plan.sourceRevision);
  const next=h.update(h.request(),saved);
  assert.equal(h.api.saveJourney(next).ok,true);
  assert.equal(h.read(first.id).plan.sourceRevision,latest.plan.sourceRevision);
});

test('road approval rejects stale profiles, coordinate changes, order, closure, provider and malformed geometry',()=>{
  for(const change of [
    h=>{h.pins[0].lat+=1e-7;},
    h=>{h.sheets.route_pins.rows[1][2]=10;},
    h=>{h.sheets.routes.rows[1][4]=true;},
    h=>{h.sheets.route_cache.rows[1][3]='other';},
    h=>{h.sheets.route_cache.rows[1][2]='[[3,4],[99,4],[5,6]]';},
    h=>{h.sheets.route_cache.rows[1][5]='invalid';},
    h=>{h.sheets.routes.rows[0][14]='profile';h.sheets.routes.rows[1][14]='walking';},
    h=>{h.sheets.route_cache.rows.push([...h.sheets.route_cache.rows[1]]);}
  ]){
    const h=harness(),req=h.request();
    change(h);
    assert.equal(h.api.saveJourney(req).ok,false);
    assert.equal(h.audit.locked,false);
  }
});

for (const language of ['en','ja']) test('notes on new journey headers use the spreadsheet language only on creation '+language,()=>{
  const h=harness();
  const english=require('../src/i18n/server.en.json');
  const japanese=require('../src/i18n/server.ja.json');
  h.api.DTP_ENGLISH_=Object.fromEntries(english);
  h.api.dtpLanguagePack_=()=>({language:'ja',label:'日本語',messages:japanese});
  h.api.PropertiesService.getUserProperties=()=>({getProperty:()=>language});
  const request=h.request();
  assert.equal(h.audit.notes.length,0);
  assert.equal(h.api.saveJourney(request).ok,true);
  assert.equal(h.api.saveJourney(request).ok,true);
  assert.equal(h.api.saveRouteGroup({...h.api.getRouteGroups()[0],__editToken:'synthetic',profile:'driving'}).ok,true);
  const labels=Object.fromEntries(language==='ja'?japanese:english);
  const expected={journeys:'history',journey_stops:'stops',journey_plans:'plans',routes:'profile'};
  assert.deepEqual(h.audit.notes.map(x=>x.name).sort(),Object.keys(expected).sort());
  for(const note of h.audit.notes){
    assert.equal(note.locked,true);
    assert.equal(note.row,1);
    assert.equal(note.col,note.name==='routes'?15:1);
    assert.equal(note.text,labels['server.journey.'+expected[note.name]]);
  }
});
