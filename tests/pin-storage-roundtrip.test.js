const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '..', 'Code.js'), 'utf8');
function harness(timeZone = 'Asia/Tokyo', {convert = value => typeof value === 'string' ? value.replace(/^'/, '') : value, Clock = Date} = {}) {
  const rows = [];
  const receipts = require('./audio-storage-harness').makeHarness().sheets.get('import_receipts');
  let timezoneReads = 0;
  const lock = {held:false, releases:0, writes:0};
  const sheet = {
    getLastRow: () => rows.length,
    getLastColumn: () => rows[0].length,
    getDataRange: () => ({getValues: () => rows.map(row => row.slice())}),
    appendRow: row => rows.push(row.map(convert)),
    getRange: (r, c, n = 1, w = 1) => ({
      getValues: () => rows.slice(r - 1, r - 1 + n).map(row => row.slice(c - 1, c - 1 + w)),
      getFormulas: () => Array.from({length:n}, () => Array(w).fill('')),
      getValue: () => rows[r - 1][c - 1],
      setValue: value => { rows[r-1][c-1] = convert(value); lock.writes++; },
      setValues: values => {
        lock.writes++;
        values.forEach((row, i) => row.forEach((v, j) => { rows[r - 1 + i][c - 1 + j] = convert(v); }));
      }
    })
  };
  const context = vm.createContext({
    Date:Clock, console,
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    SpreadsheetApp: {getActiveSpreadsheet: () => ({
      getSpreadsheetTimeZone: () => {timezoneReads++; return timeZone;},
      getSheetByName: name => name === 'config' ? require('./legacy-access-fixture').legacyConfig() : name === 'map_info' ? sheet : name === 'import_receipts' ? receipts : name === 'route_pins' ? {getLastRow:()=>1} : null
    }), flush() {}},
    LockService: {getScriptLock: () => ({
      tryLock() { assert.equal(lock.held,false); lock.held = true; return true; },
      releaseLock() { lock.held = false; lock.releases++; }
    })},
    CacheService: {getScriptCache: () => ({get: key => key === 'EDIT_TOKEN_test-token' ? '1' : null})},
    Session: {getScriptTimeZone: () => 'Etc/UTC'},
    Utilities: {
      DigestAlgorithm:{SHA_256:'SHA_256'},Charset:{UTF_8:'UTF_8'},
      computeDigest: (_,value) => Array.from(require('node:crypto').createHash('sha256').update(value).digest()),
      getUuid: () => 'duplicate-local',
      formatDate: (date, zone, pattern) => {
        const p = Object.fromEntries(new Intl.DateTimeFormat('en-GB', {
          timeZone:zone, year:'numeric', month:'2-digit', day:'2-digit', hour:'2-digit', minute:'2-digit', second:'2-digit', hourCycle:'h23'
        }).formatToParts(date).map(part => [part.type, part.value]));
        return pattern.includes("'T'") ? `${p.year}-${p.month}-${p.day}T${p.hour}:${p.minute}:${p.second}` : `${p.year}/${p.month}/${p.day} ${p.hour}:${p.minute}:${p.second}`;
      }
    }
  });
  vm.runInContext(source + `;this.api={
    PinData,MAP_INFO_HEADERS,appendMapInfoRow_,updatePinDetails,duplicatePin,bulkUpdatePinMetadata,
    encodeSpreadsheetLiteral_,movePin,unplacePin,photoAttachTarget_,audioReceiptMapTarget_,saveMapData,
    finalizeImportPhotoAttach_,finalizeImportAudioLink_,writeImportReceipt_,bulkUpdatePinStatus
  };`, context);
  const api = context.api;
  rows.push(Array.from(api.MAP_INFO_HEADERS));
  const row = Array(16).fill('');
  Object.assign(row, {0:'2026/09/09 14:00:00',1:'original',5:'#e53935',8:'pin-1',14:'default'});
  rows.push(row);
  return {api, rows, row, sheet, receipts, lock, timezoneReads:()=>timezoneReads, edit:data=>api.updatePinDetails({__editToken:'test-token',id:'pin-1',title:'edited',...data})};
}

test('stored Date uses spreadsheet timezone across a day boundary and survives edit/read', () => {
  const h = harness();
  h.row[12] = new Date('2025-07-19T23:16:45Z');
  const pin = h.api.PinData.rowToPin(h.row);
  assert.equal(pin.eventAt, '2025-07-20T08:16:45');
  assert.equal(h.edit({expectedUpdatedAt:'',eventAt:pin.eventAt}).ok, true);
  assert.equal(h.api.PinData.rowToPin(h.row).eventAt, pin.eventAt);
});

test('Date conversion honors spreadsheet DST instead of the script or machine timezone', () => {
  const h = harness('America/New_York');
  h.row[12] = new Date('2025-07-20T00:16:00Z');
  assert.equal(h.api.PinData.rowToPin(h.row).eventAt, '2025-07-19T20:16:00');
  h.row[12] = new Date('2025-01-20T00:16:00Z');
  assert.equal(h.api.PinData.rowToPin(h.row).eventAt, '2025-01-19T19:16:00');
  assert.equal(h.timezoneReads(), 1);
});

test('legacy text timestamps, blanks and invalid dates keep their validation behavior', () => {
  const h = harness();
  for (const [input, expected] of [['2024-02-29T12:30','2024-02-29T12:30'],['2025-02-29T12:30',''],['',''],[new Date(NaN),'']]) {
    h.row[12] = input;
    assert.equal(h.api.PinData.rowToPin(h.row).eventAt, expected);
  }
  assert.equal(h.timezoneReads(), 0);
});

test('editing formula-like text roundtrips as literal text in title, description and tags', () => {
  const h = harness();
  for (const text of ['=1+1','+example','-example','@example',"'example",'\u200Bdtp-sheet:v1:v:=example']) {
    assert.equal(h.edit({expectedUpdatedAt:h.row[13],title:text,description:text,tags:[text]}).ok, true);
    const pin = h.api.PinData.rowToPin(h.row);
    assert.equal(pin.title, text);
    assert.equal(pin.description, text);
    assert.equal(pin.tags[0], text);
    for (const column of [1,2,11]) assert.equal(h.row[column].startsWith('='), false);
  }
});

test('duplicate and bulk tag editing retain literal encoding without leaking its marker', () => {
  const h = harness();
  for (const column of [1,2,11]) h.row[column] = h.api.encodeSpreadsheetLiteral_('=1+1');
  const duplicated = h.api.duplicatePin({__editToken:'test-token',sourcePinId:'pin-1',mode:'unplaced'});
  assert.equal(duplicated.ok, true);
  assert.equal(h.rows[2][1].startsWith('='), false);
  assert.equal(h.rows[2][2].startsWith('='), false);
  assert.equal(h.api.PinData.rowToPin(h.rows[2]).tags[0], '=1+1');
  const result = h.api.bulkUpdatePinMetadata({__editToken:'test-token',ids:['pin-1'],versions:[{id:'pin-1',expectedUpdatedAt:''}],tagMode:'add',tags:['second']});
  assert.equal(result.ok, true);
  assert.deepEqual(Array.from(h.api.PinData.rowToPin(h.row).tags), ['=1+1','second']);
  assert.equal(h.row[11].startsWith('='), false);
});

test('duplicate response matches stored text even when user text resembles the codec marker', () => {
  const h = harness();
  const value = '\u200Bdtp-sheet:v1:v:=literal-user-text';
  for (const column of [1,2,11]) h.row[column] = h.api.encodeSpreadsheetLiteral_(value);
  const result = h.api.duplicatePin({__editToken:'test-token',sourcePinId:'pin-1',mode:'unplaced'});
  const loaded = h.api.PinData.rowToPin(h.rows[2]);
  assert.equal(result.pin.title, loaded.title);
  assert.equal(result.pin.description, value);
  assert.equal(result.pin.tags[0], value);
});

test('two tabs: stale tag save cannot erase the first description, even on an unversioned row', () => {
  const h = harness();
  const tabA = h.api.PinData.rowToPin(h.row);
  const tabB = h.api.PinData.rowToPin(h.row);
  assert.equal(h.edit({...tabA, description:'first tab', expectedUpdatedAt:tabA.updatedAt}).ok,true);
  const first = h.row.slice();
  const stale = h.edit({...tabB, tags:['second'], expectedUpdatedAt:tabB.updatedAt});
  assert.equal(stale.ok,false);
  assert.match(stale.error,/Updated elsewhere.+reload/);
  assert.equal(h.row[2],'first tab');
  assert.deepEqual(h.row,first);
  assert.deepEqual(h.lock,{held:false,releases:2,writes:1});
  assert.equal(h.edit({title:'unversioned'}).ok,false);
  assert.deepEqual(h.row,first);
});

for (const method of ['updatePinDetails','movePin','unplacePin']) {
  test(method + ' rejects missing versions even on a blank version row', () => {
    const h = harness();
    const result = h.api[method]({__editToken:'test-token',id:'pin-1',title:'change',lat:40,lng:140});
    assert.equal(result.ok,false);
    assert.match(result.error,/reload/i);
    assert.equal(h.lock.writes,0);
    assert.equal(h.lock.held,false);
  });
}

test('the lock protects the version check and invalid explicit versions fail closed', () => {
  const h = harness();
  h.row[13] = new Date('2026-01-01T00:00:00Z');
  const pin = h.api.PinData.rowToPin(h.row);
  const range = h.sheet.getRange;
  h.sheet.getRange = (...args) => {
    assert.equal(h.lock.held,true);
    return range(...args);
  };
  assert.equal(h.edit({expectedUpdatedAt:pin.updatedAt}).ok,true);
  for (const version of [pin.updatedAt,'',null,0,{}]) {
    assert.equal(h.edit({expectedUpdatedAt:version}).ok,false);
  }
  assert.equal(h.lock.writes,1);
  assert.equal(h.lock.held,false);
});

const fixedTime = '2026-12-28T00:00:00.000Z';
class Clock extends Date {
  constructor(...args) { super(...(args.length ? args : [fixedTime])); }
  static now() { return Date.parse(fixedTime); }
}

test('rapid edits and bulk metadata changes cannot reuse a millisecond version', () => {
  const h = harness('Asia/Tokyo',{Clock});
  const first = h.edit({expectedUpdatedAt:''});
  const second = h.edit({expectedUpdatedAt:first.updatedAt});
  const bulk = h.api.bulkUpdatePinMetadata({__editToken:'test-token',ids:['pin-1'],versions:[{id:'pin-1',expectedUpdatedAt:second.updatedAt}],tagMode:'add',tags:['a']});
  const versions = [first.updatedAt,second.updatedAt,bulk.updates[0].updatedAt];
  assert.equal(new Set(versions).size,3);
  assert.equal(h.edit({expectedUpdatedAt:first.updatedAt}).ok,false);
});

for (const action of ['movePin','unplacePin']) {
  for (const mediaKind of ['photo','audio']) test(action + ' then ' + mediaKind + ' commits the link on the same row', () => {
    const h = harness();
    const {makeHarness} = require('./audio-storage-harness');
    const receipts = makeHarness().sheets.get('import_receipts');
    const result = h.api[action]({__editToken:'test-token',id:'pin-1',lat:40,lng:140,expectedUpdatedAt:''});
    const target = {targetPinId:'pin-1',operationMode:'attach-existing-pin',expectedUpdatedAt:result.updatedAt};
    const expected = {idempotencyKeyHash:'key',payloadHash:'payload',pinId:'pin-1',leaseOwner:'owner',
      targetFolderId:'folder',tempFileName:'temp'};
    h.api.writeImportReceipt_(receipts,{...expected,idempotencyKey:'key',mediaKind,fileId:'media',imageUrl:'image'});
    if (mediaKind === 'photo') h.api.finalizeImportPhotoAttach_(receipts,h.sheet,expected,target);
    else h.api.finalizeImportAudioLink_(receipts,h.sheet,expected,target);
    assert.equal(h.row[mediaKind === 'photo' ? 6 : 15],'media');
    assert.deepEqual(h.row.slice(3,5),action === 'movePin' ? [40,140] : ['','']);
    assert.equal(h.lock.held,false);
  });

  test(action + ' returns the exact saved version for immediate photo and audio attachment', () => {
    const h = harness('Asia/Tokyo',{Clock});
    h.row[13] = fixedTime;
    const request = {__editToken:'test-token',id:'pin-1',lat:40,lng:140,expectedUpdatedAt:fixedTime};
    const result = h.api[action](request);
    assert.equal(result.ok,true);
    assert.equal(result.updatedAt,h.row[13]);
    assert.notEqual(result.updatedAt,fixedTime);
    const target = {targetPinId:'pin-1',operationMode:'attach-existing-pin',expectedUpdatedAt:result.updatedAt};
    assert.equal(h.api.photoAttachTarget_(h.sheet,target,null).target.rowNumber,2);
    assert.equal(h.api.audioReceiptMapTarget_(h.sheet,target,null).target.rowNumber,2);
    assert.equal(h.edit({description:'other tab',expectedUpdatedAt:result.updatedAt}).ok,true);
    assert.throws(() => h.api.photoAttachTarget_(h.sheet,target,null), {code:'PIN_PHOTO_ATTACH_CONFLICT'});
    assert.throws(() => h.api.audioReceiptMapTarget_(h.sheet,target,null), {code:'PIN_AUDIO_CONFLICT'});
    const snapshot = h.row.slice();
    assert.equal(h.api[action](request).ok,false);
    assert.deepEqual(h.row,snapshot);
    assert.equal(h.lock.held,false);
  });
}

test('a lost saveMapData response can be retried without appending the pin twice', () => {
  const h = harness();
  const data = {__editToken:'test-token',requestId:'6539cf94-18b1-4499-9022-3b85e360d8de',title:'new',lat:35,lng:139};
  const first = h.api.saveMapData(data);
  const replay = h.api.saveMapData({...data,lat:36});
  assert.equal(h.rows.length,3);
  assert.equal(replay.id,first.id);
  assert.equal(replay.pin.lat,35);
  assert.equal(replay.deduplicated,true);
  assert.equal(h.lock.held,false);
  assert.throws(() => h.api.saveMapData({...data,__editToken:''}),/EDIT_ACCESS_DENIED/);
});

test('a versioned bulk status update at the same millisecond invalidates an open editor', () => {
  const h = harness('Asia/Tokyo',{Clock});
  const {updatedAt} = h.edit({expectedUpdatedAt:''});
  const status = h.api.bulkUpdatePinStatus({__editToken:'test-token',ids:['pin-1'],versions:[{id:'pin-1',expectedUpdatedAt:updatedAt}],status:'完了'});
  assert.equal(status.updatedCount,1);
  assert.equal(h.edit({expectedUpdatedAt:updatedAt,status:'未対応'}).ok,false);
  assert.equal(h.row[10],'done');
});

// The real sheet consumed one apostrophe and converted unquoted text on write.
function convertCell(value) {
  if (typeof value !== 'string') return value;
  if (value.startsWith("'")) return value.slice(1);
  if (value === '001') return 1;
  if (value === '1/2') return new Date('2026-01-02T00:00:00Z');
  if (/^\d{4}\/\d\d\/\d\d \d\d:\d\d:\d\d$/.test(value)) return new Date(value);
  return value;
}

test('new pins and later partial saves preserve numeric and date-like text', () => {
  const h = harness('Asia/Tokyo',{convert:convertCell});
  const input = {title:'001',description:'1/2',tags:['001']};
  const added = h.api.saveMapData({...input,__editToken:'test-token',lat:35,lng:139});
  assert.equal(added.ok,true);
  assert.deepEqual([1,2,11].map(i=>h.rows[2][i]),['001','1/2','001']);
  assert.equal(h.edit({...input,expectedUpdatedAt:''}).ok,true);
  assert.equal(h.edit({expectedUpdatedAt:h.row[13],title:"'001"}).ok,true);
  assert.deepEqual([1,2,11].map(i=>h.row[i]),["'001",'1/2','001']);
  const bulk = {__editToken:'test-token', ids:['pin-1'],tagMode:'replace',tags:['1/2']};
  bulk.versions = [{id:'pin-1',expectedUpdatedAt:h.row[13]}];
  const saved = h.api.bulkUpdatePinMetadata(bulk);
  assert.equal(saved.updatedCount,1);
  assert.equal(h.row[11],'1/2');
  bulk.versions[0].expectedUpdatedAt = saved.updates[0].updatedAt;
  assert.equal(h.api.bulkUpdatePinMetadata(bulk).updatedCount,0);
});

test('duplicate version matches the stored row for immediate attachment, move and edit', () => {
  const h = harness('Asia/Tokyo',{convert:convertCell});
  assert.equal(h.edit({expectedUpdatedAt:'',title:'001',description:'1/2',tags:['001']}).ok,true);
  const loaded = h.api.PinData.rowToPin(h.row);
  const copy = h.api.duplicatePin({__editToken:'test-token',sourcePinId:'pin-1',mode:'unplaced'}).pin;
  const target = {targetPinId:copy.id,operationMode:'attach-existing-pin',expectedUpdatedAt:copy.updatedAt};
  assert.equal(loaded.title,'001');
  assert.equal(loaded.description,'1/2');
  assert.equal(loaded.tags[0],'001');
  assert.equal(copy.description,loaded.description);
  assert.equal(copy.updatedAt,h.rows[2][13]);
  for (const name of ['photoAttachTarget_', 'audioReceiptMapTarget_']) {
    assert.doesNotThrow(()=>h.api[name](h.sheet,target,null));
  }
  const payload={__editToken:'test-token',id:copy.id,expectedUpdatedAt:copy.updatedAt};
  const moved=h.api.movePin({...payload,lat:35,lng:139});
  assert.equal(moved.ok,true);
  assert.equal(h.api.updatePinDetails({...payload,title:'001',expectedUpdatedAt:moved.updatedAt}).ok,true);
});

for (const [method, change] of [
  ['bulkUpdatePinMetadata',{tagMode:'add',tags:['new']}],
  ['bulkUpdatePinStatus',{status:'完了'}]
]) {
  test(method + ' rejects omitted versions without writing', () => {
    const h = harness();
    const result = h.api[method]({__editToken:'test-token',ids:['pin-1'],...change});
    assert.equal(result.ok,false);
    assert.match(result.error,/reload/i);
    assert.equal(h.lock.writes,0);
    assert.equal(h.lock.held,false);
  });

  test(method + ' checks all selected versions under lock before changing either row', () => {
    const h = harness();
    const second = h.row.slice();
    second[8] = 'pin-2';
    second[13] = 'b';
    h.rows.push(second);
    const range = h.sheet.getRange;
    h.sheet.getRange = (...args) => {
      assert.equal(h.lock.held,true);
      return range(...args);
    };
    const versions = [{id:'pin-1',expectedUpdatedAt:''},{id:'pin-2',expectedUpdatedAt:'b'}];
    const save = versions => h.api[method]({__editToken:'test-token',ids:['pin-2','pin-1'],versions,...change});
    const first = h.edit({description:'A',expectedUpdatedAt:''});
    const before = JSON.stringify(h.rows);
    const stale = save(versions);
    assert.equal(stale.ok,false);
    assert.match(stale.error,/Updated elsewhere.+reload/);
    versions[0].expectedUpdatedAt = first.updatedAt;
    for (const invalid of [null, [], [versions[0]], [versions[1],versions[1]],
      [versions[0], {id:'pin-2',expectedUpdatedAt:null}], [...versions, {id:'extra',expectedUpdatedAt:''}]]) {
      assert.equal(save(invalid).ok,false);
    }
    h.rows.push(second.slice());
    assert.equal(save(versions).ok,false);
    h.rows.pop();
    assert.equal(JSON.stringify(h.rows),before);
    assert.equal(h.lock.writes,1);
    assert.equal(h.lock.held,false);
    const result = save(versions);
    assert.equal(result.updatedCount,2);
    assert.deepEqual(Array.from(result.updates,u => [u.id,u.updatedAt]),[['pin-2',second[13]],['pin-1',h.row[13]]]);
    const saved = result.updates.map(u => ({id:u.id,expectedUpdatedAt:u.updatedAt}));
    const writes = h.lock.writes;
    assert.equal(save(saved).updatedCount,0);
    assert.equal(h.lock.writes,writes);
    assert.equal(h.edit({expectedUpdatedAt:saved[1].expectedUpdatedAt,description:'B'}).ok,true);
    assert.equal(h.api.movePin({__editToken:'test-token',id:'pin-2',lat:32,lng:140,expectedUpdatedAt:saved[0].expectedUpdatedAt}).ok,true);
    assert.equal(h.lock.held,false);
  });

  test(method + ' invalidates old editors even when a later column write fails', () => {
    const h = harness();
    const range = h.sheet.getRange;
    h.sheet.getRange = (...args) => {
      const result = range(...args);
      if (args[1] === 11 || args[1] === 12) result.setValues = () => { throw Error('write failed'); };
      return result;
    };
    assert.throws(() => h.api[method]({__editToken:'test-token',ids:['pin-1'],
      versions:[{id:'pin-1',expectedUpdatedAt:''}],...change}),/write failed/);
    assert.equal(h.lock.held,false);
    assert.equal(h.edit({expectedUpdatedAt:''}).ok,false);
  });
}

const draft = {__editToken:'test-token',requestId:'74078a36-41b5-430f-9992-3a919f4a06f3',title:'draft',lat:35,lng:139};

test('saveMapData stops on damaged receipt headers or duplicate keys and directs the administrator to restore history', () => {
  for (const width of [16, 17, 21, 'duplicate']) {
    const h = harness();
    assert.equal(h.api.saveMapData(draft).ok,true);
    if (width === 'duplicate') {
      h.receipts.appendRow(h.receipts.rows[1]);
    } else {
      for (const row of h.receipts.rows) row.length = width;
      h.receipts.rows[0][0] = 'private invalid header';
    }
    const before = JSON.stringify([h.receipts.rows,h.rows]);
    const result = h.api.saveMapData(draft);
    assert.equal(result.ok,false);
    assert.equal(JSON.stringify([h.receipts.rows,h.rows]),before);
    assert.equal(h.lock.held,false);
    assert.match(result.error,/Copy your input/);
    assert.match(result.error,/administrator.+Restore/);
    assert.doesNotMatch(result.error,/reload|Reload|再読み込み|private|draft|test-token|74078a36/);
  }
});

for (const width of [16,17]) test('saveMapData refuses short history on first save and replay, width='+width, () => {
  for (const replay of [false,true]) {
    const h = harness();
    if (replay) assert.equal(h.api.saveMapData(draft).ok,true);
    for (const row of h.receipts.rows) row.length = width;
    const before = JSON.stringify([h.receipts.rows,h.rows]);
    const result = h.api.saveMapData(draft);
    assert.equal(result.ok,false);
    assert.match(result.error,/administrator.+Restore/);
    assert.equal(JSON.stringify([h.receipts.rows,h.rows]),before);
    assert.equal(h.lock.held,false);
  }
});

test('saveMapData preserves source history and user columns across save and replay', () => {
  for (const width of [21,22]) {
    const h = harness();
    const headers = h.receipts.rows[0];
    if (width === 22) headers.push('custom');
    const prior = Array(width).fill('');
    prior[0] = 'previous';
    prior[16] = 'source';
    if (width === 22) prior[21] = '=preserve()';
    h.receipts.appendRow(prior);
    assert.equal(h.api.saveMapData(draft).ok,true);
    assert.equal(h.api.saveMapData(draft).deduplicated,true);
    assert.equal(headers.length,width);
    if (width === 22) assert.equal(headers[21],'custom');
    assert.deepEqual(h.receipts.rows[1],prior);
    assert.equal(h.receipts.rows.length,3);
    assert.equal(h.lock.held,false);
  }
});

test('saveMapData does not recreate a deleted pin when the original response was lost', () => {
  const h = harness();
  const first = h.api.saveMapData(draft);
  assert.equal(first.ok,true);
  h.rows.pop();
  const replay = h.api.saveMapData({...draft,lat:42});
  assert.equal(replay.ok,false);
  assert.match(replay.error,/deleted.+reload/);
  assert.equal(h.rows.length,2);
  assert.equal(h.receipts.rows.length,2);
  assert.equal(h.receipts.rows[1].length,21);
  assert.equal(h.receipts.rows[1][4],'completed');
  assert.equal(h.lock.held,false);
});

test('a draft key cannot choose or adopt an existing pin ID, even if its timestamp differs only on replay', () => {
  const h = harness();
  h.row[8] = draft.requestId;
  assert.equal(h.api.saveMapData(draft).ok,false);
  assert.equal(h.rows.length,2);
  assert.equal(h.receipts.rows.length,1);
  h.row[8] = 'original';
  const first = h.api.saveMapData(draft);
  assert.notEqual(first.id,draft.requestId);
  assert.equal(h.rows[2][8],first.id);
  h.rows[2][0] = 'other creation';
  h.rows[2][1] = 'unrelated';
  const replay = h.api.saveMapData(draft);
  assert.equal(replay.ok,false);
  assert.equal(replay.pin,undefined);
  assert.equal(h.rows.length,3);
  assert.equal(h.lock.held,false);
});

test('a confirmed append failure permits first save at new coordinates and preserves legacy receipt rows', () => {
  const h = harness();
  const legacy = Array(16).fill('');
  legacy[0] = 'prior-key';
  legacy[7] = 'prior-pin';
  legacy[15] = '=preserve()';
  h.receipts.appendRow(legacy);
  const append = h.sheet.appendRow;
  h.sheet.appendRow = () => {assert.equal(h.lock.held,true); throw Error('append failed');};
  assert.equal(h.api.saveMapData(draft).ok,false);
  assert.equal(h.lock.held,false);
  assert.equal(h.receipts.rows[2][4],'failed');
  h.sheet.appendRow = append;
  const result = h.api.saveMapData({...draft,lat:40});
  assert.equal(result.ok,true);
  assert.equal(h.rows[2][3],40);
  assert.equal(h.receipts.rows.length,3);
  assert.deepEqual(h.receipts.rows[1],legacy);
  assert.equal(h.receipts.rows[2][4],'completed');
  assert.equal(h.lock.held,false);
});

for (const deleted of [false,true]) test('interruption after map append never appends twice, deleted='+deleted, () => {
  const h = harness();
  const range = h.receipts.getRange;
  h.receipts.getRange = (...args) => {
    const r = range(...args);
    if (args[0] === 2 && args[1] === 5) r.setValue = () => {throw Error('journal update failed');};
    return r;
  };
  assert.equal(h.api.saveMapData(draft).ok,false);
  assert.equal(h.rows.length,3);
  assert.equal(h.receipts.rows[1][4],'reserved');
  assert.equal(h.lock.held,false);
  if (deleted) h.rows.pop();
  h.receipts.getRange = range;
  const replay = h.api.saveMapData({...draft,lat:41});
  assert.equal(replay.ok,!deleted);
  if (!deleted) {
    assert.equal(replay.deduplicated,true);
    assert.equal(replay.pin.lat,35);
    assert.equal(h.receipts.rows[1][4],'completed');
  }
  assert.equal(h.rows.length,deleted ? 2 : 3);
  assert.equal(h.lock.held,false);
});

test('journal failures and collisions stop before append and never overwrite other receipts', () => {
  const h = harness();
  assert.throws(()=>h.api.saveMapData({...draft,__editToken:''}),/EDIT_ACCESS_DENIED/);
  assert.equal(h.receipts.rows.length,1);
  const append = h.receipts.appendRow;
  h.receipts.appendRow = () => { throw Error('no receipt'); };
  assert.equal(h.api.saveMapData(draft).ok,false);
  assert.equal(h.rows.length,2);
  h.receipts.appendRow = append;
  assert.equal(h.api.saveMapData(draft).ok,true);
  h.receipts.rows[1][18] = 'delete-pin-photo';
  const before = JSON.stringify(h.receipts.rows);
  assert.equal(h.api.saveMapData(draft).ok,false);
  assert.equal(JSON.stringify(h.receipts.rows),before);
  assert.equal(h.rows.length,3);
  assert.equal(h.lock.held,false);
});

test('an unconfirmed reservation never creates an untracked row or changes a previous receipt', () => {
  const h = harness();
  const prior = Array(21).fill('');
  prior[0] = 'existing';
  prior[4] = 'completed';
  h.receipts.appendRow(prior);
  h.receipts.appendRow = () => {};
  assert.equal(h.api.saveMapData(draft).ok,false);
  assert.equal(h.rows.length,2);
  assert.deepEqual(h.receipts.rows[1],prior);
  assert.equal(h.lock.held,false);
});

test('an append that throws after writing cannot be treated as a failed first save', () => {
  const h = harness();
  const append = h.sheet.appendRow;
  h.sheet.appendRow = row => { append(row); throw Error('response lost'); };
  assert.equal(h.api.saveMapData(draft).ok,false);
  assert.equal(h.receipts.rows[1][4],'reserved');
  assert.equal(h.rows.length,3);
  h.rows.pop();
  h.sheet.appendRow = append;
  assert.equal(h.api.saveMapData(draft).ok,false);
  assert.equal(h.rows.length,2);
  assert.equal(h.lock.held,false);
});

test('replay recognizes a timestamp converted to a Date in the sheet timezone and retains later edits', () => {
  const h = harness('Asia/Tokyo',{Clock});
  const first = h.api.saveMapData(draft);
  assert.equal(first.ok,true);
  h.rows[2][0] = new Clock('2026-12-27T15:00:00Z');
  const later = h.edit({id:first.id,title:'other tab',expectedUpdatedAt:''});
  assert.equal(later.ok,true);
  const replay = h.api.saveMapData(draft);
  assert.equal(replay.pin.title,'other tab');
  assert.equal(replay.pin.updatedAt,later.updatedAt);
  assert.equal(h.rows.length,3);
});
