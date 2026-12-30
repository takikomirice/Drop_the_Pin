const assert = require('node:assert/strict');
const fs = require('node:fs');
const test = require('node:test');
const vm = require('node:vm');
const { makeHarness } = require('./audio-storage-harness');

const code = fs.readFileSync('Code.js', 'utf8');
const pack = fs.readFileSync('Ja.js', 'utf8');

function fixture(lang = '', installed = true) {
  const h = makeHarness({ sheets: { config: [
    ['設定項目', '値', '説明'],
    ['IMAGE_DRIVE_URL', 'private-url', ''],
    ['EDIT_KEY', 'private-key', '編集URL用の共有キー'],
    ['EDIT_URL', 'private-url', 'custom'],
    ['WEB_APP_URL', 'private-url', ''],
    ['EXTRA', 'private-extra', '']
  ] } });
  const state = { lang, alerts: [], menus: [], answer: 'NO', owner: true, locked: false,
    writes: [], notes: Array(16).fill(''), formula: 'config:5:3' };
  state.notes[1] = 'Custom title note';
  for (const [name, sheet] of h.sheets) {
    sheet.getSheetId = () => name;
    const get = sheet.getRange;
    sheet.getRange = (row, col, height = 1, width = 1) => {
      const range = get(row, col, height, width);
      range.getFormulas = () => Array.from({ length: height }, (_, i) =>
        Array.from({ length: width }, (_, j) => state.formula === [name, row + i, col + j].join(':') ? '=""' : ''));
      range.getNotes = () => [state.notes.slice(col - 1, col - 1 + width)];
      range.setNote = value => {
        assert.equal(state.locked, true);
        assert.equal(name, 'map_info');
        assert.equal(row, 1);
        state.writes.push(col);
        if (state.fail === col) throw Error('private-provider');
        if (state.ignore !== col) state.notes[col - 1] = value;
      };
      range.activate = () => {};
      return range;
    };
  }
  const ss = { getId: () => 'fixture', getName: () => 'fixture', getSheetByName: name => h.sheets.get(name),
    getSheets: () => [...h.sheets.values()] };
  const ui = {
    Button: { YES: 'YES', OK: 'OK' }, ButtonSet: { YES_NO: 'YES_NO', OK: 'OK', OK_CANCEL: 'OK_CANCEL' },
    createMenu(title) {
      return { title, items: [],
        addItem(label, fn) { this.items.push([label, fn]); return this; },
        addSubMenu(menu) { this.sub = menu; return this; },
        addToUi() { state.menus.push(this); }
      };
    },
    alert(title, text, buttons) {
      assert.equal(state.locked, false);
      state.alerts.push([title, text, buttons]);
      if (buttons === 'YES_NO') state.duringPrompt?.();
      return state.answer;
    }
  };
  const api = vm.createContext({
    SpreadsheetApp: { getUi: () => ui, getActiveSpreadsheet: () => ss, flush() {} },
    DriveApp: { searchFiles(query) {
      assert.equal(state.locked, false);
      assert.match(query, /'me' in owners/);
      let available = true;
      return { hasNext: () => available, next() {
        available = false;
        return { getId: () => state.owner ? 'fixture' : 'different' };
      } };
    } },
    CacheService: { getScriptCache: () => ({ get: () => '1' }) },
    LockService: { getScriptLock: () => ({
      tryLock() { state.locked = !state.busy; return state.locked; },
      releaseLock() { state.locked = false; }
    }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }), getUserProperties: () => ({
      getProperty: () => state.lang,
      setProperty: (key, value) => { state.lang = value; state.key = key; }
    }) }
  });
  vm.runInContext(code + (installed ? '\n' + pack : ''), api);
  return { api, state, h, ui, ss };
}

test('onOpen uses only user properties and the menu, with English fallback and private callbacks', () => {
  const { api, state, h } = fixture();
  delete api.DriveApp;
  delete api.LockService;
  delete api.SpreadsheetApp.getActiveSpreadsheet;
  api.onOpen({ language: 'ja' });
  const menu = state.menus.at(-1);
  assert.equal(menu.title, 'Settings');
  assert.equal(menu.items[0][0], 'Initial setup');
  assert.equal(menu.sub.title, 'Language');
  assert.deepEqual(menu.sub.items.map(([label]) => label), ['English', '日本語']);
  for (const [, fn] of menu.sub.items) assert.match(fn, /_$/);
  api[menu.sub.items[1][1]]();
  assert.equal(state.lang, 'ja');
  assert.ok(state.key);
  api.onOpen();
  const ja = state.menus.at(-1);
  assert.equal(ja.title, '設定');
  assert.equal(ja.sub.title, '言語');
  assert.deepEqual(ja.items.map(([label]) => label), ['初期設定', '編集URLを更新・開く', '編集キーを再生成', 'シートの説明を更新', 'ピンの移行内容を確認']);
  api[ja.sub.items[0][1]]();
  assert.equal(state.lang, 'en');
  assert.equal(h.audit.sheetWrites, 0);
  api.PropertiesService.getUserProperties = () => { throw Error('private-provider'); };
  api.onOpen();
  assert.equal(state.menus.at(-1).title, 'Settings');
  api[menu.sub.items[1][1]]();
  assert.doesNotMatch(JSON.stringify(state.alerts), /private/);
  for (const f of [fixture('ja', false), fixture('xx')]) {
    f.api.onOpen();
    assert.equal(f.state.menus[0].title, 'Settings');
  }
  const bare = fixture('ja', false);
  bare.api.onOpen();
  assert.equal(bare.state.menus[0].sub, undefined);
});

test('only the owner can confirm shared notes and only standard or blank targets change', () => {
  const { api, state, h } = fixture('ja');
  const config = h.sheets.get('config').rows;
  const original = structuredClone(config);
  const map = h.sheets.get('map_info').rows;
  const before = structuredClone(map);
  api.onOpen();
  const [, fn] = state.menus[0].items.find(([label]) => label === 'シートの説明を更新');
  assert.match(fn, /_$/);
  api[fn]('en');
  assert.match(state.alerts[0][1], /config.*C2/);
  assert.match(state.alerts[0][1], /map_info.*15/);
  assert.match(state.alerts[0][1], /バックアップ/);
  assert.equal(state.alerts[0][2], 'YES_NO');
  assert.equal(h.audit.sheetWrites + state.writes.length, 0);
  state.answer = 'YES';
  api[fn]();
  assert.equal(state.writes.length, 15);
  assert.equal(state.notes[1], 'Custom title note');
  assert.match(state.notes[0], /日時/);
  assert.match(config[1][2], /Google/);
  assert.deepEqual(config.slice(2), original.slice(2));
  assert.equal(config[1][1], original[1][1]);
  assert.deepEqual(map, before);
  const writes = h.audit.sheetWrites + state.writes.length;
  api[fn]();
  assert.equal(state.alerts.at(-1)[2], 'OK');
  assert.match(state.alerts.at(-1)[0], /不要/);
  assert.equal(h.audit.sheetWrites + state.writes.length, writes);
  state.lang = 'en';
  api[fn]();
  assert.match(config[2][2], /edit URL/i);
  assert.match(state.notes[0], /created/i);
  assert.deepEqual(config.slice(3), original.slice(3));
  assert.doesNotMatch(JSON.stringify(state.alerts), /private|custom/i);
});

test('ownership, schema, formulas, row identity, changed notes and lock conflicts stop before writing', () => {
  for (const change of [
    f => { f.state.owner = false; },
    f => { f.state.busy = true; },
    f => { f.state.formula = 'config:2:3'; },
    f => { f.state.notes[0] = 'manual'; },
    f => { f.h.sheets.get('config').rows[1][2] = 'manual'; },
    f => { f.h.sheets.get('config').rows[1][0] = 'EDIT_URL'; },
    f => { f.h.sheets.get('config').getSheetId = () => 'new'; },
    f => { f.h.sheets.get('map_info').rows[0].reverse(); }
  ]) {
    const f = fixture();
    f.state.answer = 'YES';
    f.state.duringPrompt = () => change(f);
    f.api.updateSheetNotes_();
    assert.equal(f.state.alerts[0][2], 'YES_NO');
    assert.match(f.state.alerts.at(-1)[0], /stopped/i);
    assert.equal(f.h.audit.sheetWrites + f.state.writes.length, 0);
    assert.equal(f.state.locked, false);
  }
  const f = fixture();
  f.state.owner = false;
  f.api.updateSheetNotes_();
  assert.match(f.state.alerts[0][1], /owner/);
  assert.equal(f.state.alerts[0][2], 'OK');
});

test('note write failures and incomplete writes are reported safely and can be resumed', () => {
  for (const key of ['ignore', 'fail']) {
    const { api, state } = fixture();
    state[key] = 3;
    state.answer = 'YES';
    api.updateSheetNotes_();
    assert.equal(state.locked, false);
    assert.match(state.alerts.at(-1)[0], /stopped/i);
    assert.doesNotMatch(JSON.stringify(state.alerts), /private/);
    delete state[key];
    api.updateSheetNotes_();
    assert.match(state.alerts.at(-1)[0], /updated/i);
    assert.equal(state.writes.filter(col => col === 1).length, 1);
  }
});

test('setup, edit URL and history recovery use the sheet language without leaking provider details', () => {
  for (const lang of ['en', 'ja']) {
    const { api, state, h } = fixture(lang);
    const ja = lang === 'ja';
    h.sheets.get('config').rows[4][1] = '';
    api.refreshAndOpenEditUrl();
    assert.match(state.alerts.at(-1)[0], ja ? /編集URL/ : /edit URL/);
    api.regenerateEditKeyFromMenu();
    assert.match(state.alerts.at(-1)[1], ja ? /使えなく/ : /stop working/);
    h.sheets.get('map_info').getRange = () => { throw Error('private-provider'); };
    api.setupSheet();
    assert.match(state.alerts.at(-1)[1], /map_info/);
    h.sheets.get('import_receipts').rows.length = 0;
    api.setupSheet();
    assert.match(state.alerts.at(-1)[1], ja ? /復元/ : /Restore/);
    h.sheets.delete('import_receipts');
    api.setupSheet();
    assert.match(state.alerts.at(-1)[1], ja ? /未導入/ : /never/);
    assert.equal(state.alerts.at(-1)[2], 'YES_NO');
    assert.doesNotMatch(JSON.stringify(state.alerts), /private/);
  }
});

test('web failures use safe stable codes and English fallback independently of the spreadsheet', () => {
  const { api } = fixture('ja');
  const request = { __editToken: 'fake', language: 'ja' };
  const failures = [
    [api.pinVersionConflict_({}, 'private'), 'PIN_UPDATE_CONFLICT'],
    [api.deletePin({ ...request, id: 'fake' }), 'PIN_DELETE_CONFLICT'],
    [api.createShareLink(request), 'SHARE_ROUTE_TARGETS_INVALID'],
    [api.importItemFailureFromError_(api.importItemError_('IMPORT_RECEIPT_CORRUPTED', 'private', false)), 'IMPORT_RECEIPT_CORRUPTED'],
    [api.getFolderContents_('private'), 'DRIVE_IMPORT_FOLDER_READ_FAILED'],
    [api.trackStorageFailureFromError_(Error('private')), 'TRACK_STORAGE_FAILED'],
    [api.pinDeletePrecheckFailure_(Error('private')), 'PIN_DELETE_PRECHECK_FAILED']
  ];
  for (const [result, code] of failures) {
    assert.equal(result.errorCode, code);
    assert.doesNotMatch(result.error, /private|[ぁ-んァ-ン一-龥]/);
    assert.match(result.error, /[a-z]/);
  }
  assert.equal(failures[3][0].retryable, false);
  assert.equal(failures[5][0].retryable, true);
  assert.throws(() => api.saveMapData({ language: 'ja' }), /EDIT_ACCESS_DENIED/);
  for (const scope of ['edit', 'view', 'shared']) {
    assert.doesNotMatch(api.getI18nJson_(scope), /server\.menu/);
  }
});

test('English alone can update exact legacy descriptions without changing other Japanese text', () => {
  const { api, state, h } = fixture('ja', false);
  const rows = h.sheets.get('config').rows;
  rows[3][2] = '独自の説明';
  state.answer = 'YES';
  api.updateSheetNotes_();
  assert.equal(rows[2][2], 'Shared key for the edit URL');
  assert.equal(rows[3][2], '独自の説明');
  assert.deepEqual(rows[0], ['設定項目', '値', '説明']);
});

test('partial packs cannot insert formulas and provider fields cannot masquerade as notices', () => {
  const { api, state, h } = fixture('fr', false);
  api.dtpLanguagePack_ = () => ({
    language: 'fr', label: 'Français', messages: [['server.config.folder', '=FORMULA()']]
  });
  state.answer = 'YES';
  api.updateSheetNotes_();
  assert.match(h.sheets.get('config').rows[1][2], /^Google Drive/);
  api.DriveApp.searchFiles = () => { throw { sheetNotice: 'private-provider' }; };
  api.updateSheetNotes_();
  assert.doesNotMatch(JSON.stringify(state.alerts), /private|FORMULA/);
});

test('GAS Web requests cannot select a spreadsheet language or confirm setup and key rotation', () => {
  const { api, h } = fixture('ja');
  api.SpreadsheetApp.getUi = () => null;
  for (const call of [api.setupSheet, api.promptWebAppUrl, api.refreshAndOpenEditUrl,
    api.showEditUrlDialog, api.regenerateEditKeyFromMenu]) {
    assert.throws(() => call('ja', true));
  }
  for (const name of ['useEnglish', 'useLanguagePack', 'saveSheetLanguage', 'updateSheetNotes',
    'inspectSheetNotes', 'runSheetCommand', 'migratePinSchema']) assert.equal(api[name], undefined);
  assert.equal(h.audit.sheetWrites, 0);
  let reads = 0;
  api.PropertiesService.getUserProperties = () => { reads++; return { getProperty: () => 'ja' }; };
  h.sheets.get('map_info').rows[0][1] = 'unknown';
  assert.throws(() => api.openMapInfoSheet_(), /map_info/);
  assert.equal(reads, 0);
});

test('preserve media root failures and reject unknown provider codes', () => {
  const { api } = fixture();
  const failure = code => api.importItemFailureFromError_(api.importItemError_(code, 'private', true));
  assert.equal(failure('DRIVE_MEDIA_ROOT_MISSING').errorCode, 'DRIVE_MEDIA_ROOT_MISSING');
  for (const key of ['constructor', '__proto__', 'private-provider']) {
    const result = failure(key);
    assert.equal(result.errorCode, 'IMPORT_ITEM_SAVE_FAILED');
    assert.equal(result.retryable, true);
    assert.doesNotMatch(JSON.stringify(result), /private/);
  }
});

test('English and Japanese guidance covers failures without serving private dictionary entries to browsers', () => {
  const { api } = fixture();
  for (const [id, en, ja] of [
    ['edit.concurrentUpdate', /Updated elsewhere.*reload/, /更新.*再読み込み/],
    ['edit.previousSaveUncertain', /deleted.*reload/, /削除.*再読み込み/],
    ['server.error.PIN_DELETE_CONFLICT', /changed.*Reload/, /更新.*再読み込み/],
    ['server.error.PIN_DELETE_PRECHECK_FAILED', /not deleted.*try again/, /削除.*再試行/],
    ['server.error.PIN_PHOTO_PROTECTION_UNAVAILABLE', /photo.*try again/, /写真.*再試行/],
    ['server.error.SHARED_PAYLOAD_TOO_LARGE', /fewer pins or routes/, /ピンまたはルートを減らして/],
    ['server.error.SHARE_ROUTE_TARGETS_INVALID', /routes to share/, /共有するルート/],
    ['server.history', /administrator.*Restore.*never.*backup/, /入力内容を控え.*管理者.*復元.*未導入.*バックアップ/],
    ['import.save.move', /pin was saved/, /ピンは登録しました/],
    ['import.save.attachMove', /photo was attached/, /写真は追加しました/],
    ['server.error.SPREADSHEET_MUTATION_BUSY', /Another update/, /別の更新処理/],
    ['import.save.sharing', /permission.*organization/, /共有設定.*共有変更権限.*組織の共有制限/]
  ]) {
    assert.match(api.translate_(id), en);
    assert.match(api.translate_(id, {}, 'ja'), ja);
  }
  for (const scope of ['edit', 'view', 'shared']) {
    const keys = Object.keys(api.getMessages_(scope, 'ja'));
    assert.equal(keys.some(key => key.startsWith('server.')), false);
  }
});

test('the migration review is a private menu action and rejects non-owners before any write', () => {
  for (const lang of ['en', 'ja']) {
    const { api, state, h } = fixture(lang);
    state.owner = false;
    state.answer = 'YES';
    api.onOpen();
    const review = state.menus[0].items.find(([label]) =>
      label === (lang === 'en' ? 'Review pin migration' : 'ピンの移行内容を確認'));
    assert.ok(review);
    assert.equal(review[1], 'migratePinSchema_');
    assert.equal(api.migratePinSchema, undefined);
    assert.throws(() => api[review[1]](), lang === 'en' ? /owner/i : /所有者/);
    assert.equal(state.alerts.length, 0);
    assert.equal(h.audit.sheetWrites, 0);
  }
});
