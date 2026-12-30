const assert = require('node:assert/strict');
const { createHash, randomUUID } = require('node:crypto');
const fs = require('node:fs');
const vm = require('node:vm');
const { makeHarness } = require('./audio-storage-harness');

const code = fs.readFileSync(require.resolve('../Code.js'), 'utf8');
const index = fs.readFileSync(require.resolve('../index.html'), 'utf8');
const address = name => name + '@' + 'example.invalid';
const installer = address('installer');
const other = address('other');

function fixture() {
  const { sheets } = makeHarness();
  const entries = new Map();
  const cache = new Map();
  const metadata = [];
  const calls = { active: 0, opened: [], sheets: [], writes: 0, releases: 0, logs: [] };
  const book = {
    getId: () => 'bound-book',
    getDeveloperMetadata: () => metadata.slice(),
    addDeveloperMetadata(key, value) {
      assert.equal(state.locked, true);
      metadata.push({ getKey: () => key, getValue: () => value });
    },
    getSheets: () => [...sheets.values()],
    getSheetByName(name) { calls.sheets.push(name); return sheets.get(name); }
  };
  const state = { active: installer, effective: installer, script: 'bound-script', book };
  const properties = {
    getProperty: key => entries.has(key) ? entries.get(key) : null,
    setProperties(values) {
      assert.equal(state.locked, true);
      calls.writes++;
      for (const [key, value] of Object.entries(values)) entries.set(key, value);
    }
  };
  const output = { setTitle() { return this; }, addMetaTag() { return this; }, setXFrameOptionsMode(mode) { calls.frame = mode; return this; } };
  const template = { evaluate: () => output };
  const api = {
    Session: {
      getActiveUser: () => ({ getEmail: () => state.active }),
      getEffectiveUser: () => ({ getEmail: () => state.effective })
    },
    ScriptApp: { getScriptId: () => state.script, getService: () => ({ getUrl: () => '' }) },
    SpreadsheetApp: {
      getActiveSpreadsheet() { calls.active++; return state.book; },
      openById(id) { calls.opened.push(id); return book; },
      getUi: () => ({ alert() {} })
    },
    PropertiesService: { getScriptProperties: () => properties },
    LockService: { getScriptLock: () => ({
      tryLock() { state.locked = !state.busy; return state.locked; },
      releaseLock() { state.locked = false; calls.releases++; }
    }) },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (_, value) => [...createHash('sha256').update(value).digest()],
      getUuid: randomUUID
    },
    HtmlService: {
      createTemplateFromFile: name => name === 'shared' ? template : ({ getRawContent: () => name === 'index' ? index : '' }),
      createTemplate: () => template, XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' }
    },
    CacheService: { getScriptCache: () => ({ get: key => cache.get(key), put: (key, value) => cache.set(key, value) }) },
    Logger: { log: (...args) => calls.logs.push(args) }
  };
  vm.runInNewContext(code, api);
  return { api, cache, state, calls, entries, properties, sheets, book, template };
}

function membersFixture(active = installer) {
  const f = fixture();
  f.api.bindContainer_();
  f.state.active = active;
  const roster = {
    revision: 7,
    members: [
      { memberId: 'a', email: address('admin'), role: 'admin', groupId: '', enabled: true },
      { memberId: 'b', email: other, role: 'editor', groupId: 'g', enabled: true },
      { memberId: 'c', email: address('peer'), role: 'editor', groupId: '', enabled: true },
      { memberId: 'd', email: address('viewer'), role: 'viewer', groupId: '', enabled: true }
    ],
    groups: [{ groupId: 'g', scope: 'group', enabled: true }]
  };
  const marker = ['DTP_ACCESS_V1', 'members/' + randomUUID() + '/' + f.entries.get('DTP_CONTAINER_CHECK_V1')];
  f.entries.set(marker[0], marker[1]);
  f.sheets.get('config').rows.push(marker);
  f.sheets.set('members', { getLastRow: () => 7 });
  f.api.readMemberRoster_ = ss => {
    assert.equal(ss, f.book);
    return roster;
  };
  const session = () => ({ __editToken: f.api.issueEditTokenFromRequest_({}) });
  return { ...f, roster, marker, session };
}

module.exports = { fixture, membersFixture, address, installer, other };
