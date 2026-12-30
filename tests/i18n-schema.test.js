const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const { makeHarness, pinRow, audioPayload, validMp3Bytes } = require('./audio-storage-harness');
const workbook = require('./fixtures/v3/workbook');

const read = name => fs.readFileSync(path.join(__dirname, '..', name), 'utf8');
const source = read('Code.js');
const english = [
  'timestamp', 'title', 'description', 'latitude', 'longitude', 'pinColor', 'fileId', 'imageUrl',
  'id', 'referenceUrls', 'status', 'tags', 'eventAt', 'updatedAt', 'icon', 'audioId'
];
const pairs = [['未対応', 'pending'], ['対応中', 'in_progress'], ['完了', 'done'], ['保留', 'on_hold'], ['', '']];
const { pins, jobs, csv, geo, readPreset, presetRow } = vm.runInNewContext(
  source + '\n' + read('src/client/import-job.js') + '\n' + read('src/client/pin-interchange.js') +
  '\n({pins: PinData, jobs: ImportJobCore, csv: CsvPinInterchangeCore, geo: GeoJsonPinInterchangeCore,' +
  'readPreset: inputPresetRowToModel_, presetRow: inputPresetToRow_})',
  { PIN_COLORS: [{ hex: '#e53935' }], PIN_ICONS: [{ id: 'default' }],
    PIN_STATUSES: pairs.slice(0, 4).map(pair => pair[1]), URL, crypto: { randomUUID: () => 'example' } }
);

for (const [legacy, id] of pairs) {
  test('pins, presets, drafts and interchange agree for ' + (id || 'blank'), () => {
    for (const status of [legacy, id]) {
      const pin = pins.rowToPin(pinRow({ status, title: '完了', description: '001', icon: 'default',
        color: '#e53935', links: '' }));
      assert.equal(pin.status, id);
      assert.equal(pin.title, '完了');
      assert.equal(pins.normalizeStatus(status), id);
      const preset = workbook().sheets.input_presets[1];
      preset[10] = status ? 'set' : 'clear';
      preset[11] = status;
      assert.equal(presetRow(readPreset(preset, 0))[11], id);
      assert.equal(jobs.createItem({ status }).status, id);
      const feature = { type: 'Feature', geometry: null, properties: { title: '完了', status } };
      const csvInput = 'schemaVersion,title,status\n1,完了,' + status;
      const geoInput = JSON.stringify({ type: 'FeatureCollection', features: [feature] });
      assert.equal(csv.buildImportJob(csvInput).items[0].status, id);
      assert.equal(geo.buildImportJob(geoInput).items[0].status, id);
      const exported = [{ ...pin, status }];
      const csvText = csv.serializePins(exported);
      const geoText = geo.serializePins(exported);
      assert.equal(csv.parseCsv(csvText)[1][8], id);
      assert.equal(JSON.parse(geoText).features[0].properties.status, id);
      for (const [core, text] of [[csv, csvText], [geo, geoText]]) {
        const item = core.buildImportJob(text).items[0];
        assert.equal(item.uploadStatus, 'queued');
        assert.equal(item.status, id);
        assert.equal(item.description, '001');
      }
    }
  });
}

test('unrecognized stored statuses survive reading and never become an allowed input', () => {
  for (const status of ['custom', 'constructor', '__proto__']) {
    assert.equal(pins.rowToPin(pinRow({ status })).status, status);
    assert.throws(() => pins.normalizeStatus(status));
    assert.throws(() => jobs.createItem({ status }));
  }
});

function copy() {
  const { sheets } = workbook();
  sheets.map_info[1][1] = '完了';
  sheets.map_info[1][2] = '001';
  sheets.map_info[0].push('extra');
  sheets.map_info[1].push('保留');
  sheets.map_info.push(pinRow({ id: 'extra', status: 'custom' }));
  return sheets;
}

test('audio imports cannot populate an unlabelled P column in a pre-audio map', () => {
  const headers = workbook().sheets.map_info[0].slice(0, 15);
  const h = makeHarness({ sheets: { map_info: [headers] } });
  const input = audioPayload({ audioBase64: Buffer.from(validMp3Bytes(2048)).toString('base64') });
  assert.equal(h.api.saveImportAudioItem(input).ok, false);
  assert.equal(h.audit.sheetWrites, 0);
  assert.equal(h.audit.drive.creates, 0);
});

function migration(sheets = copy()) {
  const h = makeHarness({ sheets });
  const data = () => Object.fromEntries([...h.sheets].map(([name, sheet]) => [name, sheet.rows]));
  const options = { answer: 'NO', owned: ['other', 'fixture'], locked: false, alerts: [] };
  const ss = {
    getName: () => "Pin's \\ map",
    getId: () => 'fixture',
    getSheetByName: name => h.sheets.get(name)
  };
  for (const [name, sheet] of h.sheets) {
    sheet.getSheetId = () => name;
    const getRange = sheet.getRange;
    sheet.getRange = (row, col, height = 1, width = 1) => {
      const range = getRange(row, col, height, width);
      range.getFormulas = () => Array.from({ length: height }, (_, i) =>
        Array.from({ length: width }, (_, j) => options.formula === [name, row + i, col + j].join(':') ? '=""' : ''));
      const write = range.setValues;
      range.setValues = values => {
        assert.equal(options.locked, true);
        if (options.fail === name + ':' + col) throw Error('simulated interruption');
        if (options.ignore === name + ':' + col) return range;
        return write(values);
      };
      return range;
    };
  }
  const ui = {
    Button: { YES: 'YES' }, ButtonSet: { YES_NO: 'YES_NO', OK: 'OK' },
    alert(title, text, buttons) {
      assert.equal(options.locked, false);
      options.alerts.push([title, text, buttons]);
      if (buttons === 'YES_NO') options.beforeConfirm?.();
      return options.answer;
    }
  };
  const api = vm.createContext({
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    Date, SpreadsheetApp: { getActiveSpreadsheet: () => ss, getUi: () => ui, flush() {} },
    DriveApp: {
      searchFiles(query) {
        assert.equal(options.locked, false);
        assert.match(query, /'me' in owners/);
        assert.ok(query.includes("title = 'Pin\\'s \\\\ map'"));
        const ids = options.owned.slice();
        return {
          hasNext: () => ids.length > 0,
          next() { const id = ids.shift(); return { getId: () => id }; }
        };
      }
    },
    LockService: { getScriptLock: () => ({
      tryLock() { options.locked = !options.busy; return options.locked; },
      releaseLock() { options.locked = false; }
    }) }
  });
  vm.runInContext(source, api);
  return { h, ss, api, options, data, run: () => api.migratePinSchema_() };
}

test('English and Japanese header rows are skipped and media references remain protected', () => {
  for (const headers of [english, workbook().sheets.map_info[0]]) {
    const { api, data, h } = migration();
    data().map_info[0] = headers;
    data().import_receipts.splice(1);
    assert.deepEqual(Array.from(pins.rowsToPins(data().map_info), p => p.id), ['a', 'b', 'c', 'old', 'extra']);
    const refs = api.getMediaDriveAssociations_();
    assert.equal(refs.managedPhotoIds.has('sample_photo_0001'), true);
    assert.equal(refs.managedAudioIds.has('sample_audio_0001'), true);
    assert.equal(refs.photoOwners.sample_photo_0001.a, true);
    assert.equal(h.audit.sheetWrites, 0);
  }
});

test('owner preview names affected sheets, counts and exclusions before any write', () => {
  const { run, options, h } = migration();
  run();
  const [, text, buttons] = options.alerts[0];
  assert.equal(buttons, 'YES_NO');
  assert.match(text, /map_info.*16.*3/);
  assert.match(text, /input_presets.*1/);
  assert.match(text, /K5/);
  assert.match(text, /K6/);
  assert.equal(h.audit.sheetWrites, 0);
});

test('only an explicit owner action in the spreadsheet can migrate', () => {
  for (const owned of [[], ['other']]) {
    const { run, options, h } = migration();
    Object.assign(options, { owned, answer: 'YES' });
    assert.throws(run, /owner/i);
    assert.equal(h.audit.sheetWrites, 0);
  }
  const { api, run, h } = migration();
  api.SpreadsheetApp.getUi = () => null;
  assert.throws(run);
  assert.equal(h.audit.sheetWrites, 0);
  assert.equal(api.migratePinSchema, undefined);
});

test('migration aborts on formulas, replacement, value or identity conflicts and a busy lock', () => {
  for (const conflict of [
    m => { m.data().map_info[0][8] = 'custom'; },
    m => { m.data().input_presets[0].reverse(); },
    m => { m.data().map_info[1][10] = '完了'; },
    m => { m.data().map_info[1][8] = 'replacement'; },
    m => { m.data().map_info[1][8] = 'a '; },
    m => { m.data().map_info[1][8] = 'b'; },
    m => { m.data().input_presets[1][10] = 'keep'; },
    m => { m.h.sheets.get('input_presets').getSheetId = () => 'new'; },
    m => { m.options.busy = true; },
    m => { m.options.owned = []; },
    ...['map_info:1:1', 'map_info:2:9', 'map_info:2:11', 'input_presets:2:12'].map(cell => m => { m.options.formula = cell; })
  ]) {
    const m = migration();
    Object.assign(m.options, { answer: 'YES', beforeConfirm: () => conflict(m) });
    assert.throws(m.run);
    assert.equal(m.options.alerts.length, 1);
    assert.equal(m.h.audit.sheetWrites, 0);
    assert.equal(m.options.locked, false);
  }
});

test('Drive association reads fail closed if the schema changes before the data snapshot', () => {
  const { api, h } = migration();
  const sheet = h.sheets.get('map_info');
  const read = sheet.getDataRange;
  sheet.getDataRange = () => {
    sheet.rows[0][6] = 'custom';
    return read();
  };
  assert.throws(() => api.getMediaDriveAssociations_(), /DRIVE_MEDIA_INBOX_READ_FAILED/);
});

test('a user ID equal to a column name is not a header when converting data-only rows', () => {
  for (const id of ['ID', 'id']) {
    assert.equal(pins.rowsToPins([pinRow({ id })])[0]?.id, id);
  }
});

test('migration never reports success for a missing write', () => {
  const { run, options } = migration();
  Object.assign(options, { answer: 'YES', ignore: 'map_info:11' });
  assert.throws(run, /verify/i);
  assert.equal(options.alerts.length, 1);
  assert.equal(options.locked, false);
});

test('migration writes separate status ranges and does not convert unknown, unused or orphan values', () => {
  const { options, data, run, h } = migration();
  const map = data().map_info;
  const presets = data().input_presets;
  map[0] = english.slice();
  map.push(pinRow({ id: 'after-gap', status: '未対応' }), pinRow({ id: '', status: '完了' }));
  presets.push([...presets[1]]);
  presets[2][0] = 'unused';
  presets[2][10] = 'keep';
  options.answer = 'YES';
  run();
  assert.deepEqual(map.slice(1).map(row => row[10]), ['in_progress', 'done', 'on_hold', '', 'custom', 'pending', '完了']);
  assert.equal(presets[2][11], '対応中');
  assert.deepEqual(h.audit.events.map(e => [e.sheet, e.column, e.values.length, e.values[0].length]),
    [['map_info', 11, 3, 1], ['map_info', 11, 1, 1], ['input_presets', 12, 1, 1]]);
});

test('interrupted migration resumes, preserves unrelated data, converges and supports restoring a copy', () => {
  const backup = copy();
  const { run, data, h, options } = migration(structuredClone(backup));
  Object.assign(options, { answer: 'YES', fail: 'input_presets:12', formula: 'map_info:2:3' });
  assert.throws(run, error => {
    assert.match(error.message, /migration interrupted/i);
    assert.doesNotMatch(error.message, /simulated interruption/);
    return true;
  });
  assert.ok(h.audit.sheetWrites > 0);
  assert.equal(options.locked, false);
  options.fail = '';
  run();
  const expected = structuredClone(backup);
  expected.map_info[0].splice(0, 16, ...english);
  expected.map_info[1][10] = 'in_progress';
  expected.map_info[2][10] = 'done';
  expected.map_info[3][10] = 'on_hold';
  expected.input_presets[1][11] = 'in_progress';
  assert.deepEqual(data(), expected);
  const writes = h.audit.sheetWrites;
  run();
  assert.equal(h.audit.sheetWrites, writes);
  assert.deepEqual(data(), expected);
  for (const [name, sheet] of h.sheets) sheet.rows.splice(0, sheet.rows.length, ...structuredClone(backup[name]));
  assert.deepEqual(data(), backup);
  assert.equal(pins.rowToPin(data().map_info[1]).status, 'in_progress');
});
