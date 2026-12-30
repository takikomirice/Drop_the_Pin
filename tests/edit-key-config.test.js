const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const codeJs = fs.readFileSync(path.join(root, 'Code.js'), 'utf8');
const indexHtml = fs.readFileSync(path.join(root, 'index.html'), 'utf8');

function createSheet(rows = [], name = '') {
  let maxColumns = Math.max(26, rows.reduce((maximum, row) => Math.max(maximum, row.length), 0));
  return {
    sheetName: name,
    rows: rows.map((row) => row.slice()),
    activated: false,
    activatedRanges: [],
    hyperlinkRows: [],
    getLastRow() {
      return this.rows.length;
    },
    getLastColumn() {
      return this.rows.reduce((maximum, row) => Math.max(maximum, row.length), 0);
    },
    getMaxColumns() {
      return maxColumns;
    },
    insertColumnsAfter(_after, count) {
      maxColumns += count;
    },
    getName() {
      return this.sheetName;
    },
    setName(nextName) {
      this.sheetName = nextName;
      return this;
    },
    getRange(row, column, numRows = 1, numColumns = 1) {
      if (typeof row === 'string') {
        const match = row.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
        if (!match) {
          return {
            setNumberFormat() { return this; },
            setBackground() { return this; },
            setFontColor() { return this; },
            setFontWeight() { return this; }
          };
        }
        const columnNumber = (letters) => letters.split('').reduce(
          (total, letter) => total * 26 + letter.charCodeAt(0) - 64,
          0
        );
        row = Number(match[2]);
        column = columnNumber(match[1]);
        numRows = match[4] ? Number(match[4]) - row + 1 : 1;
        numColumns = match[3] ? columnNumber(match[3]) - column + 1 : 1;
      }
      const range = {
        getValues: () => {
          const values = [];
          for (let r = 0; r < numRows; r += 1) {
            const source = this.rows[row - 1 + r] || [];
            values.push(source.slice(column - 1, column - 1 + numColumns));
          }
          return values;
        },
        getFormulas: () => Array.from(
          { length: numRows },
          () => Array(numColumns).fill('')
        ),
        setValues: (values) => {
          for (let r = 0; r < numRows; r += 1) {
            const targetRow = row - 1 + r;
            if (!this.rows[targetRow]) this.rows[targetRow] = [];
            for (let c = 0; c < numColumns; c += 1) {
              this.rows[targetRow][column - 1 + c] = values[r][c];
            }
          }
          return range;
        },
        getValue: () => (this.rows[row - 1] || [])[column - 1],
        setValue: (value) => {
          if (!this.rows[row - 1]) this.rows[row - 1] = [];
          this.rows[row - 1][column - 1] = value;
          return range;
        },
        setBackground: () => range,
        setFontColor: () => range,
        setFontWeight: () => range,
        setNumberFormat: () => range,
        setShowHyperlink: () => {
          this.hyperlinkRows.push([row, column]);
          return range;
        },
        activate: () => {
          this.activatedRanges.push([row, column]);
          return range;
        }
      };
      return range;
    },
    appendRow(row) {
      this.rows.push(row.slice());
    },
    setFrozenRows() {},
    setColumnWidth() {},
    insertRowBefore(row) {
      this.rows.splice(row - 1, 0, []);
    },
    activate() {
      this.activated = true;
      return this;
    }
  };
}

function loadApi(configRows = [['設定項目', '値', '説明']], options = {}) {
  const sheets = {};
  const sheetOrder = [];
  const initialSheets = options.initialSheets || [{ name: 'config', rows: configRows }];
  initialSheets.forEach((definition) => {
    const sheet = createSheet(definition.rows || [], definition.name);
    sheets[definition.name] = sheet;
    sheetOrder.push(sheet);
  });
  const menuItems = [];
  const logs = [];
  const cache = {};
  const templates = [];
  const htmlFileReads = [];
  const templateSources = [];
  const ui = {
    Button: { OK: 'OK', YES: 'YES', NO: 'NO' },
    ButtonSet: { OK: 'OK', YES_NO: 'YES_NO' },
    createMenu: (name) => ({
      name,
      addItem(label, functionName) {
        menuItems.push({ label, functionName });
        return this;
      },
      addToUi() {
        return this;
      }
    }),
    alerts: [],
    alert(...args) {
      this.alerts.push(args);
      return options.alertResult || 'OK';
    },
    prompt: () => ({
      getSelectedButton: () => options.promptButton || 'CANCEL',
      getResponseText: () => options.promptText || ''
    })
  };
  let activeSheet = sheetOrder[0] || null;
  const spreadsheet = {
    getId: () => 'test-map',
    getSheetByName: (name) => sheetOrder.find((sheet) => sheet.getName() === name) || null,
    getSheets: () => sheetOrder.slice(),
    insertSheet: (name) => {
      const sheet = createSheet([], name);
      sheets[name] = sheet;
      sheetOrder.push(sheet);
      return sheet;
    },
    getActiveSheet: () => activeSheet,
    setActiveSheet: (sheet) => {
      activeSheet = sheet;
      return sheet;
    },
    moveActiveSheet: (position) => {
      const currentIndex = sheetOrder.indexOf(activeSheet);
      if (currentIndex === -1) return;
      sheetOrder.splice(currentIndex, 1);
      sheetOrder.splice(Math.max(0, Math.min(position - 1, sheetOrder.length)), 0, activeSheet);
    }
  };
  function createTemplateRecord(kind, value) {
    const template = {
      kind,
      name: kind === 'file' ? value : undefined,
      source: kind === 'source' ? value : undefined,
      evaluate: () => ({
        title: '',
        meta: [],
        xFrameMode: '',
        setTitle(title) {
          this.title = title;
          return this;
        },
        addMetaTag(name, value) {
          this.meta.push([name, value]);
          return this;
        },
        setXFrameOptionsMode(mode) {
          this.xFrameMode = mode;
          return this;
        }
      })
    };
    templates.push(template);
    return template;
  }
  const context = {
    Logger: { log(...args) { logs.push(args); } },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (_, value) => [...require('node:crypto').createHash('sha256').update(value).digest()],
      getUuid: () => '11111111-2222-4333-8444-555555555555' },
    ScriptApp: { getService: () => ({
      getUrl: () => {
        if (options.serviceUrlError) throw new Error('not deployed');
        return options.serviceUrl === undefined
          ? 'https://script.google.com/macros/s/deploy/exec'
          : options.serviceUrl;
      }
    }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    SpreadsheetApp: {
      getUi: () => ui,
      getActiveSpreadsheet: () => spreadsheet
    },
    HtmlService: {
      createTemplateFromFile: (name) => ['index', 'style'].includes(name) ? {
        getRawContent() {
          htmlFileReads.push(name);
          if (name === 'style') return options.style ?? fs.readFileSync(path.join(root, 'style.html'), 'utf8');
          return options.rawIndexContent === undefined ? indexHtml : options.rawIndexContent;
        }
      } : createTemplateRecord('file', name),
      createHtmlOutputFromFile: (name) => {
        htmlFileReads.push(name);
        return { getContent: () => (options.rawIndexContent === undefined ? indexHtml : options.rawIndexContent).replace(/<\?/g, '&lt;?') };
      },
      createTemplate: (source) => {
        templateSources.push(source);
        return createTemplateRecord('source', source);
      },
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' },
      createHtmlOutput: (html) => ({ html, setWidth() { return this; }, setHeight() { return this; } })
    },
    CacheService: {
      getScriptCache: () => ({
        get: key => cache[key]?.value ?? null,
        put: (key, value, ttl) => {
          if (options.cacheUnavailable) throw new Error('private cache failure ' + key);
          cache[key] = { value, ttl };
        }
      })
    }
  };
  if (options.language) {
    context.PropertiesService.getUserProperties = () => ({ getProperty: () => options.language });
    vm.runInNewContext(fs.readFileSync(path.join(root, 'Ja.js'), 'utf8'), context);
  }
  vm.runInNewContext(`${codeJs}
globalThis.__editKeyApi = {
  EDIT_KEY_CONFIG_KEY: EDIT_KEY_CONFIG_KEY,
  WEB_APP_URL_CONFIG_KEY: WEB_APP_URL_CONFIG_KEY,
  EDIT_URL_CONFIG_KEY: EDIT_URL_CONFIG_KEY,
  EDIT_TOKEN_TTL_SECONDS: EDIT_TOKEN_TTL_SECONDS,
  generateEditKey_: generateEditKey_,
  normalizeWebAppUrl_: normalizeWebAppUrl_,
  ensureEditUrlConfig_: ensureEditUrlConfig_,
  refreshEditUrlConfig_: refreshEditUrlConfig_,
  buildSharedViewUrl_: buildSharedViewUrl_,
  onOpen: onOpen,
  doGet: doGet,
  setupSheet: setupSheet,
  promptWebAppUrl: promptWebAppUrl,
  regenerateEditKeyFromMenu: regenerateEditKeyFromMenu,
  refreshAndOpenEditUrl: refreshAndOpenEditUrl,
  showEditUrlDialog: showEditUrlDialog
};`, context);
  return {
    api: context.__editKeyApi,
    sheets,
    sheetOrder,
    menuItems,
    logs,
    cache,
    templates,
    htmlFileReads,
    templateSources,
    ui
  };
}

function rowByKey(sheet, key) {
  return sheet.rows.find((row) => row[0] === key);
}

function rowsByKey(sheet, key) {
  return sheet.rows.filter((row) => row[0] === key);
}

test('edit key config constants and URL normalizer are present', () => {
  const { api } = loadApi();

  assert.equal(api.EDIT_KEY_CONFIG_KEY, 'EDIT_KEY');
  assert.equal(api.WEB_APP_URL_CONFIG_KEY, 'WEB_APP_URL');
  assert.equal(api.EDIT_URL_CONFIG_KEY, 'EDIT_URL');
  assert.match(api.generateEditKey_(), /^ed_[A-Za-z0-9]+$/);
  assert.equal(
    api.normalizeWebAppUrl_(' https://script.google.com/macros/s/xxxxx/exec?x=1#hash/ '),
    'https://script.google.com/macros/s/xxxxx/exec'
  );
  assert.equal(
    api.normalizeWebAppUrl_('https://script.google.com/a/e.osakamanabi.jp/macros/s/xxxxx/exec/'),
    'https://script.google.com/a/macros/e.osakamanabi.jp/s/xxxxx/exec'
  );
  assert.ok(codeJs.includes('function getConfiguredWebAppUrl_()'));
});

test('setupSheet creates one EDIT_URL row while preserving an existing edit key', () => {
  let loaded = loadApi(undefined, { alertResult: 'YES' });

  loaded.api.setupSheet();
  assert.match(rowByKey(loaded.sheets.config, 'EDIT_KEY')[1], /^ed_[A-Za-z0-9]+$/);
  assert.equal(rowByKey(loaded.sheets.config, 'WEB_APP_URL')[1], '');
  assert.equal(rowsByKey(loaded.sheets.config, 'EDIT_URL').length, 1);
  assert.equal(rowByKey(loaded.sheets.config, 'EDIT_URL')[2], 'Anyone with this URL can edit the map. Share it only with trusted editors.');

  loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'existing-key', '既存説明']
  ], { alertResult: 'YES' });
  loaded.api.setupSheet();
  assert.equal(rowByKey(loaded.sheets.config, 'EDIT_KEY')[1], 'existing-key');
  assert.equal(rowByKey(loaded.sheets.config, 'WEB_APP_URL')[1], '');
  assert.equal(rowsByKey(loaded.sheets.config, 'EDIT_URL').length, 1);
  loaded.api.setupSheet();
  assert.equal(rowsByKey(loaded.sheets.config, 'EDIT_URL').length, 1);
});

test('setup uses the sheet preference, keeps fixed English keys and does not translate existing descriptions', () => {
  for (const language of ['en', 'ja']) {
    const loaded = loadApi([], { language });
    const ja = language === 'ja';
    loaded.api.setupSheet(ja ? 'en' : 'ja');
    assert.deepEqual(loaded.sheets.config.rows[0], ['key', 'value', 'description']);
    assert.equal(loaded.sheets.map_info.rows[0][0], 'timestamp');
    assert.equal(loaded.ui.alerts.at(-1)[0], ja ? '初期設定完了' : 'Initial setup complete');
    assert.match(loaded.ui.alerts.at(-1)[1], /IMAGE_DRIVE_URL.*RENAME_FILE_WITH_TITLE/s);
    const row = rowByKey(loaded.sheets.config, 'EDIT_URL');
    assert.match(row[2], ja ? /共有範囲/ : /trusted editors/);
    row[2] = '';
    loaded.api.setupSheet();
    assert.equal(row[2], '');
  }
});

test('generated GAS has no separate throwing edit URL builder', () => {
  const gas = {};
  vm.runInNewContext(codeJs, gas);
  assert.equal('buildEditUrl_' in gas, false);
});

test('app URLs use configured WEB_APP_URL and fall back to ScriptApp URL', () => {
  let loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class-edit-key', ''],
    ['WEB_APP_URL', 'https://script.google.com/a/e.osakamanabi.jp/macros/s/xxxxx/exec?ignored=1#hash', '']
  ]);

  assert.equal(
    loaded.api.refreshEditUrlConfig_().url,
    'https://script.google.com/a/macros/e.osakamanabi.jp/s/xxxxx/exec?mode=edit&editKey=class-edit-key'
  );
  assert.equal(
    loaded.api.buildSharedViewUrl_('share token'),
    'https://script.google.com/a/macros/e.osakamanabi.jp/s/xxxxx/exec?view=shared&token=share%20token'
  );
  loaded.api.doGet({ parameter: {} });
  assert.equal(
    loaded.templates[0].execUrl,
    'https://script.google.com/a/macros/e.osakamanabi.jp/s/xxxxx/exec'
  );

  loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class-edit-key', ''],
    ['WEB_APP_URL', '', '']
  ]);

  assert.equal(
    loaded.api.refreshEditUrlConfig_().url,
    'https://script.google.com/macros/s/deploy/exec?mode=edit&editKey=class-edit-key'
  );
  assert.equal(
    loaded.api.buildSharedViewUrl_('share token'),
    'https://script.google.com/macros/s/deploy/exec?view=shared&token=share%20token'
  );
  loaded.api.doGet({ parameter: {} });
  assert.equal(loaded.templates[0].execUrl, 'https://script.google.com/macros/s/deploy/exec');
});

test('refreshEditUrlConfig writes a normalized, encoded EDIT_URL and replaces a stale value', () => {
  const loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class edit/key?', ''],
    ['WEB_APP_URL', 'https://script.google.com/a/e.osakamanabi.jp/macros/s/xxxxx/exec?ignored=1#hash', ''],
    ['EDIT_URL', 'stale-url', '']
  ]);

  const first = loaded.api.refreshEditUrlConfig_();
  assert.equal(first.url,
    'https://script.google.com/a/macros/e.osakamanabi.jp/s/xxxxx/exec?mode=edit&editKey=class%20edit%2Fkey%3F'
  );
  assert.equal(rowByKey(loaded.sheets.config, 'EDIT_URL')[1], first.url);
  assert.deepEqual(loaded.sheets.config.hyperlinkRows.at(-1), [4, 2]);

  rowByKey(loaded.sheets.config, 'WEB_APP_URL')[1] = 'https://script.google.com/macros/s/next/exec///?old=1';
  const second = loaded.api.refreshEditUrlConfig_();
  assert.equal(second.url,
    'https://script.google.com/macros/s/next/exec?mode=edit&editKey=class%20edit%2Fkey%3F'
  );
});

test('setupSheet clears EDIT_URL without failing when the service URL is unavailable', () => {
  const loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class-edit-key', ''],
    ['WEB_APP_URL', '', ''],
    ['EDIT_URL', 'old-url', '']
  ], { serviceUrlError: true, alertResult: 'YES' });

  assert.doesNotThrow(() => loaded.api.setupSheet());
  assert.equal(rowByKey(loaded.sheets.config, 'EDIT_URL')[1], '');
});

test('spreadsheet menu exposes edit URL operations', () => {
  const { api, menuItems } = loadApi();

  api.onOpen();

  assert.deepEqual(menuItems, [
    { label: 'Initial setup', functionName: 'setupSheet' },
    { label: 'Refresh and open edit URL', functionName: 'refreshAndOpenEditUrl' },
    { label: 'Regenerate edit key', functionName: 'regenerateEditKeyFromMenu' },
    { label: 'Update sheet notes', functionName: 'updateSheetNotes_' },
    { label: 'Review pin migration', functionName: 'migratePinSchema_' }
  ]);
});

test('setupSheet puts config first without disturbing existing data or other sheet order', () => {
  const loaded = loadApi([], {
    alertResult: 'YES',
    initialSheets: [
      { name: 'notes', rows: [['keep-notes']] },
      { name: 'config', rows: [
        ['設定項目', '値', '説明'],
        ['CUSTOM_FORMULA', '=1+1', '維持する説明'],
        ['EDIT_KEY', 'existing-key', '既存説明'],
        ['EDIT_URL', '=HYPERLINK("https://example.com","編集")', '式を維持する説明']
      ] },
      { name: 'archive', rows: [['keep-archive']] }
    ]
  });

  loaded.api.setupSheet();
  assert.equal(loaded.sheetOrder[0].getName(), 'config');
  assert.deepEqual(
    loaded.sheetOrder.filter((sheet) => ['notes', 'archive'].includes(sheet.getName())).map((sheet) => sheet.getName()),
    ['notes', 'archive']
  );
  assert.deepEqual(rowByKey(loaded.sheets.config, 'CUSTOM_FORMULA'), [
    'CUSTOM_FORMULA', '=1+1', '維持する説明'
  ]);
  assert.deepEqual(rowByKey(loaded.sheets.config, 'EDIT_URL'), [
    'EDIT_URL', '=HYPERLINK("https://example.com","編集")', '式を維持する説明'
  ]);

  loaded.api.setupSheet();
  assert.equal(loaded.sheetOrder.filter((sheet) => sheet.getName() === 'config').length, 1);
  assert.equal(loaded.sheetOrder.filter((sheet) => sheet.getName() === 'map_info').length, 1);
  assert.deepEqual(rowByKey(loaded.sheets.config, 'CUSTOM_FORMULA'), [
    'CUSTOM_FORMULA', '=1+1', '維持する説明'
  ]);
  assert.deepEqual(rowByKey(loaded.sheets.config, 'EDIT_URL'), [
    'EDIT_URL', '=HYPERLINK("https://example.com","編集")', '式を維持する説明'
  ]);
});

test('setup keeps an empty map_info separate from the new config even when it is the only sheet', () => {
  const loaded = loadApi([], { initialSheets: [{ name: 'map_info', rows: [] }] });
  loaded.api.setupSheet();
  const [config, map] = loaded.sheetOrder;
  assert.equal(config.getName(), 'config');
  assert.equal(config.rows[0].length, 3);
  assert.equal(map.getName(), 'map_info');
  assert.equal(map.rows[0][0], 'timestamp');
  assert.equal(map.rows[0][15], 'audioId');
});

test('setupSheet safely renames a sole blank initial sheet to config before creating map_info', () => {
  const loaded = loadApi([], {
    initialSheets: [{ name: 'シート1', rows: [] }]
  });

  loaded.api.setupSheet();
  assert.equal(loaded.sheetOrder[0].getName(), 'config');
  assert.equal(loaded.sheetOrder.filter((sheet) => sheet.getName() === 'config').length, 1);
  assert.equal(loaded.sheetOrder[1].getName(), 'map_info');
  assert.deepEqual(loaded.sheetOrder[0].rows[0].slice(0, 3), ['key', 'value', 'description']);
});

test('menu edit URL operation and its compatibility wrapper select EDIT_URL without a modal', () => {
  const loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class-edit-key', ''],
    ['WEB_APP_URL', 'https://script.google.com/macros/s/deploy/exec', '']
  ]);

  loaded.api.onOpen();
  loaded.api[loaded.menuItems[1].functionName]();
  const editUrlRow = loaded.sheets.config.rows.findIndex((row) => row[0] === 'EDIT_URL') + 1;
  assert.equal(rowByKey(loaded.sheets.config, 'EDIT_URL')[1],
    'https://script.google.com/macros/s/deploy/exec?mode=edit&editKey=class-edit-key');
  assert.equal(loaded.sheets.config.activated, true);
  assert.deepEqual(loaded.sheets.config.activatedRanges, [[editUrlRow, 2]]);
  assert.equal(loaded.ui.alerts.length, 0);

  loaded.api.showEditUrlDialog();
  assert.deepEqual(loaded.sheets.config.activatedRanges, [[editUrlRow, 2], [editUrlRow, 2]]);
  assert.deepEqual(loaded.logs, []);
  assert.equal(codeJs.includes('showModalDialog'), false);
});

test('menu clears a stale EDIT_URL and reports an unavailable service without exposing secrets', () => {
  const loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class-edit-key', ''],
    ['WEB_APP_URL', '', ''],
    ['EDIT_URL', 'https://example.invalid/?editKey=stale-key', '']
  ], { serviceUrlError: true });

  loaded.api.refreshAndOpenEditUrl();
  assert.equal(rowByKey(loaded.sheets.config, 'EDIT_URL')[1], '');
  assert.deepEqual(loaded.sheets.config.activatedRanges, [[4, 2]]);
  assert.equal(loaded.ui.alerts.length, 1);
  assert.doesNotMatch(JSON.stringify(loaded.ui.alerts), /class-edit-key|stale-key|https:/);
  assert.deepEqual(loaded.logs, []);
});

test('prompting for WEB_APP_URL and regenerating EDIT_KEY refresh EDIT_URL without retaining an old URL', () => {
  let loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'old-key', ''],
    ['WEB_APP_URL', 'https://script.google.com/macros/s/old/exec', '']
  ], { promptButton: 'OK', promptText: 'https://script.google.com/macros/s/new/exec?ignored=1' });
  loaded.api.refreshEditUrlConfig_();
  loaded.api.promptWebAppUrl();
  assert.equal(rowByKey(loaded.sheets.config, 'EDIT_URL')[1], 'https://script.google.com/macros/s/new/exec?mode=edit&editKey=old-key');

  loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'old-key', ''],
    ['WEB_APP_URL', 'https://script.google.com/macros/s/deploy/exec', '']
  ], { alertResult: 'YES' });
  const oldUrl = loaded.api.refreshEditUrlConfig_().url;
  loaded.api.regenerateEditKeyFromMenu();
  assert.notEqual(rowByKey(loaded.sheets.config, 'EDIT_URL')[1], oldUrl);
  assert.match(rowByKey(loaded.sheets.config, 'EDIT_URL')[1], /editKey=ed_/);
});

test('index doGet strips the raw vendor prefix before creating and assigning the template', () => {
  const loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class-edit-key', ''],
    ['WEB_APP_URL', 'https://script.google.com/macros/s/deploy/exec', '']
  ]);

  loaded.api.doGet({ parameter: {
    mode: 'edit',
    editKey: 'class-edit-key'
  } });

  assert.deepEqual(loaded.htmlFileReads, ['index', 'style']);
  assert.equal(loaded.templates[0].kind, 'source');
  assert.equal(loaded.templateSources.length, 1);
  assert.match(loaded.templateSources[0], /^\s*<!DOCTYPE html>/);
  assert.equal(loaded.templateSources[0].includes('AUDIO_VENDOR_BUNDLE_START'), false);
  assert.equal(loaded.templateSources[0].includes('AUDIO_VENDOR_BUNDLE_END'), false);
  assert.equal(loaded.templateSources[0].includes('globalThis.Mediabunny='), false);
  assert.equal(loaded.templateSources[0].includes('globalThis.MediabunnyMp3Encoder='), false);
  assert.equal(loaded.templateSources[0].includes('<? if (editToken)'), false);
  assert.equal(loaded.templateSources[0].includes('&lt;?'), false);
  assert.ok(loaded.templateSources[0].includes('data-dtp-audio-editor-boundary="start"'));
  assert.equal(loaded.templates[0].execUrl, 'https://script.google.com/macros/s/deploy/exec');
  assert.equal(loaded.templates[0].token, '');
  assert.match(loaded.templates[0].editToken, /^edt_[A-Za-z0-9]+$/);
});

test('shared doGet keeps createTemplateFromFile and never reads raw index', () => {
  const loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class-edit-key', ''],
    ['WEB_APP_URL', '', '']
  ]);

  loaded.api.doGet({ parameter: { view: 'shared', token: 'share-token' } });

  assert.deepEqual(loaded.htmlFileReads, ['style']);
  assert.deepEqual(loaded.templateSources, []);
  assert.equal(loaded.templates[0].kind, 'file');
  assert.equal(loaded.templates[0].name, 'shared');
  assert.equal(loaded.templates[0].token, 'share-token');
  assert.equal(loaded.templates[0].editToken, '');
});

test('index doGet fails closed before template creation for malformed vendor regions', () => {
  const start = 'AUDIO_VENDOR_BUNDLE_START';
  const end = 'AUDIO_VENDOR_BUNDLE_END';
  const malformedIndexes = [
    `unexpected prefix\n${indexHtml}`,
    indexHtml.replace(start, `${start}\n${start}`),
    indexHtml.replace(end, `${end}\n${end}`),
    `${end}\n<script>\nglobalThis.Mediabunny={};globalThis.MediabunnyMp3Encoder={};\n</script>\n${start}\n<!DOCTYPE html>`
  ];

  malformedIndexes.forEach((rawIndexContent) => {
    const loaded = loadApi([
      ['設定項目', '値', '説明'],
      ['EDIT_KEY', 'class-edit-key', ''],
      ['WEB_APP_URL', '', '']
    ], { rawIndexContent });
    assert.throws(() => loaded.api.doGet({ parameter: {} }), /vendor|bundle|index/i);
    assert.deepEqual(loaded.htmlFileReads, ['index']);
    assert.deepEqual(loaded.templateSources, []);
    assert.deepEqual(loaded.templates, []);
  });
});

test('doGet issues a temporary viewer audio token only for ordinary viewing', () => {
  const loaded = loadApi([['Key', 'Value', 'Description'], ['EDIT_KEY', 'class-edit-key', '']]);
  loaded.api.doGet({ parameter: { viewerAudioToken: 'untrusted' } });
  const view = loaded.templates[0];
  assert.equal(view.editToken, '');
  assert.match(view.viewerAudioToken, /^vau_[a-f0-9]{32}$/i);
  const entries = Object.entries(loaded.cache);
  assert.equal(entries.length, 4);
  assert.equal(loaded.cache['journey-current'].value, view.journeyToken);
  assert.equal(loaded.cache['journey-' + view.journeyToken].ttl, 21600);
  assert.notEqual(view.journeyToken, view.viewerAudioToken);
  const current = loaded.cache.VIEWER_AUDIO_CURRENT;
  assert.equal(current.value, view.viewerAudioToken);
  assert.equal(current.ttl, 1800);
  const [key, { ttl }] = entries.find(([key]) => key.startsWith('VIEWER_AUDIO_TOKEN_'));
  assert.equal(key, 'VIEWER_AUDIO_TOKEN_' + view.viewerAudioToken);
  assert.ok(ttl > 0 && ttl <= 21600);
  assert.ok(!view.execUrl.includes(view.viewerAudioToken));
  assert.ok(!JSON.stringify(loaded.logs).includes(view.viewerAudioToken));

  for (const parameter of [
    { view: 'shared', token: 'share-token' },
    { view: 'shared', mode: 'edit', editKey: 'class-edit-key' },
    { mode: 'edit', editKey: 'wrong' },
    { mode: 'edit', editKey: 'class-edit-key' }
  ]) {
    const other = loadApi([['Key', 'Value', 'Description'], ['EDIT_KEY', 'class-edit-key', '']]);
    other.api.doGet({ parameter });
    assert.equal(other.templates[0].viewerAudioToken, '');
    assert.equal(Object.keys(other.cache).length, other.templates[0].editToken ? 1 : 0);
  }
});

test('viewer audio cache failure leaves the map available without credentials', () => {
  const loaded = loadApi(undefined, { cacheUnavailable: true });
  loaded.api.doGet({ parameter: {} });
  assert.equal(loaded.templates[0].viewerAudioToken, '');
  assert.equal(loaded.templates[0].editToken, '');
  assert.doesNotMatch(JSON.stringify(loaded.logs), /private cache|vau_/);
});

test('doGet issues edit tokens only for matching edit mode and key', () => {
  let loaded = loadApi([
    ['設定項目', '値', '説明'],
    ['EDIT_KEY', 'class-edit-key', ''],
    ['WEB_APP_URL', '', ''],
    ['EDIT_URL', 'https://example.invalid/?mode=edit&editKey=wrong-key', '']
  ]);
  loaded.api.doGet({ parameter: { mode: 'edit', editKey: 'class-edit-key' } });
  assert.match(loaded.templates[0].editToken, /^edt_[A-Za-z0-9]+$/);
  assert.equal(Object.values(loaded.cache)[0].ttl, loaded.api.EDIT_TOKEN_TTL_SECONDS);

  [
    {},
    { mode: 'public', editKey: 'class-edit-key' },
    { view: 'shared', mode: 'edit', editKey: 'class-edit-key' },
    { mode: 'edit', editKey: 'wrong-key' }
  ].forEach((parameter) => {
    loaded = loadApi([
      ['設定項目', '値', '説明'],
      ['EDIT_KEY', 'class-edit-key', ''],
      ['WEB_APP_URL', '', '']
    ]);
    loaded.api.doGet({ parameter });
    assert.equal(loaded.templates[0].editToken, '');
    if (parameter.view !== 'shared') {
      assert.equal(loaded.templateSources[0].includes('data-dtp-audio-editor-boundary="start"'), false);
      assert.equal(loaded.templateSources[0].includes('&lt;?'), false);
    }
  });
});

test('EDIT_URL is not used for authorization or logged by the refresh helper', () => {
  const issueStart = codeJs.indexOf('function issueEditTokenFromRequest_');
  const issueEnd = codeJs.indexOf('function openDataSpreadsheet_', issueStart);
  const refreshStart = codeJs.indexOf('function refreshEditUrlConfig_');
  const refreshEnd = codeJs.indexOf('function promptWebAppUrl', refreshStart);
  assert.equal(codeJs.slice(issueStart, issueEnd).includes('EDIT_URL_CONFIG_KEY'), false);
  assert.equal(codeJs.slice(refreshStart, refreshEnd).includes('Logger.'), false);
});

test('index receives the edit token template value', () => {
  assert.ok(indexHtml.includes('window.__EDIT_TOKEN__ = <?!= JSON.stringify(editToken || \'\') ?>;'));
});

test('doGet passes only the fixed raw style as a value, never as template source', () => {
  const style = '<style>/* <?!= token ?> $& $$ $1 */</style>';
  for (const view of ['shared', 'index']) {
    const loaded = loadApi(undefined, { style });
    loaded.api.doGet({ parameter: { view, style: 'other', commonStyle: 'other', file: 'other' } });
    assert.deepEqual(loaded.htmlFileReads, view === 'shared' ? ['style'] : ['index', 'style']);
    assert.equal(loaded.templates.length, 1);
    assert.equal(loaded.templates[0].commonStyle, style);
    assert.ok(!loaded.templateSources.some(source => source.includes(style)));
  }
});

const { fixture, membersFixture, other } = require('./access-harness');

test('legacy cache requires an explicit intact legacy config and no member artifacts', () => {
  for (const change of [
    f => f.sheets.delete('config'),
    f => f.sheets.get('config').rows.pop(),
    f => f.sheets.get('config').rows.push(['EDIT_KEY', 'key']),
    f => f.sheets.get('config').rows.push(['DTP_ACCESS_V1', '']),
    f => f.entries.set('DTP_ACCESS_V1', 'broken'),
    f => f.sheets.set('members', {}),
    f => f.api.bindContainer_()
  ]) {
    const f = fixture();
    const url = { mode: 'edit', editKey: 'key' };
    const old = { __editToken: 'old' };
    f.cache.set('EDIT_TOKEN_old', '1');
    f.api.assertEditToken_(old);
    assert.throws(() => f.api.requireAction_('members.manage', old), /EDIT_ACCESS_DENIED/);
    const fresh = { __editToken: f.api.issueEditTokenFromRequest_(url) };
    assert.ok(fresh.__editToken);
    f.api.assertEditToken_(fresh);
    change(f);
    assert.equal(f.api.issueEditTokenFromRequest_(url), '');
    for (const payload of [old, fresh]) assert.throws(() => f.api.assertEditToken_(payload), /EDIT_ACCESS_DENIED/);
  }
});

test('deleting either access marker, losing binding or migrating cannot restore a legacy URL', () => {
  for (const change of [
    f => f.entries.delete(f.marker[0]),
    f => f.sheets.get('config').rows.pop(),
    f => f.entries.clear(),
    f => { f.marker[1] = f.marker[1].replace('members', 'migrating'); f.entries.set(f.marker[0], f.marker[1]); }
  ]) {
    const f = membersFixture();
    f.cache.set('EDIT_TOKEN_old', '1');
    const url = { mode: 'edit', editKey: 'key' };
    assert.equal(f.api.issueEditTokenFromRequest_(url), '');
    assert.throws(() => f.api.assertEditToken_({ __editToken: 'old' }), /EDIT_ACCESS_DENIED/);
    change(f);
    assert.equal(f.api.issueEditTokenFromRequest_(url), '');
    assert.equal(f.api.issueEditTokenFromRequest_({}), '');
    assert.throws(() => f.api.assertEditToken_({ __editToken: 'old' }), /EDIT_ACCESS_DENIED/);
  }
});

test('member and legacy edit pages retain default frame protection, viewers and shares allow embedding', () => {
  for (const parameter of [{}, { view: 'shared', token: 'synthetic' }, { view: 'share' }, { token: 'synthetic' }]) {
    const f = membersFixture();
    f.api.doGet({ parameter });
    const editing = Object.keys(parameter).length === 0;
    assert.equal(!!f.template.editToken, editing);
    assert.equal(f.calls.frame, editing ? undefined : 'ALLOWALL');
    if (!editing) assert.ok(![...f.cache.keys()].some(key => key.startsWith('EDIT_TOKEN_')));
    assert.doesNotMatch(JSON.stringify([f.template, f.calls.logs]), /@|memberId|groupId|installerHash|root_media_1234567890/);
  }
  const f = membersFixture(other);
  f.state.active = '';
  f.api.doGet({ parameter: { role: 'owner' } });
  assert.equal(f.calls.frame, 'ALLOWALL');
  assert.equal(f.template.editToken, '');
  const legacy = fixture();
  legacy.api.doGet({ parameter: { mode: 'edit', editKey: 'key' } });
  assert.ok(legacy.template.editToken);
  assert.equal(legacy.calls.frame, undefined);
});

test('legacy menu operations cannot modify a bound map even with a forged owner payload', () => {
  const { api, sheets } = membersFixture(other);
  const before = JSON.stringify(sheets.get('config').rows);
  for (const name of ['setupSheet', 'promptWebAppUrl', 'refreshAndOpenEditUrl', 'showEditUrlDialog', 'regenerateEditKeyFromMenu']) {
    assert.throws(() => api[name]({ role: 'owner' }), /Could not complete this operation/);
  }
  assert.equal(JSON.stringify(sheets.get('config').rows), before);
});

test('legacy settings and freshly issued sessions are tied to the current key and book', () => {
  const f = fixture();
  const request = { mode: 'edit', editKey: 'key' };
  const payload = { __editToken: f.api.issueEditTokenFromRequest_(request), renameFileWithTitle: true };
  assert.ok(f.api.getAppSettings(payload).rootFolderId);
  assert.equal(f.api.updateAppSettings(payload).renameFileWithTitle, true);
  f.sheets.get('config').rows.find(row => row[0] === 'EDIT_KEY')[1] = 'rotated';
  assert.throws(() => f.api.assertEditToken_(payload), /EDIT_ACCESS_DENIED/);
  const next = { __editToken: f.api.issueEditTokenFromRequest_({ ...request, editKey: 'rotated' }) };
  f.api.assertEditToken_(next);
  f.book.getId = () => 'different';
  assert.throws(() => f.api.assertEditToken_(next), /EDIT_ACCESS_DENIED/);
});

test('legacy confirmation dialogs cannot commit key changes after a mode transition', () => {
  const f = fixture();
  const sheet = f.sheets.get('config');
  const key = sheet.rows.find(row => row[0] === 'EDIT_KEY');
  f.api.SpreadsheetApp.getUi = () => ({
    Button: { YES: 'YES' }, ButtonSet: { YES_NO: 'YES_NO' },
    alert() { f.entries.set('DTP_ACCESS_V1', 'migrating'); return 'YES'; }
  });
  assert.throws(() => f.api.regenerateEditKeyFromMenu());
  assert.equal(key[1], 'key');
});
