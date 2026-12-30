// ============================================================
//  Drop the Pin! — Google Apps Script backend
// ============================================================

const SPREADSHEET_LITERAL_MARKER_ = '\u200Bdtp-sheet:v1:';
const SPREADSHEET_LITERAL_VALUE_PREFIX_ = SPREADSHEET_LITERAL_MARKER_ + 'v:';
const SPREADSHEET_LITERAL_ESCAPE_PREFIX_ = SPREADSHEET_LITERAL_MARKER_ + 'e:';
// Apps Script globals are scoped to one execution. Resolve the sheet timezone
// once when reading legacy Date cells, without changing stored values.
let mapInfoTimeZone_ = null;

function readStoredPinEventAt_(value) {
  if (value instanceof Date) {
    if (!Number.isFinite(value.getTime())) return '';
    if (mapInfoTimeZone_ === null) {
      mapInfoTimeZone_ = openDataSpreadsheet_().getSpreadsheetTimeZone();
    }
    value = Utilities.formatDate(value, mapInfoTimeZone_, "yyyy-MM-dd'T'HH:mm:ss");
  }
  return PinData.normalizeEventAt(value);
}

function encodeSpreadsheetLiteral_(value) {
  const source = String(value == null ? '' : value);
  if (source.indexOf(SPREADSHEET_LITERAL_MARKER_) === 0) {
    return SPREADSHEET_LITERAL_ESCAPE_PREFIX_ + source;
  }
  return /^[=+\-@\t\r]/.test(source)
    ? SPREADSHEET_LITERAL_VALUE_PREFIX_ + source
    : source;
}

function decodeSpreadsheetLiteral_(value) {
  const source = String(value == null ? '' : value);
  if (source.indexOf(SPREADSHEET_LITERAL_VALUE_PREFIX_) === 0) {
    const decoded = source.slice(SPREADSHEET_LITERAL_VALUE_PREFIX_.length);
    return /^[=+\-@\t\r]/.test(decoded) ? decoded : source;
  }
  if (source.indexOf(SPREADSHEET_LITERAL_ESCAPE_PREFIX_) === 0) {
    const decoded = source.slice(SPREADSHEET_LITERAL_ESCAPE_PREFIX_.length);
    return decoded.indexOf(SPREADSHEET_LITERAL_MARKER_) === 0 ? decoded : source;
  }
  return source;
}

const PinData = (function() {
  const DEFAULT_COLOR = '#e53935';
  const DEFAULT_ICON = 'default';
  const URL_RE = /^https?:\/\/\S+$/i;
  const COLOR_OPTIONS = [
    '#e53935', '#e91e63', '#9c27b0', '#3f51b5', '#2196f3',
    '#00bcd4', '#009688', '#4caf50', '#8bc34a', '#ffeb3b',
    '#ff9800', '#ff5722', '#795548', '#607d8b', '#212121'
  ];
  const STATUS_OPTIONS = ['pending', 'in_progress', 'done', 'on_hold'];
  const LEGACY_STATUSES = ['未対応', '対応中', '完了', '保留'];
  const ICON_OPTIONS = ['default', 'photo', 'food', 'hotel', 'nature', 'shop', 'transit', 'warning'];
  const MAX_TAGS = 5;

  function legacyStatusId(value) {
    return STATUS_OPTIONS[LEGACY_STATUSES.indexOf(value)];
  }

  function readStatus(value) {
    const s = String(value == null ? '' : value).trim();
    return legacyStatusId(s) || s;
  }

  // Keep the original digest input for retries against pre-migration receipts.
  function receiptStatus(value) {
    const index = STATUS_OPTIONS.indexOf(value);
    return index < 0 ? value : LEGACY_STATUSES[index];
  }

  function normalizeStatus(value) {
    const s = readStatus(value);
    if (s === '') return '';
    if (STATUS_OPTIONS.indexOf(s) === -1) {
      throw new Error('invalid status');
    }
    return s;
  }

  function normalizeIcon(value) {
    const icon = String(value || '').trim().toLowerCase();
    if (!icon) return DEFAULT_ICON;
    return ICON_OPTIONS.indexOf(icon) === -1 ? DEFAULT_ICON : icon;
  }

  function normalizeEventAt(value) {
    const raw = String(value || '').trim();
    if (!raw) return '';
    const match = raw.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?$/);
    if (!match) return '';
    const year = Number(match[1]);
    const month = Number(match[2]);
    const day = Number(match[3]);
    const hour = Number(match[4]);
    const minute = Number(match[5]);
    const second = Number(match[6] || '0');
    if (year < 1 || month < 1 || month > 12 || hour > 23 || minute > 59 || second > 59) return '';
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
    const days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    if (day < 1 || day > days[month - 1]) return '';
    return match[6] ? raw : raw.slice(0, 16);
  }

  function normalizeTags(values) {
    if (!Array.isArray(values)) return [];
    const seen = {};
    const result = [];
    for (var i = 0; i < values.length; i++) {
      const raw = String(values[i] || '').trim().replace(/^#/, '');
      if (!raw) continue;
      const key = raw.toLowerCase();
      if (seen[key]) continue;
      seen[key] = true;
      result.push(raw);
    }
    if (result.length > MAX_TAGS) {
      throw new Error('tags must be ' + MAX_TAGS + ' or fewer');
    }
    return result;
  }

  function serializeTags(values) {
    return normalizeTags(values).join('|');
  }

  function deserializeTags(value) {
    return String(value || '')
      .split('|')
      .map(function(t) { return t.trim(); })
      .filter(function(t) { return t.length > 0; });
  }

  function deserializeLinks(value) {
    return String(value || '')
      .split('|')
      .map(function(item) { return item.trim(); })
      .filter(function(item) { return item && URL_RE.test(item); });
  }

  function normalizeLinks(links) {
    if (Array.isArray(links)) {
      return links
        .map(function(item) { return String(item || '').trim(); })
        .filter(function(item) { return item && URL_RE.test(item); });
    }
    return deserializeLinks(links);
  }

  function serializeLinks(links) {
    return normalizeLinks(links).join('|');
  }

  function buildFileNameForSave(title, originalName, shouldSync) {
    const maxLength = 180;
    function safePart(value) {
      return String(value == null ? '' : value)
        .replace(/[\u0000-\u001f\u007f]/g, '')
        .replace(/[<>:"/\\|?*]/g, '_')
        .replace(/[. ]+$/g, '')
        .trim();
    }
    const rawOriginal = String(originalName || 'image');
    const originalExtensionMatch = rawOriginal.match(/(\.[A-Za-z0-9]{1,10})$/);
    const extension = originalExtensionMatch ? originalExtensionMatch[1] : '';
    const safeOriginal = safePart(rawOriginal) || ('image' + extension);
    const normalizedTitle = safePart(
      String(title || '').replace(/\.(?:jpe?g|png|gif|webp|heic|heif)$/i, '')
    );
    let baseName = shouldSync && normalizedTitle
      ? normalizedTitle
      : safePart(extension ? safeOriginal.slice(0, -extension.length) : safeOriginal);
    if (!baseName) baseName = 'image';
    const maxBaseLength = Math.max(1, maxLength - extension.length);
    return baseName.slice(0, maxBaseLength).replace(/[. ]+$/g, '') + extension;
  }

  function toNumberOrNull(value) {
    if (value === '' || value == null) return null;
    const num = Number(value);
    return Number.isFinite(num) ? num : null;
  }

  function toBooleanSetting(value) {
    if (value === true) return true;
    return String(value || '').trim().toLowerCase() === 'true';
  }

  function rowToPin(row) {
    return {
      timestamp: row[0] ? (row[0] instanceof Date ? row[0].toISOString() : String(row[0])) : '',
      title: decodeSpreadsheetLiteral_(row[1]),
      description: decodeSpreadsheetLiteral_(row[2]),
      lat: toNumberOrNull(row[3]),
      lng: toNumberOrNull(row[4]),
      color: row[5] || DEFAULT_COLOR,
      fileId: row[MAP_PHOTO_INDEX] || '',
      imageUrl: row[7] || '',
      id: row[MAP_ID_INDEX] || '',
      links: deserializeLinks(row[9] || ''),
      status: readStatus(row[MAP_STATUS_INDEX]),
      tags: deserializeTags(decodeSpreadsheetLiteral_(row[11])),
      eventAt: readStoredPinEventAt_(row[12]),
      updatedAt: row[13] ? String(row[13]) : '',
      icon: normalizeIcon(row[14]),
      audioId: String(row[MAP_AUDIO_INDEX] || '')
    };
  }

  function rowsToPins(rows) {
    if (!Array.isArray(rows) || rows.length === 0) return [];
    const dataRows = knownMapHeaders_(rows[0]) ? rows.slice(1) : rows;
    return dataRows.filter(function(row) { return row && row[MAP_ID_INDEX]; }).map(rowToPin);
  }

  return {
    DEFAULT_COLOR: DEFAULT_COLOR,
    DEFAULT_ICON: DEFAULT_ICON,
    COLOR_OPTIONS: COLOR_OPTIONS.slice(),
    STATUS_OPTIONS: STATUS_OPTIONS,
    ICON_OPTIONS: ICON_OPTIONS.slice(),
    deserializeLinks: deserializeLinks,
    normalizeLinks: normalizeLinks,
    rowToPin: rowToPin,
    rowsToPins: rowsToPins,
    serializeLinks: serializeLinks,
    serializeTags: serializeTags,
    deserializeTags: deserializeTags,
    normalizeTags: normalizeTags,
    normalizeStatus: normalizeStatus,
    readStatus: readStatus,
    legacyStatusId: legacyStatusId,
    receiptStatus: receiptStatus,
    normalizeIcon: normalizeIcon,
    normalizeEventAt: normalizeEventAt,
    toBooleanSetting: toBooleanSetting,
    buildFileNameForSave: buildFileNameForSave
  };
})();

const SHEET_NAME = 'map_info';
const CONFIG_SHEET_NAME = 'config';
const SHARE_LINKS_SHEET_NAME = 'share_links';
const ROUTES_SHEET_NAME = 'routes';
const ROUTE_PINS_SHEET_NAME = 'route_pins';
const ROUTE_CACHE_SHEET_NAME = 'route_cache';
const TRACKS_SHEET_NAME = 'tracks';
const TRACK_SEGMENTS_SHEET_NAME = 'track_segments';
const INPUT_PRESETS_SHEET_NAME = 'input_presets';
const IMPORT_RECEIPTS_SHEET_NAME = 'import_receipts';
const MAP_INFO_HEADERS = [
  'timestamp', 'title', 'description', 'latitude', 'longitude', 'pinColor', 'fileId', 'imageUrl',
  'id', 'referenceUrls', 'status', 'tags', 'eventAt', 'updatedAt', 'icon', 'audioId'
];
const MAP_ID_INDEX = MAP_INFO_HEADERS.indexOf('id');
const MAP_PHOTO_INDEX = MAP_INFO_HEADERS.indexOf('fileId');
const MAP_AUDIO_INDEX = MAP_INFO_HEADERS.indexOf('audioId');
const MAP_STATUS_INDEX = MAP_INFO_HEADERS.indexOf('status');
const LEGACY_MAP_INFO_HEADERS = [
  'タイムスタンプ', 'タイトル', '説明',
  '緯度', '経度', 'ピンの色',
  'ファイルID', '画像URL', 'ID', '参考URL一覧',
  '状態', 'タグ', 'イベント時刻', '更新時刻', 'アイコン', '音声ID'
];
const MAP_INFO_COLUMN_WIDTHS = [160, 180, 250, 90, 90, 90, 200, 350, 230, 320, 100, 200, 170, 170, 120];
const MAP_INFO_EVENT_AT_COLUMN = 13;
const MAP_INFO_UPDATED_AT_COLUMN = 14;
const MAP_INFO_ICON_COLUMN = 15;
const MAP_INFO_COLUMN_COUNT = MAP_INFO_HEADERS.length;
const DEFAULT_COLOR = PinData.DEFAULT_COLOR;
const DEFAULT_SHARE_LINK_LABEL = 'Drop the Pin!';
const DEFAULT_ROUTE_COLOR = '#1e88e5';
const MAX_ROUTE_PINS = 100;
const EDIT_KEY_CONFIG_KEY = 'EDIT_KEY';
const WEB_APP_URL_CONFIG_KEY = 'WEB_APP_URL';
const EDIT_URL_CONFIG_KEY = 'EDIT_URL';
const EDIT_TOKEN_TTL_SECONDS = 6 * 60 * 60;
const EDIT_TOKEN_CACHE_PREFIX = 'EDIT_TOKEN_';
const VIEWER_AUDIO_TOKEN_CACHE_PREFIX = 'VIEWER_AUDIO_TOKEN_';
const VIEWER_AUDIO_TOKEN_TTL_SECONDS = 6 * 60 * 60;
const VIEWER_AUDIO_CURRENT_KEY = 'VIEWER_AUDIO_CURRENT';
const VIEWER_AUDIO_REUSE_SECONDS = 30 * 60;
const SHARE_LINKS_LEGACY_HEADERS = ['createdAt', 'label', 'token', 'tags', 'tagMode', 'enabled', 'revokedAt', 'colors', 'routeIds'];
const SHARE_ROUTE_TARGETS_HEADER = 'routeTargetsJson';
const SHARE_LINKS_HEADERS = SHARE_LINKS_LEGACY_HEADERS.concat([SHARE_ROUTE_TARGETS_HEADER]);
const SHARED_PAYLOAD_MAX_PINS = 2000;
const SHARED_PAYLOAD_MAX_ROUTES = 100;
const SHARED_PAYLOAD_MAX_COORDINATE_POINTS = 50000;
const SHARED_PAYLOAD_MAX_JSON_BYTES = 5 * 1024 * 1024;
const SHARED_PAYLOAD_TOO_LARGE_CODE = 'SHARED_PAYLOAD_TOO_LARGE';
const SHARE_ROUTE_TARGET_TYPES = {
  'pin-route': true,
  'gpx-route': true,
  'geojson-route': true
};
const ROUTES_HEADERS = ['routeId', 'name', 'color', 'routeMode', 'closed', 'startPinId', 'endPinId', 'createdAt', 'updatedAt', 'orderIndex', 'visible', 'showNumbers', 'showLine', 'lineStyle'];
const ROUTE_PINS_HEADERS = ['routeId', 'pinId', 'pinOrder', 'createdAt', 'updatedAt'];
const ROUTE_CACHE_HEADERS = ['cacheKey', 'routeId', 'coordsJson', 'provider', 'createdAt', 'expiresAt'];
const TRACKS_HEADERS = [
  'trackId', 'name', 'description', 'color', 'sourceType', 'sourceName', 'activeRevision',
  'payloadHash', 'segmentCount', 'pointCount', 'distanceMeters', 'minElevation', 'maxElevation',
  'startTime', 'endTime', 'boundsJson', 'createdAt', 'updatedAt', 'orderIndex', 'visible',
  'lineStyle', 'lineWidth'
];
const TRACK_SEGMENTS_HEADERS = [
  'trackId', 'revisionId', 'segmentIndex', 'chunkIndex', 'pointsJson', 'pointCount',
  'createdAt', 'updatedAt'
];
const INPUT_PRESET_HEADERS = [
  'presetId', 'name', 'enabled', 'orderIndex', 'tagsMode', 'tags', 'colorMode',
  'color', 'iconMode', 'icon', 'statusMode', 'status', 'createdAt', 'updatedAt'
];
const INPUT_PRESET_COLUMN_COUNT = INPUT_PRESET_HEADERS.length;
const IMPORT_RECEIPT_HEADERS = [
  'idempotencyKey', 'jobId', 'itemId', 'payloadHash', 'state', 'leaseOwner',
  'leaseUntil', 'pinId', 'targetFolderId', 'tempFileName', 'fileId', 'imageUrl',
  'folderUrl', 'createdAt', 'updatedAt', 'lastErrorCode', 'sourceDriveFileId',
  'mediaKind', 'operationMode', 'targetPinId', 'cleanupFileId'
];
const IMPORT_RECEIPT_COLUMN_COUNT = IMPORT_RECEIPT_HEADERS.length;
const IMPORT_RECEIPT_STATES = {
  RESERVED: 'reserved',
  FILE_SAVED: 'file_saved',
  LINKED: 'linked',
  COMPLETED: 'completed',
  CLEANUP_PENDING: 'cleanup_pending',
  FAILED: 'failed'
};
const IMPORT_ITEM_LEASE_MS = 7 * 60 * 1000;
const IMPORT_AUDIO_MIN_BYTES = 1024;
const IMPORT_AUDIO_MAX_BYTES = 4 * 1024 * 1024;
const IMPORT_ITEM_ID_MAX_LENGTH = 128;
const IMPORT_IDEMPOTENCY_KEY_MAX_LENGTH = IMPORT_ITEM_ID_MAX_LENGTH * 2 + 1;
const MAX_INPUT_PRESETS = 100;
const MAX_TRACKS = 100;
const MAX_TRACK_SEGMENTS = 200;
const MAX_TRACK_POINTS = 20000;
const TRACK_POINTS_PER_CHUNK = 500;
const TRACK_POINTS_JSON_MAX_LENGTH = 40000;
const TRACK_ID_MAX_LENGTH = 128;
const TRACK_REVISION_ID_MAX_LENGTH = 128;
const TRACK_NAME_MAX_LENGTH = 100;
const TRACK_DESCRIPTION_MAX_LENGTH = 400;
const TRACK_SOURCE_NAME_MAX_LENGTH = 200;
const TRACK_STAGE_PROPERTY_PREFIX_ = 'TRACK_STAGE_V1_';
const TRACK_RETIRED_REVISION_PROPERTY_PREFIX_ = 'TRACK_RETIRED_REVISION_V1_';
const INPUT_PRESET_NAME_MAX_LENGTH = 60;
const SHARED_ROAD_ROUTE_CACHE_PROVIDER = 'osrm';
const SHARE_ROUTE_NONE_SENTINEL = '__share_no_routes__';
const SAFE_COLOR_RE = /^#[0-9a-fA-F]{6}$/;
const ROUTE_LINE_STYLES = { solid: true, dashed: true, dotted: true };
const PIN_TITLE_MAX_LENGTH = 80;
const SPREADSHEET_MUTATION_LOCK_TIMEOUT_MS = 5000;

// ============================================================
//  Spreadsheet menus and setup
// ============================================================

const SHEET_LANGUAGE_KEY_ = 'dtp.sheetLanguage';

function sheetLanguage_() {
  const pack = getLanguagePack_();
  if (pack) {
    try {
      if (PropertiesService.getUserProperties().getProperty(SHEET_LANGUAGE_KEY_) === pack.language) {
        return pack.language;
      }
    } catch (_error) {
      // Simple triggers must still open the English menu without property access.
    }
  }
  return 'en';
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const language = sheetLanguage_();
  const menu = ui.createMenu(translate_('server.menu.settings', {}, language))
    .addItem(translate_('server.menu.setup', {}, language), 'setupSheet')
    .addItem(translate_('server.menu.url', {}, language), 'refreshAndOpenEditUrl')
    .addItem(translate_('server.menu.key', {}, language), 'regenerateEditKeyFromMenu');
  const pack = getLanguagePack_();
  if (pack) {
    menu.addSubMenu(ui.createMenu(translate_('server.menu.language', {}, language))
      .addItem('English', 'useEnglish_').addItem(pack.label, 'useLanguagePack_'));
  }
  menu.addItem(translate_('server.menu.notes', {}, language), 'updateSheetNotes_')
    .addItem(translate_('server.migration.review', {}, language), 'migratePinSchema_')
    .addToUi();
}

function useEnglish_() {
  saveSheetLanguage_('en');
}

function useLanguagePack_() {
  const pack = getLanguagePack_();
  if (pack) saveSheetLanguage_(pack.language);
}

function saveSheetLanguage_(language) {
  const ui = SpreadsheetApp.getUi();
  try {
    PropertiesService.getUserProperties().setProperty(SHEET_LANGUAGE_KEY_, language);
  } catch (_error) {
    ui.alert(translate_('server.menu.language', {}, language), translate_('server.menu.failed', {}, language), ui.ButtonSet.OK);
    return;
  }
  // Sheets cannot remove the previous menu under its old, translated name.
  ui.alert(translate_('server.menu.language', {}, language), translate_('server.menu.reopen', {}, language), ui.ButtonSet.OK);
}

const CONFIG_HEADERS_ = ['key', 'value', 'description'];
const LEGACY_CONFIG_HEADERS_ = ['設定項目', '値', '説明'];
// Read-only compatibility with descriptions stored before language packs.
const LEGACY_CONFIG_DESCRIPTIONS_ = {
  IMAGE_DRIVE_URL: '写真を保存するGoogleドライブフォルダのURL（フォルダを右クリック→共有→リンクをコピー）',
  RENAME_FILE_WITH_TITLE: 'true の場合、タイトル編集時に Drive 上の写真名も同じタイトルへ更新',
  EDIT_KEY: '編集URL用の共有キー',
  WEB_APP_URL: 'デプロイ済みWebアプリの /exec URL',
  EDIT_URL: '編集用WebアプリURL。知っている人は編集できるため、共有範囲に注意してください。'
};
const CONFIG_NOTES_ = Object.freeze({
  IMAGE_DRIVE_URL: 'server.config.folder',
  RENAME_FILE_WITH_TITLE: 'server.config.rename',
  EDIT_KEY: 'server.config.key',
  WEB_APP_URL: 'server.config.web',
  EDIT_URL: 'server.config.edit'
});

function configDescription_(key, language) {
  const id = CONFIG_NOTES_[key];
  const description = translate_(id, {}, language);
  // A language pack must never turn a plain-text description into a formula.
  return /^\s*[=+@'-]/.test(description) ? translate_(id) : description;
}

// Only these errors carry trusted translation IDs and safe parameters.
class SheetNotice_ extends Error {
  constructor(id, params) {
    super(translate_(id, params));
    this.id = id;
    this.params = params;
  }
}

function sheetErrorText_(error, language, fallback) {
  return error instanceof SheetNotice_
    ? translate_(error.id, error.params, language)
    : translate_(fallback, {}, language);
}

function inspectSheetNotes_(ss, language) {
  const config = ss.getSheetByName(CONFIG_SHEET_NAME);
  const map = ss.getSheetByName(SHEET_NAME);
  if (!config || !map || !config.getLastRow()) throw new SheetNotice_('server.notes.layout');
  // Do not read the values in column B, even for the confirmation dialog.
  const keys = config.getRange(1, 1, config.getLastRow(), 1);
  const names = keys.getValues();
  const keyFormulas = keys.getFormulas();
  const descriptions = config.getRange(1, 3, names.length, 1);
  const values = descriptions.getValues();
  const formulas = descriptions.getFormulas();
  const heading = config.getRange(1, 1, 1, 3);
  const headers = heading.getValues()[0];
  if (heading.getFormulas()[0].some(Boolean)
      || ![CONFIG_HEADERS_, LEGACY_CONFIG_HEADERS_].some(row => row.every((key, i) => key === headers[i]))) {
    throw new SheetNotice_('server.notes.layout');
  }
  const pack = getLanguagePack_();
  function standard(id, text) {
    return text === '' || text === translate_(id) || (pack && text === translate_(id, {}, pack.language));
  }
  const changes = [];
  const seen = new Set();
  names.forEach(([key], i) => {
    if (!Object.prototype.hasOwnProperty.call(CONFIG_NOTES_, key)) return;
    if (seen.has(key)) throw new SheetNotice_('server.notes.layout');
    seen.add(key);
    const before = values[i][0];
    if (keyFormulas[i][0] || formulas[i][0] || (!standard(CONFIG_NOTES_[key], before) && before !== LEGACY_CONFIG_DESCRIPTIONS_[key])) return;
    const after = configDescription_(key, language);
    if (before !== after) changes.push({ key, row: i + 1, before, after });
  });
  const width = Math.min(map.getLastColumn(), MAP_INFO_COLUMN_COUNT);
  if (width < MAP_AUDIO_INDEX) throw new SheetNotice_('server.notes.layout');
  const range = map.getRange(1, 1, 1, width);
  const mapHeaders = range.getValues()[0];
  if (!knownMapHeaders_(mapHeaders) || range.getFormulas()[0].some(Boolean)) throw new SheetNotice_('server.notes.layout');
  const notes = [];
  range.getNotes()[0].forEach((before, i) => {
    const id = 'server.notes.' + MAP_INFO_HEADERS[i];
    const after = translate_(id, {}, language);
    if (before !== after && standard(id, before)) notes.push({ column: i + 1, before, after });
  });
  return { configId: config.getSheetId(), mapId: map.getSheetId(), headers, mapHeaders, changes, notes };
}

function updateSheetNotes_() {
  const ui = SpreadsheetApp.getUi();
  const language = sheetLanguage_();
  const pack = getLanguagePack_();
  try {
    const ss = openMenuSpreadsheet_();
    assertSheetOwner_(ss);
    const preview = inspectSheetNotes_(ss, language);
    const summary = [
      [CONFIG_SHEET_NAME, preview.changes.map(item => 'C' + item.row)],
      [SHEET_NAME, preview.notes.map(item => String.fromCharCode(64 + item.column) + '1')]
    ].map(([sheet, cells]) => translate_('server.notes.summary', {
      sheet, count: cells.length, cells: cells.join(', ') || '—'
    }, language)).join('\n');
    if (!preview.changes.length && !preview.notes.length) {
      ui.alert(translate_('server.notes.none', {}, language), summary, ui.ButtonSet.OK);
      return;
    }
    const answer = ui.alert(translate_('server.menu.notes', {}, language),
      summary + '\n\n' + translate_('server.notes.confirm', {
        language: language === 'en' ? 'English' : pack.label
      }, language), ui.ButtonSet.YES_NO);
    if (!ui.Button || !ui.Button.YES || answer !== ui.Button.YES) return;
    assertSheetOwner_(ss);
    const result = withSpreadsheetMutationLock_(function() {
      const current = inspectSheetNotes_(ss, language);
      if (JSON.stringify(current) !== JSON.stringify(preview)) throw new SheetNotice_('server.notes.changed');
      const config = ss.getSheetByName(CONFIG_SHEET_NAME);
      const map = ss.getSheetByName(SHEET_NAME);
      try {
        for (const note of current.notes) map.getRange(1, note.column).setNote(note.after);
        for (const item of current.changes) config.getRange(item.row, 3).setValue(item.after);
      } finally {
        SpreadsheetApp.flush();
      }
      const actual = map.getRange(1, 1, 1, current.mapHeaders.length).getNotes()[0];
      const descriptions = config.getRange(1, 3, config.getLastRow(), 1).getValues();
      if (current.notes.some(note => actual[note.column - 1] !== note.after)
          || current.changes.some(item => descriptions[item.row - 1][0] !== item.after)) {
        throw new SheetNotice_('server.notes.changed');
      }
      return { ok: true };
    });
    if (!result.ok) throw new SheetNotice_('server.error.SPREADSHEET_MUTATION_BUSY');
    ui.alert(translate_('server.notes.complete', {}, language), summary, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert(translate_('server.notes.stopped', {}, language),
      sheetErrorText_(error, language, 'server.menu.problem'), ui.ButtonSet.OK);
  }
}

// Never infer a missing header from a data row. Extensions after the known
// columns are user-owned. Only the pre-audio Japanese layout may end at O.
function knownMapHeaders_(row) {
  if (!row) return null;
  if (MAP_INFO_HEADERS.every(function(cell, i) { return row[i] === cell; })) return MAP_INFO_HEADERS;
  const width = Math.min(row.length, MAP_INFO_COLUMN_COUNT);
  if (width < MAP_AUDIO_INDEX) return null;
  const legacy = LEGACY_MAP_INFO_HEADERS.slice(0, width);
  return legacy.every(function(cell, i) { return row[i] === cell; }) ? legacy : null;
}

function readMapSnapshot_(sheet) {
  const rows = sheet.getDataRange().getValues();
  if (!knownMapHeaders_(rows[0])) throw new Error('Unexpected map_info layout.');
  return rows;
}

function checkedPinHeaders_(sheet, name) {
  const map = name === SHEET_NAME;
  const expected = map ? MAP_INFO_HEADERS : INPUT_PRESET_HEADERS;
  const width = Math.min(sheet.getLastColumn(), expected.length);
  if (width === expected.length || (map && width === MAP_AUDIO_INDEX)) {
    const range = sheet.getRange(1, 1, 1, width);
    const values = range.getValues()[0];
    const formulas = range.getFormulas()[0];
    if (values.length === width && formulas.length === width && !formulas.some(Boolean)) {
      if (map) {
        const headers = knownMapHeaders_(values);
        if (headers) return headers;
      } else if (expected.every(function(cell, i) { return values[i] === cell; })) return expected;
    }
  }
  throw new SheetNotice_('server.migration.layout', { sheet: name });
}

// Use the existing Drive scope. A matching name alone never grants access.
function assertSheetOwner_(ss) {
  const title = ss.getName().replace(/\\/g, '\\\\').replace(/'/g, "\\'");
  const files = DriveApp.searchFiles("'me' in owners and trashed = false and title = '" + title + "'");
  const id = ss.getId();
  while (files.hasNext()) {
    if (files.next().getId() === id) return;
  }
  throw new SheetNotice_('server.notes.owner');
}

// Keep only the schema and the row identities, modes and statuses needed for
// conflict detection. Never copy free text or media columns into a write.
function inspectPinMigration_(ss) {
  return [SHEET_NAME, INPUT_PRESETS_SHEET_NAME].map(function(name) {
    const sheet = ss.getSheetByName(name);
    if (!sheet) throw new SheetNotice_('server.migration.missing', { sheet: name });
    const map = name === SHEET_NAME;
    const headers = checkedPinHeaders_(sheet, name);
    if (map && headers.length !== MAP_INFO_COLUMN_COUNT) {
      throw new SheetNotice_('server.migration.audio');
    }
    const column = map ? MAP_STATUS_INDEX + 1 : INPUT_PRESET_HEADERS.indexOf('status') + 1;
    const count = sheet.getLastRow() - 1;
    const plan = {
      name: name, sheetId: sheet.getSheetId(), headers: headers,
      changeHeaders: map && headers[0] === LEGACY_MAP_INFO_HEADERS[0], column: column,
      rows: [], changes: [], skipped: []
    };
    if (!count) return plan;
    const idRange = sheet.getRange(2, map ? MAP_ID_INDEX + 1 : 1, count, 1);
    const ids = idRange.getValues();
    const idFormulas = idRange.getFormulas();
    const range = sheet.getRange(2, map ? column : column - 1, count, map ? 1 : 2);
    const formulas = range.getFormulas();
    const seen = new Set();
    range.getValues().forEach(function(row, i) {
      const id = String(ids[i][0] == null ? '' : ids[i][0]).trim();
      const address = (map ? 'K' : 'L') + (i + 2);
      if (idFormulas[i][0] || formulas[i].some(Boolean)) {
        throw new SheetNotice_('server.migration.formula', { sheet: name, row: i + 2 });
      }
      if (id && seen.has(id)) throw new SheetNotice_('server.migration.duplicate', { sheet: name });
      seen.add(id);
      plan.rows.push([ids[i][0], row]);
      const next = PinData.legacyStatusId(row[map ? 0 : 1]);
      if (id && (map || row[0] === 'set') && next) {
        plan.changes.push([i + 2, next]);
      } else {
        plan.skipped.push(address);
      }
    });
    return plan;
  });
}

function applyPinMigration_(ss, preview) {
  assertSheetOwner_(ss);
  return withSpreadsheetMutationLock_(function() {
    const plans = inspectPinMigration_(ss);
    if (JSON.stringify(plans) !== JSON.stringify(preview)) {
      throw new SheetNotice_('server.migration.changed');
    }
    try {
      plans.forEach(function(plan) {
        const sheet = ss.getSheetByName(plan.name);
        if (sheet.getSheetId() !== plan.sheetId) throw new SheetNotice_('server.migration.replaced', { sheet: plan.name });
        if (plan.changeHeaders) sheet.getRange(1, 1, 1, MAP_INFO_COLUMN_COUNT).setValues([MAP_INFO_HEADERS]);
        for (let i = 0; i < plan.changes.length;) {
          const start = plan.changes[i][0];
          const values = [];
          while (i < plan.changes.length && plan.changes[i][0] === start + values.length) {
            const [row, next] = plan.changes[i++];
            values.push([next]);
            plan.rows[row - 2][1][plan.name === SHEET_NAME ? 0 : 1] = next;
          }
          sheet.getRange(start, plan.column, values.length, 1).setValues(values);
        }
      });
    } finally {
      SpreadsheetApp.flush();
    }
    inspectPinMigration_(ss).forEach(function(actual, index) {
      const expected = plans[index];
      if (actual.sheetId !== expected.sheetId || actual.changeHeaders
          || JSON.stringify(actual.rows) !== JSON.stringify(expected.rows)) {
        throw new SheetNotice_('server.migration.verify', { sheet: actual.name });
      }
    });
    return { ok: true };
  });
}

// Private spreadsheet menu action. No web RPC, trigger or setup call.
// UI prompts suspend execution, so obtain the script lock only after consent.
function migratePinSchema_() {
  runSheetCommand_(reviewPinMigration_, 'server.migration.interrupted');
}

function reviewPinMigration_(ui, language) {
  const ss = openMenuSpreadsheet_();
  assertSheetOwner_(ss);
  const preview = inspectPinMigration_(ss);
  const summary = preview.map(function(plan) {
    return translate_('server.migration.summary', {
      sheet: plan.name, headers: plan.changeHeaders ? MAP_INFO_COLUMN_COUNT : 0,
      statuses: plan.changes.length, excluded: plan.skipped.length
    }, language) + (plan.skipped.length ? ' (' + plan.skipped.join(', ') + ')' : '');
  }).join('\n');
  if (!preview.some(function(plan) { return plan.changeHeaders || plan.changes.length; })) {
    ui.alert(translate_('server.migration.none', {}, language), summary, ui.ButtonSet.OK);
    return;
  }
  const answer = ui.alert(translate_('server.migration.review', {}, language),
    summary + '\n' + translate_('server.migration.confirm', {}, language), ui.ButtonSet.YES_NO);
  if (!ui.Button || !ui.Button.YES || answer !== ui.Button.YES) return;
  const result = applyPinMigration_(ss, preview);
  if (!result.ok) throw new SheetNotice_('server.error.SPREADSHEET_MUTATION_BUSY');
  ui.alert(translate_('server.migration.done', {}, language), summary, ui.ButtonSet.OK);
}

// No caller-supplied locale or consent. Obtain the bound UI before any writes.
function runSheetCommand_(command, fallback = 'server.menu.problem') {
  const ui = SpreadsheetApp.getUi();
  if (!ui || typeof ui.alert !== 'function') throw new Error(translate_('server.menu.required'));
  const language = sheetLanguage_();
  try {
    command(ui, language);
  } catch (error) {
    throw new Error(sheetErrorText_(error, language, fallback));
  }
}

function assertLegacyMenu_() {
  if (readContainerBinding_() || hasInstallationRecord_()) {
    throw new Error('EDIT_ACCESS_DENIED');
  }
  const ss = openMenuSpreadsheet_();
  if (hasInstallationSheets_(ss)) throw new Error('EDIT_ACCESS_DENIED');
}

function runLegacySheetCommand_(command) {
  runSheetCommand_(function(ui, language) {
    assertLegacyMenu_();
    command(ui, language);
  });
}

function setupSheet() {
  runLegacySheetCommand_(setupSheet_);
}

function setupSheet_(ui, language) {
  const ss = openMenuSpreadsheet_();
  const history = inspectImportReceiptSchemaForSave_(ss.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), true);
  if (history.state === 'corrupted') {
    ui.alert(translate_('server.setup.stopped', {}, language), translate_('server.history', {}, language), ui.ButtonSet.OK);
    return;
  }
  if (history.state === 'missing' && ss.getSheets().some(function(sheet) { return sheet.getLastRow() > 0; })) {
    const answer = ui.alert(
      translate_('server.setup.missing', {}, language),
      translate_('server.setup.confirm', {}, language),
      ui.ButtonSet.YES_NO
    );
    if (!ui.Button || !ui.Button.YES || answer !== ui.Button.YES) return;
    assertLegacyMenu_();
    if (ss.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME)) throw new SheetNotice_('server.history');
  }

  let sheet = ss.getSheetByName(SHEET_NAME);
  let headers = null;
  try {
    if (sheet && sheet.getLastRow()) headers = checkedPinHeaders_(sheet, SHEET_NAME);
    const presets = ss.getSheetByName(INPUT_PRESETS_SHEET_NAME);
    if (presets && presets.getLastRow()) checkedPinHeaders_(presets, INPUT_PRESETS_SHEET_NAME);
  } catch (error) {
    ui.alert(translate_('server.setup.stopped', {}, language), translate_('server.setup.layout', {}, language), ui.ButtonSet.OK);
    return;
  }

  const configSheet = prepareConfigSheetFirst_(ss);
  ensureConfigEntry_(configSheet, 'IMAGE_DRIVE_URL', '', language);
  ensureConfigEntry_(configSheet, 'RENAME_FILE_WITH_TITLE', 'false', language);
  refreshEditUrlConfig_(configSheet, { preserveExistingFormula: true, language });

  prepareMapSheets_(ss, headers, history.state);

  const sheets = [SHEET_NAME, CONFIG_SHEET_NAME, SHARE_LINKS_SHEET_NAME, ROUTES_SHEET_NAME,
    ROUTE_PINS_SHEET_NAME, ROUTE_CACHE_SHEET_NAME, TRACKS_SHEET_NAME, TRACK_SEGMENTS_SHEET_NAME,
    INPUT_PRESETS_SHEET_NAME, IMPORT_RECEIPTS_SHEET_NAME].join(', ');
  ui.alert(translate_('server.setup.done', {}, language),
    translate_('server.setup.next', { sheets }, language), ui.ButtonSet.OK);
}

function prepareMapSheets_(ss, headers, historyState) {
  // A sole, blank map_info may have just been reused as the config sheet.
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getMaxColumns() < MAP_INFO_COLUMN_COUNT) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      MAP_INFO_COLUMN_COUNT - sheet.getMaxColumns()
    );
  }

  if (!headers) {
    sheet.getRange(1, 1, 1, MAP_INFO_COLUMN_COUNT).setValues([MAP_INFO_HEADERS]);
  } else if (headers.length === MAP_AUDIO_INDEX) {
    sheet.getRange(1, MAP_AUDIO_INDEX + 1).setValue(LEGACY_MAP_INFO_HEADERS[MAP_AUDIO_INDEX]);
  }
  sheet.getRange(1, 1, 1, MAP_INFO_COLUMN_COUNT)
    .setBackground('#4caf50')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  MAP_INFO_COLUMN_WIDTHS.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
  sheet.getRange('D:D').setNumberFormat('0.000000');
  sheet.getRange('E:E').setNumberFormat('0.000000');

  ensureShareLinksSheet_(ss);
  ensureHeaderSheet_(ss, ROUTES_SHEET_NAME, ROUTES_HEADERS);
  ensureHeaderSheet_(ss, ROUTE_PINS_SHEET_NAME, ROUTE_PINS_HEADERS);
  ensureHeaderSheet_(ss, ROUTE_CACHE_SHEET_NAME, ROUTE_CACHE_HEADERS);
  ensureHeaderSheet_(ss, TRACKS_SHEET_NAME, TRACKS_HEADERS);
  ensureHeaderSheet_(ss, TRACK_SEGMENTS_SHEET_NAME, TRACK_SEGMENTS_HEADERS);
  ensureHeaderSheet_(ss, INPUT_PRESETS_SHEET_NAME, INPUT_PRESET_HEADERS);
  ensureImportReceiptsSheet_(ss, historyState);
}

function prepareConfigSheetFirst_(ss) {
  let configSheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  const sheets = typeof ss.getSheets === 'function' ? ss.getSheets() : [];

  if (!configSheet) {
    const initialSheet = sheets.length === 1 ? sheets[0] : null;
    const blankInitialSheet = initialSheet
      && initialSheet.getLastRow() === 0
      && (typeof initialSheet.getLastColumn !== 'function' || initialSheet.getLastColumn() === 0)
      && typeof initialSheet.setName === 'function';
    configSheet = blankInitialSheet
      ? initialSheet.setName(CONFIG_SHEET_NAME)
      : ss.insertSheet(CONFIG_SHEET_NAME);
  }

  if (configSheet.getLastRow() === 0) {
    configSheet.getRange(1, 1, 1, 3).setValues([CONFIG_HEADERS_]);
    configSheet.getRange('A1:C1')
      .setBackground('#1565c0')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    configSheet.setFrozenRows(1);
    [200, 350, 300].forEach(function(width, index) {
      configSheet.setColumnWidth(index + 1, width);
    });
  }

  moveSheetToFirst_(ss, configSheet);
  return configSheet;
}

function moveSheetToFirst_(ss, sheet) {
  if (typeof ss.getSheets !== 'function'
      || typeof ss.setActiveSheet !== 'function'
      || typeof ss.moveActiveSheet !== 'function') return;
  const sheets = ss.getSheets();
  if (!sheets.length || sheets[0] === sheet) return;
  const previousActive = typeof ss.getActiveSheet === 'function' ? ss.getActiveSheet() : null;
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(1);
  if (previousActive && previousActive !== sheet) ss.setActiveSheet(previousActive);
}

function doGet(e) {
  var params = (e && e.parameter) || {};
  var templateName = params.view === 'shared' ? 'shared' : 'index';
  var requestEditToken = templateName === 'index' ? issueEditTokenFromRequest_(params) : '';
  var template;
  if (templateName === 'shared') {
    template = HtmlService.createTemplateFromFile('shared');
  } else {
    var rawIndex = HtmlService.createTemplateFromFile('index').getRawContent();
    var vendorLocation = locateAudioVendorBundleInIndex_(rawIndex);
    var strippedIndex = stripAudioVendorBundleFromIndex_(rawIndex, vendorLocation);
    if (requestEditToken) {
      try {
        const context = requireEditSession_({ __editToken: requestEditToken });
        if (context.migration || accessPermissions_(context).canInitialize) {
          strippedIndex = strippedIndex.replace('window.__DTP_SETUP__ = false;', 'window.__DTP_SETUP__ = true;');
        }
      } catch (_error) {
        // The settings RPC rechecks the session.
      }
    }
    template = HtmlService.createTemplate(prepareIndexTemplate_(strippedIndex, requestEditToken, params.debugStartup === '1'));
  }
  const scope = templateName === 'shared' ? 'shared' : requestEditToken ? 'edit' : 'view';
  template.i18nJson = getI18nJson_(scope);
  // CSS is a raw value, never part of the evaluated template source.
  template.commonStyle = HtmlService.createTemplateFromFile('style').getRawContent();
  try {
    template.execUrl = getConfiguredWebAppUrl_();
  } catch (_error) {
    template.execUrl = '';
  }
  template.token = params.token || '';
  template.editToken = requestEditToken;
  template.journeyToken = scope === 'view' && params.mode !== 'edit' && params.view !== 'share' ? issueJourneyToken_() : '';
  template.viewerAudioToken = scope === 'view' && params.mode !== 'edit' ? issueViewerAudioToken_() : '';
  const output = template.evaluate()
    .setTitle('Drop the Pin!')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  return requestEditToken ? output : output.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function prepareIndexTemplate_(source, editToken, debugStartup) {
  // Resolve the editor condition before GAS parses the large inline script.
  // Server-side editor APIs continue to enforce the issued edit token.
  return String(source).replace('window.__STARTUP_DEBUG__ = false;', 'window.__STARTUP_DEBUG__ = ' + (editToken && debugStartup === true ? 'true' : 'false') + ';').replace(/<\?\s*if\s*\(editToken\)\s*\{\s*\?>\s*(<template data-dtp-audio-editor-boundary="start"><\/template>[\s\S]*?<template data-dtp-audio-editor-boundary="end"><\/template>)\s*<\?\s*\}\s*\?>/, function(_match, editor) {
    return editToken ? editor : '';
  });
}

const AUDIO_VENDOR_VERSION_ = '1.50.8';
const AUDIO_VENDOR_START_SENTINEL_ = 'AUDIO_VENDOR_BUNDLE_START';
const AUDIO_VENDOR_END_SENTINEL_ = 'AUDIO_VENDOR_BUNDLE_END';

function countTextOccurrences_(text, needle) {
  return String(text || '').split(needle).length - 1;
}

function locateAudioVendorBundleInIndex_(rawIndex) {
  const content = String(rawIndex || '');
  if (countTextOccurrences_(content, AUDIO_VENDOR_START_SENTINEL_) !== 1
      || countTextOccurrences_(content, AUDIO_VENDOR_END_SENTINEL_) !== 1) {
    throw new Error('Audio vendor bundle markers are invalid.');
  }

  const startIndex = content.indexOf(AUDIO_VENDOR_START_SENTINEL_);
  const endIndex = content.indexOf(AUDIO_VENDOR_END_SENTINEL_);
  if (startIndex < 0 || endIndex <= startIndex) {
    throw new Error('Audio vendor bundle markers are out of order.');
  }

  if (content.slice(0, startIndex).trim()) {
    throw new Error('Audio vendor bundle is not at the index prefix.');
  }

  // Match the wrapper without normalizing the source or shifting raw index offsets.
  const region = content.slice(startIndex + AUDIO_VENDOR_START_SENTINEL_.length, endIndex);
  const script = /^\r?\n<script>\r?\n([\s\S]*?)\r?\n<\/script>\r?\n$/.exec(region);
  if (!script) {
    throw new Error('Audio vendor script wrapper is invalid.');
  }

  const source = script[1];
  if (!source.trim() || /\r(?!\n)|<\/script/i.test(source)) {
    throw new Error('Audio vendor source is invalid.');
  }
  if (countTextOccurrences_(source, 'globalThis.Mediabunny=') !== 1
      || countTextOccurrences_(source, 'globalThis.MediabunnyMp3Encoder=') !== 1) {
    throw new Error('Audio vendor public API is invalid.');
  }

  const afterEndIndex = endIndex + AUDIO_VENDOR_END_SENTINEL_.length;
  var documentStartIndex;
  if (content.slice(afterEndIndex, afterEndIndex + 2) === '\r\n') {
    documentStartIndex = afterEndIndex + 2;
  } else if (content.charAt(afterEndIndex) === '\n') {
    documentStartIndex = afterEndIndex + 1;
  } else {
    throw new Error('Audio vendor bundle must precede the index document.');
  }
  if (!/^<!DOCTYPE html>/i.test(content.slice(documentStartIndex))) {
    throw new Error('Audio vendor bundle is not followed by the index document.');
  }

  return {
    source: source,
    startIndex: startIndex,
    endIndex: endIndex,
    documentStartIndex: documentStartIndex
  };
}

function stripAudioVendorBundleFromIndex_(rawIndex, vendorLocation) {
  const content = String(rawIndex || '');
  const location = vendorLocation || locateAudioVendorBundleInIndex_(content);
  return content.slice(location.documentStartIndex);
}

function getAudioVendorBundle(payload) {
  requireAction_('pin.create', payload);
  const rawIndex = HtmlService.createHtmlOutputFromFile('index').getContent();
  const vendorLocation = locateAudioVendorBundleInIndex_(rawIndex);
  return {
    version: AUDIO_VENDOR_VERSION_,
    source: vendorLocation.source
  };
}

function getPinAudioData(payload) {
  const context = requireActionContext_('pin.create', payload);
  checkPinMediaRead_(context, payload);
  return pinAudioDataById_(payload.pinId);
}

function getViewerPinAudioData(payload) {
  const token = payload && payload.viewerAudioToken;
  let authorized = false;
  try {
    authorized = typeof token === 'string' && /^vau_[a-f0-9]{32}$/i.test(token)
      && CacheService.getScriptCache().get(VIEWER_AUDIO_TOKEN_CACHE_PREFIX + token) === '1';
  } catch (_error) {
    // A cache outage must not expose a token or grant access.
  }
  if (!authorized) throw new Error('VIEWER_AUDIO_ACCESS_DENIED');
  return pinAudioDataById_(typeof payload.pinId === 'string' ? payload.pinId : '');
}

function pinAudioDataById_(value) {
  try {
    const pinId = normalizeImportIdentifier_(value, 'pinId', IMPORT_ITEM_ID_MAX_LENGTH);
    return pinAudioDataFromBlob_(readPinAudioBlobByPinId_(pinId));
  } catch (_error) {
    throw importItemError_('PIN_AUDIO_NOT_FOUND', 'pin audio is unavailable.', false);
  }
}

function getPinPhotoData(payload) {
  const context = requireActionContext_('pin.create', payload);
  checkPinMediaRead_(context, payload);
  let pinId;
  try {
    pinId = normalizeImportIdentifier_(
      payload && payload.pinId,
      'pinId',
      IMPORT_ITEM_ID_MAX_LENGTH
    );
    return pinPhotoDataFromBlob_(readPinPhotoBlobByPinId_(pinId, context.mode === 'members'));
  } catch (_error) {
    throw importItemError_('PIN_PHOTO_NOT_FOUND', 'pin photo is unavailable.', false);
  }
}

function pinPhotoDataFromBlob_(blob) {
  const mimeType = blob ? String(blob.getContentType() || '').toLowerCase() : '';
  if (!isPinPhotoReadMimeType_(mimeType)) {
    throw new Error('pin photo is unavailable.');
  }
  const bytes = blob.getBytes();
  const byteLength = bytes && Number.isSafeInteger(bytes.length) ? bytes.length : -1;
  if (byteLength < 1 || byteLength > DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES) {
    throw new Error('pin photo is unavailable.');
  }
  return {
    ok: true,
    mimeType: mimeType,
    byteLength: byteLength,
    base64: Utilities.base64Encode(bytes)
  };
}

function pinAudioDataFromBlob_(blob) {
  if (!blob || String(blob.getContentType()) !== 'audio/mpeg') {
    throw new Error('pin audio is unavailable.');
  }
  const bytes = blob.getBytes();
  const byteLength = bytes && Number.isSafeInteger(bytes.length) ? bytes.length : -1;
  if (byteLength < IMPORT_AUDIO_MIN_BYTES || byteLength > IMPORT_AUDIO_MAX_BYTES) {
    throw new Error('pin audio is unavailable.');
  }
  return {
    ok: true,
    mimeType: 'audio/mpeg',
    byteLength: byteLength,
    base64: Utilities.base64Encode(bytes)
  };
}

// ============================================================
//  Configuration and sheet access
// ============================================================

function ensureConfigEntry_(sheet, key, value, language) {
  const lastRow = sheet.getLastRow();
  const keys = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat() : [];
  const index = keys.indexOf(key);
  if (index === -1) {
    sheet.appendRow([key, typeof value === 'function' ? value() : value, configDescription_(key, language)]);
    return;
  }

  const row = index + 2;
  const valueRange = sheet.getRange(row, 2);
  if (valueRange.getValue() === '' && !rangeHasFormula_(valueRange)) {
    valueRange.setValue(typeof value === 'function' ? value() : value);
  }
  // Existing descriptions are shared. Only the owner can refresh them explicitly.
}

function rangeHasFormula_(range) {
  if (!range) return false;
  if (typeof range.getFormula === 'function' && range.getFormula()) return true;
  const value = typeof range.getValue === 'function' ? range.getValue() : '';
  return typeof value === 'string' && value.charAt(0) === '=';
}

function generateEditKey_() {
  return 'ed_' + Utilities.getUuid().replace(/[^A-Za-z0-9]/g, '');
}

function generateEditToken_() {
  return 'edt_' + Utilities.getUuid().replace(/[^A-Za-z0-9]/g, '');
}

function issueViewerAudioToken_() {
  try {
    // Ordinary viewers have the same map access. Reuse one short-lived pointer
    // so page loads do not crowd edit sessions out of the script cache.
    const cache = CacheService.getScriptCache();
    const current = cache.get(VIEWER_AUDIO_CURRENT_KEY);
    if (current && cache.get(VIEWER_AUDIO_TOKEN_CACHE_PREFIX + current) === '1') return current;
    const token = 'vau_' + Utilities.getUuid().replace(/-/g, '');
    // Concurrent issuers keep their own valid tokens. Reuse never extends the TTL.
    cache.put(VIEWER_AUDIO_TOKEN_CACHE_PREFIX + token, '1', VIEWER_AUDIO_TOKEN_TTL_SECONDS);
    cache.put(VIEWER_AUDIO_CURRENT_KEY, token, VIEWER_AUDIO_REUSE_SECONDS);
    return token;
  } catch (_error) {
    // Viewer audio is optional during map startup.
    return '';
  }
}

function getEditTokenCacheKey_(token) {
  return EDIT_TOKEN_CACHE_PREFIX + String(token || '').trim();
}

function requireEditSession_(payload) {
  try {
    const token = payload && payload.__editToken;
    if (typeof token === 'string' && /^[A-Za-z0-9_-]{1,200}$/.test(token)) {
      const cached = CacheService.getScriptCache().get(getEditTokenCacheKey_(token));
      if (cached) {
        const context = readAccessContext_();
        if (context && (cached === '1' ? context.mode === 'legacy' : cached === editSessionValue_(context))) {
          return context;
        }
      }
    }
  } catch (_error) {
    // Do not expose provider errors, cache keys or roster data.
  }
  throw new Error('EDIT_ACCESS_DENIED');
}

// Until E classifies each operation, only the installer or legacy editor
// may enter existing mutation and Drive endpoints.
function assertEditToken_(payload) {
  return requireAction_('settings', payload);
}

function withSpreadsheetMutationLock_(callback) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    acquired = lock.tryLock(SPREADSHEET_MUTATION_LOCK_TIMEOUT_MS);
    if (!acquired) return serverFailure_('SPREADSHEET_MUTATION_BUSY');
    return callback();
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function normalizeWebAppUrl_(url) {
  var normalized = String(url || '').trim();
  if (!normalized) return '';
  normalized = normalized.split('#')[0].split('?')[0].replace(/\/+$/, '');
  return normalized.replace(
    /^https:\/\/script\.google\.com\/a\/([^/]+)\/macros\/s\//,
    'https://script.google.com/a/macros/$1/s/'
  );
}

function ensureEditUrlConfig_(configSheet, language) {
  const sheet = configSheet || openMenuSpreadsheet_().getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) throw new SheetNotice_('server.configMissing');
  ensureConfigEntry_(sheet, EDIT_KEY_CONFIG_KEY, generateEditKey_, language);
  ensureConfigEntry_(sheet, WEB_APP_URL_CONFIG_KEY, '', language);
  ensureConfigEntry_(sheet, EDIT_URL_CONFIG_KEY, '', language);
  return sheet;
}

function getConfiguredWebAppUrl_() {
  const config = getAppConfig_();
  return normalizeWebAppUrl_(config[WEB_APP_URL_CONFIG_KEY]) ||
    normalizeWebAppUrl_(ScriptApp.getService().getUrl());
}

function refreshEditUrlConfig_(configSheet, options) {
  const sheet = ensureEditUrlConfig_(configSheet, options && options.language);
  const lastRow = sheet.getLastRow();
  const rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  const config = {};
  const rowNumbers = {};
  rows.forEach(function(row, index) {
    const key = String(row[0] || '');
    if (!key || rowNumbers[key]) return;
    config[key] = String(row[1] || '');
    rowNumbers[key] = index + 2;
  });

  const editKey = String(config[EDIT_KEY_CONFIG_KEY] || '').trim();
  let webAppUrl = normalizeWebAppUrl_(config[WEB_APP_URL_CONFIG_KEY]);
  if (!webAppUrl) {
    try {
      webAppUrl = normalizeWebAppUrl_(ScriptApp.getService().getUrl());
    } catch (error) {
      webAppUrl = '';
    }
  }

  const editUrl = editKey && webAppUrl
    ? webAppUrl + '?mode=edit&editKey=' + encodeURIComponent(editKey)
    : '';
  const editUrlCell = sheet.getRange(rowNumbers[EDIT_URL_CONFIG_KEY], 2);
  if (options && options.preserveExistingFormula && rangeHasFormula_(editUrlCell)) {
    return { url: String(editUrlCell.getValue() || ''), row: rowNumbers[EDIT_URL_CONFIG_KEY] };
  }
  editUrlCell.setValue(editUrl);
  if (typeof editUrlCell.setShowHyperlink === 'function') {
    editUrlCell.setShowHyperlink(true);
  }
  return { url: editUrl, row: rowNumbers[EDIT_URL_CONFIG_KEY] };
}

function promptWebAppUrl() {
  runLegacySheetCommand_(promptWebAppUrl_);
}

function promptWebAppUrl_(ui, language) {
  const sheet = ensureEditUrlConfig_(null, language);
  const response = ui.prompt(
    translate_('server.url.prompt', {}, language),
    translate_('server.url.instructions', {}, language),
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  assertLegacyMenu_();
  const normalizedUrl = normalizeWebAppUrl_(response.getResponseText());
  setConfigValue_(WEB_APP_URL_CONFIG_KEY, normalizedUrl, sheet);
  refreshEditUrlConfig_(sheet);
  const message = normalizedUrl ? translate_('server.url.configured', {}, language)
    : translate_('server.url.cleared', {}, language);
  ui.alert(translate_('server.url.saved', {}, language), message, ui.ButtonSet.OK);
}

function refreshAndOpenEditUrl() {
  runLegacySheetCommand_(refreshAndOpenEditUrl_);
}

function refreshAndOpenEditUrl_(ui, language) {
  const configSheet = openMenuSpreadsheet_().getSheetByName(CONFIG_SHEET_NAME);
  const result = refreshEditUrlConfig_(configSheet, { language });
  configSheet.activate();
  configSheet.getRange(result.row, 2).activate();
  if (!result.url) {
    ui.alert(translate_('server.url.unavailable', {}, language), translate_('server.url.deploy', {}, language), ui.ButtonSet.OK);
  }
}

function showEditUrlDialog() {
  refreshAndOpenEditUrl();
}

function regenerateEditKeyFromMenu() {
  runLegacySheetCommand_(regenerateEditKeyFromMenu_);
}

function regenerateEditKeyFromMenu_(ui, language) {
  const sheet = ensureEditUrlConfig_(null, language);
  const result = ui.alert(
    translate_('server.menu.key', {}, language),
    translate_('server.url.confirm', {}, language),
    ui.ButtonSet.YES_NO
  );
  if (!ui.Button || !ui.Button.YES || result !== ui.Button.YES) return;
  assertLegacyMenu_();
  setConfigValue_(EDIT_KEY_CONFIG_KEY, generateEditKey_(), sheet);
  refreshEditUrlConfig_(sheet);
  ui.alert(translate_('server.url.regenerated', {}, language), translate_('server.url.share', {}, language), ui.ButtonSet.OK);
}

function issueEditTokenFromRequest_(params) {
  if (!params || params.view === 'shared' || params.view === 'share' || params.token) return '';
  try {
    const context = readAccessContext_();
    if (!context) return '';
    if (context.mode === 'legacy') {
      if (params.mode !== 'edit' || typeof params.editKey !== 'string' || params.editKey.trim() !== context.config.key) return '';
    } else if (params.mode === 'edit' || params.editKey !== undefined) return '';

    const editToken = generateEditToken_();
    CacheService.getScriptCache().put(getEditTokenCacheKey_(editToken), editSessionValue_(context), EDIT_TOKEN_TTL_SECONDS);
    return editToken;
  } catch (_error) {
    return '';
  }
}

function openMenuSpreadsheet_() {
  const binding = readContainerBinding_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || (binding && ss.getId() !== binding.spreadsheetId)) throw new Error('CONTAINER_UNAVAILABLE');
  return ss;
}

function openDataSpreadsheet_() {
  const binding = readContainerBinding_();
  return openCheckedSpreadsheet_(binding, binding && identityChecks_(readIdentity_(), binding));
}

function openCheckedSpreadsheet_(binding, checks) {
  try {
    // Only installations predating binding use the legacy active container.
    if (!binding) {
      const active = SpreadsheetApp.getActiveSpreadsheet();
      if (active) return active;
    } else if (checks.effectiveMatchesInstaller) {
      const ss = SpreadsheetApp.openById(binding.spreadsheetId);
      if (ss.getId() === binding.spreadsheetId) return ss;
    }
  } catch (_error) {
    // Provider errors can contain the target ID. Never retry another book.
  }
  throw new Error('CONTAINER_UNAVAILABLE');
}

function getAppConfig_() {
  const sheet = openDataSpreadsheet_().getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return {};

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  const config = {};
  data.forEach(function(row) {
    if (row[0]) config[String(row[0])] = String(row[1] || '');
  });
  return config;
}

function setConfigValue_(key, value, configSheet) {
  const sheet = configSheet || openDataSpreadsheet_().getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) throw new SheetNotice_('server.configMissing');

  const lastRow = sheet.getLastRow();
  const keys = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat() : [];
  const index = keys.indexOf(key);
  if (index === -1) {
    sheet.appendRow([key, String(value), '']);
    return;
  }
  sheet.getRange(index + 2, 2).setValue(String(value));
}

function extractDriveFolderId_(url) {
  const match = String(url || '').match(/\/folders\/([A-Za-z0-9_-]{10,200})(?:[/?#]|$)/);
  return match ? match[1] : null;
}

function getDriveFolderUrl_(folderId) {
  return folderId ? 'https://drive.google.com/drive/folders/' + folderId : '';
}

function getRootFolderId_() {
  const config = getAppConfig_();
  return extractDriveFolderId_(config.IMAGE_DRIVE_URL || '');
}

function getRenameFileWithTitle_() {
  const config = getAppConfig_();
  return PinData.toBooleanSetting(config.RENAME_FILE_WITH_TITLE);
}

function openMapInfoSheet_(spreadsheet = openDataSpreadsheet_()) {
  const sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Missing sheet: map_info');
  checkedPinHeaders_(sheet, SHEET_NAME);
  return sheet;
}

function getRequiredSheet_(sheetName) {
  const sheet = openDataSpreadsheet_().getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(sheetName + ' is missing. Run setupSheet() from the spreadsheet.');
  }
  return sheet;
}

function openShareLinksSheet_() {
  return getRequiredSheet_(SHARE_LINKS_SHEET_NAME);
}

function openRoutesSheet_() {
  return getRequiredSheet_(ROUTES_SHEET_NAME);
}

function openRoutePinsSheet_() {
  return getRequiredSheet_(ROUTE_PINS_SHEET_NAME);
}

function openRouteCacheSheet_() {
  return getRequiredSheet_(ROUTE_CACHE_SHEET_NAME);
}

function openInputPresetsSheet_() {
  const sheet = getRequiredSheet_(INPUT_PRESETS_SHEET_NAME);
  checkedPinHeaders_(sheet, INPUT_PRESETS_SHEET_NAME);
  return sheet;
}

function readFixedWidthDataRows_(sheet, columnCount) {
  const dataRowCount = Math.max(0, sheet.getLastRow() - 1);
  if (dataRowCount === 0) return [];

  const actualColumnCount = Math.max(columnCount, sheet.getLastColumn());
  return sheet.getRange(2, 1, dataRowCount, actualColumnCount).getValues();
}

function readFormulaPreservingDataRows_(sheet, columnCount) {
  const dataRowCount = Math.max(0, sheet.getLastRow() - 1);
  if (dataRowCount === 0) return { values: [], outputRows: [] };

  const actualColumnCount = Math.max(columnCount, sheet.getLastColumn());
  const range = sheet.getRange(2, 1, dataRowCount, actualColumnCount);
  const values = range.getValues();
  const formulas = range.getFormulas();
  const outputRows = values.map(function(row, rowIndex) {
    return row.map(function(value, columnIndex) {
      return formulas[rowIndex][columnIndex] || value;
    });
  });
  return { values: values, outputRows: outputRows };
}

function rewriteFixedWidthDataRows_(sheet, columnCount, previousRowCount, nextRows) {
  const writeRowCount = Math.max(previousRowCount, nextRows.length);
  if (writeRowCount === 0) return;

  const actualColumnCount = Math.max(columnCount, sheet.getLastColumn());
  const output = nextRows.map(function(row) {
    const copied = new Array(actualColumnCount).fill('');
    for (var i = 0; i < Math.min(row.length, actualColumnCount); i += 1) {
      copied[i] = row[i];
    }
    return copied;
  });
  while (output.length < writeRowCount) {
    output.push(new Array(actualColumnCount).fill(''));
  }

  const requiredRows = writeRowCount + 1;
  if (requiredRows > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
  }
  // Keep the header and clear trailing rows in the same write.
  sheet.getRange(2, 1, writeRowCount, actualColumnCount).setValues(output);
}

function filterAndRewriteFixedWidthDataRows_(sheet, columnCount, shouldRemove) {
  const snapshot = readFormulaPreservingDataRows_(sheet, columnCount);
  const keptRows = [];
  const removedRows = [];
  snapshot.values.forEach(function(row, index) {
    if (shouldRemove(row, index)) {
      removedRows.push(row);
    } else {
      keptRows.push(snapshot.outputRows[index]);
    }
  });
  if (removedRows.length > 0) {
    rewriteFixedWidthDataRows_(sheet, columnCount, snapshot.values.length, keptRows);
  }
  return { keptRows: keptRows, removedRows: removedRows };
}

const DTP_ENGLISH_ = {
  "view.journey.saveChanged": "The sources have changed. Missing routes and stops will be omitted when you save. Continue?",
  "common.playback.start": "Play route",
  "common.playback.back": "Back to map",
  "common.playback.play": "Play",
  "common.playback.pause": "Pause",
  "common.playback.seek": "Playback position (presentation time)",
  "common.playback.speed": "Playback speed",
  "common.playback.distance": "Playback by distance. Playback time differs from travel time.",
  "common.playback.time": "Playback by recorded time with breaks shortened.",
  "common.playback.plan": "Plan",
  "common.playback.actual": "Recording",
  "common.playback.imported": "Unclassified",
  "common.playback.unavailable": "No playable route. Check the route and filters.",
  "common.playback.visit": "Visit {n}",
  "common.playback.photo": "Photo",
  "common.playback.audio": "Audio",
  "view.journey.list": "Journeys",
  "view.journey.choose": "Choose a journey or route",
  "view.journey.saved": "Saved journeys",
  "view.journey.single": "Standalone routes",
  "view.journey.intro": "Choose a saved journey. If it has a plan and a recording, select Compare, then choose a route to play.",
  "view.journey.empty": "No saved journeys or routes available.",
  "view.journey.routesOnly": "No saved journeys. Choose a standalone route to play.",
  "view.journey.standalone": "A standalone route plays without stop arrivals.",
  "view.journey.damaged": "Unreadable journey name",
  "view.journey.recovery": "A journey name could not be read. Ask the owner to check the backup before restoring it. Other journeys are available.",
  "view.journey.target": "Route to play",
  "view.journey.pin": "Pin to add",
  "view.journey.suggestion": "Match suggestion",
  "view.journey.display": "Routes to display",
  "view.journey.offset": "Original UTC offset for this stop (optional)",
  "view.journey.format": "Use ±HH:MM only if known. UTC is +00:00.",
  "view.journey.noTime": "No matching time.",
  "view.journey.badOffset": "Check the UTC offset or leave it blank.",
  "view.journey.hours": "{n} h",
  "view.journey.minutes": "{n} min",
  "view.journey.seconds": "{n} s",
  "view.journey.joinTime": "{a} {b}",
  "view.journey.new": "New journey",
  "view.journey.name": "Journey name",
  "view.journey.save": "Confirm and save",
  "view.journey.retry": "Resend unchanged",
  "view.journey.reload": "Reload",
  "view.journey.none": "None",
  "view.journey.both": "Compare",
  "view.journey.close": "Close",
  "view.journey.recorded": "I confirm this is a GPS recording",
  "view.journey.legend": "Dashed = plan · Solid = recording · Dotted = unclassified",
  "view.journey.stops": "Stops",
  "view.journey.add": "Add a stop",
  "view.journey.remove": "Remove stop",
  "view.journey.clear": "Clear match",
  "view.journey.use": "Use suggestion",
  "view.journey.manual": "Set manually",
  "view.journey.segment": "Segment",
  "view.journey.point": "Point",
  "view.journey.match": "Segment {s}, point {p}",
  "view.journey.position": "By location",
  "view.journey.time": "By time",
  "view.journey.pending": "Not matched",
  "view.journey.confirmed": "Matched stops",
  "view.journey.diff": "Difference (recording − plan)",
  "view.journey.unknown": "Unknown",
  "view.journey.estimate": "Estimated time",
  "view.journey.elapsed": "Recorded time excluding gaps",
  "view.journey.changed": "Save the changed route first. Recheck stops after reloading.",
  "view.journey.missing": "Sources changed or are missing. Check the snapshot. Recalculate road routes and reselect to confirm a replacement.",
  "view.journey.reselect": "Use latest plan",
  "view.journey.access": "Could not load. Check access and reload the map.",
  "view.journey.invalid": "Check the name, routes and stops.",
  "view.journey.conflict": "Changed elsewhere. Reload and check the latest revision.",
  "view.journey.storage": "Save unverified. Retry unchanged or reload to check.",
  "view.journey.share": "Include one saved journey. Select all its routes and pins in the share scope.",
  "view.journey.notShared": "Check the journey revision and share scope.",
  "view.journey.discard": "Discard unsaved journey changes?",
  "view.journey.export": "Export the confirmed route",
  "view.journey.exportError": "This route cannot be exported in that format.",
  "view.route.travelMode": "Travel mode",
  "view.route.driving": "Driving",
  "view.route.walking": "Walking",
  "view.route.cycling": "Cycling",
  "view.route.profileUnavailable": "Road routing is for driving only. For walking or cycling, use straight lines or import a GPX file.",
  "view.route.cacheMiss": "No saved road route. Showing straight lines.",
  "view.route.recalculate": "Recalculate route",
  "view.route.sendAndSearch": "Send and search",
  "view.route.sendLocations": "Send this route’s ordered coordinates to the external OSRM service to find a driving route? Cancel to keep coordinates here and show straight lines.",
  "view.journey.pins": "Pin list",
  "view.journey.routes": "Edit routes",
  "common.map.saveFirst": "Save your changes and reopen the pin before adding a photo or updating audio.",
  "common.map.closePanel": "Close pin and show map menu",
  "common.map.previousPin": "Previous pin",
  "common.map.nextPin": "Next pin",
  "common.map.settings": "Details",
  "common.display.language": "Language",
  "common.display.system": "System theme. Switch to light mode",
  "common.display.light": "Light mode. Switch to dark mode",
  "common.display.dark": "Dark mode. Use system theme",
  "common.display.expand": "Show display controls",
  "common.display.collapse": "Hide display controls",
  "common.display.fullscreen": "Full screen",
  "common.display.exit": "Exit full screen",
  "common.display.restore": "Restore layout",
  "audio.play": "Play audio",
  "common.retry": "Retry",
  "pins.count": {
    "one": "{count} pin",
    "other": "{count} pins"
  },
  "view.status.pending": "Pending",
  "view.status.in_progress": "In progress",
  "view.status.done": "Done",
  "view.status.on_hold": "On hold",
  "view.status.unset": "Not set",
  "view.status.keep": "No change",
  "view.status.all": "Status: All",
  "view.status.summary": "Status: {status}",
  "view.closeList": "Close list",
  "view.moreActions": "More actions",
  "view.more": "More",
  "view.help": "Help",
  "view.theme": "Theme",
  "view.sharedReadOnlyBanner": "📤 Shared view (read only) — You cannot edit or add pins.",
  "view.searchPinsTagsOrPlaces": "Search pins, tags or places",
  "view.filterAndSort": "Filter and sort",
  "view.manualOrder": "Manual order",
  "view.newestFirst": "Newest first",
  "view.oldestFirst": "Oldest first",
  "view.byTitle": "By title",
  "view.filterByStatus": "Filter by status",
  "view.filterByColor": "Filter by color",
  "view.filterByIcon": "Filter by icon",
  "view.filterByTag": "Filter by tag",
  "view.clearFilters": "Clear filters",
  "view.tagFilter": "Tag filter",
  "view.pinsAndRoutes": "Pins and routes",
  "view.mapContents": "Map contents",
  "view.pins": "Pins",
  "view.routes": "Routes",
  "view.loading": "Loading...",
  "view.loadingData": "Loading data…",
  "view.pinPlacement": "Pin placement",
  "view.placed": "Placed",
  "view.unplaced": "Unplaced",
  "view.resizePinRouteLists": "Adjust the height of the pin and route lists",
  "view.expandRoutes": "Expand routes",
  "view.routeList": "Route list",
  "view.couldNotLoadRoutes": "Could not load routes.",
  "view.reloadRoutes": "Reload routes",
  "view.reloadGpx": "Reload GPX",
  "view.tracks": "Tracks",
  "view.trackVisibilityHelp": "Show or hide continuous tracks and fit the entire track on the map.",
  "view.cancel": "Cancel",
  "view.done": "Done",
  "view.back": "Back",
  "view.basics": "Basics",
  "view.selectAPinOnTheMap": "Select a pin on the map to see details. Search titles, descriptions and tags, or filter by color, icon, tag and status.",
  "view.useTabToSelectAMap": "Use Tab to select a map pin and Enter or Space to open it.",
  "view.pinAudio": "Pin audio",
  "view.helpPinAudio": "At the regular URL, in edit mode or in preview, open a pin with audio and select “Play audio” in the pin panel. You can trim or change audio in edit mode only.",
  "view.helpPlaybackRetry": "If prompted to press Play, use the player’s play button. If playback fails, select “Retry”. At the regular URL, reload the map if retrying fails.",
  "view.locationHelp": "Location",
  "view.helpPhotoPrivacy": "Photos with GPS data are placed automatically. Avoid posting photos of homes, school routes or places that could identify someone. Move or unplace pins as needed.",
  "view.aboutEditing": "About editing",
  "view.helpMemberAccess": "With member access, open the regular URL to edit within your assigned permissions. If you cannot be identified or lack editing permission, the map is read-only.",
  "view.helpEditAccess": "In legacy mode, the regular URL is read-only. Anyone with EDIT_URL on the config sheet can edit. Keep it private. In the spreadsheet, Settings → Refresh and open edit URL keeps the current key. To invalidate the old link, use Settings → Regenerate edit key. Existing edit tokens can remain valid for up to 6 hours after issue.",
  "view.editMode": "Edit mode",
  "view.helpEditActions": "Depending on your permissions, you can add, edit, delete and place pins. Editing routes requires map management permission. Editing is disabled in view mode.",
  "view.helpPinSelection": "Select editable pins by name for bulk actions. Switching between Placed and Unplaced clears the selection. Use ︙ for details or placement options. Select a read-only pin by name to see it on the map or open its details.",
  "view.helpPlacement": "Drag a temporary pin to move it. With the Place button focused, use the arrow keys to move, Enter to place and Esc to go back. Hold Shift for smaller steps.",
  "view.unplacedPins": "Unplaced pins",
  "view.helpUnplaced": "Pins without a location can be placed later or kept as notes off the map.",
  "view.helpRoutes": "Routes connect pins in order. In view mode you can show or hide routes and switch between roads and straight lines. Search and filters also include pins outside routes.",
  "view.shareLinks": "Share links",
  "view.helpSharing": "Choose tags, colors and routes for a read-only page. Route selection controls the lines and route list only. Use tags and colors to filter pins.",
  "view.addingMaps": "Adding maps",
  "view.helpCustomMaps": "Customize your own app to add maps. Check each provider’s terms and fees.",
  "view.close": "Close",
  "view.title": "Title",
  "view.description": "Description",
  "view.dateAndTime": "Date and time",
  "view.tags": "Tags",
  "view.color": "Color",
  "view.icon": "Icon",
  "view.status": "Status",
  "view.location": "Location",
  "view.openDrive": "Open Drive",
  "view.open": "Open",
  "view.pinImage": "Pin image",
  "view.goToThisLocation": "Go to this location",
  "view.viewFullPhoto": "View full photo",
  "view.viewDetails": "View details",
  "view.latitude": "Latitude",
  "view.longitude": "Longitude",
  "view.timeTaken": "Time taken",
  "view.distance": "Distance",
  "view.notice": "Notice",
  "view.confirm": "Confirm",
  "view.pageTitle": "Drop the Pin! | Map",
  "view.red": "Red",
  "view.pink": "Pink",
  "view.purple": "Purple",
  "view.indigo": "Indigo",
  "view.blue": "Blue",
  "view.cyan": "Cyan",
  "view.teal": "Teal",
  "view.green": "Green",
  "view.lime": "Lime",
  "view.yellow": "Yellow",
  "view.orange": "Orange",
  "view.deepOrange": "Deep orange",
  "view.brown": "Brown",
  "view.gray": "Gray",
  "view.black": "Black",
  "view.default": "Default",
  "view.photo": "Photo",
  "view.food": "Food",
  "view.hotel": "Hotel",
  "view.nature": "Nature",
  "view.shop": "Shop",
  "view.transit": "Transit",
  "view.warning": "Warning",
  "view.invalidEditKey": "The edit key could not be verified. Check EDIT_KEY on the config sheet and editKey in the URL.",
  "view.readOnlyBanner": "Read only. To edit, open EDIT_URL on the config sheet.",
  "view.theEditKeyInThisUrl": "The edit key in this URL could not be verified.",
  "view.readOnlyHint": "Read only. Open the edit URL.",
  "view.loadingPhoto": "Loading photo...",
  "view.couldNotDisplayPhoto": "Could not display photo",
  "view.untitled": "Untitled",
  "view.unnamedRoute": "Unnamed route",
  "view.switchToLightTheme": "Switch to light theme",
  "view.switchToDarkTheme": "Switch to dark theme",
  "view.openList": "Open list",
  "view.created": "Created",
  "view.updated": "Updated",
  "view.unknownDistance": "Unknown distance",
  "view.elevationUnknown": "Elevation —",
  "view.show": "Shown",
  "view.hide": "Hidden",
  "view.hideRoute": "Hide route",
  "view.showRoute": "Show route",
  "view.fitOnMap": "Fit on map",
  "view.unnamedTrack": "Unnamed track",
  "view.hideTrack": "Hide",
  "view.showTrack": "Show",
  "view.noTracksYet": "No tracks yet.",
  "view.routePinList": "Route pin list",
  "view.noPinsYet": "No pins yet.",
  "view.deletedPin": "(Deleted pin)",
  "view.hidden": " Hidden",
  "view.showNumbers": "Show numbers",
  "view.pinNumberHelp": "Show each pin’s number in the route.",
  "view.showLine": "Show line",
  "view.routeLineHelp": "Draw the route line on the map.",
  "view.followRoads": "Follow roads",
  "view.followRoadsHelp": "Turn on to follow roads or off to connect points directly.",
  "view.loopRoute": "Loop route",
  "view.loopHelp": "Return to the first point after the last point.",
  "view.routePins": "Route pins",
  "view.collapseRoutes": "Collapse routes",
  "view.couldNotLoadPins": "Could not load pins.",
  "view.couldNotLoadData": "Could not load data.",
  "view.loadingInitialData": "Loading initial data. Please wait.",
  "view.useViewModeOnNarrowScreens": "Use view mode on narrow screens.",
  "view.placeNotFound": "Place not found",
  "view.searching": "Searching...",
  "view.connectionError": "Connection error",
  "view.pinNotFoundCheckTheLink": "Pin not found. Check the link.",
  "view.noPinsMatchTheSpecifiedTags": "No pins match the specified tags.",
  "view.couldNotLoadSettings": "Could not load settings",
  "view.couldNotLoadRouteGroups": "Could not load route groups",
  "view.couldNotLoadTracks": "Could not load tracks",
  "view.gpxLoadFailed": "Could not load GPX. Previously loaded GPX is still available.",
  "view.failedToLoadPins": "Failed to load pins",
  "view.pinLoadRetry": "Could not load pins. Try reloading later.",
  "view.loadingPhotoDetail": "Loading photo…",
  "view.noDescription": "No description.",
  "view.selectionCount": "{count} selected",
  "view.photoAlt": "Photo of {title}",
  "view.fullPhoto": "View full photo of {title}",
  "view.elevation": "Elevation {min}–{max} m",
  "view.elevationRange": "{min}–{max} m",
  "view.closeDetails": "Close details for {name}",
  "view.openDetails": "Open details for {name}",
  "view.trackPoints": "Points: {count} · {distance}",
  "view.trackFormat": "Format: {format}",
  "view.fromPins": "From pins",
  "view.noRoutesYet": "No routes yet.",
  "view.gpxWarnings": "GPX partially loaded ({count} warnings). Showing readable data.",
  "view.markerLabel": "Pin: {title}",
  "view.eventTime": "Event time",
  "view.untitledPin": "(Untitled)",
  "view.pin": "Pin",
  "view.placeAddress": "{name}, {address}",
  "edit.members.partial": "The pin was saved. Reload and check the attachment before adding it to that pin. Do not create another pin.",
  "edit.members.manage": "Management · Members",
  "edit.members.setup": "Start your map",
  "edit.members.migration": "Management · Switch to member access",
  "edit.members.migrationPaused": "Editing is paused. This version blocks old edit links and sessions. Existing pins and shared links stay in place.",
  "edit.members.migrationCheck": "Check the map, its backup and who can read the spreadsheet and media folder. Sheet readers can see the roster. Confirmation keeps editing paused.",
  "edit.members.migrationChecked": "I checked the map, backup and sharing settings.",
  "edit.members.migrationConfirm": "Record my review",
  "edit.members.migrationRelease": "Review saved. The installer must retire all old deployments and record the shutdown privately. Reload the regular map URL to check progress.",
  "edit.members.migrationWait": "Allow at least 6 hours after shutdown was recorded for old sessions to expire. The installer must then finish privately. Reload the regular map URL to check progress.",
  "edit.members.migrationInterrupted": "Confirmation could not be verified. Reload the regular map URL before trying again. If no step appears, ask the installer to check the saved records.",
  "edit.members.mapName": "Map name",
  "edit.members.storage": "Photo and audio storage",
  "edit.members.auto": "Create a private folder",
  "edit.members.existingFolder": "Use an existing folder",
  "edit.members.folder": "Folder ID",
  "edit.members.privacy": "Check who can read the spreadsheet and folder. Sheet readers can see the roster. Individual photos may be shared by link. Existing folder permissions stay unchanged.",
  "edit.members.checked": "I checked the sharing settings",
  "edit.members.start": "Create map",
  "edit.members.reload": "Saved. This session has ended. Reload the page to check the changes.",
  "edit.members.expired": "Access could not be verified. Copy your input and reload the page.",
  "edit.members.conflict": "The roster changed. Copy your input, reload and review the new list.",
  "edit.members.unknown": "Result unknown. Do not send again. Copy your input and reload to check what was saved.",
  "edit.members.invalid": "Check your input and review the changes again.",
  "edit.members.interrupted": "Setup stopped. Check the deployment and destination. If a folder was recorded, reload with the same settings. Ask the installer to inspect partial writes.",
  "edit.members.loading": "Checking…",
  "edit.members.members": "Members",
  "edit.members.groups": "Groups",
  "edit.members.batch": "Add in bulk",
  "edit.members.classroom": "Import from Classroom",
  "edit.members.manual": "Paste email addresses",
  "edit.members.classroomHelp": "Choose a class, role and group, then review the students. Only new members can be added.",
  "edit.members.reviewTitle": "Review members",
  "edit.members.noName": "Name unavailable",
  "edit.members.showEmail": "Show email",
  "edit.members.hideEmail": "Hide email",
  "edit.members.course": "Class",
  "edit.members.chooseCourse": "Choose a class",
  "edit.members.classroomUnavailable": "Could not load Classroom data. Check the connection and permissions, or paste email addresses. No members were added.",
  "edit.members.noCourses": "No active classes found. You can paste email addresses instead.",
  "edit.members.noStudents": "This class has no students. Choose another class or paste email addresses.",
  "edit.members.selectAll": "Select all new members",
  "edit.members.viewer": "Viewer",
  "edit.members.editor": "Editor",
  "edit.members.admin": "Administrator",
  "edit.members.role": "Role",
  "edit.members.groupName": "Group name",
  "edit.members.affiliation": "Group",
  "edit.members.none": "No group",
  "edit.members.scope": "Editors can edit pins by",
  "edit.members.self": "Themselves only",
  "edit.members.group": "Their group",
  "edit.members.all": "Everyone",
  "edit.members.search": "Search by email or group",
  "edit.members.empty": "No matches",
  "edit.members.newGroup": "Create group",
  "edit.members.enabled": "Active",
  "edit.members.paused": "Paused",
  "edit.members.resume": "Resume",
  "edit.members.pause": "Pause",
  "edit.members.remove": "Remove",
  "edit.members.update": "Save changes",
  "edit.members.groupHelp": "Pausing a group stops editing for its editors. Resuming keeps individual pauses. Administrators are unaffected.",
  "edit.members.paste": "Paste email addresses, separated by lines, tabs or commas. No invitations will be sent.",
  "edit.members.review": "Review entries",
  "edit.members.add": "Add",
  "edit.members.existing": "Already registered",
  "edit.members.duplicate": "Duplicate entry",
  "edit.members.invalidRow": "Invalid or reserved address",
  "edit.members.changeRequired": "Change role or group separately",
  "edit.members.line": "Line {count}",
  "edit.members.grant": "Grant {count} people administrator access to all pins, routes, sharing and member management",
  "edit.members.register": "Register selected ({count})",
  "edit.members.confirmDelete": "Remove this member? They may still view the map.",
  "edit.members.preview": "Preview as viewer",
  "edit.members.ownerOnly": "Only the owner can grant or resume editing beyond personal pins.",
  "edit.pinSubject": "1 pin · {title}",
  "edit.pinDeletionNote": "Original files are kept. Deleting a pin cannot be undone.",
  "edit.nearbyCount": "Nearby pins: {count}. These pins stay unchanged. You can edit or delete your pin later.",
  "edit.discardNote": "Saved pins and original files are kept.",
  "edit.discardAudio": "Discard the selected audio?",
  "edit.audioDiscardNote": "Edits to this clip cannot be recovered. The original and saved audio are kept.",
  "edit.audioDeleteNote": "Only the audio will be removed. This cannot be undone. The pin and photo stay intact.",
  "edit.comparePin": "Check latest pin",
  "edit.compareLatest": "Latest saved version",
  "edit.compareDraft": "Your draft",
  "edit.compareUnavailable": "Could not retrieve the latest pin. Keep a copy of your draft and reload the map before saving again.",
  "edit.journeyDiscardNote": "Changes to this journey cannot be recovered. Discarding does not undo any saves.",
  "edit.manageShareLinks": "Manage share links",
  "edit.share": "Share",
  "edit.manageData": "Manage data",
  "edit.data": "Data",
  "edit.settings": "Settings",
  "edit.openStorageFolderInDrive": "Open storage folder in Drive",
  "edit.previewing": "Previewing",
  "edit.preview": "Preview",
  "edit.editAddressWarning": "This address allows editing. Do not share it.",
  "edit.addPin": "Add pin",
  "edit.selectedPinActions": "Selected pin actions",
  "edit.clearSelection": "Clear selection",
  "edit.editSelected": "Edit selected",
  "edit.delete": "Delete",
  "edit.addRoute": "Add route",
  "edit.howToCreateARoute": "How to create a route",
  "edit.createARouteFromPins": "Create a route from pins",
  "edit.createARouteFromGpxGeojson": "Create a route from GPX / GeoJSON",
  "edit.dropHereToDelete": "Drop here to delete",
  "edit.place": "Place",
  "edit.add": "Add",
  "edit.chooseHowToAddPins": "Choose how to add pins",
  "edit.singlePinHint": "Enter details and location for one pin",
  "edit.importPhotosFromDevice": "Import photos from device",
  "edit.batchPhotoHint": "Register 1–20 photos together",
  "edit.importPhotosFromDrive": "Import photos from Drive",
  "edit.selectPhotosFromTheImportInbox": "Select photos from the import inbox",
  "edit.importAudioFromDevice": "Import audio from device",
  "edit.editAudioAndCreateAPin": "Edit audio and create a pin",
  "edit.importAudioFromDrive": "Import audio from Drive",
  "edit.driveAudioHint": "Choose one audio file from the inbox",
  "edit.chooseOneM4AMp3OrWav": "Choose one M4A, MP3 or WAV file from the import inbox.",
  "edit.audioToImport": "Audio to import",
  "edit.loadSelectedAudio": "Load selected audio",
  "edit.titleRequiredPhotoOptional": "A title is required. Photos are optional.",
  "edit.inputPresets": "Input presets",
  "edit.presetScope": "Apply to tags, color, icon and status",
  "edit.inputPresetToApply": "Input preset to apply",
  "edit.apply": "Apply",
  "edit.reload": "Reload",
  "edit.photoOptional": "Photo (optional)",
  "edit.choosePhoto": "Choose photo",
  "edit.previewOfSelectedPhoto": "Preview of selected photo",
  "edit.removePhoto": "Remove photo",
  "edit.photoLocation": "Photo location",
  "edit.chooseOnMap": "Choose on map",
  "edit.selectPhotoLocationForAPhoto": "Select Photo location for a photo with valid GPS data.",
  "edit.storageFolder": "Storage folder",
  "edit.openCurrentFolder": "Open current folder",
  "edit.save": "Save",
  "edit.source": "Source",
  "edit.importInbox": "Import inbox",
  "edit.topLevelOnly": "(top level only)",
  "edit.photosAwaitingImport": "Photos awaiting import",
  "edit.selectAll": "Select all",
  "edit.deselectAll": "Deselect all",
  "edit.initialPhotos": "0 photos · 0 imported",
  "edit.hideImportedPhotos": "Hide imported photos",
  "edit.initialSelection": "Selected: 0",
  "edit.initialSize": "Total: 0 KB",
  "edit.photoArchiveNotice": "After registration, a JPEG is created for display and the original moves to the original folder without deletion or conversion.",
  "edit.noSupportedPhotosInThisFolder": "No supported photos in this folder.",
  "edit.photoLimits": "1–20 photos • 15 MB each • 100 MB total",
  "edit.choosePhotos": "Choose photos",
  "edit.manageSavedAppSettings": "Manage saved app settings.",
  "edit.closeSettings": "Close settings",
  "edit.renamePhotoWhenTitleChanges": "Rename photo when title changes",
  "edit.renameManagedOnly": "Only photo files managed by this app are renamed to match the title.",
  "edit.syncPhotoNames": "Sync photo names",
  "edit.inputPresetManagement": "Input preset management",
  "edit.presetSettingsHelp": "Manage up to 100 combinations of tags, colors, icons and statuses.",
  "edit.manageInputPresets": "Manage input presets",
  "edit.openFolderHelp": "Open the configured storage folder in a new tab.",
  "edit.dataHelp": "Import and export pins or import routes.",
  "edit.closeDataPanel": "Close data panel",
  "edit.pinData": "Pin data",
  "edit.fixedFormatPinDataForSpreadsheets": "Fixed-format pin data for spreadsheets.",
  "edit.import": "Import",
  "edit.export": "Export",
  "edit.downloadColorAndIconReference": "Download color and icon reference",
  "edit.colorAndIconReference": "Color and icon reference",
  "edit.pointDataForGisTools": "Point data for GIS tools.",
  "edit.routeData": "Route data",
  "edit.gpxRoutes": "GPX routes",
  "edit.gpxHelp": "Import routes from GPS devices or tracking apps.",
  "edit.geojsonRoutes": "GeoJSON routes",
  "edit.importGisLinestringRoutes": "Import GIS LineString routes.",
  "edit.presetManagerHelp": "Manage presets for applying tags, colors, icons and statuses.",
  "edit.closeInputPresetManagement": "Close input preset management",
  "edit.presetList": "Preset list",
  "edit.presets": "Presets",
  "edit.presetLimit": "0 / 100",
  "edit.presetOrderHelp": "Up to 100 presets. Drag or use the up and down buttons to reorder.",
  "edit.noInputPresetsYet": "No input presets yet.",
  "edit.createFirstPreset": "Select Add to create your first preset.",
  "edit.presetEditor": "Preset editor",
  "edit.chooseOrAddPreset": "Choose a preset from the list or add a new one.",
  "edit.editPreset": "Edit preset",
  "edit.presetName": "Preset name",
  "edit.enable": "Enable",
  "edit.set": "Set",
  "edit.clear": "Clear",
  "edit.tagLimit": "(up to 5)",
  "edit.noLocationData": "📍 No location data",
  "edit.chooseALocationNow": "Choose a location now",
  "edit.saveUnplaced": "Save unplaced",
  "edit.addPhoto": "Add photo",
  "edit.addAudio": "Add audio",
  "edit.replaceAudio": "Replace audio",
  "edit.removeAudio": "Remove audio",
  "edit.addToRoute": "Add to route",
  "edit.addPhotoFromDevice": "Add photo from device",
  "edit.addPhotoFromDrive": "Add photo from Drive",
  "edit.chooseAudioFromDevice": "Choose audio from device",
  "edit.chooseAudioFromDrive": "Choose audio from Drive",
  "edit.edit": "Edit",
  "edit.unplace": "Unplace",
  "edit.startPlacement": "Start placement",
  "edit.duplicateUnplaced": "Duplicate unplaced",
  "edit.duplicateHere": "Duplicate here",
  "edit.duplicateAtANewLocation": "Duplicate at a new location",
  "edit.editPin": "Edit pin",
  "edit.readFromExif": "Read from EXIF",
  "edit.tagExamples": "(e.g. #tree #bird, up to 5)",
  "edit.referenceUrl": "Reference URL",
  "edit.pinColor": "Pin color",
  "edit.bulkEdit": "Bulk edit",
  "edit.applyStatus": "Apply status",
  "edit.tagAction": "Tag action",
  "edit.replace": "Replace",
  "edit.tagSeparators": "(separate with spaces, commas or #, up to 5)",
  "edit.replaceTagsHelp": "Replaces all existing tags. Applying a blank field removes all tags.",
  "edit.onlyPlacedPinsAreAffected": "Only placed pins are affected.",
  "edit.deletePin": "Delete pin",
  "edit.routeSettings": "Route settings",
  "edit.routeName": "Route name",
  "edit.defaultRouteName": "New route",
  "edit.rename": "Rename",
  "edit.routeColor": "Route color",
  "edit.lineStyle": "Line style",
  "edit.solid": "Solid",
  "edit.dashed": "Dashed",
  "edit.dotted": "Dotted",
  "edit.enterARouteName": "Enter a route name.",
  "edit.chooseARouteFileFormat": "Choose a route file format.",
  "edit.importGpx": "Import GPX",
  "edit.importGeojson": "Import GeoJSON",
  "edit.manageSharing": "Manage sharing",
  "edit.displayName": "Display name",
  "edit.defaultsToDropThePin": "Defaults to Drop the Pin!",
  "edit.includedTags": "Included tags",
  "edit.includedPinColors": "Included pin colors",
  "edit.routesToDisplay": "Routes to display",
  "edit.routeSelectionHelp": "Routes control lines. Tags and colors filter pins.",
  "edit.selectAllRoutes": "Select all",
  "edit.shareAccessWarning": "Even with filters, anyone with app access can see the entire map and play all pin audio at the regular URL. Keep sensitive locations and audio on a separate private map. Never share edit or preview URLs.",
  "edit.create": "Create",
  "edit.existingLinks": "Existing links",
  "edit.shareLinkWarning": "Only share the links below. Never share edit or preview URLs. Anyone with app access can see the entire map and play all pin audio at the regular URL. Keep sensitive locations and audio on a separate private map.",
  "edit.shareQrCode": "Share QR code",
  "edit.qrReadOnly": "This QR code opens a read-only view. It contains no edit URL or editKey.",
  "edit.privacyCheck": "Before sharing, check photos, descriptions and locations for personal information or overly precise locations.",
  "edit.copyUrl": "Copy URL",
  "edit.preparingPhotos": "Preparing photos",
  "edit.selectedItems": "Selected items",
  "edit.waiting": "Waiting",
  "edit.processing": "Processing",
  "edit.ready": "Ready",
  "edit.failed": "Failed",
  "edit.canceled": "Canceled",
  "edit.currentFile": "Current file",
  "edit.returnToForm": "Return to form",
  "edit.reviewImport": "Review import",
  "edit.importProgress": "Import progress",
  "edit.applyToSelected": "Apply to selected",
  "edit.applyToAll": "Apply to all",
  "edit.filterImportItems": "Filter import items",
  "edit.all": "All",
  "edit.needsReview": "Needs review",
  "edit.registering": "Registering",
  "edit.registered": "Registered",
  "edit.itemList": "Item list",
  "edit.noItems": "No items.",
  "edit.editSelectedItem": "Edit selected item",
  "edit.onePerLine": "(one per line)",
  "edit.metadataStatus": "Metadata status",
  "edit.conversionStatus": "Conversion status",
  "edit.removeThisItem": "Remove this item",
  "edit.matchPhotoLocationsToRouteTimes": "Match photo locations to route times",
  "edit.importItemPreview": "Import item preview",
  "edit.currentLocation": "Current location",
  "edit.noLocation": "No location",
  "edit.matchPreservesCoordinates": "Matching alone leaves existing GPS and manually entered coordinates unchanged.",
  "edit.estimatePhotoLocation": "Estimate photo locations from saved routes",
  "edit.matchTimesHelp": "Match capture times to saved route times. Matching alone does not apply coordinates.",
  "edit.savedRoutes": "Saved routes",
  "edit.routeTimeZoneHelp": "Candidate route times use this browser’s local time.",
  "edit.photoTimeZoneEG09": "Photo time zone (e.g. +09:00)",
  "edit.cameraClockCorrectionSeconds": "Camera clock correction (seconds)",
  "edit.clockExample": "+300 if 5 minutes slow, -120 if 2 minutes fast",
  "edit.advancedSettings": "Advanced settings",
  "edit.maximumInterpolationGap": "Maximum interpolation gap",
  "edit.endpointTolerance": "Endpoint tolerance",
  "edit.match": "Match",
  "edit.clearMatches": "Clear matches",
  "edit.matchCounts": "Match counts",
  "edit.matchesByPhoto": "Matches by photo",
  "edit.applyLocationsToSelectedPhotos": "Apply locations to selected photos",
  "edit.resumeRemainingItems": "Resume remaining items",
  "edit.discardImport": "Discard import",
  "edit.routeImportPreview": "Route import preview",
  "edit.forGpxAndGeojsonRoutes": "For GPX and GeoJSON routes",
  "edit.editRoute": "Edit route",
  "edit.name": "Name",
  "edit.lineType": "Line type",
  "edit.showByDefault": "Show by default",
  "edit.routeOverview": "Route overview",
  "edit.overview": "Overview",
  "edit.sourceFile": "Source file",
  "edit.segments": "Segments",
  "edit.points": "Points",
  "edit.timeRange": "Time range",
  "edit.elevationRange": "Elevation range",
  "edit.nearbyPinsHaveTheSameName": "⚠️ Nearby pins have the same name",
  "edit.duplicateWarning": "These pins are already nearby. You can still save this pin.",
  "edit.saveAnyway": "Save anyway",
  "edit.startupDiagnostics": "Startup diagnostics",
  "edit.startupMeasurements": "Startup measurements",
  "edit.measuringStartup": "Time to pin-add-ready: measuring",
  "edit.copyResults": "Copy results",
  "edit.running": "Running",
  "edit.success": "Success",
  "edit.couldNotCopy": "Could not copy",
  "edit.copied": "Copied",
  "edit.routeNameLimit": "Use up to 100 characters for the route name.",
  "edit.routeDescriptionLimit": "Use up to 400 characters for the description.",
  "edit.chooseAColorAgain": "Choose a color again.",
  "edit.chooseALineStyleAgain": "Choose a line style again.",
  "edit.preparingCsvImport": "Preparing CSV import...",
  "edit.importingCsv": "Importing CSV...",
  "edit.creatingReference": "Creating reference...",
  "edit.preparingGeojsonImport": "Preparing GeoJSON import...",
  "edit.importingGeojson": "Importing GeoJSON...",
  "edit.preparingGpxImport": "Preparing GPX import...",
  "edit.importingGpx": "Importing GPX...",
  "edit.couldNotOpenTheFilePicker": "Could not open the file picker. Try again.",
  "edit.couldNotImportTheGpxFile": "Could not import the GPX file.",
  "edit.couldNotImportTheGeojsonFile": "Could not import the GeoJSON file.",
  "edit.useUpTo5Tags": "Use up to 5 tags",
  "edit.empty": "Empty",
  "edit.clearTags": "Clear tags",
  "edit.clearStatus": "Clear status",
  "edit.presetsRequireEditing": "Input presets are available only in edit mode.",
  "edit.couldNotLoadPresets": "Could not load presets.",
  "edit.presetListRetry": "Could not load the list. Close and reopen it.",
  "edit.reorder": "Reorder",
  "edit.disablePreset": "Disable preset",
  "edit.enablePreset": "Enable preset",
  "edit.disable": "Disable",
  "edit.duplicatePreset": "Duplicate preset",
  "edit.deletePreset": "Delete preset",
  "edit.movePresetUp": "Move preset up",
  "edit.movePresetDown": "Move preset down",
  "edit.saving": "Saving...",
  "edit.newPreset": "New preset",
  "edit.youCanHaveUpTo100": "You can have up to 100 input presets.",
  "edit.enterAPresetName": "Enter a preset name.",
  "edit.presetNameLimit": "Use up to 60 characters for the preset name.",
  "edit.presetActionRequired": "Change at least one field from No change.",
  "edit.noPresetToEdit": "No preset to edit.",
  "edit.couldNotSaveThePreset": "Could not save the preset.",
  "edit.confirmDelete": "Delete",
  "edit.couldNotDeleteThePreset": "Could not delete the preset.",
  "edit.couldNotSaveTheEnabledState": "Could not save the enabled state.",
  "edit.couldNotSaveTheOrder": "Could not save the order.",
  "edit.savingSettingsPleaseWait": "Saving settings. Please wait.",
  "edit.moving": "Moving…",
  "edit.applyingBulkChanges": "Processing…",
  "edit.applyBulk": "Apply to selected",
  "edit.unplaceDraftWarning": "Apply or cancel your changes before unplacing pins.",
  "edit.enterTagsToAddOrRemove": "Enter tags to add or remove",
  "edit.selectionMissing": "Selected pins not found. Reload the page.",
  "edit.verifySaveAfterReload": "Could not verify the save. Copy your input and reload the page.",
  "edit.selectionChanged": "The selected pins changed. Copy your input and select them again.",
  "edit.bulkUpdateFailed": "Bulk update failed",
  "edit.duplicateOnePinAtATime": "Duplicate one pin at a time",
  "edit.copyOnePinAtATime": "Copy one pin at a time",
  "edit.sourcePinNotFound": "Source pin not found",
  "edit.openStorageFolder": "Open storage folder",
  "edit.couldNotLoadTheStorageFolder": "Could not load the storage folder",
  "edit.couldNotGetTheStorageFolder": "Could not get the storage folder. We will retry next time.",
  "edit.couldNotSaveRoute": "Could not save route",
  "edit.trackOrderFailed": "Could not save the GPX / GeoJSON route order. Reload and check the order before trying again.",
  "edit.unplacedRouteWarning": "Cannot add unplaced pins to a route.",
  "edit.finishPlacementFirst": "Finish placement before adding to a route",
  "edit.alreadyOnRoute": "This pin is already on the route",
  "edit.pinAddedToRoute": "Pin added to route",
  "edit.dropHereToAddToRoute": "Drop here to add to route",
  "edit.alreadyOnTargetRoute": "This pin is already on this route",
  "edit.onlyPlacedPinsCanBeAdded": "Only placed pins can be added to a route",
  "edit.waitForTheRouteToFinish": "Wait for the route to finish saving",
  "edit.routePlacementBusy": "Cannot add to a route during placement",
  "edit.routeShareDisabled": "Cannot add to a route in shared view",
  "edit.choosePinRoute": "Add to a route made from pins",
  "edit.urlSchemeRequired": "Enter a URL starting with HTTP or HTTPS",
  "edit.finishImportFirst": "Finish or discard the current import.",
  "edit.finishImportBeforeSettings": "Finish or discard the current import before opening settings.",
  "edit.finishImportBeforeData": "Finish or discard the current import before opening data.",
  "edit.couldNotSaveSettings": "Could not confirm whether the settings were saved",
  "edit.reloadRequired": "Reload required",
  "edit.audioConflict": "The pin may have changed. Reload and check the audio.",
  "edit.removeAudioFromThisPin": "Remove audio from this pin?",
  "edit.audioCleanupPending": "Audio removed from the pin. Drive cleanup is incomplete. Ask your administrator to check the file.",
  "edit.couldNotConfirmAudioRemoval": "Could not confirm audio removal",
  "edit.verifyAudioRemoval": "Check your connection, reload and check whether the audio remains.",
  "edit.deleteWithMedia": "Deleting this pin also moves its Drive photo and audio to the trash.",
  "edit.deleteWithPhoto": "Deleting this pin also moves its Drive photo to the trash.",
  "edit.deleteWithAudio": "Deleting this pin also moves its Drive audio to the trash.",
  "edit.thisPinWillBeDeleted": "This pin will be deleted.",
  "edit.selectShareRoutesAgain": "Select the routes to share again.",
  "edit.tooMuchSharedDataToDisplay": "Too much shared data to display. Share fewer items.",
  "edit.disableShareLink": "Disable share link",
  "edit.disableThisShareLink": "Disable this link? Viewers will lose access. You can enable it again if its scope is verified.",
  "edit.disableLink": "Disable",
  "edit.couldNotUpdateShareLink": "Could not confirm whether the link was updated",
  "edit.deleteShareLink": "Delete share link",
  "edit.deleteShareLinkWarning": "Permanently delete this share link? This cannot be undone.",
  "edit.couldNotDeleteShareLink": "Could not confirm whether the link was deleted",
  "edit.changeLocation": "Change location",
  "edit.checkTheRouteDetails": "Check the route details.",
  "edit.routeNotFoundReloadThePage": "Route not found. Reload the page.",
  "edit.updateBusy": "Another update is in progress. Try again shortly.",
  "edit.trackStorageMissing": "Track storage is missing. Contact the administrator.",
  "edit.trackStorageInvalid": "Track storage is inconsistent. Contact the administrator.",
  "edit.couldNotUpdateRouteDisplaySettings": "Could not update route display settings. Try again later.",
  "edit.displaySettingsMayHaveBeenSaved": "Display settings may have been saved. Reload to check.",
  "edit.couldNotUpdateRouteDisplaySettingsRetry": "Could not confirm the update. Check your connection and reload to verify before retrying.",
  "edit.cannotEditRoute": "Cannot edit route",
  "edit.finishImportingOrSavingAndTry": "Finish importing or saving and try again.",
  "edit.editRouteDisplaySettings": "Edit route display settings",
  "edit.deleteBusy": "Wait for the other operation to finish before deleting.",
  "edit.couldNotDeleteTrackInformationTry": "Could not delete track information. Try again later.",
  "edit.couldNotDeleteRouteSegmentsTry": "Could not delete route segments. Try again later.",
  "edit.shareCleanupFailed": "Track deleted, but share links could not be updated. Reload the page.",
  "edit.thisRouteWasAlreadyDeletedReload": "This route was already deleted. Reload the page.",
  "edit.routeRefreshFailed": "Route deleted, but the display could not be updated. Reload the page.",
  "edit.couldNotDeleteRouteTryAgain": "Could not delete route. Try again later.",
  "edit.cannotDeleteRoute": "Cannot delete route",
  "edit.routeMatchingBusy": "This route is being used to match photo times. Finish or discard matching and retry.",
  "edit.deleteRoute": "Delete route",
  "edit.thisDeletesTheSavedGeojsonGpx": "This deletes the saved GeoJSON / GPX route data.",
  "edit.confirmationInterrupted": "Another operation started during confirmation. Wait and retry.",
  "edit.routeDeletionFailed": "Route deletion failed",
  "edit.displayUpdateFailed": "Display update failed",
  "edit.routeDeleteNetworkError": "Could not confirm deletion. Reload and check the route before trying again.",
  "edit.editRouteVisibilitySettings": "Edit route visibility settings",
  "edit.renameRoute": "Rename route",
  "edit.enterANewRouteName": "Enter a new route name.",
  "edit.enterANameForTheNew": "Enter a name for the new route.",
  "edit.dropPlacedPins": "Drop placed pins to add them to the route",
  "edit.noPinsYetDropPlacedPins": "No pins yet. Drop placed pins here.",
  "edit.dragToReorder": "Drag to reorder",
  "edit.removeFromRoute": "Remove from route",
  "edit.queued": "Queued",
  "edit.routeSaving": "Saving",
  "edit.restoreChronologicalPinOrder": "Restore chronological pin order",
  "edit.chronological": "Chronological",
  "edit.undoLastRoutePinChange": "Undo last route pin change",
  "edit.routeEditAction": "Edit route",
  "edit.backToEditing": "Back to editing",
  "edit.importOrSaveBusy": "Wait for the import or save to finish.",
  "edit.finishBeforeViewing": "Finish or cancel the current import and close it before switching to view mode.",
  "edit.presetBusy": "Wait for the preset operation to finish.",
  "edit.waitForSavingToFinish": "Wait for saving to finish.",
  "edit.deleteSelectedPins": "Delete selected pins",
  "edit.loadingDrivePhotos": "Loading Drive photos...",
  "edit.checkingDrive": "Checking Drive...",
  "edit.removeSinglePhotoFirst": "Remove the single photo before selecting multiple photos.",
  "edit.applyingPreset": "Wait for the input preset to finish applying.",
  "edit.checkingDestination": "Wait for the folder check to finish.",
  "edit.waitForPhotoProcessingToFinish": "Wait for photo processing to finish.",
  "edit.closeCsvBeforePhotos": "Close CSV import before selecting multiple photos.",
  "edit.closeGeoPinsBeforePhotos": "Close GeoJSON pin import before selecting multiple photos.",
  "edit.closeGeoRoutesBeforePhotos": "Close GeoJSON route import before selecting multiple photos.",
  "edit.checkingPhotos": "Checking photos",
  "edit.canceling": "Canceling",
  "edit.preparationComplete": "Preparation complete",
  "edit.convertingHeic": "Converting HEIC",
  "edit.readingLocation": "Reading location",
  "edit.preparingPreview": "Preparing preview",
  "edit.chooseAudioUpTo200Mb": "Choose audio up to 200 MB.",
  "edit.chooseM4AMp3OrWav": "Choose M4A, MP3 or WAV.",
  "edit.cannotUseAnEmptyAudioFile": "Cannot use an empty audio file.",
  "edit.audioImportCanceled": "Audio import canceled.",
  "edit.reselectDriveAudio": "Could not verify Drive audio. Select it again.",
  "edit.thisBrowserCannotLoadDriveAudio": "This browser cannot load Drive audio.",
  "edit.retryEditedAudio": "Could not verify edited audio. Try again.",
  "edit.couldNotStartAudioImport": "Could not start audio import.",
  "edit.audio": "Audio",
  "edit.checkingDriveAudio": "Checking Drive audio…",
  "edit.chooseOneAudioFile": "Choose one audio file.",
  "edit.noAudioAwaitingImport": "No audio awaiting import.",
  "edit.loadLargeAudioFile": "Load large audio file",
  "edit.largeAudioWarning": "Audio over 50 MB may take time to process. Continue?",
  "edit.continue": "Continue",
  "edit.editLongRecording": "Edit long recording",
  "edit.longAudioWarning": "Audio longer than 5 minutes may take time to process. Continue?",
  "edit.confirmAudioReplacement": "Confirm audio replacement",
  "edit.confirmAddingAudio": "Confirm adding audio",
  "edit.reviewAudioPin": "Review audio pin",
  "edit.saveOnlyAudioToThisPin": "Save only audio to this pin. Details and location will stay the same.",
  "edit.audioLocationHelp": "Review the details, then choose a map location or leave unplaced.",
  "edit.audioSavedCleanupPending": "Audio saved. Drive cleanup is incomplete. Ask your administrator to check the files.",
  "edit.driveAudioRetry": "Could not load Drive audio. Try again.",
  "edit.couldNotCheckDriveAudioInbox": "Could not check Drive audio inbox. Try again.",
  "edit.photoPreparationFailed": "Photo preparation failed.",
  "edit.couldNotPreparePhoto": "Could not prepare photo",
  "edit.chooseOnePhotoToAdd": "Choose one photo to add.",
  "edit.thisPinAlreadyHasAPhoto": "This pin already has a photo.",
  "edit.missingPhotoTarget": "Target pin not found. Reload the page.",
  "edit.folderCheckFailed": "Could not verify the folder. Open it again.",
  "edit.choose1To20Photos": "Choose 1 to 20 photos.",
  "edit.couldNotVerifyTheDriveFolder": "Could not verify the Drive folder. Open it again.",
  "edit.chooseAStorageFolder": "Choose a storage folder.",
  "edit.chooseUpTo20Photos": "Choose up to 20 photos.",
  "edit.checkPhotoDefaults": "Check the default tags and other values.",
  "edit.couldNotStartPhotoImport": "Could not start photo import.",
  "edit.couldNotVerifyPhotoDefaults": "Could not verify photo defaults.",
  "edit.couldNotStartAddingAPhoto": "Could not start adding a photo.",
  "edit.choosePreset": "Choose preset",
  "edit.loadingPresets": "Loading presets...",
  "edit.noActivePresets": "No active presets. Create one in preset management.",
  "edit.presetLoadRetry": "Could not load presets. Reload and retry.",
  "edit.presetApplyFailed": "Could not apply preset. Check your input.",
  "edit.preparingImport": "Preparing import.",
  "edit.addBusy": "Wait for saving or importing to finish before adding items.",
  "edit.importBusy": "Wait for the current operation to finish before importing.",
  "edit.finishImportBeforeAdd": "Finish or discard the current import before adding a pin.",
  "edit.selectedPhoto": "Selected photo",
  "edit.usePhotoGps": "Save with the location from the photo.",
  "edit.mapPlacementHelp": "Select Save, adjust the location on the map and select Place to confirm.",
  "edit.unplacedHelp": "Save as an unplaced pin without a location.",
  "edit.copiedUrl": "Copied!",
  "edit.copyFailed": "Copy failed",
  "edit.none": "None",
  "edit.deletedRoute": "Deleted route",
  "edit.working": "Working...",
  "edit.enabled": "Enabled",
  "edit.disabledSharingStopped": "Disabled (sharing stopped)",
  "edit.disableSharing": "Disable",
  "edit.enableSharing": "Enable",
  "edit.invalidShareUrl": "Cannot verify the share URL. Ask the administrator to check settings.",
  "edit.couldNotLoadShareLinks": "Could not load share links",
  "edit.couldNotPrepareDriveMediaStorage": "Could not prepare Drive media storage.",
  "edit.discardYourInput": "Discard your input?",
  "edit.unsavedInputCannotBeRestored": "Unsaved input cannot be restored.",
  "edit.discard": "Discard",
  "edit.reopenEditor": "Copy your input and reopen the edit page.",
  "edit.concurrentUpdate": "Updated elsewhere. Copy your input and reload to check changes.",
  "edit.previousSaveUncertain": "This pin may have been deleted. Copy your input and reload to check.",
  "edit.positionSaveRetry": "Check your connection and the save result. Retry if the location has not changed.",
  "edit.draftSaveRetry": "Your input is still here. Check your connection and the save result. Retry if it was not saved.",
  "edit.savingPinPleaseWait": "Saving pin. Please wait.",
  "edit.titleIsRequired": "Title is required",
  "edit.savingPin": "Saving…",
  "edit.updateFailed": "Update failed",
  "edit.couldNotUpdatePin": "Could not update pin",
  "edit.pinSaved": "Saved",
  "edit.photoNameSyncIncomplete": "The pin was saved. We couldn’t confirm the photo file name change. You don’t need to save the pin again.",
  "edit.deleting": "Deleting…",
  "edit.cleaningUpPhotosAndAudio": "Cleaning up photos and audio…",
  "edit.cleaningUp": "Cleaning up…",
  "edit.cleanupStopped": "Cleanup stopped",
  "edit.checkYourPhotoAndAudioFolders": "\nCheck your photo and audio folders, then resume in Settings.",
  "edit.aPinWithTheSameId": "\nA pin with the same ID still exists. Its files and details were left unchanged. Reload and check the pin and its attachments before deleting it.",
  "edit.cleanupPending": "Cleanup pending",
  "edit.cleanupComplete": "Cleanup complete",
  "edit.noPinsNeedCleanup": "No pins need cleanup",
  "edit.resumeCleanup": "Resume cleanup",
  "edit.couldNotConfirmCleanup": "Could not confirm cleanup",
  "edit.noNeedToDeletePinsAgain": "No need to delete pins again. Resume cleanup in Settings. If the issue persists, ask the administrator to check the app version and save records.",
  "edit.resumeCleanupOfDeletedPins": "Resume cleanup of deleted pins?",
  "edit.cleanupWarning": "Review pending records and move unused managed photos and audio to the trash. Originals and existing pins will be kept.",
  "edit.resume": "Resume",
  "edit.previousPhotosKept": "Previous photos kept",
  "edit.photoOrAudioCleanupIsIncomplete": "Photo or audio cleanup is incomplete. Resume it in Settings.",
  "edit.cleanupPendingForDeletedPins": "Cleanup pending for deleted pins",
  "edit.cleanupRecovery": "Reload and check the current pins and photos. Resume cleanup of deleted pins in Settings.",
  "edit.someDeletionsFailed": "Some deletions failed",
  "edit.bulkDeletionFailed": "Bulk deletion failed",
  "edit.couldNotDeletePin": "Could not delete pin",
  "edit.pinNotFoundReloadThePage": "Pin not found. Reload the page.",
  "edit.couldNotSaveLocation": "Could not save location",
  "edit.unplacePins": "Unplace pins?",
  "edit.reselectPins": "The selected pins changed. Select them again.",
  "edit.someChangesFailed": "Some changes failed",
  "edit.untitledCopy": "Untitled (copy)",
  "edit.couldNotDuplicatePin": "Could not confirm whether the pin was duplicated",
  "edit.duplicatePinsInEditModeOnly": "Duplicate pins in edit mode only",
  "edit.duplicationFailed": "Duplication failed",
  "edit.pasteLocation": "Click the map where you want to paste",
  "edit.duplicateLocation": "Choose a location on the map for the duplicate",
  "edit.couldNotChangePin": "Could not change pin",
  "edit.couldNotMovePin": "Could not move pin",
  "edit.placementMarker": "Placing pin: {title}",
  "edit.dragToMoveWithPlaceFocused": "Drag to move. With Place focused, use the arrow keys to move, Enter to place and Esc to go back.",
  "edit.startTheAudioImportAgain": "Start the audio import again.",
  "edit.checkPreviousPhotoSave": "Check previous photo save",
  "edit.previousDetailsWarning": "Retry with the previous details and location. If already saved, that pin will appear. Your latest changes will be ignored. Continue?",
  "edit.continueWithPreviousDetails": "Continue with previous details",
  "edit.saveFailed": "Save failed",
  "edit.previousSaveConfirmed": "Previous save confirmed",
  "edit.previousSaveDisplayed": "Showing the saved pin. Changes made on retry were not applied.",
  "edit.waitForHeicConversionToFinish": "Wait for HEIC conversion to finish.",
  "edit.heicSaveBlocked": "HEIC conversion failed. Select the photo again before saving.",
  "edit.photoIsNotReady": "Photo is not ready.",
  "edit.audioNoGps": "Audio has no location. Choose a location on the map or save unplaced.",
  "edit.checkTheAudioPinDetails": "Check the audio pin details.",
  "edit.waitForTheImportToFinish": "Wait for the import to finish before saving.",
  "edit.reselectPhotoLocation": "Photo location unavailable. Choose a location again.",
  "edit.couldNotPlacePin": "Could not place pin",
  "edit.clearSearchAndFiltersBeforeReordering": "Clear search and filters before reordering pins.",
  "edit.chooseManualOrderToReorderPins": "Choose Manual order to reorder pins.",
  "edit.thisBrowserCannotConvertHeic": "This browser cannot convert HEIC.",
  "edit.heicJpegFailed": "Could not create a JPEG from HEIC.",
  "edit.couldNotReadCaptureTime": "Could not read capture time",
  "edit.exifReadFailed": "Could not read capture time from EXIF.",
  "edit.convertingHeicPhoto": "Converting HEIC photo",
  "edit.heicConversionFailedChooseAnotherPhoto": "HEIC conversion failed. Choose another photo.",
  "edit.locationReadFromPhoto": "Location read from photo.",
  "edit.noGpsDataChooseALocation": "No GPS data. Choose a location when saving.",
  "edit.unsupportedGpsFormat": "Location metadata is unsupported for this photo format.",
  "edit.invalidGps": "Invalid GPS data. Cannot use this photo’s location.",
  "edit.couldNotReadPhotoLocation": "Could not read photo location.",
  "edit.savingUpload": "Saving…",
  "edit.captureTimeUnavailable": "Capture time unavailable",
  "edit.exifNewPhotoOnly": "EXIF is only available for a photo selected while adding a pin.",
  "edit.readyTime": "Time to pin-add-ready: {time} ms",
  "edit.colorSummary": "Color: {color}",
  "edit.iconSummary": "Icon: {icon}",
  "edit.tagSummary": "Tags: {tags}",
  "edit.tagSeparator": ", ",
  "edit.presetCount": "{count} / 100",
  "edit.confirmPresetDelete": "Delete preset “{name}”? Existing pins stay intact. This cannot be undone.",
  "edit.reopenManager": "{message}\nClose and reopen preset management.",
  "edit.placedSelection": "Selected placed pins: {count}.",
  "edit.bulkCount": "Pins to change: {count}",
  "edit.bulkUpdated": "Pins updated: {count}",
  "edit.checkInput": "Check your input.\n{messages}",
  "edit.pinCopied": "Copied {title}. Press Ctrl+V to paste.",
  "edit.addToGroup": "Adding to “{name}” · Select pins on the map",
  "edit.addedCount": "Added: {count}",
  "edit.renameOnUpdate": "Updating renames managed photos to match the title. Original Drive photos stay unchanged.",
  "edit.keepOnUpdate": "Photo names and original Drive photos stay unchanged.",
  "edit.renameOnSave": "Saving renames managed photos to match the title. Original Drive photos stay unchanged.",
  "edit.keepOnSave": "Saving keeps photo names. Original Drive photos stay unchanged.",
  "edit.couldNotSaveSettingsDetails": "Note your changes. Reload the page and check Settings before saving again.",
  "edit.couldNotCreateShareLinkDetails": "Could not confirm whether the link was created. Reopen Share and check the list before creating another link.",
  "edit.couldNotUpdateShareLinkDetails": "Reopen Share and check whether the link is enabled before changing it again.",
  "edit.couldNotDeleteShareLinkDetails": "Reopen Share and check whether the link is still listed before deleting it again.",
  "edit.routeSaveUnconfirmed": "Could not confirm whether the route was saved",
  "edit.routeSaveRecovery": "The changes were undone on this screen. Reload the page and check the route before trying again.",
  "edit.routeDeleteUnconfirmed": "Could not confirm whether the route was deleted",
  "edit.routeDeleteRecovery": "Reload the page and check whether the route is still listed before deleting it again.",
  "edit.couldNotLoadShareLinksDetails": "Check your connection and reopen Share to reload the list.",
  "edit.targetPin": "Target pin: {title}",
  "edit.deleteTrack": "Delete “{name}”?\n",
  "edit.deleteGroup": "Delete route “{name}”? The pins will be kept. This cannot be undone.",
  "edit.bulkDeleteConfirm": "Delete {count} pins? Unused managed Drive photos and audio will move to the trash.",
  "edit.openFolder": "Open {name}",
  "edit.presetApplied": "Applied {name}",
  "edit.locationCount": "Locations: {count}",
  "edit.visibleRoutes": "Routes shown: {routes}",
  "edit.restoredRoutes": "Routes shown if re-enabled: {routes}",
  "edit.removeUrl": "Remove URL",
  "edit.qrAlt": "QR code for the shared view URL",
  "edit.copy": "Copy",
  "edit.changePhotoNameSyncInSettings": "Change photo name sync in Settings.",
  "edit.noSubfoldersHere": "No subfolders here.",
  "edit.couldNotLoadFolders": "Could not load folders.",
  "edit.qrFallback": "Could not generate QR code. Copy the URL to share.",
  "edit.noTagsYet": "No tags yet.",
  "edit.noRoutesAvailable": "No routes available",
  "edit.loadingShareLinks": "Loading share links...",
  "edit.noShareLinksYet": "No share links yet.",
  "edit.shareScopeUnverified": "You cannot open this link because its sharing settings could not be verified. Check the original settings and create a new link.",
  "edit.shareRecordsInvalid": "Could not verify share records. Contact the administrator.",
  "edit.deletedPinCleanup": "Deleted pin cleanup",
  "edit.cleanupSettingsHelp": "Resume photo and audio cleanup. Existing pins will be kept.",
  "edit.viewOnMap": "View on map",
  "edit.cleanupCount": "Completed: {done}, pending: {pending}, skipped: {skipped}.",
  "edit.retainedPhotos": "Previous photos kept in Drive because the photo changed for the same pin ID: {count}.",
  "edit.remainingCleanup": "Photos or audio awaiting cleanup: {count}. Retry cleanup only? You can also resume later in Settings.",
  "edit.failedDeletes": "Failed to delete {count} of {total}. Photos may have changed. Reload and check the current pins.",
  "edit.couldNotDuplicatePinDetails": "Reload the page and check for a copy before duplicating the pin again.",
  "edit.clearPositions": "Locations to clear: {count}. Pin details will be kept.",
  "edit.failedUpdates": "Could not verify {count} of {total} changes. Reload to check.",
  "edit.unplacedCount": "Pins unplaced: {count}",
  "edit.duplicateHereNotice": "Duplicated {title} here",
  "edit.duplicateMap": "Duplicated {title} on the map",
  "edit.pasteMap": "Pasted {title} on the map",
  "edit.pasteUnplaced": "Pasted {title} as an unplaced pin",
  "edit.createUnplaced": "Created {title} as an unplaced pin",
  "edit.approxDistance": "Distance: about {distance} m",
  "edit.unconfirmedUpdate": "Could not confirm the update. Another edit may have changed this pin. Copy your input and reload to check.",
  "edit.unconfirmedCreation": "Could not confirm the save. The previous pin may have been deleted. Copy your input and reload. If the save history is unavailable, ask the administrator to restore it.",
  "edit.rootFolder": "Root folder",
  "edit.undo": "Undo",
  "edit.shareRouteEntry": "{name} ({type})",
  "edit.shareRouteSeparator": ", ",
  "edit.shareLinkSummary": "{date} · {mode} · {status}",
  "edit.audio.redo": "Redo",
  "edit.audio.reset": "Reset edits",
  "edit.audio.closeTrim": "Close trim controls",
  "edit.audio.startHere": "Start here",
  "edit.audio.endHere": "End here",
  "edit.audio.mono": "mono",
  "edit.audio.stereo": "stereo",
  "edit.audio.unavailable": "N/A",
  "shared.sort": "Sort pins",
  "edit.audio.title": "Edit audio",
  "edit.audio.close": "Close audio editor",
  "edit.audio.editor": "Audio editor",
  "edit.audio.openHelp": "Open help",
  "edit.audio.choose": "Choose another audio file",
  "edit.audio.range": "Edit audio range",
  "edit.audio.fullWave": "Full waveform",
  "edit.audio.overview": "Full waveform. Click or drag to seek.",
  "edit.audio.playhead": "Playback position",
  "edit.audio.controls": "Playback controls",
  "edit.audio.rewind": "Return to the start",
  "edit.audio.playFull": "Play from current position",
  "edit.audio.position": "Current position",
  "edit.audio.total": "Total duration",
  "edit.audio.detailWave": "Detailed waveform",
  "edit.audio.detail": "Selection waveform",
  "edit.audio.move": "Move selection",
  "edit.audio.start": "Selection start",
  "edit.audio.end": "Selection end",
  "edit.audio.rangeHelp": "Drag the center to move the selection or the handles to change its range.",
  "edit.audio.timeHelp": "Click a number to type or drag left or right to adjust by 0.1 seconds. Hold Shift for one-second steps.",
  "edit.audio.rangeControls": "Clip controls",
  "edit.audio.duration": "Selection duration",
  "edit.audio.startTime": "Start time",
  "edit.audio.endTime": "End time",
  "edit.audio.actions": "Selection actions",
  "edit.audio.playSelection": "Play selection",
  "edit.audio.encode": "Create MP3 from selection",
  "edit.audio.cancel": "Cancel and close audio",
  "edit.audio.volume": "Volume",
  "edit.audio.auto": "Automatic volume adjustment",
  "edit.audio.target": "Target volume",
  "edit.audio.quieter": "Quieter",
  "edit.audio.low": "Low",
  "edit.audio.normal": "Normal",
  "edit.audio.louder": "Louder",
  "edit.audio.high": "High",
  "edit.audio.gain": "Fine-tune volume",
  "edit.audio.resetGain": "Reset adjustment",
  "edit.audio.result": "Generated MP3",
  "edit.audio.preview": "Preview generated MP3",
  "edit.audio.use": "Use this audio",
  "edit.audio.adjust": "Adjust selection",
  "edit.audio.help": "How to edit audio",
  "edit.audio.closeHelp": "Close help",
  "edit.audio.icons": "Icons",
  "edit.audio.folder": "Folder",
  "edit.audio.back": "Rewind",
  "edit.audio.toggle": "Play / Stop",
  "edit.audio.toggleHelp": "Play all audio or the selection. Press again to stop.",
  "edit.audio.startHelp": "Start time of the clip",
  "edit.audio.endHelp": "End time of the clip",
  "edit.audio.arrows": "Double arrow",
  "edit.audio.length": "Clip length",
  "edit.audio.check": "Check mark",
  "edit.audio.encodeHelp": "Convert the selection to MP3",
  "edit.audio.dismiss": "Close audio",
  "edit.audio.settings": "Adjust",
  "edit.audio.adjustHelp": "Change the range or settings",
  "edit.audio.waveHelp": "Using the waveform",
  "edit.audio.drag": "Drag the middle of the selection to move it.",
  "edit.audio.resize": "Drag either edge to change the start or end time.",
  "edit.audio.enterTime": "Type a time or drag it left or right.",
  "edit.audio.autoHelp": "AUTO balances the volume across recordings.",
  "edit.audio.levelHelp": "Choose Low, Normal or High, then fine-tune the volume with the slider.",
  "edit.audio.trim": "Trimming",
  "edit.audio.limits": "Select between 0.5 and 120 seconds.",
  "edit.audio.wait": "Longer recordings may take more time to convert to MP3.",
  "edit.audio.privacy": "Audio is processed in your browser only.",
  "edit.audio.warning": "Audio longer than 5 minutes or larger than 50 MB may take longer to process on phones.",
  "edit.audio.channels": "Only mono and stereo audio are supported.",
  "edit.audio.sliceFailed": "Could not trim the audio buffer.",
  "edit.audio.gainFailed": "Could not apply gain to the audio buffer.",
  "edit.audio.invalidSettings": "Volume settings must be an object.",
  "edit.audio.invalidEnabled": "enabled must be a boolean.",
  "edit.audio.invalidPreset": "preset must be small, medium or large.",
  "edit.audio.invalidGain": "manualGainDb must be a finite number.",
  "edit.audio.invalidFile": "Provide a File or Blob.",
  "edit.audio.tooLarge": "This file exceeds 200 MB.",
  "edit.audio.readFailed": "Could not read this file. Choose another recording.",
  "edit.audio.unsupported": "Choose an M4A, MP3 or WAV file.",
  "edit.audio.decodeFailed": "This browser could not read the recording. Try another file or browser.",
  "edit.audio.invalidAudio": "This browser could not read the recording.",
  "edit.audio.tooLong": "This recording exceeds 10 minutes.",
  "edit.audio.tooShort": "Choose a recording at least 0.5 seconds long.",
  "edit.audio.playFailed": "Could not play audio. Check your browser playback settings.",
  "edit.audio.convertChannels": "Convert the recording to mono or stereo, then choose it again.",
  "edit.audio.encodeFailed": "Could not create the MP3. Try again.",
  "edit.audio.resultInvalid": "Could not verify the generated audio.",
  "edit.audio.useFailed": "Could not use the generated audio. Try again.",
  "edit.audio.stopped": "Stopped",
  "edit.audio.playingFull": "Playing full audio",
  "edit.audio.playingSelection": "Playing selection",
  "edit.audio.paused": "Paused",
  "edit.audio.stopFull": "Stop full playback",
  "edit.audio.stopSelection": "Stop selection playback",
  "edit.audio.analyzing": "Analyzing volume",
  "edit.audio.encoding": "Creating MP3…",
  "edit.audio.mock": "{status} (demo)",
  "edit.audio.rangeValue": "Start {start}, end {end}",
  "edit.audio.startValue": "Start {start}",
  "edit.audio.endValue": "End {end}",
  "edit.audio.import.invalidFile": "Could not verify the audio file.",
  "edit.audio.import.unsupported": "Choose an M4A, MP3 or WAV file.",
  "edit.audio.import.empty": "Choose a nonempty audio file.",
  "edit.audio.import.driveInvalid": "Could not verify the audio response from Drive.",
  "edit.audio.import.invalidResult": "Could not verify the edited audio.",
  "edit.audio.import.unavailable": "Could not open the audio editor.",
  "edit.audio.import.cancelled": "Audio import cancelled.",
  "edit.audio.import.tooLarge": "Choose an audio file up to 200 MB.",
  "edit.audio.import.driveUnsupported": "This browser cannot load audio from Drive.",
  "edit.audio.import.location": "Choose a map position or leave the pin unplaced.",
  "edit.audio.import.target": "Could not verify the target pin.",
  "edit.audio.import.invalidDraft": "Could not verify the audio import.",
  "edit.audio.import.required": "Start an audio import first.",
  "edit.audio.import.fixedLocation": "The existing pin keeps its location.",
  "edit.audio.import.saveFailed": "Could not save the audio pin.",
  "edit.audio.import.cleanup": "Audio saved. Drive cleanup is incomplete. Ask your administrator to check the files.",
  "edit.audio.import.noRetry": "There is no audio import to retry.",
  "common.audio.region": "Audio",
  "common.audio.pin": "Pin audio",
  "common.audio.loading": "Preparing audio…",
  "common.audio.failed": "Could not play audio",
  "common.audio.expired": "Playback access expired. Copy any unsaved text first. Reload the map to play audio.",
  "common.audio.manual": "Press the play button",
  "shared.help": "Help",
  "shared.dark": "Switch to dark mode",
  "shared.search": "Search pins, tags or places",
  "shared.filters": "Filter and sort",
  "shared.newest": "Newest first",
  "shared.oldest": "Oldest first",
  "shared.sortTitle": "By title",
  "shared.colorFilter": "Filter by color",
  "shared.tagFilter": "Filter by tag",
  "shared.clear": "Clear filters",
  "shared.resetHint": "Restore the original route display",
  "shared.reset": "Reset routes",
  "shared.colors": "Pin colors",
  "shared.tags": "Filter tags",
  "shared.panel": "Pins and routes",
  "shared.tabs": "View",
  "shared.pins": "Pins",
  "shared.routes": "Routes",
  "shared.resize": "Adjust the height of the pin and route lists",
  "shared.expand": "Expand routes",
  "shared.routeHint": "Use a route button to switch between Road, Straight and Hidden.",
  "shared.collapseList": "Close list",
  "shared.intro": "How to explore this shared map",
  "shared.readOnly": "This map is read-only",
  "shared.permissions": "You cannot add, edit or delete pins.",
  "shared.openPin": "Select a pin on the map or in the list to view details.",
  "shared.play": "Open a pin with audio and select “Play audio” in the pin panel.",
  "shared.retry": "If prompted, use the play button on the player. If playback fails, select “Retry”.",
  "shared.searchHelp": "Search and filter",
  "shared.filterHelp": "Search for pins or places, filter by tag or color, or change the sort order.",
  "shared.routeHelp": "Use the display button on a route card to switch between Road, Straight and Hidden. Select “Reset routes” to restore the original view.",
  "shared.keyboard": "Keyboard shortcuts",
  "shared.shortcuts": "Use Tab or Shift+Tab to move between controls. Open a map pin with Enter or Space. Press Escape to close details or help.",
  "shared.note": "Note",
  "shared.scope": "Pins outside the shared routes may appear for context. The original tag and color filters and your current search and filters determine which pins appear.",
  "shared.moreMaps": "Adding more maps",
  "shared.providers": "You can add maps by customizing your own app. Check each provider’s terms and fees.",
  "shared.close": "Close",
  "shared.image": "Pin image",
  "shared.fullPhoto": "View full photo",
  "shared.default": "Default",
  "shared.photo": "Photo",
  "shared.food": "Food",
  "shared.hotel": "Lodging",
  "shared.nature": "Nature",
  "shared.shop": "Shop",
  "shared.transit": "Transit",
  "shared.loadingPhoto": "Loading photo…",
  "shared.light": "Switch to light mode",
  "shared.unnamed": "Unnamed route",
  "shared.event": "Event time",
  "shared.unset": "Not set",
  "shared.created": "Created",
  "shared.hidden": "Hidden",
  "shared.straight": "Straight",
  "shared.road": "Road",
  "shared.distance": "Distance",
  "shared.points": "Stops",
  "shared.method": "Mode",
  "shared.noTags": "No tags are available for this link.",
  "shared.noColors": "No colors are available for this link.",
  "shared.network": "Connection failed. Check your connection and try again.",
  "shared.mapLoadError": "Could not load the map. Reload the page.",
  "shared.tooLarge": "Too much data to display. Share fewer items.",
  "shared.revoked": "This shared link is no longer valid",
  "shared.loading": "Loading shared map…",
  "shared.missing": "Shared link not found",
  "shared.empty": "No pins have been shared.",
  "shared.fromPins": "From pins",
  "shared.members": "Pins on this route",
  "shared.visible": "Visible",
  "shared.hideRoute": "Hide route",
  "shared.showRoute": "Show route",
  "shared.collapse": "Collapse routes",
  "shared.noRoutes": "No routes have been shared.",
  "shared.routeError": "Could not display routes.",
  "shared.pinError": "Could not display pins.",
  "shared.noMatches": "No pins match your filters.",
  "shared.openList": "Open list",
  "shared.noPlace": "Place not found",
  "shared.searching": "Searching…",
  "shared.offline": "Connection error",
  "shared.pin": "Pin",
  "shared.viewPhoto": "View full photo of {title}",
  "shared.marker": "Pin: {title}",
  "shared.details": "Show details for {title}",
  "shared.filterTag": "Filter by tag: {tag}",
  "shared.findColor": "Search for {color}",
  "shared.filterColor": "Filter by color: {color}",
  "shared.openRoute": "Open details for {routeName}",
  "shared.closeRoute": "Close details for {routeName}",
  "shared.fit": "Show all of {routeName} on the map",
  "shared.mode": "Route display: {mode}",
  "shared.track": "Segments: {segments} · Points: {points} · {distance}",
  "shared.trackPoints": {
    "one": "Route with {count} point",
    "other": "Route with {count} points"
  },
  "shared.stops": {
    "one": "{count} stop",
    "other": "{count} stops"
  },
  "shared.summary": "Stops: {count} · {distance}",
  "shared.straightSummary": "Stops: {count} · {distance} (straight line)",
  "shared.place": "{name}, {address}",
  "shared.language": "Language",
  "common.map.region": "Map",
  "common.map.zoomIn": "Zoom in",
  "common.map.zoomOut": "Zoom out",
  "common.map.closePopup": "Close popup",
  "common.map.standard": "Standard map",
  "common.map.relief": "Shaded relief",
  "common.map.world": "World",
  "common.map.note": "Terrain in Japan, with global relief elsewhere. Details may blur at high zoom.",
  "common.map.cluster": "{count} pins. Zoom in to view.",
  "common.map.toggle": "Map ▾",
  "common.map.cycleLanguage": "Language: {current}. Switch to {next}",
  "common.map.cycle": "Background map: {current}. Switch to {next}",
  "common.map.cancel": "Background map: {current}. Cancel loading {name}",
  "common.map.unavailable": "No map displayed",
  "common.map.change": "Switch map",
  "common.map.background": "Background map",
  "common.map.retry": "Map failed to load\nRetry",
  "common.map.loading": "Loading {name}…",
  "common.map.failed": "Could not load {name}. Try again.",
  "common.map.kept": "Could not load {name}. Showing the previous map.",
  "common.map.untitled": "(Untitled)",
  "common.map.zoomPhoto": "Enlarge photo",
  "common.map.photoOf": "Photo of {title}",
  "common.map.loadingPhoto": "Loading photo…",
  "common.map.retryPhoto": "Reload photo",
  "common.map.info": "Details",
  "common.map.noDescription": "No description.",
  "common.map.more": "More actions",
  "common.map.closeInfo": "Close details",
  "common.map.back": "Back to photo",
  "common.map.photoError": "Could not display the photo",
  "common.map.withAudio": "Pin with audio",
  "common.map.noPhoto": "No photo",
  "import.preview.review": "Needs review",
  "import.preview.saving": "Saving",
  "import.preview.saved": "Saved",
  "import.preview.failed": "Failed",
  "import.preview.photo": "photo",
  "import.preview.loadingPresets": "Loading presets…",
  "import.preview.noPresets": "No presets are available.",
  "import.preview.presetFailure": "Could not load presets. Reload and try again.",
  "import.preview.presetApply": "Could not apply the preset. Check your entries.",
  "import.preview.preparing": "Preparing",
  "import.preview.ready": "Ready",
  "import.preview.running": "Processing",
  "import.preview.cancelling": "Canceling",
  "import.preview.cancelled": "Canceled",
  "import.preview.partial": "Some items failed",
  "import.preview.remove": "Remove this item.",
  "import.preview.edit": "Check your entries.",
  "import.preview.contact": "Contact your administrator.",
  "import.preview.unknown": "Could not confirm the save. Select Retry to check the save status.",
  "import.match.exact": "Location found: exact match",
  "import.match.interpolated": "Location found: interpolated along the route",
  "import.match.endpoint": "Location found: endpoint",
  "import.match.gps": "Using existing GPS data",
  "import.match.missing": "No capture time",
  "import.match.invalid": "Invalid capture time",
  "import.match.untimed": "No timestamps in this track",
  "import.match.outside": "Outside the track’s time range",
  "import.match.gap": "Time gap too large",
  "import.match.multiple": "Multiple matches",
  "import.match.check": "Check your entries",
  "import.match.noTime": {
    "one": "{count} track point has no timestamp.",
    "other": "{count} track points have no timestamps."
  },
  "import.match.largeGap": {
    "one": "{count} section has a large time gap.",
    "other": "{count} sections have large time gaps."
  },
  "import.match.duplicate": {
    "one": "{count} section has consecutive points with the same timestamp.",
    "other": "{count} sections have consecutive points with the same timestamp."
  },
  "import.match.reversed": {
    "one": "Time runs backward in {count} section.",
    "other": "Time runs backward in {count} sections."
  },
  "import.match.overlap": {
    "one": "{count} pair of track sections overlaps in time.",
    "other": "{count} pairs of track sections overlap in time."
  },
  "import.match.unknownTime": "Time unknown",
  "import.match.count.total": "Photos",
  "import.match.count.matched": "With locations",
  "import.match.count.exact": "Exact",
  "import.match.count.interpolated": "Interpolated",
  "import.match.count.endpoint": "Endpoints",
  "import.match.count.gps": "Existing GPS",
  "import.match.count.invalid": "Invalid capture time",
  "import.match.count.outside": "Outside track",
  "import.match.count.gap": "Large gaps",
  "import.match.count.ambiguous": "Ambiguous",
  "import.match.count.bad": "Invalid input",
  "import.match.excluded": "Routes with unconfirmed updates were excluded. Reload your routes.",
  "import.match.untitled": "Untitled",
  "import.match.empty": "No saved routes with timestamps. Import a GPX route first.",
  "import.match.busy": "Matching…",
  "import.match.stale": "Settings changed. Run the match again.",
  "import.match.success": "Applied locations from the saved route to the selected photos.",
  "import.match.choose": "Review the matches and select photos to update.",
  "import.match.settings": "Check your saved route and time matching settings.",
  "import.match.instructions": "Click Match to check locations before applying them.",
  "import.match.noRoutes": "No saved routes with timestamps",
  "import.preview.apply": "Apply locations to selected photos",
  "import.preview.unplaced": "No location",
  "import.preview.item": "Import item",
  "import.preview.image": "Import preview",
  "import.preview.waiting": "Waiting for the current item to finish.",
  "import.preview.retry": "Only failed items can be retried.",
  "import.preview.noRetry": "Some items cannot be retried.",
  "import.preview.cancelledNote": "Import canceled",
  "import.preview.resume": "You can resume the remaining items.",
  "import.preview.start": "Start import",
  "import.preview.close": "Close",
  "import.preview.discard": "Discard import",
  "import.preview.discardClose": "Discard and close",
  "import.preview.pin": "pin",
  "import.preview.title": "Review import",
  "import.preview.captured": "Capture time",
  "import.preview.invalid": "Check the import details.",
  "import.preview.operationFailed": "Import failed.",
  "import.preview.wait": "Wait for the import to finish.",
  "import.preview.mismatch": "The displayed items do not match the import.",
  "import.preview.empty": "No items to import.",
  "import.preview.state": "Start an import only when preparing or ready.",
  "import.preview.busy": "Finish this import before opening another.",
  "import.preview.otherBusy": "Another import is in progress.",
  "import.preview.csv": "Review CSV import",
  "import.preview.event": "Event time",
  "import.preview.geo": "Review GeoJSON import",
  "import.drive.access": "Check your permission to import photos from Drive.",
  "import.drive.root": "No Drive source folder is configured.",
  "import.drive.folder": "Check the Drive folder.",
  "import.drive.open": "Could not open the Drive folder.",
  "import.drive.list": "Could not list photos. Reopen the Drive folder.",
  "import.drive.outside": "This folder is outside the import source.",
  "import.drive.overflow": "Too many files are waiting. Reduce the files directly in this folder and reopen it.",
  "import.drive.photo": "Check the Drive photo.",
  "import.drive.openPhoto": "Could not open the Drive photo.",
  "import.drive.outsidePhoto": "This photo is outside the import source.",
  "import.drive.format": "Unsupported photo format.",
  "import.drive.size": "Each photo must be 15 MB or smaller.",
  "import.drive.read": "Could not read the Drive photo. Select it again.",
  "import.drive.convert": "This browser cannot convert Drive photos to files.",
  "import.drive.required": "Select at least one photo from Drive.",
  "import.drive.limit": "Select up to 20 photos from Drive.",
  "import.drive.duplicate": "You selected the same Drive photo twice.",
  "import.drive.total": "Keep the selected photos within 100 MB in total.",
  "import.drive.selection": "Check the selected Drive photos.",
  "import.drive.loading": "Loading photos from Drive.",
  "import.drive.cancelled": "Canceled loading photos from Drive.",
  "import.drive.start": "Could not start loading Drive photos.",
  "import.drive.response": "Could not verify the Drive contents. Reopen the folder.",
  "import.drive.destination": "Could not verify the destination folder. Reopen it.",
  "import.drive.storageMissing": "Set IMAGE_DRIVE_URL in the config sheet to the Drive folder for photos and audio.",
  "import.drive.storageDuplicates": "Duplicate folders or guide files were found in Drive. Keep one of each, then try again.",
  "import.drive.storageConflict": "A name needed for a folder or guide file is already in use in Drive. Check the names and try again.",
  "import.drive.storageParent": "Check that the folders and guide files are in the correct locations in Drive.",
  "import.drive.storageCreate": "Could not prepare Drive storage. Check your permission to create files and folders.",
  "import.drive.imported": "Imported",
  "import.drive.emptyNew": "No new supported photos in this folder.",
  "import.drive.empty": "No supported photos in this folder.",
  "import.drive.select": "Select photos",
  "import.drive.minimum": "Select at least one photo.",
  "import.drive.busy": "Loading Drive photos…",
  "import.drive.checking": "Checking Drive…",
  "import.drive.cleared": "Cleared all selections.",
  "import.drive.handoff": "Could not open the selected Drive photos for review. Select them again.",
  "import.photo.unsupported": "Unsupported file format.",
  "import.photo.convert": "Could not convert the HEIC/HEIF image to JPEG.",
  "import.photo.prepare": "Could not prepare the photo.",
  "import.photo.preview": "Could not generate a preview.",
  "import.photo.file": "Invalid file reference.",
  "import.field.title": "Enter a title.",
  "import.field.titleLimit": "Use up to 80 characters for the title.",
  "import.field.descriptionLimit": "Use up to 400 characters for the description.",
  "import.field.coordinates": "Enter valid latitude and longitude values.",
  "import.field.tagLimit": "Use up to 5 tags.",
  "import.field.url": "Enter a URL starting with http:// or https://.",
  "import.field.chooseColor": "Choose a color again.",
  "import.field.chooseIcon": "Choose an icon again.",
  "import.field.chooseStatus": "Choose a status again.",
  "import.field.date": "Enter a valid date and time.",
  "import.field.item": "item",
  "import.photo.missing": "No photo to upload.",
  "import.photo.remove": "Could not prepare the photo. Remove this item.",
  "import.photo.invalid": "This item has import errors. Remove it.",
  "import.history.help": "Could not verify the save history. Copy your entries, stop and contact your administrator. Restore any lost history. Only if this spreadsheet never had a save history, make a backup and run Settings → Initial setup.",
  "import.save.id": "Missing import item ID.",
  "import.save.unavailable": "Photo saving is unavailable.",
  "import.save.retry": "Could not save the photo. Try again.",
  "import.save.busy": "Saving…",
  "import.save.managed": "Could not save the managed photo. Try again.",
  "import.save.select": "Could not verify the selected Drive photo. Select it again.",
  "import.save.previous": "Could not verify an earlier Drive import. Reload the page.",
  "import.save.display": "Cannot display this Drive photo. Choose another photo.",
  "import.save.verify": "Could not verify the selected Drive photo. Try again.",
  "import.save.sharing": "Cannot enable link sharing. Check inherited folder sharing, your permission to change file sharing and organization restrictions.",
  "import.save.checkSharing": "Could not verify link sharing for the managed photo. Try again.",
  "import.save.copy": "Could not create a managed copy. Check your permission to create files in the destination folder.",
  "import.save.finalize": "Could not finalize the managed copy. Try again.",
  "import.save.linked": "This Drive photo is already linked to another pin.",
  "import.save.createFolder": "Could not create the original folder. Check your Drive permissions.",
  "import.save.folders": "Multiple folders named original were found. Keep only one and try again.",
  "import.save.move": "The pin was saved, but the original photo could not be moved to original/photos. Check your Drive permissions and retry this item.",
  "import.save.moveUnknown": "The pin was saved, but the move to original/photos could not be verified. Check Drive and retry this item.",
  "import.save.afterMove": "The original photo was filed, but the pin could not be saved. Try again.",
  "import.save.pinRetry": "Could not add the pin. Try again.",
  "import.save.target": "Pin not found. Reload the page.",
  "import.save.attached": "This pin already has a photo.",
  "import.save.changed": "The pin was updated elsewhere. Reload the page and try again.",
  "import.save.displayCopy": "Could not create a display copy. Check your Drive permissions.",
  "import.save.attachMove": "The photo was attached to the pin, but the move to original/photos could not be confirmed. Check Drive and retry this item.",
  "import.save.attach": "The photo is ready but could not be attached to the pin. Try again.",
  "import.save.photo": "Could not save the photo.",
  "import.save.photoConflict": "The details differ from the previous import. Resubmit only with the same photo, title and other entries. You can edit the title after saving. If you are unsure of the original details, stop here.",
  "import.save.photoRecovery": "We could not verify that this matches the previous import. Stop retrying and ask the installer to check the save history, pin and photo.",
  "import.save.pinUnavailable": "Pin saving is unavailable.",
  "import.save.retryPin": "Could not save the pin. Try again.",
  "import.save.pin": "Could not save the pin.",
  "import.photo.init": "Could not start the photo import.",
  "import.photo.busy": "Another photo import is in progress.",
  "import.photo.single": "Select exactly one photo to add.",
  "import.photo.destination": "Select a destination folder.",
  "import.photo.prepareAgain": "Could not prepare the photo. Select it again.",
  "import.photo.match": "Could not start time matching.",
  "import.photo.review": "Review photos",
  "import.photo.attach": "Add a photo to an existing pin",
  "import.photo.device": "Device",
  "import.match.options": "Check the time matching settings.",
  "import.match.photos": "Check the photos to match.",
  "import.match.reload": "Reload the selected track.",
  "import.match.time": "Check the capture time.",
  "import.match.required": "Select a track with timestamps.",
  "import.match.coordinates": "Cannot apply locations. Check the photo coordinates.",
  "import.match.locked": "Wait for the photos to finish saving.",
  "import.match.selection": "Select photos to update.",
  "import.match.result": "Could not verify the results. Run the match again.",
  "import.match.failure": "Could not match photos by time.",
  "import.csv.empty": "The CSV file is empty.",
  "import.csv.characters": "The CSV contains invalid characters.",
  "import.csv.afterQuote": "Invalid character after a closing quote.",
  "import.csv.quote": "Unexpected quote.",
  "import.csv.openQuote": "Missing closing quote.",
  "import.csv.colorCode": "Color code",
  "import.csv.colorId": "Color ID",
  "import.csv.colorName": "Color name",
  "import.csv.iconId": "Icon ID",
  "import.csv.iconName": "Icon name",
  "import.csv.header": "Missing CSV header.",
  "import.csv.rows": "CSV rows must be an array.",
  "import.csv.rowArray": "Each CSV row must be an array.",
  "import.field.list": "Check the list values.",
  "import.field.tags": "Check the tags.",
  "import.field.links": "Check the reference URLs.",
  "import.field.event": "Check the event time.",
  "import.field.location": "Check the latitude and longitude.",
  "import.field.color": "Check the color.",
  "import.field.icon": "Check the icon.",
  "import.field.status": "Check the status.",
  "import.field.schema": "Check schemaVersion.",
  "import.field.input": "Check the input values.",
  "import.geo.object": "The top level must be a GeoJSON object.",
  "import.geo.collection": "Use a GeoJSON FeatureCollection.",
  "import.geo.schema": "Unsupported Drop the Pin! GeoJSON format.",
  "import.geo.crs": "Unsupported GeoJSON coordinate reference system.",
  "import.geo.array": "GeoJSON features must be an array.",
  "import.geo.required": "Include at least one GeoJSON feature.",
  "import.geo.empty": "The GeoJSON file is empty.",
  "import.geo.characters": "The GeoJSON contains invalid characters.",
  "import.geo.syntax": "Check the JSON syntax.",
  "import.geo.geometry": "Specify geometry.",
  "import.geo.coordinates": "Check the point coordinates.",
  "import.geo.point": "Specify a Point or leave the geometry unplaced.",
  "import.geo.featureFormat": "Check the feature format.",
  "import.geo.type": "Set type to Feature.",
  "import.geo.properties": "Specify properties.",
  "import.geo.values": "Check the properties.",
  "import.geo.exportCoordinates": "Check the coordinates of the pins to export.",
  "import.csv.file": "Select a CSV file.",
  "import.csv.size": "Select a CSV file of 2 MB or less.",
  "import.csv.limit": "Use up to 20 CSV data rows.",
  "import.csv.headers": "Check the CSV headers.",
  "import.csv.required": "Include at least one CSV data row.",
  "import.csv.read": "Could not read the CSV file.",
  "import.csv.invalid": "Check the CSV contents.",
  "import.csv.edit": "CSV is available only in edit mode.",
  "import.csv.busy": "Wait for the import to finish before exporting CSV.",
  "import.csv.wait": "Wait for the CSV import to finish.",
  "import.csv.zero": "Exported 0 pins to CSV.",
  "import.csv.exportError": "Could not export CSV.",
  "import.csv.referenceBusy": "Wait for the import to finish before exporting the reference CSV.",
  "import.csv.reference": "Exported the color and icon reference CSV.",
  "import.csv.referenceError": "Could not export the reference CSV.",
  "import.csv.otherBusy": "Another import is in progress. Finish or close it and try again.",
  "import.csv.close": "Close the CSV import before selecting another file.",
  "import.csv.noPins": "No pins to import",
  "import.geo.file": "Select a GeoJSON or JSON file.",
  "import.geo.size": "Select a GeoJSON file of 2 MB or less.",
  "import.geo.limit": "Use up to 20 GeoJSON features.",
  "import.geo.version": "Unsupported GeoJSON format or schema version.",
  "import.geo.read": "Could not read the GeoJSON file.",
  "import.geo.invalid": "Check the GeoJSON contents.",
  "import.geo.edit": "GeoJSON is available only in edit mode.",
  "import.geo.busy": "Wait for the import to finish before exporting GeoJSON.",
  "import.geo.wait": "Wait for the GeoJSON import to finish.",
  "import.geo.zero": "Exported 0 pins to GeoJSON.",
  "import.geo.exportError": "Could not export GeoJSON.",
  "import.geo.close": "Close the GeoJSON import before selecting another file.",
  "import.track.filename": "Check the file name.",
  "import.track.metadata": "Check the track details.",
  "import.track.coordinates": "Check the track coordinates.",
  "import.track.elevation": "Check the track elevation.",
  "import.track.times": "Match the timestamp array structure to the coordinates.",
  "import.track.timeConflict": "coordTimes and times do not match.",
  "import.track.timestamp": "Check the track timestamps.",
  "import.track.empty": "Cannot import an empty segment.",
  "import.track.segments": "Too many track segments.",
  "import.track.points": "Too many GeoJSON points.",
  "import.track.feature": "Check the GeoJSON feature.",
  "import.track.pins": "Use GeoJSON pin import for Point features.",
  "import.track.geometry": "Cannot import this geometry as a track.",
  "import.track.multi": "Cannot import an empty MultiLineString.",
  "import.track.max": "Too many tracks generated from GeoJSON.",
  "import.gpx.parse": "Could not parse the GPX file.",
  "import.gpx.root": "Check the GPX root element.",
  "import.gpx.namespace": "Unsupported GPX namespace.",
  "import.gpx.version": "Use GPX version 1.0 or 1.1.",
  "import.gpx.mismatch": "The GPX version and namespace do not match.",
  "import.gpx.large": "The GPX file is too large.",
  "import.gpx.characters": "The GPX contains invalid characters.",
  "import.gpx.xml": "Cannot parse GPX with unsafe XML declarations.",
  "import.gpx.empty": "The GPX file is empty.",
  "import.gpx.point": "Check the GPX point coordinates.",
  "import.gpx.height": "Check the GPX elevation.",
  "import.gpx.timestamp": "Check the GPX timestamps.",
  "import.gpx.points": "Too many track points.",
  "import.gpx.required": "The GPX contains no tracks or routes.",
  "import.gpx.metadata": "Check the GPX track details.",
  "import.gpx.result": "Check the GPX parsing result.",
  "import.gpx.max": "Too many tracks generated from GPX.",
  "import.track.size": "Select a GeoJSON file of 5 MB or less.",
  "import.track.point": "Use GeoJSON Point to import points.",
  "import.track.route": "Cannot import this geometry as a route.",
  "import.track.segmentLimit": "Too many route segments.",
  "import.track.pointLimit": "Too many route points.",
  "import.track.sourceLimit": "Use up to 100,000 source points in GeoJSON.",
  "import.track.routeLimit": "This GeoJSON generates more than 20 routes.",
  "import.track.zone": "Check the route timestamps. Include a time zone.",
  "import.track.invalid": "Check the GeoJSON route data.",
  "import.gpx.file": "Select a GPX file.",
  "import.gpx.size": "Select a GPX file of 5 MB or less.",
  "import.gpx.read": "Could not read the GPX file.",
  "import.gpx.unsafe": "Cannot safely import this GPX XML declaration.",
  "import.gpx.content": "The GPX contents are too large.",
  "import.gpx.syntax": "Check the GPX XML syntax.",
  "import.gpx.format": "Unsupported GPX format. Export GPX 1.0 or 1.1.",
  "import.gpx.unsupported": "Unsupported GPX version. Export GPX 1.0 or 1.1.",
  "import.gpx.filename": "Check the GPX file name.",
  "import.gpx.coordinates": "Check the coordinates in the GPX file.",
  "import.gpx.elevation": "Check the elevation in the GPX file.",
  "import.gpx.zone": "Check the GPX timestamps. Include a time zone.",
  "import.gpx.routes": "No tracks or routes can be imported from this GPX.",
  "import.gpx.route": "Check the GPX route details.",
  "import.gpx.sourceLimit": "Use up to 100,000 source points in GPX.",
  "import.gpx.routeLimit": "This GPX generates more than 20 routes.",
  "import.gpx.invalid": "Check the GPX route data.",
  "import.track.preview": "Preview route import",
  "import.track.loading": "Preparing GeoJSON routes…",
  "import.track.saving": "Importing GeoJSON routes…",
  "import.track.idle": "Import GeoJSON routes",
  "import.track.loaded": "Loaded GeoJSON routes.",
  "import.track.edit": "Import GeoJSON routes in edit mode only.",
  "import.track.close": "Close the GeoJSON route import before selecting another file.",
  "import.gpx.loading": "Preparing GPX routes…",
  "import.gpx.saving": "Importing GPX routes…",
  "import.gpx.idle": "Import GPX routes",
  "import.gpx.loaded": "Loaded GPX routes.",
  "import.gpx.edit": "Import GPX routes in edit mode only.",
  "import.gpx.close": "Close the GPX route import before selecting another file.",
  "import.track.setup": "Run Initial setup from the Settings menu in the spreadsheet.",
  "import.track.busy": "Route saving is busy. Try again later.",
  "import.track.conflict": "Conflicting route changes. Discard the import and select the file again.",
  "import.track.limit": "Route limit exceeded.",
  "import.track.discard": "Check the route details. Discard the import and select the file again.",
  "import.track.storage": "Route storage is inconsistent. Contact your administrator.",
  "import.track.check": "Check the route details.",
  "import.track.failed": "Could not save the route. Try again later.",
  "import.track.savingNow": "Saving…",
  "import.track.import": "Import",
  "import.track.duplicate": "Confirmed the previously saved track.",
  "import.track.saved": "Saved the track.",
  "view.route.fallback": "Road routing failed. Showing straight lines.",
  "view.route.road": "Roads",
  "view.route.straight": "Straight lines",
  "view.route.failed": "Road routing failed · Straight lines",
  "view.route.unnamed": "Unnamed route",
  "import.route.none": "No routes available.",
  "import.route.all": "This pin is already on every route.",
  "import.route.busy": "A route is being saved.",
  "import.route.members": "Could not confirm whether the pins on this route were saved",
  "import.route.order": "Could not confirm whether the route order was saved",
  "view.route.untitled": "(Untitled)",
  "import.route.reorder": "Reorder pins",
  "view.route.title": "Untitled",
  "import.route.menu": "Open pin menu",
  "view.route.filtered": "No pins match the filters.",
  "view.route.unplaced": "No unplaced pins.",
  "view.route.placed": "No placed pins yet.",
  "view.route.empty": "No pins yet.",
  "import.preview.pins": {
    "one": "Saved {count} pin",
    "other": "Saved {count} pins"
  },
  "import.preview.photos": {
    "one": "Saved {count} photo",
    "other": "Saved {count} photos"
  },
  "import.preview.result": "Succeeded: {succeeded}, failed: {failed}",
  "import.match.points": {
    "one": "{count} point",
    "other": "{count} points"
  },
  "import.match.apply": "Apply suggested location to {name}",
  "import.match.appliedStatus": "{status} (applied from saved route)",
  "import.match.applySelected": {
    "one": "Apply location to {count} photo",
    "other": "Apply locations to {count} photos"
  },
  "import.preview.alt": "Photo of {name}",
  "import.preview.csvCount": {
    "one": "{count} CSV row",
    "other": "{count} CSV rows"
  },
  "import.preview.geojsonCount": {
    "one": "{count} GeoJSON feature",
    "other": "{count} GeoJSON features"
  },
  "import.palette.red": "Red",
  "import.palette.pink": "Pink",
  "import.palette.purple": "Purple",
  "import.palette.indigo": "Indigo",
  "import.palette.blue": "Blue",
  "import.palette.cyan": "Cyan",
  "import.palette.teal": "Teal",
  "import.palette.green": "Green",
  "import.palette.lime": "Lime",
  "import.palette.yellow": "Yellow",
  "import.palette.orange": "Orange",
  "import.palette.deep_orange": "Deep orange",
  "import.palette.brown": "Brown",
  "import.palette.gray": "Gray",
  "import.palette.black": "Black",
  "import.palette.default": "Default",
  "import.palette.photo": "Photo",
  "import.palette.food": "Food",
  "import.palette.hotel": "Hotel",
  "import.palette.nature": "Nature",
  "import.palette.shop": "Shop",
  "import.palette.transit": "Transit",
  "import.palette.warning": "Warning",
  "import.drive.choose": "Select {name}",
  "import.drive.count": "Photos: {total} · Imported: {imported}",
  "import.drive.skipped": {
    "one": "{count} unsupported file",
    "other": "{count} unsupported files"
  },
  "import.drive.selected": "Selected: {count}",
  "import.drive.bytes": "Total: {size}",
  "import.drive.load": {
    "one": "Load {count} photo",
    "other": "Load {count} photos"
  },
  "import.drive.progress": "Loading Drive photos: {done} / {total}",
  "import.drive.current": "Current: {name}",
  "import.drive.diagnostic": "Diagnostic code: {code}",
  "import.drive.deselected": {
    "one": "Deselected {count} imported photo.",
    "other": "Deselected {count} imported photos."
  },
  "import.field.empty": "No {item} to save.",
  "import.field.prepare": "Could not prepare the {item}. Remove this item.",
  "import.field.waiting": "No {item} waiting to be saved.",
  "import.photo.count": {
    "one": "{count} photo",
    "other": "{count} photos"
  },
  "import.photo.target": "Pin: {title} / Source: {source}",
  "import.csv.duplicate": "Duplicate CSV header: {columns}",
  "import.csv.missing": "Missing CSV headers: {columns}",
  "import.csv.ignored": "Ignored unknown columns: {columns}",
  "import.csv.rowId": "CSV row {number} / {id}",
  "import.csv.row": "CSV row {number}",
  "import.csv.max": "Use up to {max} CSV rows.",
  "import.csv.invalidItem": "CSV row {number}: {message}",
  "import.geojson.featureId": "GeoJSON feature {number} / {id}",
  "import.geojson.feature": "GeoJSON feature {number}",
  "import.geojson.max": "Use up to {max} GeoJSON features.",
  "import.geojson.invalidItem": "GeoJSON feature {number}: {message}",
  "import.csv.exported": {
    "one": "Exported {count} pin to CSV.",
    "other": "Exported {count} pins to CSV."
  },
  "import.csv.loaded": {
    "one": "Loaded {count} CSV row.",
    "other": "Loaded {count} CSV rows."
  },
  "import.geojson.exported": {
    "one": "Exported {count} pin to GeoJSON.",
    "other": "Exported {count} pins to GeoJSON."
  },
  "import.geojson.loaded": {
    "one": "Loaded {count} GeoJSON feature.",
    "other": "Loaded {count} GeoJSON features."
  },
  "import.track.geoStats": "Original: {sourcePointCount} / Saved: {pointCount} / Duplicates removed: {duplicatePointCount} / Interruptions: {interruptionCount} / Removed by time: {timeCompressedPointCount} / Removed by shape: {shapeCompressedPointCount} / Routes: {generatedTrackCount}",
  "import.track.stats": "Tracks: {trackElementCount} / Routes: {routeElementCount} / With time: {timedPointCount} / With elevation: {elevatedPointCount} / Ignored waypoints: {ignoredWaypointCount} / Empty segments skipped: {ignoredEmptySegmentCount}",
  "import.track.compression": "Original: {sourcePointCount} / Saved: {pointCount} / Duplicates removed: {duplicatePointCount} / Interruptions: {interruptionCount} / Removed by compression: {compressedPointCount} / Routes: {generatedTrackCount}",
  "import.track.interval": "Compression intervals: {intervals} s",
  "import.track.separator": ", ",
  "import.gpx.ignored": {
    "one": "Skipped {count} waypoint.",
    "other": "Skipped {count} waypoints."
  },
  "import.gpx.emptySegment": {
    "one": "Skipped {count} empty segment.",
    "other": "Skipped {count} empty segments."
  },
  "import.gpx.untimed": {
    "one": "{count} point has no timestamp.",
    "other": "{count} points have no timestamps."
  },
  "import.gpx.flat": {
    "one": "{count} point has no elevation.",
    "other": "{count} points have no elevation."
  },
  "import.track.elevationRange": "{min}–{max} m",
  "import.track.part": "{number}. {name} / {start} – {end} / Segments: {segments} / Points: {points}",
  "import.track.summary": "Segments: {segments} / Points: {points} / Distance: {distance} / {start} – {end} / Elevation: {elevation}",
  "import.track.stopped": "Stopped at route {number} of {total}. Already saved: {saved}. {reason}",
  "import.track.progress": "Saving route {number} of {total}…",
  "import.track.savedRoutes": {
    "one": "Saved {count} route.",
    "other": "Saved {count} routes."
  },
  "view.route.distance": "Distance",
  "view.route.points": "Points",
  "view.route.method": "Method",
  "view.route.status": "Status",
  "view.route.showing": "Showing straight lines",
  "view.route.pointCount": {
    "one": "{count} point",
    "other": "{count} points"
  },
  "view.route.meta": "{distance} · {method} · Showing {visible}/{total}",
  "import.route.memberFailure": "The changes were undone on this screen. Reload the page and check the pins on this route before trying again.",
  "import.route.orderFailure": "The changes were undone on this screen. Reload the page and check the route order before trying again.",
  "view.route.detail": "Show details for {title}",
  "view.route.marker": "Pin for {title}",
  "import.preview.complete": "Complete",
  "import.photo.add": "Add photo to this pin",
  "import.match.option": "{name} — {start} – {end} — {points}",
  "import.track.range": "{start} – {end}",
  "import.track.state": "{label} ({number}/{total})",
  "server.error.MIGRATION_INTERRUPTED": "Migration stopped. Reload the regular map URL to check the last saved step.",
  "server.error.SETUP_INTERRUPTED": "Setup stopped. Check the last completed step before continuing.",
  "server.error.SETUP_INVALID": "Check the map name, destination and deployment.",
  "server.journey.profile": "Travel mode. Blank legacy rows use driving. Walking and cycling support straight lines only.",
  "server.journey.history": "Journey revisions. Only committed rows are active. Keep the full history for recovery and retries.",
  "server.journey.stops": "Stops by journey revision and attempt. Segment and point numbers start at zero. Do not reorder.",
  "server.journey.plans": "Confirmed plan geometry by journey and attempt. Back up with journeys and journey_stops.",
  "server.error.JOURNEY_NOT_SHARED": "Check the journey revision and share scope.",
  "server.error.JOURNEY_INVALID": "Check the journey name, routes and stops.",
  "server.error.JOURNEY_STORAGE": "Could not verify the save. Retry with the same request.",
  "server.error.JOURNEY_CONFLICT": "Another change was saved. Reload the journey.",
  "server.error.JOURNEY_SOURCE_CHANGED": "The route changed. Reload it.",
  "server.error.JOURNEY_REQUEST_MISMATCH": "The retry does not match. Reload first.",
  "server.error.JOURNEY_ACCESS_DENIED": "Reload the map to view journeys.",
  "server.menu.settings": "Settings",
  "server.menu.setup": "Initial setup",
  "server.menu.url": "Refresh and open edit URL",
  "server.menu.key": "Regenerate edit key",
  "server.menu.language": "Language",
  "server.menu.notes": "Update sheet notes",
  "server.menu.reopen": "Reopen the spreadsheet to see the new menu. This setting applies only to you.",
  "server.menu.failed": "Could not save your language. Reopen the spreadsheet and try again.",
  "server.menu.required": "Run this command from the Settings menu in the spreadsheet.",
  "server.menu.problem": "Could not complete this operation. Check the spreadsheet and your permissions before trying again.",
  "server.setup.stopped": "Setup stopped",
  "server.setup.missing": "Save history (import_receipts) is missing",
  "server.setup.confirm": "Creating an empty history can cause duplicates and missed cleanup. If you lost previous records, choose No and ask the administrator to restore them.\nChoose Yes only if the administrator checked backups and version history, confirmed that this spreadsheet never had import_receipts and made a backup. Create a new history?",
  "server.setup.layout": "Check the column order, headings and formulas in map_info and input_presets.",
  "server.setup.done": "Initial setup complete",
  "server.setup.next": "The following sheets are ready.\n{sheets}\n\n1. Open config and set IMAGE_DRIVE_URL.\n2. If needed, set RENAME_FILE_WITH_TITLE to true.\n3. Deploy as a web app.",
  "server.config.folder": "Google Drive folder URL for photos and audio. Keep the folder private. Use Copy link without changing access.",
  "server.config.rename": "Set to true to rename the Drive photo when the pin title changes.",
  "server.config.key": "Shared key for the edit URL",
  "server.config.web": "The deployed web app’s /exec URL",
  "server.config.edit": "Anyone with this URL can edit the map. Share it only with trusted editors.",
  "server.url.prompt": "Set web app URL",
  "server.url.instructions": "Enter the deployed web app’s /exec URL. Leave it blank to use ScriptApp.getService().getUrl().",
  "server.url.saved": "Saved",
  "server.url.configured": "WEB_APP_URL has been set.",
  "server.url.cleared": "WEB_APP_URL has been cleared.",
  "server.url.unavailable": "Could not create the edit URL",
  "server.url.deploy": "Set WEB_APP_URL or deploy the web app.",
  "server.url.confirm": "All previously shared edit URLs will stop working. Existing edit tokens may remain valid for up to 6 hours after issue. Regenerate the edit key?",
  "server.url.regenerated": "Edit key regenerated",
  "server.url.share": "Share the new EDIT_URL from the config sheet with trusted editors.",
  "server.notes.owner": "Only the spreadsheet owner can make this change.",
  "server.notes.stopped": "Update stopped",
  "server.notes.none": "No updates needed",
  "server.notes.complete": "Sheet notes updated",
  "server.notes.summary": "{sheet} — {count} ({cells})",
  "server.notes.confirm": "This changes shared descriptions and header notes for everyone. Stop edits and make a backup copy first. Have you made a backup and do you want to apply these changes in {language}?",
  "server.notes.layout": "Check the headings, formulas and duplicate keys in config and map_info.",
  "server.notes.changed": "The sheet changed or the update could not be verified. Check both sheets before trying again.",
  "server.notes.timestamp": "Date and time when the pin was created.",
  "server.notes.title": "Pin title.",
  "server.notes.description": "Pin description.",
  "server.notes.latitude": "Latitude in decimal degrees. Blank for an unplaced pin.",
  "server.notes.longitude": "Longitude in decimal degrees. Blank for an unplaced pin.",
  "server.notes.pinColor": "Pin color in hexadecimal.",
  "server.notes.fileId": "Drive file ID of the photo.",
  "server.notes.imageUrl": "URL of the pin photo.",
  "server.notes.id": "Unique pin ID. Do not change it.",
  "server.notes.referenceUrls": "Reference links for this pin.",
  "server.notes.status": "Pin status (pending, in_progress, done, on_hold or blank).",
  "server.notes.tags": "Tags for this pin.",
  "server.notes.eventAt": "Date and time of the event.",
  "server.notes.updatedAt": "Last update time used to detect conflicting edits.",
  "server.notes.icon": "Pin icon ID.",
  "server.notes.audioId": "Drive file ID of the audio.",
  "server.migration.summary": "{sheet} — headers: {headers}, statuses: {statuses}, excluded: {excluded}",
  "server.migration.none": "No migration needed",
  "server.migration.review": "Review pin migration",
  "server.migration.confirm": "Only map_info A1:P1, pin statuses (K) and preset statuses (L) can change.\nStop edits and make a backup copy first. Apply these changes?",
  "server.migration.interrupted": "Migration interrupted. Check map_info and input_presets against your backup before trying again.",
  "server.migration.done": "Migration complete",
  "server.migration.layout": "Check the column order, headings and formulas in {sheet} before continuing.",
  "server.migration.missing": "Missing sheet: {sheet}",
  "server.migration.audio": "Run Settings → Initial setup to add the legacy audio header in P1 before migration.",
  "server.migration.formula": "Formula in {sheet} at row {row}",
  "server.migration.duplicate": "Duplicate ID in {sheet}",
  "server.migration.changed": "The spreadsheet changed. Review the migration again.",
  "server.migration.replaced": "Sheet replaced: {sheet}",
  "server.migration.verify": "Could not verify pin migration. Check {sheet} before retrying.",
  "server.configMissing": "The config sheet is missing. Run Initial setup.",
  "server.history": "Could not verify the save history (import_receipts). Copy your input, stop and contact the administrator. Restore any lost history. Only if this spreadsheet never had a history, make a backup and run Settings → Initial setup.",
  "server.error.SPREADSHEET_MUTATION_BUSY": "Another update is in progress. Wait a moment and try again.",
  "server.error.PIN_DELETE_CONFLICT": "The pin changed. Reload the page and check the current pin before trying to delete it again.",
  "server.error.PIN_DELETE_PRECHECK_FAILED": "Could not verify the save history. The pin was not deleted. Wait a moment and try again.",
  "server.error.PIN_DELETE_PHOTO_CONFLICT": "The photo changed or the pin could not be identified. Reload the page and check the current pin before deleting it.",
  "server.error.PIN_CLEANUP_TARGET_INVALID": "Check which pins to clean up.",
  "server.error.PIN_PHOTO_RESELECT": "Could not save the photo. Reload the page and select it again.",
  "server.error.PIN_HISTORY_UNAVAILABLE": "Could not check the save history. Copy your input and reload the page. Contact the administrator if the problem persists.",
  "server.error.PIN_ADD_FAILED": "Could not add the pin. Save again.",
  "server.error.PIN_SELECTION_INVALID": "Could not verify the selected pins. Copy your input and reload the page.",
  "server.error.SHARE_ROUTE_TARGETS_INVALID": "Select the routes to share again.",
  "server.error.SHARED_PAYLOAD_TOO_LARGE": "Too much data to share. Select fewer pins or routes.",
  "server.error.DRIVE_FOLDER_MISSING": "Set IMAGE_DRIVE_URL in the config sheet.",
  "server.error.PRESET_NAME_REQUIRED": "Enter a preset name.",
  "server.error.PRESET_NAME_TOO_LONG": "Use no more than {limit} characters for the preset name.",
  "server.error.PRESET_TAGS_MODE_INVALID": "Check the tag action.",
  "server.error.PRESET_COLOR_MODE_INVALID": "Check the color action.",
  "server.error.PRESET_ICON_MODE_INVALID": "Check the icon action.",
  "server.error.PRESET_STATUS_MODE_INVALID": "Check the status action.",
  "server.error.PRESET_NO_CHANGES": "Choose at least one setting to change.",
  "server.error.PRESET_TAG_LIMIT": "Use up to five tags.",
  "server.error.PRESET_COLOR_INVALID": "Enter a six-digit hexadecimal color with a leading #.",
  "server.error.PRESET_ICON_INVALID": "Choose a valid icon.",
  "server.error.PRESET_STATUS_INVALID": "Choose a valid status.",
  "server.error.PRESET_STATUS_REQUIRED": "Select the status to set.",
  "server.error.PRESET_NOT_FOUND": "Preset not found.",
  "server.error.PRESET_LIMIT": "You can save up to {limit} presets.",
  "server.error.PRESET_ID_REQUIRED": "Select the preset to delete.",
  "server.error.PRESET_ORDER_INVALID": "Check the preset order.",
  "server.error.PRESET_DUPLICATE_ID": "Specify each preset ID once.",
  "server.error.PRESET_ORDER_MISMATCH": "The selection does not match the saved presets.",
  "server.error.INVALID_IMPORT_PAYLOAD": "Check the import item.",
  "server.error.INVALID_AUDIO_PAYLOAD": "Check the audio details.",
  "server.error.INVALID_IDEMPOTENCY_KEY": "The import item identifiers do not match.",
  "server.error.IDEMPOTENCY_PAYLOAD_CONFLICT": "Different data was submitted for the same item.",
  "server.error.IMPORT_ITEM_IN_PROGRESS": "This item is already being saved. Wait a moment and try again.",
  "server.error.IMPORT_ITEM_LEASE_LOST": "Another process took over this save. Try again.",
  "server.error.PIN_PHOTO_PROTECTION_UNAVAILABLE": "Could not check photo protection. The pin was not deleted. Wait a moment and try again.",
  "server.error.PIN_AUDIO_TARGET_NOT_FOUND": "Could not find the pin for this audio. Reload the page.",
  "server.error.PIN_AUDIO_ALREADY_ATTACHED": "This pin already has audio.",
  "server.error.PIN_AUDIO_MISSING": "This pin has no audio to replace.",
  "server.error.IMPORT_AUDIO_SOURCE_INVALID": "Could not verify the selected Drive audio. Select it again.",
  "server.error.IMPORT_AUDIO_SOURCE_CHECK_FAILED": "Could not verify the selected Drive audio. Try again.",
  "server.error.IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED": "The audio was saved, but the original could not be moved to original/audio. Try again.",
  "server.error.IMPORT_AUDIO_FILE_INVALID": "Could not verify the managed audio file. Contact your administrator.",
  "server.error.IMPORT_AUDIO_FILE_SAVE_FAILED": "Could not save the managed audio file. Try again.",
  "server.error.IMPORT_AUDIO_MAP_UPDATE_FAILED": "The audio file is ready but could not be attached to the pin. Try again.",
  "server.error.IMPORT_AUDIO_CLEANUP_FAILED": "The audio was saved, but the previous file could not be removed. Try again.",
  "server.error.PIN_AUDIO_NOT_FOUND": "Could not verify the audio.",
  "server.error.IMPORT_ITEM_SAVE_FAILED": "Could not save the import item. Try again.",
  "server.error.DRIVE_MEDIA_ACCESS_DENIED": "Check your permission to import media from Drive.",
  "server.error.DRIVE_MEDIA_ROOT_MISSING": "No Drive media source folder is configured.",
  "server.error.DRIVE_MEDIA_KIND_INVALID": "Check the Drive media type.",
  "server.error.DRIVE_MEDIA_STRUCTURE_AMBIGUOUS": "Duplicate folders or guide files were found. Keep only one of each and try again.",
  "server.error.DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT": "An item with the same name already exists in the Drive media folder.",
  "server.error.DRIVE_MEDIA_STRUCTURE_PARENT_INVALID": "Check the Drive media folder hierarchy.",
  "server.error.DRIVE_MEDIA_STRUCTURE_FAILED": "Could not prepare the Drive media folder. Check your permission to create files and folders.",
  "server.error.DRIVE_MEDIA_INBOX_READ_FAILED": "Could not list the media in Drive.",
  "server.error.DRIVE_MEDIA_INBOX_TOO_LARGE": "The import inbox has too many items.",
  "server.error.DRIVE_AUDIO_FILE_ID_INVALID": "Check the Drive audio file.",
  "server.error.DRIVE_AUDIO_FILE_NOT_FOUND": "Could not open the Drive audio file.",
  "server.error.DRIVE_AUDIO_FILE_OUTSIDE_INBOX": "The Drive audio file is not directly in the import inbox.",
  "server.error.DRIVE_AUDIO_FILE_TYPE_UNSUPPORTED": "Unsupported audio format.",
  "server.error.DRIVE_AUDIO_FILE_EMPTY": "Cannot import an empty audio file.",
  "server.error.DRIVE_AUDIO_FILE_TOO_LARGE": "Use an audio file of 15 MB or less.",
  "server.error.DRIVE_AUDIO_FILE_READ_FAILED": "Could not read the Drive audio file.",
  "server.error.TRACK_REVISION_PAYLOAD_CONFLICT": "Different data was submitted for the same revision.",
  "server.error.TRACK_NOT_FOUND": "Track not found. Reload the page.",
  "server.error.TRACK_SHEETS_MISSING": "The tracks or track_segments sheet is missing. Run Settings → Initial setup in the spreadsheet.",
  "server.error.TRACK_METADATA_UPDATE_FAILED": "Could not update track display settings. Try again.",
  "server.error.TRACK_METADATA_DELETE_FAILED": "Could not delete the track information. Try again.",
  "server.error.TRACK_SEGMENTS_DELETE_FAILED": "Could not delete the track segments. Try again.",
  "server.error.TRACK_SHARE_REFERENCES_DELETE_FAILED": "Could not remove track references from share links. Reload the page."
};
const DTP_MESSAGE_IDS_ = {
  "view": [
    "view.journey.saveChanged",
    "view.journey.list",
    "view.journey.choose",
    "view.journey.saved",
    "view.journey.single",
    "view.journey.intro",
    "view.journey.empty",
    "view.journey.routesOnly",
    "view.journey.standalone",
    "view.journey.damaged",
    "view.journey.recovery",
    "view.journey.target",
    "view.journey.pin",
    "view.journey.suggestion",
    "view.journey.display",
    "view.journey.offset",
    "view.journey.format",
    "view.journey.noTime",
    "view.journey.badOffset",
    "view.journey.hours",
    "view.journey.minutes",
    "view.journey.seconds",
    "view.journey.joinTime",
    "view.journey.new",
    "view.journey.name",
    "view.journey.save",
    "view.journey.retry",
    "view.journey.reload",
    "view.journey.none",
    "view.journey.both",
    "view.journey.close",
    "view.journey.recorded",
    "view.journey.legend",
    "view.journey.stops",
    "view.journey.add",
    "view.journey.remove",
    "view.journey.clear",
    "view.journey.use",
    "view.journey.manual",
    "view.journey.segment",
    "view.journey.point",
    "view.journey.match",
    "view.journey.position",
    "view.journey.time",
    "view.journey.pending",
    "view.journey.confirmed",
    "view.journey.diff",
    "view.journey.unknown",
    "view.journey.estimate",
    "view.journey.elapsed",
    "view.journey.changed",
    "view.journey.missing",
    "view.journey.reselect",
    "view.journey.access",
    "view.journey.invalid",
    "view.journey.conflict",
    "view.journey.storage",
    "view.journey.share",
    "view.journey.notShared",
    "view.journey.discard",
    "view.journey.export",
    "view.journey.exportError",
    "view.route.travelMode",
    "view.route.driving",
    "view.route.walking",
    "view.route.cycling",
    "view.route.profileUnavailable",
    "view.route.cacheMiss",
    "view.route.recalculate",
    "view.route.sendAndSearch",
    "view.route.sendLocations",
    "view.journey.pins",
    "view.journey.routes",
    "view.status.pending",
    "view.status.in_progress",
    "view.status.done",
    "view.status.on_hold",
    "view.status.unset",
    "view.status.keep",
    "view.status.all",
    "view.status.summary",
    "view.closeList",
    "view.moreActions",
    "view.more",
    "view.help",
    "view.theme",
    "view.sharedReadOnlyBanner",
    "view.searchPinsTagsOrPlaces",
    "view.filterAndSort",
    "view.manualOrder",
    "view.newestFirst",
    "view.oldestFirst",
    "view.byTitle",
    "view.filterByStatus",
    "view.filterByColor",
    "view.filterByIcon",
    "view.filterByTag",
    "view.clearFilters",
    "view.tagFilter",
    "view.pinsAndRoutes",
    "view.mapContents",
    "view.pins",
    "view.routes",
    "view.loading",
    "view.loadingData",
    "view.pinPlacement",
    "view.placed",
    "view.unplaced",
    "view.resizePinRouteLists",
    "view.expandRoutes",
    "view.routeList",
    "view.couldNotLoadRoutes",
    "view.reloadRoutes",
    "view.reloadGpx",
    "view.tracks",
    "view.trackVisibilityHelp",
    "view.cancel",
    "view.done",
    "view.back",
    "view.basics",
    "view.selectAPinOnTheMap",
    "view.useTabToSelectAMap",
    "view.pinAudio",
    "view.helpPinAudio",
    "view.helpPlaybackRetry",
    "view.locationHelp",
    "view.helpPhotoPrivacy",
    "view.aboutEditing",
    "view.helpMemberAccess",
    "view.helpEditAccess",
    "view.editMode",
    "view.helpEditActions",
    "view.helpPinSelection",
    "view.helpPlacement",
    "view.unplacedPins",
    "view.helpUnplaced",
    "view.helpRoutes",
    "view.shareLinks",
    "view.helpSharing",
    "view.addingMaps",
    "view.helpCustomMaps",
    "view.close",
    "view.title",
    "view.description",
    "view.dateAndTime",
    "view.tags",
    "view.color",
    "view.icon",
    "view.status",
    "view.location",
    "view.openDrive",
    "view.open",
    "view.pinImage",
    "view.goToThisLocation",
    "view.viewFullPhoto",
    "view.viewDetails",
    "view.latitude",
    "view.longitude",
    "view.timeTaken",
    "view.distance",
    "view.notice",
    "view.confirm",
    "view.pageTitle",
    "view.red",
    "view.pink",
    "view.purple",
    "view.indigo",
    "view.blue",
    "view.cyan",
    "view.teal",
    "view.green",
    "view.lime",
    "view.yellow",
    "view.orange",
    "view.deepOrange",
    "view.brown",
    "view.gray",
    "view.black",
    "view.default",
    "view.photo",
    "view.food",
    "view.hotel",
    "view.nature",
    "view.shop",
    "view.transit",
    "view.warning",
    "view.invalidEditKey",
    "view.readOnlyBanner",
    "view.theEditKeyInThisUrl",
    "view.readOnlyHint",
    "view.loadingPhoto",
    "view.couldNotDisplayPhoto",
    "view.untitled",
    "view.unnamedRoute",
    "view.switchToLightTheme",
    "view.switchToDarkTheme",
    "view.openList",
    "view.created",
    "view.updated",
    "view.unknownDistance",
    "view.elevationUnknown",
    "view.show",
    "view.hide",
    "view.hideRoute",
    "view.showRoute",
    "view.fitOnMap",
    "view.unnamedTrack",
    "view.hideTrack",
    "view.showTrack",
    "view.noTracksYet",
    "view.routePinList",
    "view.noPinsYet",
    "view.deletedPin",
    "view.hidden",
    "view.showNumbers",
    "view.pinNumberHelp",
    "view.showLine",
    "view.routeLineHelp",
    "view.followRoads",
    "view.followRoadsHelp",
    "view.loopRoute",
    "view.loopHelp",
    "view.routePins",
    "view.collapseRoutes",
    "view.couldNotLoadPins",
    "view.couldNotLoadData",
    "view.loadingInitialData",
    "view.useViewModeOnNarrowScreens",
    "view.placeNotFound",
    "view.searching",
    "view.connectionError",
    "view.pinNotFoundCheckTheLink",
    "view.noPinsMatchTheSpecifiedTags",
    "view.couldNotLoadSettings",
    "view.couldNotLoadRouteGroups",
    "view.couldNotLoadTracks",
    "view.gpxLoadFailed",
    "view.failedToLoadPins",
    "view.pinLoadRetry",
    "view.loadingPhotoDetail",
    "view.noDescription",
    "view.selectionCount",
    "view.photoAlt",
    "view.fullPhoto",
    "view.elevation",
    "view.elevationRange",
    "view.closeDetails",
    "view.openDetails",
    "view.trackPoints",
    "view.trackFormat",
    "view.fromPins",
    "view.noRoutesYet",
    "view.gpxWarnings",
    "view.markerLabel",
    "view.eventTime",
    "view.untitledPin",
    "view.pin",
    "view.placeAddress",
    "view.route.fallback",
    "view.route.road",
    "view.route.straight",
    "view.route.failed",
    "view.route.unnamed",
    "view.route.untitled",
    "view.route.title",
    "view.route.filtered",
    "view.route.unplaced",
    "view.route.placed",
    "view.route.empty",
    "view.route.distance",
    "view.route.points",
    "view.route.method",
    "view.route.status",
    "view.route.showing",
    "view.route.pointCount",
    "view.route.meta",
    "view.route.detail",
    "view.route.marker"
  ],
  "common": [
    "common.playback.start",
    "common.playback.back",
    "common.playback.play",
    "common.playback.pause",
    "common.playback.seek",
    "common.playback.speed",
    "common.playback.distance",
    "common.playback.time",
    "common.playback.plan",
    "common.playback.actual",
    "common.playback.imported",
    "common.playback.unavailable",
    "common.playback.visit",
    "common.playback.photo",
    "common.playback.audio",
    "common.map.saveFirst",
    "common.map.closePanel",
    "common.map.previousPin",
    "common.map.nextPin",
    "common.map.settings",
    "common.display.language",
    "common.display.system",
    "common.display.light",
    "common.display.dark",
    "common.display.expand",
    "common.display.collapse",
    "common.display.fullscreen",
    "common.display.exit",
    "common.display.restore",
    "audio.play",
    "common.retry",
    "pins.count",
    "common.audio.region",
    "common.audio.pin",
    "common.audio.loading",
    "common.audio.failed",
    "common.audio.expired",
    "common.audio.manual",
    "common.map.region",
    "common.map.zoomIn",
    "common.map.zoomOut",
    "common.map.closePopup",
    "common.map.standard",
    "common.map.relief",
    "common.map.world",
    "common.map.note",
    "common.map.cluster",
    "common.map.toggle",
    "common.map.cycleLanguage",
    "common.map.cycle",
    "common.map.cancel",
    "common.map.unavailable",
    "common.map.change",
    "common.map.background",
    "common.map.retry",
    "common.map.loading",
    "common.map.failed",
    "common.map.kept",
    "common.map.untitled",
    "common.map.zoomPhoto",
    "common.map.photoOf",
    "common.map.loadingPhoto",
    "common.map.retryPhoto",
    "common.map.info",
    "common.map.noDescription",
    "common.map.more",
    "common.map.closeInfo",
    "common.map.back",
    "common.map.photoError",
    "common.map.withAudio",
    "common.map.noPhoto"
  ],
  "edit": [
    "edit.members.partial",
    "edit.members.manage",
    "edit.members.setup",
    "edit.members.migration",
    "edit.members.migrationPaused",
    "edit.members.migrationCheck",
    "edit.members.migrationChecked",
    "edit.members.migrationConfirm",
    "edit.members.migrationRelease",
    "edit.members.migrationWait",
    "edit.members.migrationInterrupted",
    "edit.members.mapName",
    "edit.members.storage",
    "edit.members.auto",
    "edit.members.existingFolder",
    "edit.members.folder",
    "edit.members.privacy",
    "edit.members.checked",
    "edit.members.start",
    "edit.members.reload",
    "edit.members.expired",
    "edit.members.conflict",
    "edit.members.unknown",
    "edit.members.invalid",
    "edit.members.interrupted",
    "edit.members.loading",
    "edit.members.members",
    "edit.members.groups",
    "edit.members.batch",
    "edit.members.classroom",
    "edit.members.manual",
    "edit.members.classroomHelp",
    "edit.members.reviewTitle",
    "edit.members.noName",
    "edit.members.showEmail",
    "edit.members.hideEmail",
    "edit.members.course",
    "edit.members.chooseCourse",
    "edit.members.classroomUnavailable",
    "edit.members.noCourses",
    "edit.members.noStudents",
    "edit.members.selectAll",
    "edit.members.viewer",
    "edit.members.editor",
    "edit.members.admin",
    "edit.members.role",
    "edit.members.groupName",
    "edit.members.affiliation",
    "edit.members.none",
    "edit.members.scope",
    "edit.members.self",
    "edit.members.group",
    "edit.members.all",
    "edit.members.search",
    "edit.members.empty",
    "edit.members.newGroup",
    "edit.members.enabled",
    "edit.members.paused",
    "edit.members.resume",
    "edit.members.pause",
    "edit.members.remove",
    "edit.members.update",
    "edit.members.groupHelp",
    "edit.members.paste",
    "edit.members.review",
    "edit.members.add",
    "edit.members.existing",
    "edit.members.duplicate",
    "edit.members.invalidRow",
    "edit.members.changeRequired",
    "edit.members.line",
    "edit.members.grant",
    "edit.members.register",
    "edit.members.confirmDelete",
    "edit.members.preview",
    "edit.members.ownerOnly",
    "edit.pinSubject",
    "edit.pinDeletionNote",
    "edit.nearbyCount",
    "edit.discardNote",
    "edit.discardAudio",
    "edit.audioDiscardNote",
    "edit.audioDeleteNote",
    "edit.comparePin",
    "edit.compareLatest",
    "edit.compareDraft",
    "edit.compareUnavailable",
    "edit.journeyDiscardNote",
    "edit.manageShareLinks",
    "edit.share",
    "edit.manageData",
    "edit.data",
    "edit.settings",
    "edit.openStorageFolderInDrive",
    "edit.previewing",
    "edit.preview",
    "edit.editAddressWarning",
    "edit.addPin",
    "edit.selectedPinActions",
    "edit.clearSelection",
    "edit.editSelected",
    "edit.delete",
    "edit.addRoute",
    "edit.howToCreateARoute",
    "edit.createARouteFromPins",
    "edit.createARouteFromGpxGeojson",
    "edit.dropHereToDelete",
    "edit.place",
    "edit.add",
    "edit.chooseHowToAddPins",
    "edit.singlePinHint",
    "edit.importPhotosFromDevice",
    "edit.batchPhotoHint",
    "edit.importPhotosFromDrive",
    "edit.selectPhotosFromTheImportInbox",
    "edit.importAudioFromDevice",
    "edit.editAudioAndCreateAPin",
    "edit.importAudioFromDrive",
    "edit.driveAudioHint",
    "edit.chooseOneM4AMp3OrWav",
    "edit.audioToImport",
    "edit.loadSelectedAudio",
    "edit.titleRequiredPhotoOptional",
    "edit.inputPresets",
    "edit.presetScope",
    "edit.inputPresetToApply",
    "edit.apply",
    "edit.reload",
    "edit.photoOptional",
    "edit.choosePhoto",
    "edit.previewOfSelectedPhoto",
    "edit.removePhoto",
    "edit.photoLocation",
    "edit.chooseOnMap",
    "edit.selectPhotoLocationForAPhoto",
    "edit.storageFolder",
    "edit.openCurrentFolder",
    "edit.save",
    "edit.source",
    "edit.importInbox",
    "edit.topLevelOnly",
    "edit.photosAwaitingImport",
    "edit.selectAll",
    "edit.deselectAll",
    "edit.initialPhotos",
    "edit.hideImportedPhotos",
    "edit.initialSelection",
    "edit.initialSize",
    "edit.photoArchiveNotice",
    "edit.noSupportedPhotosInThisFolder",
    "edit.photoLimits",
    "edit.choosePhotos",
    "edit.manageSavedAppSettings",
    "edit.closeSettings",
    "edit.renamePhotoWhenTitleChanges",
    "edit.renameManagedOnly",
    "edit.syncPhotoNames",
    "edit.inputPresetManagement",
    "edit.presetSettingsHelp",
    "edit.manageInputPresets",
    "edit.openFolderHelp",
    "edit.dataHelp",
    "edit.closeDataPanel",
    "edit.pinData",
    "edit.fixedFormatPinDataForSpreadsheets",
    "edit.import",
    "edit.export",
    "edit.downloadColorAndIconReference",
    "edit.colorAndIconReference",
    "edit.pointDataForGisTools",
    "edit.routeData",
    "edit.gpxRoutes",
    "edit.gpxHelp",
    "edit.geojsonRoutes",
    "edit.importGisLinestringRoutes",
    "edit.presetManagerHelp",
    "edit.closeInputPresetManagement",
    "edit.presetList",
    "edit.presets",
    "edit.presetLimit",
    "edit.presetOrderHelp",
    "edit.noInputPresetsYet",
    "edit.createFirstPreset",
    "edit.presetEditor",
    "edit.chooseOrAddPreset",
    "edit.editPreset",
    "edit.presetName",
    "edit.enable",
    "edit.set",
    "edit.clear",
    "edit.tagLimit",
    "edit.noLocationData",
    "edit.chooseALocationNow",
    "edit.saveUnplaced",
    "edit.addPhoto",
    "edit.addAudio",
    "edit.replaceAudio",
    "edit.removeAudio",
    "edit.addToRoute",
    "edit.addPhotoFromDevice",
    "edit.addPhotoFromDrive",
    "edit.chooseAudioFromDevice",
    "edit.chooseAudioFromDrive",
    "edit.edit",
    "edit.unplace",
    "edit.startPlacement",
    "edit.duplicateUnplaced",
    "edit.duplicateHere",
    "edit.duplicateAtANewLocation",
    "edit.editPin",
    "edit.readFromExif",
    "edit.tagExamples",
    "edit.referenceUrl",
    "edit.pinColor",
    "edit.bulkEdit",
    "edit.applyStatus",
    "edit.tagAction",
    "edit.replace",
    "edit.tagSeparators",
    "edit.replaceTagsHelp",
    "edit.onlyPlacedPinsAreAffected",
    "edit.deletePin",
    "edit.routeSettings",
    "edit.routeName",
    "edit.defaultRouteName",
    "edit.rename",
    "edit.routeColor",
    "edit.lineStyle",
    "edit.solid",
    "edit.dashed",
    "edit.dotted",
    "edit.enterARouteName",
    "edit.chooseARouteFileFormat",
    "edit.importGpx",
    "edit.importGeojson",
    "edit.manageSharing",
    "edit.displayName",
    "edit.defaultsToDropThePin",
    "edit.includedTags",
    "edit.includedPinColors",
    "edit.routesToDisplay",
    "edit.routeSelectionHelp",
    "edit.selectAllRoutes",
    "edit.shareAccessWarning",
    "edit.create",
    "edit.existingLinks",
    "edit.shareLinkWarning",
    "edit.shareQrCode",
    "edit.qrReadOnly",
    "edit.privacyCheck",
    "edit.copyUrl",
    "edit.preparingPhotos",
    "edit.selectedItems",
    "edit.waiting",
    "edit.processing",
    "edit.ready",
    "edit.failed",
    "edit.canceled",
    "edit.currentFile",
    "edit.returnToForm",
    "edit.reviewImport",
    "edit.importProgress",
    "edit.applyToSelected",
    "edit.applyToAll",
    "edit.filterImportItems",
    "edit.all",
    "edit.needsReview",
    "edit.registering",
    "edit.registered",
    "edit.itemList",
    "edit.noItems",
    "edit.editSelectedItem",
    "edit.onePerLine",
    "edit.metadataStatus",
    "edit.conversionStatus",
    "edit.removeThisItem",
    "edit.matchPhotoLocationsToRouteTimes",
    "edit.importItemPreview",
    "edit.currentLocation",
    "edit.noLocation",
    "edit.matchPreservesCoordinates",
    "edit.estimatePhotoLocation",
    "edit.matchTimesHelp",
    "edit.savedRoutes",
    "edit.routeTimeZoneHelp",
    "edit.photoTimeZoneEG09",
    "edit.cameraClockCorrectionSeconds",
    "edit.clockExample",
    "edit.advancedSettings",
    "edit.maximumInterpolationGap",
    "edit.endpointTolerance",
    "edit.match",
    "edit.clearMatches",
    "edit.matchCounts",
    "edit.matchesByPhoto",
    "edit.applyLocationsToSelectedPhotos",
    "edit.resumeRemainingItems",
    "edit.discardImport",
    "edit.routeImportPreview",
    "edit.forGpxAndGeojsonRoutes",
    "edit.editRoute",
    "edit.name",
    "edit.lineType",
    "edit.showByDefault",
    "edit.routeOverview",
    "edit.overview",
    "edit.sourceFile",
    "edit.segments",
    "edit.points",
    "edit.timeRange",
    "edit.elevationRange",
    "edit.nearbyPinsHaveTheSameName",
    "edit.duplicateWarning",
    "edit.saveAnyway",
    "edit.startupDiagnostics",
    "edit.startupMeasurements",
    "edit.measuringStartup",
    "edit.copyResults",
    "edit.running",
    "edit.success",
    "edit.couldNotCopy",
    "edit.copied",
    "edit.routeNameLimit",
    "edit.routeDescriptionLimit",
    "edit.chooseAColorAgain",
    "edit.chooseALineStyleAgain",
    "edit.preparingCsvImport",
    "edit.importingCsv",
    "edit.creatingReference",
    "edit.preparingGeojsonImport",
    "edit.importingGeojson",
    "edit.preparingGpxImport",
    "edit.importingGpx",
    "edit.couldNotOpenTheFilePicker",
    "edit.couldNotImportTheGpxFile",
    "edit.couldNotImportTheGeojsonFile",
    "edit.useUpTo5Tags",
    "edit.empty",
    "edit.clearTags",
    "edit.clearStatus",
    "edit.presetsRequireEditing",
    "edit.couldNotLoadPresets",
    "edit.presetListRetry",
    "edit.reorder",
    "edit.disablePreset",
    "edit.enablePreset",
    "edit.disable",
    "edit.duplicatePreset",
    "edit.deletePreset",
    "edit.movePresetUp",
    "edit.movePresetDown",
    "edit.saving",
    "edit.newPreset",
    "edit.youCanHaveUpTo100",
    "edit.enterAPresetName",
    "edit.presetNameLimit",
    "edit.presetActionRequired",
    "edit.noPresetToEdit",
    "edit.couldNotSaveThePreset",
    "edit.confirmDelete",
    "edit.couldNotDeleteThePreset",
    "edit.couldNotSaveTheEnabledState",
    "edit.couldNotSaveTheOrder",
    "edit.savingSettingsPleaseWait",
    "edit.moving",
    "edit.applyingBulkChanges",
    "edit.applyBulk",
    "edit.unplaceDraftWarning",
    "edit.enterTagsToAddOrRemove",
    "edit.selectionMissing",
    "edit.verifySaveAfterReload",
    "edit.selectionChanged",
    "edit.bulkUpdateFailed",
    "edit.duplicateOnePinAtATime",
    "edit.copyOnePinAtATime",
    "edit.sourcePinNotFound",
    "edit.openStorageFolder",
    "edit.couldNotLoadTheStorageFolder",
    "edit.couldNotGetTheStorageFolder",
    "edit.couldNotSaveRoute",
    "edit.trackOrderFailed",
    "edit.unplacedRouteWarning",
    "edit.finishPlacementFirst",
    "edit.alreadyOnRoute",
    "edit.pinAddedToRoute",
    "edit.dropHereToAddToRoute",
    "edit.alreadyOnTargetRoute",
    "edit.onlyPlacedPinsCanBeAdded",
    "edit.waitForTheRouteToFinish",
    "edit.routePlacementBusy",
    "edit.routeShareDisabled",
    "edit.choosePinRoute",
    "edit.urlSchemeRequired",
    "edit.finishImportFirst",
    "edit.finishImportBeforeSettings",
    "edit.finishImportBeforeData",
    "edit.couldNotSaveSettings",
    "edit.reloadRequired",
    "edit.audioConflict",
    "edit.removeAudioFromThisPin",
    "edit.audioCleanupPending",
    "edit.couldNotConfirmAudioRemoval",
    "edit.verifyAudioRemoval",
    "edit.deleteWithMedia",
    "edit.deleteWithPhoto",
    "edit.deleteWithAudio",
    "edit.thisPinWillBeDeleted",
    "edit.selectShareRoutesAgain",
    "edit.tooMuchSharedDataToDisplay",
    "edit.disableShareLink",
    "edit.disableThisShareLink",
    "edit.disableLink",
    "edit.couldNotUpdateShareLink",
    "edit.deleteShareLink",
    "edit.deleteShareLinkWarning",
    "edit.couldNotDeleteShareLink",
    "edit.changeLocation",
    "edit.checkTheRouteDetails",
    "edit.routeNotFoundReloadThePage",
    "edit.updateBusy",
    "edit.trackStorageMissing",
    "edit.trackStorageInvalid",
    "edit.couldNotUpdateRouteDisplaySettings",
    "edit.displaySettingsMayHaveBeenSaved",
    "edit.couldNotUpdateRouteDisplaySettingsRetry",
    "edit.cannotEditRoute",
    "edit.finishImportingOrSavingAndTry",
    "edit.editRouteDisplaySettings",
    "edit.deleteBusy",
    "edit.couldNotDeleteTrackInformationTry",
    "edit.couldNotDeleteRouteSegmentsTry",
    "edit.shareCleanupFailed",
    "edit.thisRouteWasAlreadyDeletedReload",
    "edit.routeRefreshFailed",
    "edit.couldNotDeleteRouteTryAgain",
    "edit.cannotDeleteRoute",
    "edit.routeMatchingBusy",
    "edit.deleteRoute",
    "edit.thisDeletesTheSavedGeojsonGpx",
    "edit.confirmationInterrupted",
    "edit.routeDeletionFailed",
    "edit.displayUpdateFailed",
    "edit.routeDeleteNetworkError",
    "edit.editRouteVisibilitySettings",
    "edit.renameRoute",
    "edit.enterANewRouteName",
    "edit.enterANameForTheNew",
    "edit.dropPlacedPins",
    "edit.noPinsYetDropPlacedPins",
    "edit.dragToReorder",
    "edit.removeFromRoute",
    "edit.queued",
    "edit.routeSaving",
    "edit.restoreChronologicalPinOrder",
    "edit.chronological",
    "edit.undoLastRoutePinChange",
    "edit.routeEditAction",
    "edit.backToEditing",
    "edit.importOrSaveBusy",
    "edit.finishBeforeViewing",
    "edit.presetBusy",
    "edit.waitForSavingToFinish",
    "edit.deleteSelectedPins",
    "edit.loadingDrivePhotos",
    "edit.checkingDrive",
    "edit.removeSinglePhotoFirst",
    "edit.applyingPreset",
    "edit.checkingDestination",
    "edit.waitForPhotoProcessingToFinish",
    "edit.closeCsvBeforePhotos",
    "edit.closeGeoPinsBeforePhotos",
    "edit.closeGeoRoutesBeforePhotos",
    "edit.checkingPhotos",
    "edit.canceling",
    "edit.preparationComplete",
    "edit.convertingHeic",
    "edit.readingLocation",
    "edit.preparingPreview",
    "edit.chooseAudioUpTo200Mb",
    "edit.chooseM4AMp3OrWav",
    "edit.cannotUseAnEmptyAudioFile",
    "edit.audioImportCanceled",
    "edit.reselectDriveAudio",
    "edit.thisBrowserCannotLoadDriveAudio",
    "edit.retryEditedAudio",
    "edit.couldNotStartAudioImport",
    "edit.audio",
    "edit.checkingDriveAudio",
    "edit.chooseOneAudioFile",
    "edit.noAudioAwaitingImport",
    "edit.loadLargeAudioFile",
    "edit.largeAudioWarning",
    "edit.continue",
    "edit.editLongRecording",
    "edit.longAudioWarning",
    "edit.confirmAudioReplacement",
    "edit.confirmAddingAudio",
    "edit.reviewAudioPin",
    "edit.saveOnlyAudioToThisPin",
    "edit.audioLocationHelp",
    "edit.audioSavedCleanupPending",
    "edit.driveAudioRetry",
    "edit.couldNotCheckDriveAudioInbox",
    "edit.photoPreparationFailed",
    "edit.couldNotPreparePhoto",
    "edit.chooseOnePhotoToAdd",
    "edit.thisPinAlreadyHasAPhoto",
    "edit.missingPhotoTarget",
    "edit.folderCheckFailed",
    "edit.choose1To20Photos",
    "edit.couldNotVerifyTheDriveFolder",
    "edit.chooseAStorageFolder",
    "edit.chooseUpTo20Photos",
    "edit.checkPhotoDefaults",
    "edit.couldNotStartPhotoImport",
    "edit.couldNotVerifyPhotoDefaults",
    "edit.couldNotStartAddingAPhoto",
    "edit.choosePreset",
    "edit.loadingPresets",
    "edit.noActivePresets",
    "edit.presetLoadRetry",
    "edit.presetApplyFailed",
    "edit.preparingImport",
    "edit.addBusy",
    "edit.importBusy",
    "edit.finishImportBeforeAdd",
    "edit.selectedPhoto",
    "edit.usePhotoGps",
    "edit.mapPlacementHelp",
    "edit.unplacedHelp",
    "edit.copiedUrl",
    "edit.copyFailed",
    "edit.none",
    "edit.deletedRoute",
    "edit.working",
    "edit.enabled",
    "edit.disabledSharingStopped",
    "edit.disableSharing",
    "edit.enableSharing",
    "edit.invalidShareUrl",
    "edit.couldNotLoadShareLinks",
    "edit.couldNotPrepareDriveMediaStorage",
    "edit.discardYourInput",
    "edit.unsavedInputCannotBeRestored",
    "edit.discard",
    "edit.reopenEditor",
    "edit.concurrentUpdate",
    "edit.previousSaveUncertain",
    "edit.positionSaveRetry",
    "edit.draftSaveRetry",
    "edit.savingPinPleaseWait",
    "edit.titleIsRequired",
    "edit.savingPin",
    "edit.updateFailed",
    "edit.couldNotUpdatePin",
    "edit.pinSaved",
    "edit.photoNameSyncIncomplete",
    "edit.deleting",
    "edit.cleaningUpPhotosAndAudio",
    "edit.cleaningUp",
    "edit.cleanupStopped",
    "edit.checkYourPhotoAndAudioFolders",
    "edit.aPinWithTheSameId",
    "edit.cleanupPending",
    "edit.cleanupComplete",
    "edit.noPinsNeedCleanup",
    "edit.resumeCleanup",
    "edit.couldNotConfirmCleanup",
    "edit.noNeedToDeletePinsAgain",
    "edit.resumeCleanupOfDeletedPins",
    "edit.cleanupWarning",
    "edit.resume",
    "edit.previousPhotosKept",
    "edit.photoOrAudioCleanupIsIncomplete",
    "edit.cleanupPendingForDeletedPins",
    "edit.cleanupRecovery",
    "edit.someDeletionsFailed",
    "edit.bulkDeletionFailed",
    "edit.couldNotDeletePin",
    "edit.pinNotFoundReloadThePage",
    "edit.couldNotSaveLocation",
    "edit.unplacePins",
    "edit.reselectPins",
    "edit.someChangesFailed",
    "edit.untitledCopy",
    "edit.couldNotDuplicatePin",
    "edit.duplicatePinsInEditModeOnly",
    "edit.duplicationFailed",
    "edit.pasteLocation",
    "edit.duplicateLocation",
    "edit.couldNotChangePin",
    "edit.couldNotMovePin",
    "edit.placementMarker",
    "edit.dragToMoveWithPlaceFocused",
    "edit.startTheAudioImportAgain",
    "edit.checkPreviousPhotoSave",
    "edit.previousDetailsWarning",
    "edit.continueWithPreviousDetails",
    "edit.saveFailed",
    "edit.previousSaveConfirmed",
    "edit.previousSaveDisplayed",
    "edit.waitForHeicConversionToFinish",
    "edit.heicSaveBlocked",
    "edit.photoIsNotReady",
    "edit.audioNoGps",
    "edit.checkTheAudioPinDetails",
    "edit.waitForTheImportToFinish",
    "edit.reselectPhotoLocation",
    "edit.couldNotPlacePin",
    "edit.clearSearchAndFiltersBeforeReordering",
    "edit.chooseManualOrderToReorderPins",
    "edit.thisBrowserCannotConvertHeic",
    "edit.heicJpegFailed",
    "edit.couldNotReadCaptureTime",
    "edit.exifReadFailed",
    "edit.convertingHeicPhoto",
    "edit.heicConversionFailedChooseAnotherPhoto",
    "edit.locationReadFromPhoto",
    "edit.noGpsDataChooseALocation",
    "edit.unsupportedGpsFormat",
    "edit.invalidGps",
    "edit.couldNotReadPhotoLocation",
    "edit.savingUpload",
    "edit.captureTimeUnavailable",
    "edit.exifNewPhotoOnly",
    "edit.readyTime",
    "edit.colorSummary",
    "edit.iconSummary",
    "edit.tagSummary",
    "edit.tagSeparator",
    "edit.presetCount",
    "edit.confirmPresetDelete",
    "edit.reopenManager",
    "edit.placedSelection",
    "edit.bulkCount",
    "edit.bulkUpdated",
    "edit.checkInput",
    "edit.pinCopied",
    "edit.addToGroup",
    "edit.addedCount",
    "edit.renameOnUpdate",
    "edit.keepOnUpdate",
    "edit.renameOnSave",
    "edit.keepOnSave",
    "edit.couldNotSaveSettingsDetails",
    "edit.couldNotCreateShareLinkDetails",
    "edit.couldNotUpdateShareLinkDetails",
    "edit.couldNotDeleteShareLinkDetails",
    "edit.routeSaveUnconfirmed",
    "edit.routeSaveRecovery",
    "edit.routeDeleteUnconfirmed",
    "edit.routeDeleteRecovery",
    "edit.couldNotLoadShareLinksDetails",
    "edit.targetPin",
    "edit.deleteTrack",
    "edit.deleteGroup",
    "edit.bulkDeleteConfirm",
    "edit.openFolder",
    "edit.presetApplied",
    "edit.locationCount",
    "edit.visibleRoutes",
    "edit.restoredRoutes",
    "edit.removeUrl",
    "edit.qrAlt",
    "edit.copy",
    "edit.changePhotoNameSyncInSettings",
    "edit.noSubfoldersHere",
    "edit.couldNotLoadFolders",
    "edit.qrFallback",
    "edit.noTagsYet",
    "edit.noRoutesAvailable",
    "edit.loadingShareLinks",
    "edit.noShareLinksYet",
    "edit.shareScopeUnverified",
    "edit.shareRecordsInvalid",
    "edit.deletedPinCleanup",
    "edit.cleanupSettingsHelp",
    "edit.viewOnMap",
    "edit.cleanupCount",
    "edit.retainedPhotos",
    "edit.remainingCleanup",
    "edit.failedDeletes",
    "edit.couldNotDuplicatePinDetails",
    "edit.clearPositions",
    "edit.failedUpdates",
    "edit.unplacedCount",
    "edit.duplicateHereNotice",
    "edit.duplicateMap",
    "edit.pasteMap",
    "edit.pasteUnplaced",
    "edit.createUnplaced",
    "edit.approxDistance",
    "edit.unconfirmedUpdate",
    "edit.unconfirmedCreation",
    "edit.rootFolder",
    "edit.undo",
    "edit.shareRouteEntry",
    "edit.shareRouteSeparator",
    "edit.shareLinkSummary",
    "edit.audio.redo",
    "edit.audio.reset",
    "edit.audio.closeTrim",
    "edit.audio.startHere",
    "edit.audio.endHere",
    "edit.audio.mono",
    "edit.audio.stereo",
    "edit.audio.unavailable",
    "edit.audio.title",
    "edit.audio.close",
    "edit.audio.editor",
    "edit.audio.openHelp",
    "edit.audio.choose",
    "edit.audio.range",
    "edit.audio.fullWave",
    "edit.audio.overview",
    "edit.audio.playhead",
    "edit.audio.controls",
    "edit.audio.rewind",
    "edit.audio.playFull",
    "edit.audio.position",
    "edit.audio.total",
    "edit.audio.detailWave",
    "edit.audio.detail",
    "edit.audio.move",
    "edit.audio.start",
    "edit.audio.end",
    "edit.audio.rangeHelp",
    "edit.audio.timeHelp",
    "edit.audio.rangeControls",
    "edit.audio.duration",
    "edit.audio.startTime",
    "edit.audio.endTime",
    "edit.audio.actions",
    "edit.audio.playSelection",
    "edit.audio.encode",
    "edit.audio.cancel",
    "edit.audio.volume",
    "edit.audio.auto",
    "edit.audio.target",
    "edit.audio.quieter",
    "edit.audio.low",
    "edit.audio.normal",
    "edit.audio.louder",
    "edit.audio.high",
    "edit.audio.gain",
    "edit.audio.resetGain",
    "edit.audio.result",
    "edit.audio.preview",
    "edit.audio.use",
    "edit.audio.adjust",
    "edit.audio.help",
    "edit.audio.closeHelp",
    "edit.audio.icons",
    "edit.audio.folder",
    "edit.audio.back",
    "edit.audio.toggle",
    "edit.audio.toggleHelp",
    "edit.audio.startHelp",
    "edit.audio.endHelp",
    "edit.audio.arrows",
    "edit.audio.length",
    "edit.audio.check",
    "edit.audio.encodeHelp",
    "edit.audio.dismiss",
    "edit.audio.settings",
    "edit.audio.adjustHelp",
    "edit.audio.waveHelp",
    "edit.audio.drag",
    "edit.audio.resize",
    "edit.audio.enterTime",
    "edit.audio.autoHelp",
    "edit.audio.levelHelp",
    "edit.audio.trim",
    "edit.audio.limits",
    "edit.audio.wait",
    "edit.audio.privacy",
    "edit.audio.warning",
    "edit.audio.channels",
    "edit.audio.sliceFailed",
    "edit.audio.gainFailed",
    "edit.audio.invalidSettings",
    "edit.audio.invalidEnabled",
    "edit.audio.invalidPreset",
    "edit.audio.invalidGain",
    "edit.audio.invalidFile",
    "edit.audio.tooLarge",
    "edit.audio.readFailed",
    "edit.audio.unsupported",
    "edit.audio.decodeFailed",
    "edit.audio.invalidAudio",
    "edit.audio.tooLong",
    "edit.audio.tooShort",
    "edit.audio.playFailed",
    "edit.audio.convertChannels",
    "edit.audio.encodeFailed",
    "edit.audio.resultInvalid",
    "edit.audio.useFailed",
    "edit.audio.stopped",
    "edit.audio.playingFull",
    "edit.audio.playingSelection",
    "edit.audio.paused",
    "edit.audio.stopFull",
    "edit.audio.stopSelection",
    "edit.audio.analyzing",
    "edit.audio.encoding",
    "edit.audio.mock",
    "edit.audio.rangeValue",
    "edit.audio.startValue",
    "edit.audio.endValue",
    "edit.audio.import.invalidFile",
    "edit.audio.import.unsupported",
    "edit.audio.import.empty",
    "edit.audio.import.driveInvalid",
    "edit.audio.import.invalidResult",
    "edit.audio.import.unavailable",
    "edit.audio.import.cancelled",
    "edit.audio.import.tooLarge",
    "edit.audio.import.driveUnsupported",
    "edit.audio.import.location",
    "edit.audio.import.target",
    "edit.audio.import.invalidDraft",
    "edit.audio.import.required",
    "edit.audio.import.fixedLocation",
    "edit.audio.import.saveFailed",
    "edit.audio.import.cleanup",
    "edit.audio.import.noRetry"
  ],
  "shared": [
    "shared.sort",
    "shared.help",
    "shared.dark",
    "shared.search",
    "shared.filters",
    "shared.newest",
    "shared.oldest",
    "shared.sortTitle",
    "shared.colorFilter",
    "shared.tagFilter",
    "shared.clear",
    "shared.resetHint",
    "shared.reset",
    "shared.colors",
    "shared.tags",
    "shared.panel",
    "shared.tabs",
    "shared.pins",
    "shared.routes",
    "shared.resize",
    "shared.expand",
    "shared.routeHint",
    "shared.collapseList",
    "shared.intro",
    "shared.readOnly",
    "shared.permissions",
    "shared.openPin",
    "shared.play",
    "shared.retry",
    "shared.searchHelp",
    "shared.filterHelp",
    "shared.routeHelp",
    "shared.keyboard",
    "shared.shortcuts",
    "shared.note",
    "shared.scope",
    "shared.moreMaps",
    "shared.providers",
    "shared.close",
    "shared.image",
    "shared.fullPhoto",
    "shared.default",
    "shared.photo",
    "shared.food",
    "shared.hotel",
    "shared.nature",
    "shared.shop",
    "shared.transit",
    "shared.loadingPhoto",
    "shared.light",
    "shared.unnamed",
    "shared.event",
    "shared.unset",
    "shared.created",
    "shared.hidden",
    "shared.straight",
    "shared.road",
    "shared.distance",
    "shared.points",
    "shared.method",
    "shared.noTags",
    "shared.noColors",
    "shared.network",
    "shared.mapLoadError",
    "shared.tooLarge",
    "shared.revoked",
    "shared.loading",
    "shared.missing",
    "shared.empty",
    "shared.fromPins",
    "shared.members",
    "shared.visible",
    "shared.hideRoute",
    "shared.showRoute",
    "shared.collapse",
    "shared.noRoutes",
    "shared.routeError",
    "shared.pinError",
    "shared.noMatches",
    "shared.openList",
    "shared.noPlace",
    "shared.searching",
    "shared.offline",
    "shared.pin",
    "shared.viewPhoto",
    "shared.marker",
    "shared.details",
    "shared.filterTag",
    "shared.findColor",
    "shared.filterColor",
    "shared.openRoute",
    "shared.closeRoute",
    "shared.fit",
    "shared.mode",
    "shared.track",
    "shared.trackPoints",
    "shared.stops",
    "shared.summary",
    "shared.straightSummary",
    "shared.place",
    "shared.language"
  ],
  "import": [
    "import.preview.review",
    "import.preview.saving",
    "import.preview.saved",
    "import.preview.failed",
    "import.preview.photo",
    "import.preview.loadingPresets",
    "import.preview.noPresets",
    "import.preview.presetFailure",
    "import.preview.presetApply",
    "import.preview.preparing",
    "import.preview.ready",
    "import.preview.running",
    "import.preview.cancelling",
    "import.preview.cancelled",
    "import.preview.partial",
    "import.preview.remove",
    "import.preview.edit",
    "import.preview.contact",
    "import.preview.unknown",
    "import.match.exact",
    "import.match.interpolated",
    "import.match.endpoint",
    "import.match.gps",
    "import.match.missing",
    "import.match.invalid",
    "import.match.untimed",
    "import.match.outside",
    "import.match.gap",
    "import.match.multiple",
    "import.match.check",
    "import.match.noTime",
    "import.match.largeGap",
    "import.match.duplicate",
    "import.match.reversed",
    "import.match.overlap",
    "import.match.unknownTime",
    "import.match.count.total",
    "import.match.count.matched",
    "import.match.count.exact",
    "import.match.count.interpolated",
    "import.match.count.endpoint",
    "import.match.count.gps",
    "import.match.count.invalid",
    "import.match.count.outside",
    "import.match.count.gap",
    "import.match.count.ambiguous",
    "import.match.count.bad",
    "import.match.excluded",
    "import.match.untitled",
    "import.match.empty",
    "import.match.busy",
    "import.match.stale",
    "import.match.success",
    "import.match.choose",
    "import.match.settings",
    "import.match.instructions",
    "import.match.noRoutes",
    "import.preview.apply",
    "import.preview.unplaced",
    "import.preview.item",
    "import.preview.image",
    "import.preview.waiting",
    "import.preview.retry",
    "import.preview.noRetry",
    "import.preview.cancelledNote",
    "import.preview.resume",
    "import.preview.start",
    "import.preview.close",
    "import.preview.discard",
    "import.preview.discardClose",
    "import.preview.pin",
    "import.preview.title",
    "import.preview.captured",
    "import.preview.invalid",
    "import.preview.operationFailed",
    "import.preview.wait",
    "import.preview.mismatch",
    "import.preview.empty",
    "import.preview.state",
    "import.preview.busy",
    "import.preview.otherBusy",
    "import.preview.csv",
    "import.preview.event",
    "import.preview.geo",
    "import.drive.access",
    "import.drive.root",
    "import.drive.folder",
    "import.drive.open",
    "import.drive.list",
    "import.drive.outside",
    "import.drive.overflow",
    "import.drive.photo",
    "import.drive.openPhoto",
    "import.drive.outsidePhoto",
    "import.drive.format",
    "import.drive.size",
    "import.drive.read",
    "import.drive.convert",
    "import.drive.required",
    "import.drive.limit",
    "import.drive.duplicate",
    "import.drive.total",
    "import.drive.selection",
    "import.drive.loading",
    "import.drive.cancelled",
    "import.drive.start",
    "import.drive.response",
    "import.drive.destination",
    "import.drive.storageMissing",
    "import.drive.storageDuplicates",
    "import.drive.storageConflict",
    "import.drive.storageParent",
    "import.drive.storageCreate",
    "import.drive.imported",
    "import.drive.emptyNew",
    "import.drive.empty",
    "import.drive.select",
    "import.drive.minimum",
    "import.drive.busy",
    "import.drive.checking",
    "import.drive.cleared",
    "import.drive.handoff",
    "import.photo.unsupported",
    "import.photo.convert",
    "import.photo.prepare",
    "import.photo.preview",
    "import.photo.file",
    "import.field.title",
    "import.field.titleLimit",
    "import.field.descriptionLimit",
    "import.field.coordinates",
    "import.field.tagLimit",
    "import.field.url",
    "import.field.chooseColor",
    "import.field.chooseIcon",
    "import.field.chooseStatus",
    "import.field.date",
    "import.field.item",
    "import.photo.missing",
    "import.photo.remove",
    "import.photo.invalid",
    "import.history.help",
    "import.save.id",
    "import.save.unavailable",
    "import.save.retry",
    "import.save.busy",
    "import.save.managed",
    "import.save.select",
    "import.save.previous",
    "import.save.display",
    "import.save.verify",
    "import.save.sharing",
    "import.save.checkSharing",
    "import.save.copy",
    "import.save.finalize",
    "import.save.linked",
    "import.save.createFolder",
    "import.save.folders",
    "import.save.move",
    "import.save.moveUnknown",
    "import.save.afterMove",
    "import.save.pinRetry",
    "import.save.target",
    "import.save.attached",
    "import.save.changed",
    "import.save.displayCopy",
    "import.save.attachMove",
    "import.save.attach",
    "import.save.photo",
    "import.save.photoConflict",
    "import.save.photoRecovery",
    "import.save.pinUnavailable",
    "import.save.retryPin",
    "import.save.pin",
    "import.photo.init",
    "import.photo.busy",
    "import.photo.single",
    "import.photo.destination",
    "import.photo.prepareAgain",
    "import.photo.match",
    "import.photo.review",
    "import.photo.attach",
    "import.photo.device",
    "import.match.options",
    "import.match.photos",
    "import.match.reload",
    "import.match.time",
    "import.match.required",
    "import.match.coordinates",
    "import.match.locked",
    "import.match.selection",
    "import.match.result",
    "import.match.failure",
    "import.csv.empty",
    "import.csv.characters",
    "import.csv.afterQuote",
    "import.csv.quote",
    "import.csv.openQuote",
    "import.csv.colorCode",
    "import.csv.colorId",
    "import.csv.colorName",
    "import.csv.iconId",
    "import.csv.iconName",
    "import.csv.header",
    "import.csv.rows",
    "import.csv.rowArray",
    "import.field.list",
    "import.field.tags",
    "import.field.links",
    "import.field.event",
    "import.field.location",
    "import.field.color",
    "import.field.icon",
    "import.field.status",
    "import.field.schema",
    "import.field.input",
    "import.geo.object",
    "import.geo.collection",
    "import.geo.schema",
    "import.geo.crs",
    "import.geo.array",
    "import.geo.required",
    "import.geo.empty",
    "import.geo.characters",
    "import.geo.syntax",
    "import.geo.geometry",
    "import.geo.coordinates",
    "import.geo.point",
    "import.geo.featureFormat",
    "import.geo.type",
    "import.geo.properties",
    "import.geo.values",
    "import.geo.exportCoordinates",
    "import.csv.file",
    "import.csv.size",
    "import.csv.limit",
    "import.csv.headers",
    "import.csv.required",
    "import.csv.read",
    "import.csv.invalid",
    "import.csv.edit",
    "import.csv.busy",
    "import.csv.wait",
    "import.csv.zero",
    "import.csv.exportError",
    "import.csv.referenceBusy",
    "import.csv.reference",
    "import.csv.referenceError",
    "import.csv.otherBusy",
    "import.csv.close",
    "import.csv.noPins",
    "import.geo.file",
    "import.geo.size",
    "import.geo.limit",
    "import.geo.version",
    "import.geo.read",
    "import.geo.invalid",
    "import.geo.edit",
    "import.geo.busy",
    "import.geo.wait",
    "import.geo.zero",
    "import.geo.exportError",
    "import.geo.close",
    "import.track.filename",
    "import.track.metadata",
    "import.track.coordinates",
    "import.track.elevation",
    "import.track.times",
    "import.track.timeConflict",
    "import.track.timestamp",
    "import.track.empty",
    "import.track.segments",
    "import.track.points",
    "import.track.feature",
    "import.track.pins",
    "import.track.geometry",
    "import.track.multi",
    "import.track.max",
    "import.gpx.parse",
    "import.gpx.root",
    "import.gpx.namespace",
    "import.gpx.version",
    "import.gpx.mismatch",
    "import.gpx.large",
    "import.gpx.characters",
    "import.gpx.xml",
    "import.gpx.empty",
    "import.gpx.point",
    "import.gpx.height",
    "import.gpx.timestamp",
    "import.gpx.points",
    "import.gpx.required",
    "import.gpx.metadata",
    "import.gpx.result",
    "import.gpx.max",
    "import.track.size",
    "import.track.point",
    "import.track.route",
    "import.track.segmentLimit",
    "import.track.pointLimit",
    "import.track.sourceLimit",
    "import.track.routeLimit",
    "import.track.zone",
    "import.track.invalid",
    "import.gpx.file",
    "import.gpx.size",
    "import.gpx.read",
    "import.gpx.unsafe",
    "import.gpx.content",
    "import.gpx.syntax",
    "import.gpx.format",
    "import.gpx.unsupported",
    "import.gpx.filename",
    "import.gpx.coordinates",
    "import.gpx.elevation",
    "import.gpx.zone",
    "import.gpx.routes",
    "import.gpx.route",
    "import.gpx.sourceLimit",
    "import.gpx.routeLimit",
    "import.gpx.invalid",
    "import.track.preview",
    "import.track.loading",
    "import.track.saving",
    "import.track.idle",
    "import.track.loaded",
    "import.track.edit",
    "import.track.close",
    "import.gpx.loading",
    "import.gpx.saving",
    "import.gpx.idle",
    "import.gpx.loaded",
    "import.gpx.edit",
    "import.gpx.close",
    "import.track.setup",
    "import.track.busy",
    "import.track.conflict",
    "import.track.limit",
    "import.track.discard",
    "import.track.storage",
    "import.track.check",
    "import.track.failed",
    "import.track.savingNow",
    "import.track.import",
    "import.track.duplicate",
    "import.track.saved",
    "import.route.none",
    "import.route.all",
    "import.route.busy",
    "import.route.members",
    "import.route.order",
    "import.route.reorder",
    "import.route.menu",
    "import.preview.pins",
    "import.preview.photos",
    "import.preview.result",
    "import.match.points",
    "import.match.apply",
    "import.match.appliedStatus",
    "import.match.applySelected",
    "import.preview.alt",
    "import.preview.csvCount",
    "import.preview.geojsonCount",
    "import.palette.red",
    "import.palette.pink",
    "import.palette.purple",
    "import.palette.indigo",
    "import.palette.blue",
    "import.palette.cyan",
    "import.palette.teal",
    "import.palette.green",
    "import.palette.lime",
    "import.palette.yellow",
    "import.palette.orange",
    "import.palette.deep_orange",
    "import.palette.brown",
    "import.palette.gray",
    "import.palette.black",
    "import.palette.default",
    "import.palette.photo",
    "import.palette.food",
    "import.palette.hotel",
    "import.palette.nature",
    "import.palette.shop",
    "import.palette.transit",
    "import.palette.warning",
    "import.drive.choose",
    "import.drive.count",
    "import.drive.skipped",
    "import.drive.selected",
    "import.drive.bytes",
    "import.drive.load",
    "import.drive.progress",
    "import.drive.current",
    "import.drive.diagnostic",
    "import.drive.deselected",
    "import.field.empty",
    "import.field.prepare",
    "import.field.waiting",
    "import.photo.count",
    "import.photo.target",
    "import.csv.duplicate",
    "import.csv.missing",
    "import.csv.ignored",
    "import.csv.rowId",
    "import.csv.row",
    "import.csv.max",
    "import.csv.invalidItem",
    "import.geojson.featureId",
    "import.geojson.feature",
    "import.geojson.max",
    "import.geojson.invalidItem",
    "import.csv.exported",
    "import.csv.loaded",
    "import.geojson.exported",
    "import.geojson.loaded",
    "import.track.geoStats",
    "import.track.stats",
    "import.track.compression",
    "import.track.interval",
    "import.track.separator",
    "import.gpx.ignored",
    "import.gpx.emptySegment",
    "import.gpx.untimed",
    "import.gpx.flat",
    "import.track.elevationRange",
    "import.track.part",
    "import.track.summary",
    "import.track.stopped",
    "import.track.progress",
    "import.track.savedRoutes",
    "import.route.memberFailure",
    "import.route.orderFailure",
    "import.preview.complete",
    "import.photo.add",
    "import.match.option",
    "import.track.range",
    "import.track.state"
  ],
  "server": [
    "server.error.MIGRATION_INTERRUPTED",
    "server.error.SETUP_INTERRUPTED",
    "server.error.SETUP_INVALID",
    "server.journey.profile",
    "server.journey.history",
    "server.journey.stops",
    "server.journey.plans",
    "server.error.JOURNEY_NOT_SHARED",
    "server.error.JOURNEY_INVALID",
    "server.error.JOURNEY_STORAGE",
    "server.error.JOURNEY_CONFLICT",
    "server.error.JOURNEY_SOURCE_CHANGED",
    "server.error.JOURNEY_REQUEST_MISMATCH",
    "server.error.JOURNEY_ACCESS_DENIED",
    "server.menu.settings",
    "server.menu.setup",
    "server.menu.url",
    "server.menu.key",
    "server.menu.language",
    "server.menu.notes",
    "server.menu.reopen",
    "server.menu.failed",
    "server.menu.required",
    "server.menu.problem",
    "server.setup.stopped",
    "server.setup.missing",
    "server.setup.confirm",
    "server.setup.layout",
    "server.setup.done",
    "server.setup.next",
    "server.config.folder",
    "server.config.rename",
    "server.config.key",
    "server.config.web",
    "server.config.edit",
    "server.url.prompt",
    "server.url.instructions",
    "server.url.saved",
    "server.url.configured",
    "server.url.cleared",
    "server.url.unavailable",
    "server.url.deploy",
    "server.url.confirm",
    "server.url.regenerated",
    "server.url.share",
    "server.notes.owner",
    "server.notes.stopped",
    "server.notes.none",
    "server.notes.complete",
    "server.notes.summary",
    "server.notes.confirm",
    "server.notes.layout",
    "server.notes.changed",
    "server.notes.timestamp",
    "server.notes.title",
    "server.notes.description",
    "server.notes.latitude",
    "server.notes.longitude",
    "server.notes.pinColor",
    "server.notes.fileId",
    "server.notes.imageUrl",
    "server.notes.id",
    "server.notes.referenceUrls",
    "server.notes.status",
    "server.notes.tags",
    "server.notes.eventAt",
    "server.notes.updatedAt",
    "server.notes.icon",
    "server.notes.audioId",
    "server.migration.summary",
    "server.migration.none",
    "server.migration.review",
    "server.migration.confirm",
    "server.migration.interrupted",
    "server.migration.done",
    "server.migration.layout",
    "server.migration.missing",
    "server.migration.audio",
    "server.migration.formula",
    "server.migration.duplicate",
    "server.migration.changed",
    "server.migration.replaced",
    "server.migration.verify",
    "server.configMissing",
    "server.history",
    "server.error.SPREADSHEET_MUTATION_BUSY",
    "server.error.PIN_DELETE_CONFLICT",
    "server.error.PIN_DELETE_PRECHECK_FAILED",
    "server.error.PIN_DELETE_PHOTO_CONFLICT",
    "server.error.PIN_CLEANUP_TARGET_INVALID",
    "server.error.PIN_PHOTO_RESELECT",
    "server.error.PIN_HISTORY_UNAVAILABLE",
    "server.error.PIN_ADD_FAILED",
    "server.error.PIN_SELECTION_INVALID",
    "server.error.SHARE_ROUTE_TARGETS_INVALID",
    "server.error.SHARED_PAYLOAD_TOO_LARGE",
    "server.error.DRIVE_FOLDER_MISSING",
    "server.error.PRESET_NAME_REQUIRED",
    "server.error.PRESET_NAME_TOO_LONG",
    "server.error.PRESET_TAGS_MODE_INVALID",
    "server.error.PRESET_COLOR_MODE_INVALID",
    "server.error.PRESET_ICON_MODE_INVALID",
    "server.error.PRESET_STATUS_MODE_INVALID",
    "server.error.PRESET_NO_CHANGES",
    "server.error.PRESET_TAG_LIMIT",
    "server.error.PRESET_COLOR_INVALID",
    "server.error.PRESET_ICON_INVALID",
    "server.error.PRESET_STATUS_INVALID",
    "server.error.PRESET_STATUS_REQUIRED",
    "server.error.PRESET_NOT_FOUND",
    "server.error.PRESET_LIMIT",
    "server.error.PRESET_ID_REQUIRED",
    "server.error.PRESET_ORDER_INVALID",
    "server.error.PRESET_DUPLICATE_ID",
    "server.error.PRESET_ORDER_MISMATCH",
    "server.error.INVALID_IMPORT_PAYLOAD",
    "server.error.INVALID_AUDIO_PAYLOAD",
    "server.error.INVALID_IDEMPOTENCY_KEY",
    "server.error.IDEMPOTENCY_PAYLOAD_CONFLICT",
    "server.error.IMPORT_ITEM_IN_PROGRESS",
    "server.error.IMPORT_ITEM_LEASE_LOST",
    "server.error.PIN_PHOTO_PROTECTION_UNAVAILABLE",
    "server.error.PIN_AUDIO_TARGET_NOT_FOUND",
    "server.error.PIN_AUDIO_ALREADY_ATTACHED",
    "server.error.PIN_AUDIO_MISSING",
    "server.error.IMPORT_AUDIO_SOURCE_INVALID",
    "server.error.IMPORT_AUDIO_SOURCE_CHECK_FAILED",
    "server.error.IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED",
    "server.error.IMPORT_AUDIO_FILE_INVALID",
    "server.error.IMPORT_AUDIO_FILE_SAVE_FAILED",
    "server.error.IMPORT_AUDIO_MAP_UPDATE_FAILED",
    "server.error.IMPORT_AUDIO_CLEANUP_FAILED",
    "server.error.PIN_AUDIO_NOT_FOUND",
    "server.error.IMPORT_ITEM_SAVE_FAILED",
    "server.error.DRIVE_MEDIA_ACCESS_DENIED",
    "server.error.DRIVE_MEDIA_ROOT_MISSING",
    "server.error.DRIVE_MEDIA_KIND_INVALID",
    "server.error.DRIVE_MEDIA_STRUCTURE_AMBIGUOUS",
    "server.error.DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT",
    "server.error.DRIVE_MEDIA_STRUCTURE_PARENT_INVALID",
    "server.error.DRIVE_MEDIA_STRUCTURE_FAILED",
    "server.error.DRIVE_MEDIA_INBOX_READ_FAILED",
    "server.error.DRIVE_MEDIA_INBOX_TOO_LARGE",
    "server.error.DRIVE_AUDIO_FILE_ID_INVALID",
    "server.error.DRIVE_AUDIO_FILE_NOT_FOUND",
    "server.error.DRIVE_AUDIO_FILE_OUTSIDE_INBOX",
    "server.error.DRIVE_AUDIO_FILE_TYPE_UNSUPPORTED",
    "server.error.DRIVE_AUDIO_FILE_EMPTY",
    "server.error.DRIVE_AUDIO_FILE_TOO_LARGE",
    "server.error.DRIVE_AUDIO_FILE_READ_FAILED",
    "server.error.TRACK_REVISION_PAYLOAD_CONFLICT",
    "server.error.TRACK_NOT_FOUND",
    "server.error.TRACK_SHEETS_MISSING",
    "server.error.TRACK_METADATA_UPDATE_FAILED",
    "server.error.TRACK_METADATA_DELETE_FAILED",
    "server.error.TRACK_SEGMENTS_DELETE_FAILED",
    "server.error.TRACK_SHARE_REFERENCES_DELETE_FAILED"
  ]
};

// The builder also runs these checks on the source dictionaries.
function dtpVariables_(id, message) {
  function signature(text) {
    if (typeof text !== 'string' || !text.trim()) throw new Error('Invalid i18n text: ' + id);
    const variable = /\{[A-Za-z_]\w*\}/g;
    if (/[{}]/.test(text.replace(variable, ''))) throw new Error('Invalid i18n variable: ' + id);
    return (text.match(variable) || []).sort().join('');
  }
  if (typeof message === 'string') return signature(message);
  if (!message || typeof message !== 'object' || Array.isArray(message)
      || Object.keys(message).length !== 2 || !Object.prototype.hasOwnProperty.call(message, 'one')
      || !Object.prototype.hasOwnProperty.call(message, 'other')) {
    throw new Error('Invalid i18n plural: ' + id);
  }
  const variables = signature(message.one);
  if (!variables.includes('{count}') || variables !== signature(message.other)) {
    throw new Error('Inconsistent i18n plural variables: ' + id);
  }
  return variables;
}

function dtpMessageTable_(rows, english) {
  if (!Array.isArray(rows)) throw new Error('Expected an i18n entry list');
  const table = Object.create(null);
  for (const row of rows) {
    if (!Array.isArray(row) || row.length !== 2) throw new Error('Invalid i18n entry');
    const [id, message] = row;
    if (typeof id !== 'string' || !/^[A-Za-z][\w-]*(?:\.[A-Za-z][\w-]*)*$/.test(id)) {
      throw new Error('Invalid i18n ID');
    }
    if (id in table) throw new Error('Duplicate i18n ID: ' + id);
    const variables = dtpVariables_(id, message);
    if (english) {
      if (!Object.prototype.hasOwnProperty.call(english, id)) throw new Error('Unknown i18n ID: ' + id);
      if (variables !== dtpVariables_(id, english[id])) throw new Error('Different i18n variables: ' + id);
    }
    table[id] = message;
  }
  return table;
}

// Apps Script globals live for one execution. Validate the optional pack only once.
let dtpPack_;
function getLanguagePack_() {
  if (dtpPack_ !== undefined) return dtpPack_;
  dtpPack_ = null;
  try {
    if (typeof dtpLanguagePack_ !== 'function') return null;
    const pack = dtpLanguagePack_();
    if (!pack || typeof pack !== 'object' || Array.isArray(pack)) return null;
    const { language, label, messages } = pack;
    if (typeof language !== 'string' || !/^[a-z]{2,3}(?:-[A-Za-z0-9]{2,8})*$/.test(language)
        || language === 'en' || typeof label !== 'string' || !label.trim()) return null;
    const table = dtpMessageTable_(messages, DTP_ENGLISH_);
    if (messages.length) dtpPack_ = { language, label, messages: table };
  } catch (error) {
    // A missing or malformed optional pack must never prevent English startup.
    return null;
  }
  return dtpPack_;
}

function getMessages_(scope, language) {
  const groups = scope === 'edit' ? ['common', 'view', 'edit', 'import']
    : scope === 'view' ? ['common', 'view']
    : scope === 'shared' ? ['common', 'shared'] : null;
  if (!groups) throw new Error('Invalid i18n scope');
  const pack = language && language !== 'en' ? getLanguagePack_() : null;
  const messages = Object.create(null);
  for (const group of groups) {
    for (const id of DTP_MESSAGE_IDS_[group]) {
      messages[id] = pack && language === pack.language && pack.messages[id] || DTP_ENGLISH_[id];
    }
  }
  return messages;
}

// Safe for direct insertion as a JSON expression in a template script.
function getI18nJson_(scope) {
  const en = getMessages_(scope, 'en');
  const pack = getLanguagePack_();
  const bundle = { en, pack: null };
  if (pack) {
    const messages = Object.create(null);
    for (const id of Object.keys(en)) {
      if (id in pack.messages) messages[id] = pack.messages[id];
    }
    bundle.pack = { language: pack.language, label: pack.label, messages };
  }
  return JSON.stringify(bundle).replace(/[<>&\u2028\u2029]/g,
    character => '\\u' + character.charCodeAt(0).toString(16).padStart(4, '0'));
}

function translate_(id, params = {}, language = 'en') {
  if (!Object.prototype.hasOwnProperty.call(DTP_ENGLISH_, id)) return id;
  const pack = language === 'en' ? null : getLanguagePack_();
  const message = pack && language === pack.language && pack.messages[id] || DTP_ENGLISH_[id];
  const text = typeof message === 'string' ? message : Number(params.count) === 1 ? message.one : message.other;
  return text.replace(/\{([A-Za-z_]\w*)\}/g, (token, name) =>
    Object.prototype.hasOwnProperty.call(params, name) ? String(params[name]) : token);
}

// Web callers localize stable codes at display time. Keep a safe English
// fallback for older clients, independent of the spreadsheet user's settings.
function serverFailure_(code, params) {
  return { ok: false, errorCode: code, error: translate_('server.error.' + code, params) };
}

function normalizeIdentityEmail_(value) {
  const normalized = typeof value === 'string' ? value.trim().toLowerCase() : '';
  return /^[a-z0-9_][a-z0-9_+.'%-]*@[a-z0-9-]+(?:\.[a-z0-9-]+)+$/.test(normalized)
    && !/\.\.|\.@|@-|\.-|-(?:\.|$)/.test(normalized) ? normalized : '';
}

// A missing visitor identity must never borrow the deployment's authority.
function readIdentity_() {
  function email(getUser) {
    try {
      return normalizeIdentityEmail_(getUser().getEmail());
    } catch (_error) {
      return '';
    }
  }
  return {
    active: email(() => Session.getActiveUser()),
    effective: email(() => Session.getEffectiveUser())
  };
}

// Private to this execution. Compare the visitor and deployment separately:
// after redeployment they can agree with each other but not the installer.
function identityChecks_(identity, binding) {
  const { active, effective } = identity;
  const matchesEffective = !!active && active === effective;
  const effectiveMatchesInstaller = !!binding && !!effective && sha256Hex_(effective) === binding.installerHash;
  return {
    hasActive: !!active,
    matchesEffective,
    matchesInstaller: matchesEffective ? effectiveMatchesInstaller
      : !!binding && !!active && sha256Hex_(active) === binding.installerHash,
    effectiveMatchesInstaller
  };
}

const CONTAINER_KEY_ = 'DTP_CONTAINER_V1';
const CONTAINER_CHECK_KEY_ = 'DTP_CONTAINER_CHECK_V1';

function validContainerId_(value) {
  return typeof value === 'string' && /^[A-Za-z0-9_-]{1,200}$/.test(value);
}

// A separate checksum detects incomplete writes, deletion of either property
// and accidental edits. Script editors remain trusted. No client-supplied IDs.
function readContainerBinding_() {
  try {
    const properties = PropertiesService.getScriptProperties();
    const raw = properties.getProperty(CONTAINER_KEY_);
    const check = properties.getProperty(CONTAINER_CHECK_KEY_);
    if (raw === null && check === null) return null;
    if (typeof raw === 'string' && check === sha256Hex_(raw)) {
      const binding = JSON.parse(raw);
      if (validContainerId_(binding.scriptId) && binding.scriptId === ScriptApp.getScriptId()
          && validContainerId_(binding.spreadsheetId)
          && typeof binding.installerHash === 'string' && /^[a-f0-9]{64}$/.test(binding.installerHash)) {
        return binding;
      }
    }
  } catch (_error) {
    // Never expose provider errors or treat an unreadable binding as absent.
  }
  throw new Error('CONTAINER_UNAVAILABLE');
}

// Run manually once from the bound script editor, before deployment.
function bindContainer_() {
  if (arguments.length) throw new Error('CONTAINER_UNAVAILABLE');
  try {
    const result = withSpreadsheetMutationLock_(function() {
      if (readContainerBinding_() || hasInstallationRecord_()) return false;
      const identity = readIdentity_();
      if (!identity.active || identity.active !== identity.effective) return false;
      const scriptId = ScriptApp.getScriptId();
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const spreadsheetId = ss.getId();
      if (!validContainerId_(scriptId) || !validContainerId_(spreadsheetId)) return false;
      if (hasInstallationSheets_(ss) || setupAnchor_(ss) !== null) return false;
      const raw = JSON.stringify({ scriptId, spreadsheetId, installerHash: sha256Hex_(identity.active) });
      PropertiesService.getScriptProperties().setProperties({
        [CONTAINER_KEY_]: raw,
        [CONTAINER_CHECK_KEY_]: sha256Hex_(raw)
      });
      return JSON.stringify(readContainerBinding_()) === raw;
    });
    if (result === true) return true;
  } catch (_error) {
    // Do not retry or overwrite a possibly committed binding.
  }
  throw new Error('CONTAINER_UNAVAILABLE');
}

// A mode change is a private installation operation. No RPC writes these
// markers. A half-written transition or a surviving roster blocks legacy use.
const ACCESS_KEY_ = 'DTP_ACCESS_V1';
const WEB_SETUP_KEY_ = 'DTP_WEB_SETUP_V1';
const LEGACY_STOPPED_KEY_ = 'DTP_LEGACY_STOPPED_V1';
const MIGRATION_KEY_ = 'DTP_MIGRATION_V1';

function hasInstallationRecord_() {
  const properties = PropertiesService.getScriptProperties();
  return [ACCESS_KEY_, WEB_SETUP_KEY_, MIGRATION_KEY_, LEGACY_STOPPED_KEY_]
    .some(key => properties.getProperty(key) !== null);
}

function hasInstallationSheets_(ss) {
  return !!ss.getSheetByName('members') || !!ss.getSheetByName('pin_owners') || readAccessConfig_(ss).marker !== null;
}

function readAccessConfig_(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  const access = { key: '', marker: null };
  const last = sheet ? sheet.getLastRow() : 0;
  if (last < 2) return access;
  const range = sheet.getRange(2, 1, last - 1, 2);
  const formulas = range.getFormulas();
  const seen = new Set();
  range.getValues().forEach(([name, value], i) => {
    if (name === 'IMAGE_DRIVE_URL' || name === 'RENAME_FILE_WITH_TITLE') access[name] = String(value || '');
    if (name !== EDIT_KEY_CONFIG_KEY && name !== ACCESS_KEY_) return;
    if (seen.has(name) || formulas[i][0] || formulas[i][1] || typeof value !== 'string') {
      throw new Error('EDIT_ACCESS_DENIED');
    }
    seen.add(name);
    if (name === ACCESS_KEY_) access.marker = value;
    else access.key = value.trim();
  });
  return access;
}

function viewerActor_() {
  return { role: 'viewer', memberId: '', groupId: '', scope: 'self', revision: 0 };
}

// D reads and validates the entire rectangle, including headers and metadata.
// Validate the authorization projection too, before granting even the owner.
function rosterActor_(roster, identity, checks) {
  const { revision, members, groups } = roster;
  if (!Number.isSafeInteger(revision) || revision < 0 || !Array.isArray(members) || !Array.isArray(groups)) {
    return viewerActor_();
  }
  const byGroup = new Map();
  for (const group of groups) {
    if (!validContainerId_(group.groupId) || byGroup.has(group.groupId)
        || !['self', 'group', 'all'].includes(group.scope) || typeof group.enabled !== 'boolean') return viewerActor_();
    byGroup.set(group.groupId, group);
  }
  const byEmail = new Map();
  const ids = new Set(['owner']);
  for (const row of members) {
    if (!validContainerId_(row.memberId) || ids.has(row.memberId)
        || !row.email || normalizeIdentityEmail_(row.email) !== row.email || byEmail.has(row.email)
        || row.email === identity.effective
        || !['admin', 'editor', 'viewer'].includes(row.role) || typeof row.enabled !== 'boolean'
        || (row.groupId !== '' && !byGroup.has(row.groupId))) return viewerActor_();
    ids.add(row.memberId);
    byEmail.set(row.email, row);
  }
  if (checks.hasActive && checks.matchesEffective && checks.matchesInstaller && checks.effectiveMatchesInstaller) {
    return { role: 'owner', memberId: 'owner', groupId: '', scope: 'all', revision };
  }
  const member = byEmail.get(identity.active);
  if (!member || !member.enabled || member.role === 'viewer') return viewerActor_();
  const { role, memberId, groupId } = member;
  const group = byGroup.get(groupId);
  if (role === 'editor' && group && !group.enabled) return viewerActor_();
  return { role, memberId, groupId, scope: role === 'admin' ? 'all' : group ? group.scope : 'self', revision };
}

function readAccessContext_() {
  const binding = readContainerBinding_();
  const properties = PropertiesService.getScriptProperties();
  const marker = properties.getProperty(ACCESS_KEY_);
  const identity = readIdentity_();
  const checks = identityChecks_(identity, binding);
  const ss = openCheckedSpreadsheet_(binding, checks);
  const config = readAccessConfig_(ss);
  const hasRoster = !!ss.getSheetByName('members');
  if (!binding) {
    if (marker !== null || config.marker !== null || !config.key || hasRoster
        || hasInstallationRecord_()) return null;
    return { mode: 'legacy', ss, config, actor: viewerActor_() };
  }
  if (!checks.hasActive || !checks.effectiveMatchesInstaller) return null;

  const migration = properties.getProperty(MIGRATION_KEY_);
  const migrated = typeof marker === 'string' && marker.endsWith('/migrated');
  const empty = marker === null && config.marker === null && !config.key && !hasRoster && !hasInstallationRecord_()
    && ss.getSheets().every(sheet => sheet.getLastRow() === 0) && setupAnchor_(ss) === null;
  if (!empty && (typeof marker !== 'string'
      || !/^(members|initializing|migrating)\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\/[0-9a-f]{64}(?:\/migrated)?$/.test(marker)
      || marker.split('/')[2] !== sha256Hex_(JSON.stringify(binding)))) return null;
  const mode = empty ? 'empty' : marker.split('/')[0];
  if (migrated) {
    const job = readMigrationJob_(migration, true);
    if (mode !== 'members' || job?.stage !== 'complete' || migrationReadyMarker_(job) !== marker || config.key) return null;
  } else if (mode !== 'migrating' && migration !== null) return null;
  if (mode === 'members' && !migrated) {
    const setup = properties.getProperty(WEB_SETUP_KEY_);
    if (setup !== null) {
      const job = JSON.parse(setup);
      if (job?.stage !== 'complete' || (job.ready && job.ready !== marker)) return null;
    }
  }
  let actor;
  if (mode === 'migrating' && checks.matchesEffective && checks.matchesInstaller && marker === config.marker) {
    const job = readMigrationJob_(migration);
    if (!['review', 'confirmed', 'waiting'].includes(job?.stage) || job.marker !== marker) return null;
    checkMigrationReview_(ss, job, properties);
    return { mode, ss, config, marker, binding, active: identity.active, migration: job,
      actor: { role: 'owner', memberId: 'owner', groupId: '', scope: 'all', revision: 0 } };
  }
  if (mode === 'members' && marker === config.marker && hasRoster && typeof readMemberRoster_ === 'function') {
    actor = rosterActor_(readMemberRoster_(ss), identity, checks);
  } else if ((empty || (mode === 'initializing' && !config.key && (config.marker === null || marker === config.marker)))
      && checks.matchesEffective && checks.matchesInstaller) {
    actor = { role: 'owner', memberId: 'owner', groupId: '', scope: 'all', revision: 0 };
  }
  if (!actor || actor.role === 'viewer') return null;
  return { mode, ss, config, actor, marker, binding, active: identity.active };
}

function resolveActor_() {
  try {
    const context = readAccessContext_();
    return context ? context.actor : viewerActor_();
  } catch (_error) {
    return viewerActor_();
  }
}

// Store only a fingerprint. It is recomputed from server data on every RPC,
// including checks made after waiting for a mutation lock.
function editSessionValue_(context) {
  const { mode, ss, config, marker, binding, active, actor } = context;
  const fields = [mode, ss.getId(), config.key, marker, binding, active, actor];
  if (context.migration) fields.push(context.migration);
  return 'v2/' + sha256Hex_(JSON.stringify(fields));
}

function accessPermissions_(context) {
  const legacy = context?.mode === 'legacy';
  const member = context?.mode === 'members';
  const owner = member && context.actor.role === 'owner';
  const manager = owner || (member && context.actor.role === 'admin');
  return {
    ...(context?.migration ? { migration: context.migration.stage } : {}),
    canInitialize: context?.mode === 'empty' || context?.mode === 'initializing',
    canChangeSettings: legacy || owner,
    canManageMembers: manager,
    canManageAdmins: owner,
    canExpandScope: owner,
    canManageMap: manager || legacy,
    canCreatePin: member || legacy
  };
}

// Action is a server literal. Never dispatch by an RPC-supplied action.
// E must check ownership and side effects separately for existing pins.
function requireAction_(action, targets) {
  return requireActionContext_(action, targets).actor;
}

function requireActionContext_(action, targets) {
  const context = requireEditSession_(targets);
  const flags = accessPermissions_(context);
  switch (action) {
    case 'initialize': if (flags.canInitialize) return context; break;
    case 'migration.confirm': if (flags.migration === 'review') return context; break;
    case 'settings': if (flags.canChangeSettings) return context; break;
    case 'members.manage': if (flags.canManageMembers) return context; break;
    case 'members.admin': if (flags.canManageAdmins) return context; break;
    case 'scope.expand': if (flags.canExpandScope) return context; break;
    case 'map.manage': if (flags.canManageMap) return context; break;
    case 'pin.create': if (flags.canCreatePin) return context; break;
  }
  throw new Error('EDIT_ACCESS_DENIED');
}

const MEMBER_HEADERS_ = ['kind', 'id', 'email', 'role', 'groupId', 'name', 'scope', 'enabled'];
const MEMBER_ROLES_ = ['admin', 'editor', 'viewer'];
const MEMBER_SCOPES_ = ['self', 'group', 'all'];
const MEMBER_CONTROLS_ = /[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/u;

function memberEmail_(value) {
  if (typeof value !== 'string' || MEMBER_CONTROLS_.test(value)) return '';
  const email = normalizeIdentityEmail_(value);
  return email.length <= 50000 ? email : '';
}

function memberGroupName_(value) {
  if (typeof value !== 'string' || MEMBER_CONTROLS_.test(value)) return '';
  const name = value.trim();
  return /^[=+\-@']/.test(name) || name.length > 50000 ? '' : name;
}

function memberRequestId_(value) {
  return validContainerId_(value) && /^[a-zA-Z0-9]/.test(value);
}

// Bind the entire rectangle, including its last receipt, to this book. This
// detects accidental edits and lost rows. Sheet/script editors remain trusted.
function memberChecksum_(ss, revision, requestId, digest, rows) {
  return sha256Hex_(JSON.stringify([ss.getId(), revision, requestId, digest, rows]));
}

function readMemberTable_(ss) {
  try {
    const sheet = ss.getSheetByName('members');
    const height = sheet.getLastRow();
    if (height < 2 || sheet.getLastColumn() !== MEMBER_HEADERS_.length) throw Error();
    const range = sheet.getRange(1, 1, height, MEMBER_HEADERS_.length);
    const formulas = range.getFormulas();
    const values = range.getValues();
    if (values.length !== height || formulas.length !== height
        || values.some(row => row.length !== MEMBER_HEADERS_.length)
        || formulas.some(row => row.length !== MEMBER_HEADERS_.length || row.some(cell => cell !== ''))
        || MEMBER_HEADERS_.some((header, i) => values[0][i] !== header)) throw Error();

    const [kind, revision, requestId, digest, checksum, ...unused] = values[1];
    const rows = values.slice(2);
    if (kind !== 'meta' || unused.some(value => value !== '')
        || !Number.isSafeInteger(revision) || revision < 0
        || (revision === 0 ? requestId !== '' || digest !== '' || rows.length
          : !memberRequestId_(requestId) || typeof digest !== 'string' || !/^[a-f0-9]{64}$/.test(digest))
        || checksum !== memberChecksum_(ss, revision, requestId, digest, rows)) throw Error();

    const members = [];
    const groups = [];
    const ids = new Set(['owner']);
    const emails = new Set([readIdentity_().effective]);
    const groupIds = new Set();
    for (const [type, id, email, role, groupId, name, scope, enabled] of rows) {
      if (!validContainerId_(id) || ids.has(id) || typeof enabled !== 'boolean') throw Error();
      ids.add(id);
      if (type === 'group') {
        if (email !== '' || role !== '' || groupId !== '' || !name || memberGroupName_(name) !== name
            || !MEMBER_SCOPES_.includes(scope)) throw Error();
        groups.push({ groupId: id, name, scope, enabled });
        groupIds.add(id);
      } else if (type === 'member') {
        if (name !== '' || scope !== '' || !email || memberEmail_(email) !== email
            || emails.has(email) || !MEMBER_ROLES_.includes(role)) throw Error();
        members.push({ memberId: id, email, role, groupId, enabled });
        emails.add(email);
      } else throw Error();
    }
    if (members.some(row => row.groupId !== '' && !groupIds.has(row.groupId))) throw Error();
    return { sheet, height, requestId, digest, roster: { revision, members, groups } };
  } catch (_error) {
    throw new Error('MEMBER_ROSTER_INVALID');
  }
}

function readMemberRoster_(ss) {
  return readMemberTable_(ss).roster;
}

function writeMemberTable_(ss, sheet, height, roster, requestId, digest) {
  try {
    const { revision, groups, members } = roster;
    const rows = groups.map(g => ['group', g.groupId, '', '', '', g.name, g.scope, g.enabled]);
    for (const m of members) rows.push(['member', m.memberId, m.email, m.role, m.groupId, '', '', m.enabled]);
    const checksum = memberChecksum_(ss, revision, requestId, digest, rows);
    // Sheets consumes the apostrophe. Keep numeric-looking names and IDs as text.
    const meta = ['meta', revision, requestId ? "'" + requestId : '', digest, checksum, '', '', ''];
    for (let i = 0; i < groups.length; i++) rows[i][5] = "'" + rows[i][5];
    const values = [MEMBER_HEADERS_, meta, ...rows];
    while (values.length < height) values.push(Array(MEMBER_HEADERS_.length).fill(''));
    const capacity = sheet.getMaxRows();
    if (values.length > capacity) sheet.insertRowsAfter(capacity, values.length - capacity);
    sheet.getRange(1, 1, values.length, MEMBER_HEADERS_.length).setValues(values);
    SpreadsheetApp.flush();
    const saved = readMemberTable_(ss);
    if (saved.roster.revision !== revision || saved.requestId !== requestId || saved.digest !== digest) throw Error();
    return saved.roster;
  } catch (_error) {
    throw new Error('MEMBER_SAVE_FAILED');
  }
}

// The installer has already been checked and the caller holds ScriptLock.
// Interrupted setup must verify its own progress before reading an existing sheet.
function createMemberRoster_(ss) {
  if (ss.getSheetByName('members')) throw new Error('MEMBER_ROSTER_EXISTS');
  return writeMemberTable_(ss, ss.insertSheet('members'), 0, { revision: 0, members: [], groups: [] }, '', '');
}

function memberFields_(data, required, optional = []) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) return false;
  // Only plain records with enumerable own fields participate in the receipt.
  const proto = Object.getPrototypeOf(data);
  const keys = Object.keys(data);
  return (!proto || !Object.getPrototypeOf(proto)) && keys.length === Reflect.ownKeys(data).length
    && required.every(key => Object.prototype.hasOwnProperty.call(data, key))
    && keys.every(key => required.includes(key) || optional.includes(key));
}

function memberInvalid_() {
  return { ok: false, errorCode: 'MEMBER_INVALID_REQUEST' };
}

function memberManagement_(payload) {
  const context = requireActionContext_('members.manage', payload);
  try {
    const table = readMemberTable_(context.ss);
    const installer = readIdentity_().effective;
    if (table.roster.revision === context.actor.revision && installer
        && sha256Hex_(installer) === context.binding.installerHash) return { ...table, context, installer };
  } catch (_error) {
    // No provider/roster details in RPC errors.
  }
  throw new Error('EDIT_ACCESS_DENIED');
}

function listMembers(payload) {
  const { roster } = memberManagement_(payload);
  return arguments.length === 1 && memberFields_(payload, ['__editToken']) ? roster : memberInvalid_();
}

// The optional advanced service runs as the deployer. Only the bound installer
// may read it. Keep provider errors and incomplete pages out of RPC responses.
function classroomPages_(payload, key, fetchPage) {
  const rows = [];
  const seen = new Set();
  let pageToken;
  do {
    try {
      const page = fetchPage(pageToken ? { pageToken } : {});
      if (!page || typeof page !== 'object' || Array.isArray(page)) return null;
      const items = page[key] === undefined ? [] : page[key];
      if (!Array.isArray(items)) return null;
      rows.push(...items);
      pageToken = page.nextPageToken;
      if (pageToken !== undefined && (typeof pageToken !== 'string' || seen.has(pageToken))) return null;
      seen.add(pageToken);
    } catch (_error) {
      return null;
    }
    // The RPC checked the first call. Recheck after each page before continuing
    // to another page, reading students, or returning any data.
    requireActionContext_('members.admin', payload);
  } while (pageToken);
  return rows;
}

function classroomTeachingCourses_(payload) {
  const courses = classroomPages_(payload, 'courses', page => Classroom.Courses.list({
    teacherId: 'me', courseStates: ['ACTIVE'], pageSize: 100,
    fields: 'nextPageToken,courses(id,name,section)', ...page
  }));
  if (!courses || courses.some(c => !c || typeof c.id !== 'string' || !c.id
      || typeof c.name !== 'string' || !c.name
      || (c.section != null && typeof c.section !== 'string'))) return null;
  return courses.map(({ id, name, section }) => ({ id, name, section: section || '' }));
}

function listClassroomCourses(payload) {
  requireActionContext_('members.admin', payload);
  if (arguments.length !== 1 || !memberFields_(payload, ['__editToken'])) return memberInvalid_();
  const courses = classroomTeachingCourses_(payload);
  return courses ? { courses } : { ok: false, errorCode: 'CLASSROOM_UNAVAILABLE' };
}

function listClassroomStudents(payload) {
  requireActionContext_('members.admin', payload);
  if (arguments.length !== 1 || !memberFields_(payload, ['__editToken', 'courseId'])
      || typeof payload.courseId !== 'string' || !payload.courseId) return memberInvalid_();
  const unavailable = { ok: false, errorCode: 'CLASSROOM_UNAVAILABLE' };
  // Recheck membership even for callers with domain-wide Classroom visibility.
  const courses = classroomTeachingCourses_(payload);
  if (!courses || !courses.some(course => course.id === payload.courseId)) return unavailable;
  const students = classroomPages_(payload, 'students', page => Classroom.Courses.Students.list(payload.courseId, {
    pageSize: 100, fields: 'nextPageToken,students(profile(emailAddress,name(fullName)))', ...page
  }));
  if (!students) return unavailable;
  const emails = students.map(student => memberEmail_(student?.profile?.emailAddress));
  if (emails.includes('')) return unavailable;
  // Keep the preview in source order, including duplicate addresses. Only
  // emails go to previewMembers and applyMemberChanges.
  const names = students.map(student => {
    const name = student.profile?.name?.fullName;
    if (typeof name !== 'string' || name.length > 512 || MEMBER_CONTROLS_.test(name)
        || /[@＠﹫\p{Cs}]/u.test(name)
        || !/[^\s\p{Default_Ignorable_Code_Point}\p{M}\u2800]/u.test(name)) return '';
    return name.trim();
  });
  return { emails, names };
}

function previewMembers(payload) {
  const { roster, installer } = memberManagement_(payload);
  const { text, role, groupId } = payload;
  const group = roster.groups.find(row => row.groupId === groupId);
  if (arguments.length !== 1 || !memberFields_(payload, ['__editToken', 'text', 'role', 'groupId'])
      || typeof text !== 'string' || !MEMBER_ROLES_.includes(role) || (groupId !== '' && !group)) return memberInvalid_();
  if (role === 'admin') requireActionContext_('members.admin', payload);
  if (role === 'editor' && group && group.scope !== 'self') requireActionContext_('scope.expand', payload);

  const existing = new Map(roster.members.map(m => [m.email, m]));
  const seen = new Set();
  const rows = [];
  const counts = { add: 0, existing: 0, duplicate: 0, invalid: 0, changeRequired: 0 };
  text.split(/\r\n?|\n/).forEach((line, index) => {
    for (const cell of line.split(/[,\t]/)) {
      if (!cell.trim() && !MEMBER_CONTROLS_.test(cell)) continue;
      const email = memberEmail_(cell);
      const match = existing.get(email);
      let status = 'add';
      if (!email || email === installer) status = 'invalid';
      else if (seen.has(email)) status = 'duplicate';
      else if (match) status = match.role === role && match.groupId === groupId ? 'existing' : 'changeRequired';
      if (email) seen.add(email);
      counts[status]++;
      rows.push({ line: index + 1, email: email || cell.trim(), status });
    }
  });
  return { revision: roster.revision, rows, counts };
}

function validMemberChange_(change) {
  switch (change?.type) {
    case 'add':
      return memberFields_(change, ['type', 'email', 'role', 'groupId'])
        && !!memberEmail_(change.email) && MEMBER_ROLES_.includes(change.role)
        && (change.groupId === '' || validContainerId_(change.groupId));
    case 'update':
      return memberFields_(change, ['type', 'memberId'], ['role', 'groupId', 'enabled'])
        && Object.keys(change).length > 2 && validContainerId_(change.memberId)
        && (!('role' in change) || MEMBER_ROLES_.includes(change.role))
        && (!('groupId' in change) || change.groupId === '' || validContainerId_(change.groupId))
        && (!('enabled' in change) || typeof change.enabled === 'boolean');
    case 'delete':
      return memberFields_(change, ['type', 'memberId']) && validContainerId_(change.memberId);
    case 'createGroup':
      return memberFields_(change, ['type', 'name', 'scope'])
        && !!memberGroupName_(change.name) && MEMBER_SCOPES_.includes(change.scope);
    case 'updateGroup':
      return memberFields_(change, ['type', 'groupId'], ['name', 'scope', 'enabled'])
        && Object.keys(change).length > 2 && validContainerId_(change.groupId)
        && (!('name' in change) || !!memberGroupName_(change.name))
        && (!('scope' in change) || MEMBER_SCOPES_.includes(change.scope))
        && (!('enabled' in change) || typeof change.enabled === 'boolean');
    default:
      return false;
  }
}

// Evaluate all targets against the same starting roster, independent of
// request order. A batch cannot remove and re-add an address or edit a row twice.
function checkMemberBatch_(payload, table) {
  const { roster, context } = table;
  const { revision, requestId, changes } = payload;
  if (!memberFields_(payload, ['__editToken', 'revision', 'requestId', 'changes'])
      || !Number.isSafeInteger(revision) || revision < 0 || !memberRequestId_(requestId)
      || !Array.isArray(changes) || !changes.length) return memberInvalid_();

  const counts = { add: 0, update: 0, delete: 0, createGroup: 0, updateGroup: 0 };
  const canonical = [];
  for (const change of changes) {
    if (!validMemberChange_(change)) return memberInvalid_();
    counts[change.type]++;
    canonical.push(Object.keys(change).sort().map(key => [key, change[key]]));
  }
  // The token changes after a reload. The authenticated member and original
  // revision, not the token or an asserted caller identity, bind the receipt.
  const digest = sha256Hex_(JSON.stringify([context.actor.memberId, revision, canonical]));
  const conflict = { ok: false, errorCode: 'MEMBER_REVISION_CONFLICT' };
  if (requestId === table.requestId) {
    return revision + 1 === roster.revision && digest === table.digest
      ? { revision: roster.revision, counts } : conflict;
  }
  if (revision !== roster.revision || !Number.isSafeInteger(revision + 1)) return conflict;

  const members = new Map(roster.members.map(row => [row.memberId, row]));
  const groups = new Map(roster.groups.map(row => [row.groupId, row]));
  const emails = new Set(roster.members.map(row => row.email));
  const touched = new Set();
  let admin = false;
  let expand = false;
  for (const change of changes) {
    const { type, groupId, memberId } = change;
    if (type === 'createGroup') {
      if (change.scope !== 'self') expand = true;
      continue;
    }
    if (type === 'updateGroup') {
      const group = groups.get(groupId);
      if (!group || touched.has(groupId)) return memberInvalid_();
      touched.add(groupId);
      const scope = change.scope ?? group.scope;
      if (MEMBER_SCOPES_.indexOf(scope) > MEMBER_SCOPES_.indexOf(group.scope)
          || (scope !== 'self' && change.enabled && !group.enabled)) expand = true;
      continue;
    }
    const current = members.get(memberId);
    if (type === 'add') {
      const email = memberEmail_(change.email);
      if (emails.has(email) || email === table.installer) return memberInvalid_();
      emails.add(email);
    } else {
      if (!current || touched.has(memberId)) return memberInvalid_();
      touched.add(memberId);
      if (memberId === context.actor.memberId) throw new Error('EDIT_ACCESS_DENIED');
    }
    if (current?.role === 'admin' || change.role === 'admin') admin = true;
    if (type === 'delete') continue;
    const target = groupId ?? current.groupId;
    const group = groups.get(target);
    if (target !== '' && !group) return memberInvalid_();
    if ((change.role ?? current.role) === 'editor' && group && group.scope !== 'self'
        && (current?.role !== 'editor' || current.groupId !== target || (!current.enabled && change.enabled))) {
      expand = true;
    }
  }
  if (admin) requireActionContext_('members.admin', payload);
  if (expand) requireActionContext_('scope.expand', payload);
  return { members, groups, digest, counts };
}

function applyMemberChanges(payload) {
  const start = memberManagement_(payload);
  if (arguments.length !== 1) return memberInvalid_();
  const checked = checkMemberBatch_(payload, start);
  if (checked.ok === false) return checked;

  return withSpreadsheetMutationLock_(function() {
    const table = memberManagement_(payload);
    const result = checkMemberBatch_(payload, table);
    // Even an apparent replay must be confirmed against the locked table.
    if (!result.digest) return result;
    const { members, groups, digest, counts } = result;
    const revision = table.roster.revision + 1;
    function newId(prefix) {
      const id = prefix + revision + '_' + Utilities.getUuid();
      if (!validContainerId_(id) || members.has(id) || groups.has(id)) throw new Error('MEMBER_SAVE_FAILED');
      return id;
    }
    for (const change of payload.changes) {
      const { type, email, role, groupId, memberId, enabled, name, scope } = change;
      if (type === 'add') {
        const id = newId('m');
        members.set(id, { memberId: id, email: memberEmail_(email), role, groupId, enabled: true });
      } else if (type === 'update') {
        const member = members.get(memberId);
        if (role !== undefined) member.role = role;
        if (groupId !== undefined) member.groupId = groupId;
        if (enabled !== undefined) member.enabled = enabled;
      } else if (type === 'delete') {
        members.delete(memberId);
      } else if (type === 'createGroup') {
        const id = newId('g');
        groups.set(id, { groupId: id, name: memberGroupName_(name), scope, enabled: true });
      } else {
        const group = groups.get(groupId);
        if (name !== undefined) group.name = memberGroupName_(name);
        if (scope !== undefined) group.scope = scope;
        if (enabled !== undefined) group.enabled = enabled;
      }
    }
    writeMemberTable_(table.context.ss, table.sheet, table.height,
      { revision, members: [...members.values()], groups: [...groups.values()] }, payload.requestId, digest);
    return { revision, counts };
  });
}

// map_info stays at 16 columns. Keep reservations across interrupted writes and
// deletions: a retry may finish the same creation, never adopt an existing pin.
const PIN_OWNER_HEADERS_ = ['pinId', 'creatorId', 'groupId', 'requestHash', 'state'];

function denyPinAccess_() {
  throw new Error('EDIT_ACCESS_DENIED');
}

function canEditPin_(actor, ownership) {
  if (!actor) return false;
  if (actor.role === 'owner' || actor.role === 'admin') return true;
  if (actor.role !== 'editor' || !validContainerId_(actor.memberId)
      || !ownership || !validContainerId_(ownership.creatorId)
      || (ownership.groupId !== '' && !validContainerId_(ownership.groupId))) return false;
  return actor.memberId === ownership.creatorId || actor.scope === 'all'
    || (actor.scope === 'group' && !!actor.groupId && actor.groupId === ownership.groupId);
}

function readPinOwners_(ss) {
  const sheet = ss.getSheetByName('pin_owners');
  const byId = new Map();
  const byRequest = new Map();
  if (sheet && sheet.getLastRow()) {
    const range = sheet.getDataRange();
    const rows = range.getValues();
    if (JSON.stringify(rows[0]) !== JSON.stringify(PIN_OWNER_HEADERS_)
        || range.getFormulas().some(row => row.some(Boolean))) denyPinAccess_();
    rows.slice(1).forEach(function([pinId, creatorId, groupId, requestHash, state], i) {
      if (!validContainerId_(pinId) || !validContainerId_(creatorId)
          || (groupId !== '' && !validContainerId_(groupId))
          || typeof requestHash !== 'string' || !/^[a-f0-9]{64}$/.test(requestHash)
          || !['pending', 'active', 'deleted'].includes(state)) denyPinAccess_();
      const record = { pinId, creatorId, groupId, requestHash, state, row: i + 2 };
      if (byId.has(pinId) || byRequest.has(requestHash)) denyPinAccess_();
      byId.set(pinId, record);
      byRequest.set(requestHash, record);
    });
  }
  return { sheet, byId, byRequest };
}

function pinAccessIndex_(context, rows) {
  const editor = context.actor.role === 'editor';
  let owners;
  if (editor) {
    try { owners = readPinOwners_(context.ss).byId; }
    catch (_) { owners = new Map(); } // Uncertain authorship grants no student rights.
  }
  const pins = new Map();
  const files = new Set();
  const shared = new Set();
  const linked = new Set();
  for (const row of rows.slice(1)) {
    const id = String(row[8] || '').trim();
    pins.set(id, pins.has(id) || String(row[8]) !== id ? null : row);
    for (const value of [row[6], row[15]]) {
      const file = String(value || '').trim();
      if (!file) continue;
      if (files.has(file)) shared.add(file);
      files.add(file);
    }
  }
  if (editor) {
    for (const [name, columns] of [['route_pins', [1]], ['routes', [5, 6]], ['journey_stops', [3]]]) {
      const sheet = context.ss.getSheetByName(name);
      if (!sheet) continue;
      for (const row of sheet.getDataRange().getValues().slice(1)) {
        for (const column of columns) {
          if (!row[column]) continue;
          if (name === 'journey_stops') {
            try { linked.add(String(JSON.parse(row[column])).trim()); }
            catch (_) { denyPinAccess_(); }
          } else linked.add(String(row[column]).trim());
        }
      }
    }
  }
  function permissions(id) {
    const key = String(id);
    const row = pins.get(key);
    const record = owners && owners.get(key);
    const canEdit = !!key && !!row && (context.mode === 'legacy'
      || canEditPin_(context.actor, record && record.state === 'active' ? record : null));
    const canDelete = canEdit && (!editor || (!linked.has(key)
      && ![row[6], row[15]].some(file => shared.has(String(file || '').trim()))));
    return { canEdit, canDelete, canDuplicate: canEdit };
  }
  return { permissions, pins, shared };
}

function requirePinTargets_(context, ids, rows, action = 'canEdit') {
  if (context.mode === 'legacy') return;
  const index = pinAccessIndex_(context, rows || readMapSnapshot_(openMapInfoSheet_(context.ss)));
  if (!ids.length || ids.some(id => !index.permissions(id)[action])) denyPinAccess_();
  return index;
}

function reservePinOwner_(context, key, receipt, sheet, beforeReserve) {
  const owners = readPinOwners_(context.ss);
  const record = owners.byRequest.get(key);
  if (record) {
    if (record.state === 'deleted' || record.creatorId !== context.actor.memberId || (receipt && receipt.pinId !== record.pinId)
        || (!receipt && record.state === 'active')) denyPinAccess_();
    const current = findMapInfoRowByPinId_(sheet, record.pinId);
    if ((!receipt && current) || (!current && record.state === 'active')) denyPinAccess_();
    if (beforeReserve) beforeReserve(record.pinId);
    return record.pinId;
  }
  if (receipt) denyPinAccess_();
  const id = Utilities.getUuid();
  if (owners.byId.has(id) || findMapInfoRowByPinId_(sheet, id)) denyPinAccess_();
  if (beforeReserve) beforeReserve(id);
  const target = owners.sheet || context.ss.insertSheet('pin_owners');
  const row = [id, context.actor.memberId, context.actor.groupId, key, 'pending'];
  const lastRow = target.getLastRow();
  const values = lastRow ? [row] : [PIN_OWNER_HEADERS_, row];
  const maxRows = target.getMaxRows();
  if (lastRow + values.length > maxRows) target.insertRowsAfter(maxRows, lastRow + values.length - maxRows);
  const range = target.getRange(lastRow + 1, 1, values.length, row.length);
  range.setNumberFormat('@');
  range.setValues(values);
  SpreadsheetApp.flush();
  if (JSON.stringify(range.getValues()) !== JSON.stringify(values)) throw new Error('PIN_HISTORY_UNAVAILABLE');
  return id;
}

function finishPinOwner_(context, key, id) {
  const receipt = findImportReceipt_(ensureImportReceiptSchemaForSave_(true), key);
  if (!receipt || receipt.pinId !== id || ![IMPORT_RECEIPT_STATES.COMPLETED,
      IMPORT_RECEIPT_STATES.CLEANUP_PENDING].includes(receipt.state)) throw new Error('PIN_HISTORY_UNAVAILABLE');
  const owners = readPinOwners_(context.ss);
  const record = owners.byRequest.get(key);
  if (!record || record.state === 'deleted' || record.pinId !== id || record.creatorId !== context.actor.memberId
      || !findMapInfoRowByPinId_(openMapInfoSheet_(context.ss), id)) denyPinAccess_();
  if (record.state === 'pending') {
    owners.sheet.getRange(record.row, 5).setValue('active');
    SpreadsheetApp.flush();
    const saved = readPinOwners_(context.ss).byRequest.get(key);
    if (!saved || saved.pinId !== id || saved.state !== 'active'
        || saved.creatorId !== record.creatorId || saved.groupId !== record.groupId) {
      throw new Error('PIN_HISTORY_UNAVAILABLE');
    }
  }
}

function projectSavedPin_(context, result, rows) {
  if (!result.pin) return result;
  const pin = result.pin;
  if (context.mode === 'legacy') {
    const snapshot = rows || readMapSnapshot_(openMapInfoSheet_(context.ss));
    const index = pinAccessIndex_(context, snapshot);
    const row = index.pins.get(pin.id);
    if (row && String(row[13] || '') === pin.updatedAt) pin.permissions = index.permissions(pin.id);
    return result;
  }
  const index = requirePinTargets_(context, [pin.id]);
  pin.permissions = index.permissions(pin.id);
  if (context.actor.role !== 'owner') pin.folderUrl = '';
  return result;
}

// GAS globals last for one synchronous execution. Member media operations
// keep one ScriptLock from target validation through Drive and receipt commit.
// Nested receipt callbacks still flush, but never acquire or release this lock.
let pinOperation_ = null;

function withPinOperation_(context, data, action, run) {
  const recheck = () => requireAction_(action, data);
  if (pinOperation_) denyPinAccess_();
  if (context.mode === 'legacy') {
    pinOperation_ = { locked: false, recheck };
    try {
      const result = run(data, context);
      if (!result.ok || !result.pin) return result;
      // Legacy media work releases its locks before returning the saved pin.
      const current = requireActionContext_(action, data);
      if (current.mode !== 'legacy') denyPinAccess_();
      return projectSavedPin_(current, result);
    } finally { pinOperation_ = null; }
  }
  return withSpreadsheetMutationLock_(function() {
    const current = requireActionContext_(action, data);
    if (current.mode !== 'members' || pinOperation_) denyPinAccess_();
    pinOperation_ = { locked: true, recheck };
    try {
      const result = run(data, current);
      if (result.ok && pinOperation_.creation) {
        const { key, id } = pinOperation_.creation;
        if (result.pin?.id !== id) denyPinAccess_();
        finishPinOwner_(current, key, id);
      }
      return projectSavedPin_(current, result);
    } finally {
      pinOperation_ = null;
      SpreadsheetApp.flush();
    }
  });
}

function checkMediaRequest_(context, data, removing) {
  if (context.mode === 'legacy') return;
  if ((data.operationMode != null && typeof data.operationMode !== 'string')
      || data.fileId || data.folderId || data.audioId || data.targetFolderId
      || ((data.sourceDriveFileId || data.sourceKind === 'drive') && context.actor.role !== 'owner')) denyPinAccess_();
  if (!removing && data.operationMode !== 'attach-existing-pin' && data.operationMode !== 'replace-existing-audio') {
    requireAction_('map.manage', data);
    return;
  }
  const id = removing ? data.pinId : data.targetPinId;
  if (typeof id !== 'string' || !id || id.trim() !== id) denyPinAccess_();
  const index = requirePinTargets_(context, [id]);
  const audio = String(index.pins.get(id)[15] || '');
  if (context.actor.role === 'editor' && audio && (removing || data.operationMode === 'replace-existing-audio')) {
    if (index.shared.has(audio.trim())) denyPinAccess_();
    if (removing) checkPinFiles_([index.pins.get(id)]);
  }
}

// Keep the original keys. Attachments bind the installer and target version
// in memberMediaHash_ below. Creations use a separate owner reservation.
function resumeMemberDrivePhoto_(context, normalized, pending, receiptSheet, mapSheet) {
  const owners = readPinOwners_(context.ss);
  const fresh = normalized.idempotencyKeyHash !== pending.idempotencyKey;
  const originalKey = pending.jobId + ':' + pending.itemId;
  if (context.actor.role !== 'owner' || pending.operationMode !== normalized.operationMode
      || pending.mediaKind !== 'photo' || pending.sourceDriveFileId !== normalized.sourceDriveFileId
      || pending.targetPinId !== normalized.targetPinId || pending.cleanupFileId
      || pending.fileId === normalized.sourceDriveFileId
      || !pending.jobId || !pending.itemId || sha256Hex_(originalKey) !== pending.idempotencyKey
      || (fresh && owners.byRequest.has(normalized.idempotencyKeyHash))
      || (!fresh && (normalized.jobId !== pending.jobId || normalized.itemId !== pending.itemId))
      || (!!pending.leaseOwner !== !!pending.leaseUntil)
      || (pending.leaseUntil && !Number.isFinite(Date.parse(pending.leaseUntil)))) denyPinAccess_();
  if (importLeaseIsActive_(pending, getImportNow_())) {
    throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'Drive source is in progress.', true);
  }
  // importReceiptFromRow_ defaults an old blank media kind to photo. Recovery
  // requires the actual member-era record, including explicit copy metadata.
  const range = receiptSheet.getRange(pending.rowNumber, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT);
  if (!recoverableDriveReceipt_(pending) || range.getFormulas()[0].some(Boolean)
      || JSON.stringify(range.getValues()[0]) !== JSON.stringify(importReceiptToRow_(pending))
      || pending.imageUrl !== (pending.fileId ? importPhotoImageUrl_(pending.fileId) : '')
      || pending.folderUrl !== (pending.fileId ? getDriveFolderUrl_(pending.targetFolderId) : '')) denyPinAccess_();
  if (fresh && findImportReceipt_(receiptSheet, pending.idempotencyKey)?.rowNumber !== pending.rowNumber) denyPinAccess_();
  Object.assign(normalized, { jobId: pending.jobId, itemId: pending.itemId,
    idempotencyKey: originalKey, idempotencyKeyHash: pending.idempotencyKey });
  const owner = owners.byRequest.get(pending.idempotencyKey);
  const hash = hashImportPayload_(normalized);
  if (normalized.targetPinId) {
    if (owner || pending.pinId !== normalized.targetPinId
        || pending.targetFolderId !== normalized.targetFolderId
        || pending.tempFileName !== importPhotoAttachTempFileName_(pending.idempotencyKey)
        || typeof pending.payloadHash !== 'string' || !/^[a-f0-9]{64}$/.test(pending.payloadHash)) denyPinAccess_();
    // A single digest binds the actor, target version and photo. A mismatch
    // cannot establish which changed and never authorizes a takeover.
    if (fresh && pending.payloadHash !== memberMediaHash_(context, normalized, hash)) {
      throw importItemError_('DRIVE_PHOTO_RECOVERY_REQUIRED', 'attachment could not be verified.', false);
    }
    return hash;
  }
  if (!owner || owner.creatorId !== context.actor.memberId || owner.state !== 'pending'
      || owner.pinId !== pending.pinId) denyPinAccess_();
  if (hash !== pending.payloadHash) {
    throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
  }
  const current = findMapInfoRowByPinId_(mapSheet, owner.pinId);
  if (!current) return hash;
  if (!pending.fileId || current.row[6] !== pending.fileId) denyPinAccess_();
  const expected = mapInfoStorageRow_(buildMapInfoRow_(normalized, {
    pinId: owner.pinId, fileId: pending.fileId, imageUrl: pending.imageUrl
  }));
  // Sheets may store the validated event text as a Date. Only compare that
  // cell in sheet time, keeping string cells and every other field exact.
  const event = current.row[12];
  if (expected[12] && event instanceof Date && Number.isFinite(event.getTime())) {
    if (expected[12].length === 16) expected[12] += ':00';
    current.row[12] = readStoredPinEventAt_(event);
  }
  // Column A is generated at creation time and is not part of the request.
  if (!current.row[0] || current.row.slice(1).some((value, i) => value !== expected[i + 1])
      || mapSheet.getRange(current.rowNumber, 1, 1, MAP_INFO_COLUMN_COUNT).getFormulas()[0].some(Boolean)) {
    throw importItemError_('DRIVE_PHOTO_RECOVERY_REQUIRED', 'pending pin changed.', false);
  }
  return hash;
}

function prepareMemberImport_(context, normalized, receipt, sheet, folderId) {
  if (context.mode === 'legacy') return;
  const key = normalized.idempotencyKeyHash;
  function checkUpload(id) {
    if (folderId) checkMemberUpload_(normalized, receipt, folderId, id);
  }
  if (normalized.targetPinId) return checkUpload(normalized.targetPinId);
  const id = reservePinOwner_(context, key, receipt, sheet, checkUpload);
  pinOperation_.creation = { key, id };
  normalized.newPinId = id;
}

function checkPinMediaRead_(context, payload) {
  if (context.mode === 'legacy') return;
  if (typeof payload.pinId !== 'string' || payload.pinId.trim() !== payload.pinId
      || Object.keys(payload).some(key => key !== '__editToken' && key !== 'pinId')) denyPinAccess_();
}

function checkDeleteSelection_(context, data, ids, rows, bulk) {
  if (context.mode === 'legacy') return null;
  if (bulk && data.ids.some(id => typeof id !== 'string')) denyPinAccess_();
  const live = new Set(rows.slice(1).map(row => String(row[MAP_ID_INDEX] || '').trim()));
  if (ids.length && ids.every(id => !live.has(id))) {
    // Only an exact replay by the same still-authorized actor gets reload
    // guidance. Unknown and foreign IDs take the same denial path.
    const digest = pinDeleteSelectionHash_(context, data, ids, bulk);
    const receipts = readPinRelationCleanup_(context, ensureImportReceiptSchemaForSave_(), ids).records;
    if (digest && ids.every(id => receipts.get(id)?.itemId === digest)) {
      return serverFailure_('PIN_DELETE_CONFLICT');
    }
    denyPinAccess_();
  }
  const index = requirePinTargets_(context, ids, rows, 'canDelete');
  // Check the ownership table before any destructive operation, including
  // one by a manager who does not otherwise need it to edit an old pin.
  if (context.actor.role !== 'editor') readPinOwners_(context.ss);
  else checkPinFiles_(ids.map(id => index.pins.get(id)));
  const versions = bulk ? data.versions : [data];
  const selected = new Set(ids);
  if (!Array.isArray(versions) || versions.length !== ids.length || (bulk && data.ids.length !== ids.length)) {
    return serverFailure_('PIN_DELETE_CONFLICT');
  }
  for (const version of versions) {
    if (!version || !selected.delete(version.id)) return serverFailure_('PIN_DELETE_CONFLICT');
    const row = index.pins.get(version.id);
    if (pinVersionConflict_(version, row[13]) || data.expectedFileIds[version.id] !== String(row[6] || '')) {
      return serverFailure_('PIN_DELETE_CONFLICT');
    }
  }
  return null;
}

function retirePinOwners_(context, ids) {
  if (context.mode === 'legacy' || !ids.length) return;
  const owners = readPinOwners_(context.ss);
  const entries = ids.map(id => owners.byId.get(id)).filter(record => record && record.state !== 'deleted')
    .map(record => ({ rowNumber: record.row }));
  for (const run of groupContiguousPinDeleteRows_(entries)) {
    owners.sheet.getRange(run.startRow, 5, run.entries.length, 1)
      .setValues(run.entries.map(() => ['deleted']));
  }
}

function memberMediaHash_(context, normalized, hash, receipt) {
  if (context.mode === 'legacy' || !normalized.targetPinId) return hash;
  const bound = sha256Hex_(JSON.stringify([context.actor.memberId, hash]));
  if (receipt && (receipt.payloadHash !== bound || receipt.pinId !== normalized.targetPinId
      || receipt.targetPinId !== normalized.targetPinId || receipt.operationMode !== normalized.operationMode)) {
    denyPinAccess_();
  }
  return bound;
}

// A temporary filename alone never establishes ownership. Reuse only the
// verified managed copy for this receipt or an unlinked matching upload.
function checkMemberUpload_(normalized, receipt, folderId, pinId) {
  const audio = !!normalized.audioBytes;
  const key = normalized.idempotencyKeyHash;
  const name = audio ? importAudioTempFileName_(key) : normalized.targetPinId
    ? importPhotoAttachTempFileName_(key) : importTempFileName_(pinId);
  function checkPhotoSource(fileId) {
    if (audio || !normalized.sourceDriveFileId) return;
    const rows = readFixedWidthDataRows_(ensureImportReceiptSchemaForSave_(), IMPORT_RECEIPT_COLUMN_COUNT);
    if (rows.some(row => String(row[16]).trim() === fileId
        || (String(row[10]).trim() === fileId && row[0] !== key))) denyPinAccess_();
  }
  if (receipt && (receipt.tempFileName !== name || receipt.targetFolderId !== folderId
      || receipt.mediaKind !== (audio ? 'audio' : 'photo'))) denyPinAccess_();
  if (receipt && receipt.fileId) {
    const linked = readMapSnapshot_(openMapInfoSheet_()).slice(1).filter(row =>
      String(row[6] || '').trim() === receipt.fileId || String(row[15] || '').trim() === receipt.fileId);
    if (linked.length > 1 || linked.some(row => row[8] !== receipt.pinId
        || row[audio ? 15 : 6] !== receipt.fileId)) denyPinAccess_();
    const saved = DriveApp.getFileById(receipt.fileId);
    if (!mediaDriveIsActive_(saved) || !mediaDriveIsExactDirectChild_(saved, folderId)
        || saved.getMimeType() !== (audio ? 'audio/mpeg' : 'image/jpeg')) denyPinAccess_();
    if (!audio && normalized.sourceDriveFileId && receipt.state !== IMPORT_RECEIPT_STATES.COMPLETED) {
      checkPhotoSource(receipt.fileId);
      if (saved.getId() !== receipt.fileId || saved.getSize() !== normalized.jpegBytes.length
          || Utilities.base64Encode(saved.getBlob().getBytes()) !== normalized.base64.split(',')[1]) denyPinAccess_();
    }
    return;
  }
  const iterator = DriveApp.getFolderById(folderId).getFilesByName(name);
  if (!iterator.hasNext()) return;
  const file = iterator.next();
  if (!receipt || iterator.hasNext() || !mediaDriveIsExactDirectChild_(file, folderId)) denyPinAccess_();
  checkPhotoSource(file.getId());
  const expected = audio ? normalized.audioBase64 : normalized.base64.split(',')[1];
  if (file.getMimeType() !== (audio ? 'audio/mpeg' : 'image/jpeg')
      || file.getSize() !== (audio ? normalized.audioBytes : normalized.jpegBytes).length
      || Utilities.base64Encode(file.getBlob().getBytes()) !== expected
      || readMapSnapshot_(openMapInfoSheet_()).slice(1).some(row =>
        row[6] === file.getId() || row[15] === file.getId())) denyPinAccess_();
}

function photoIsManagedForPin_(pinId, fileId) {
  const receipts = ensureImportReceiptSchemaForSave_();
  const rows = readFixedWidthDataRows_(receipts, IMPORT_RECEIPT_COLUMN_COUNT);
  const matching = rows.filter(row => row[10] === fileId);
  if (matching.length !== 1 || matching[0][7] !== pinId || matching[0][17] !== 'photo') return false;
  const root = DriveApp.getFolderById(getMediaDriveRootId_());
  const folder = mediaDriveInspectFolder_(root, MEDIA_DRIVE_NAMES.photos);
  if (!folder || matching[0][8] !== folder.getId()) return false;
  const file = DriveApp.getFileById(fileId);
  return !file.isTrashed() && file.getMimeType() === 'image/jpeg'
    && mediaDriveIsExactDirectChild_(file, folder.getId());
}

// Cleanup after replacement/removal must still refer to the old managed
// audio of this very pin, even after its map cell has already changed.
function checkPreviousAudio_(pinId, fileId) {
  if (!fileId) denyPinAccess_();
  const selected = new Map([[fileId, { pin: pinId, kind: 'audio' }]]);
  checkFileReceipts_(selected);
}

function checkPinFiles_(rows) {
  const selected = new Map();
  for (const row of rows) {
    for (const column of [6, 15]) {
      if (row[column]) selected.set(row[column], { pin: row[8], kind: column === 6 ? 'photo' : 'audio' });
    }
  }
  if (selected.size) checkFileReceipts_(selected);
}

function checkFileReceipts_(selected) {
  const matches = new Set();
  for (const receipt of readFixedWidthDataRows_(ensureImportReceiptSchemaForSave_(), IMPORT_RECEIPT_COLUMN_COUNT)) {
    if (selected.has(receipt[16])) denyPinAccess_();
    const file = receipt[10];
    const target = selected.get(file);
    if (!target) continue;
    if (matches.has(file) || target.pin !== receipt[7] || target.kind !== receipt[17]
        || receipt[4] !== IMPORT_RECEIPT_STATES.COMPLETED) denyPinAccess_();
    matches.add(file);
  }
  if (matches.size !== selected.size) denyPinAccess_();
}

// Keep a separate, non-secret witness in the book before creating anything
// in Drive. Loss of both script checkpoints must not mean "start again".
function setupAnchor_(ss) {
  const records = ss.getDeveloperMetadata().filter(entry => entry.getKey() === WEB_SETUP_KEY_);
  if (!records.length) return null;
  if (records.length !== 1 || !records[0].getValue()) throw Error();
  return records[0].getValue();
}

function initializeMap(payload) {
  requireActionContext_('initialize', payload);
  return withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('initialize', payload);
    try {
      return initializeEmptyMap_(context, payload);
    } catch (_error) {
      // No provider details or retry suggestion on an uncertain write.
      return serverFailure_('SETUP_INTERRUPTED');
    }
  });
}

function setupFolder_(id, active, privateOnly) {
  if (!/^[\w-]{10,200}$/.test(id)) throw Error();
  const folder = DriveApp.getFolderById(id);
  if (folder.getId() !== id || folder.isTrashed()
      || ![DriveApp.Permission.OWNER, DriveApp.Permission.EDIT].includes(folder.getAccess(active))) throw Error();
  if (privateOnly && (folder.getSharingAccess() !== DriveApp.Access.PRIVATE
      || folder.getEditors().length || folder.getViewers().length)) throw Error();
}

function initializeEmptyMap_({ ss, mode, marker, active, binding }, payload) {
  const { name, requestId, folderId, folderMode } = payload;
  const auto = folderMode === 'auto';
  const url = normalizeWebAppUrl_(ScriptApp.getService().getUrl());
  if (typeof name !== 'string' || !name.trim() || name !== name.trim() || name.length > 100
      || /^[=+@'-]|[\x00-\x1f]/.test(name) || typeof requestId !== 'string' || !/^[\w-]{1,100}$/.test(requestId)
      || typeof folderId !== 'string' || (auto ? folderId !== '' : folderMode !== 'existing' || !/^[\w-]{10,200}$/.test(folderId))
      || !/^https:\/\/script\.google\.com\/(?:a\/)?macros\/(?:[a-z0-9.-]+\/)?s\/[\w-]+\/exec$/i.test(url)
      || typeof createMemberRoster_ !== 'function' || typeof readMemberRoster_ !== 'function') {
    return serverFailure_('SETUP_INVALID');
  }

  function checkBlank() {
    if (ss.getSheets().some(sheet => sheet.getLastRow() !== 0) || ss.getSheetByName('members')
        || inspectImportReceiptSchemaForSave_(ss.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), true).state !== 'missing') throw Error();
  }
  checkBlank();
  const properties = PropertiesService.getScriptProperties();
  const fingerprint = sha256Hex_(JSON.stringify([name, folderMode, folderId, url, binding]));
  const previous = properties.getProperty(WEB_SETUP_KEY_);
  let job;
  function checkpoint(stage) {
    job.stage = stage;
    properties.setProperties({ [ACCESS_KEY_]: job.marker, [WEB_SETUP_KEY_]: JSON.stringify(job) });
    if (properties.getProperty(ACCESS_KEY_) !== job.marker
        || properties.getProperty(WEB_SETUP_KEY_) !== JSON.stringify(job)) throw Error();
  }

  if (mode === 'empty') {
    if (previous !== null) throw Error();
    if (!auto) setupFolder_(folderId, active, false);
    job = { requestId, fingerprint, folderId, marker: 'initializing/' + Utilities.getUuid() + '/' + sha256Hex_(JSON.stringify(binding)) };
    ss.addDeveloperMetadata(WEB_SETUP_KEY_, job.marker);
    SpreadsheetApp.flush();
    if (setupAnchor_(ss) !== job.marker) throw Error();
    if (auto) {
      checkpoint('creating');
      checkSetupOwner_(job.marker, active);
      job.folderId = DriveApp.createFolder(name).getId();
    }
    checkpoint('folder');
  } else {
    job = JSON.parse(previous);
    if (job.marker !== marker || setupAnchor_(ss) !== marker || job.stage !== 'folder' || job.fingerprint !== fingerprint
        || (!auto && job.folderId !== folderId)) throw Error();
  }
  // Only the known folder stage can resume on the Web. Never repair partial sheets here.
  checkSetupOwner_(job.marker, active);
  setupFolder_(job.folderId, active, auto);
  checkBlank();
  checkpoint('sheets');
  const config = prepareConfigSheetFirst_(ss);
  config.getRange(2, 1, 5, 3).setValues([
    [ACCESS_KEY_, job.marker, ''],
    ['MAP_NAME', pinTextCellInput_(name), ''],
    ['IMAGE_DRIVE_URL', getDriveFolderUrl_(job.folderId), configDescription_('IMAGE_DRIVE_URL', 'en')],
    ['RENAME_FILE_WITH_TITLE', 'false', configDescription_('RENAME_FILE_WITH_TITLE', 'en')],
    [WEB_APP_URL_CONFIG_KEY, url, configDescription_(WEB_APP_URL_CONFIG_KEY, 'en')]
  ]);
  prepareMapSheets_(ss, null, 'missing');
  createMemberRoster_(ss);
  SpreadsheetApp.flush();
  const roster = readMemberRoster_(ss);
  if (roster.revision !== 0 || !Array.isArray(roster.members)
      || roster.members.length || !Array.isArray(roster.groups) || roster.groups.length || !ss.getSheetByName('members')
      || inspectImportReceiptSchemaForSave_(ss.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), true).state !== 'current'
      || readAccessConfig_(ss).marker !== job.marker) throw Error();
  checkSetupOwner_(job.marker, active);
  job.revision = roster.revision;
  job.ready = job.marker.replace(/^initializing\//, 'members/');
  checkpoint('verified');
  completeWebSetup_(ss, properties, job);
  return { ok: true, revision: roster.revision };
}

function completeWebSetup_(ss, properties, job) {
  const { ready } = job;
  if (readAccessConfig_(ss).marker === job.marker) {
    ss.getSheetByName(CONFIG_SHEET_NAME).getRange(2, 2).setValue(ready);
    SpreadsheetApp.flush();
  }
  if (readAccessConfig_(ss).marker !== ready) throw Error();
  properties.setProperties({ [ACCESS_KEY_]: ready, [WEB_SETUP_KEY_]: JSON.stringify({ ...job, stage: 'complete' }) });
  if (properties.getProperty(WEB_SETUP_KEY_) !== JSON.stringify({ ...job, stage: 'complete' })
      || readAccessContext_()?.marker !== ready) throw Error();
}

function checkSetupOwner_(marker, active) {
  // Setting the first marker invalidates the original token. Check the current binding and identity directly.
  const current = readAccessContext_();
  if (current?.mode !== 'initializing' || current.marker !== marker
      || current.actor.role !== 'owner' || current.active !== active) throw Error();
}

function inspectSetupRecovery_({ ss, binding, current, properties }) {
  const job = JSON.parse(properties.getProperty(WEB_SETUP_KEY_));
  const marker = job?.marker;
  const access = properties.getProperty(ACCESS_KEY_);
  if (!current || !marker || setupAnchor_(ss) !== marker
      || (access !== marker && !(job.stage === 'verified' && job.ready === access && readAccessConfig_(ss).marker === access))
      || !/^initializing\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\/[0-9a-f]{64}$/.test(marker)
      || marker.split('/')[2] !== sha256Hex_(JSON.stringify(binding))
      || properties.getProperty(MIGRATION_KEY_) !== null || properties.getProperty(LEGACY_STOPPED_KEY_) !== null) throw Error();
  return { job, access, folderEvidence: properties.getProperty('DTP_RECOVER_FOLDER_V1') };
}

// Only complete, untouched headers and the original empty roster can be
// finalized. Never fill gaps, repair history, adopt data or create a folder.
function recoverWebSetup_() {
  return privateInstallationStep_(arguments.length, inspectSetupRecovery_, (target, { job, folderEvidence }) => {
    const { ss, properties, active, binding } = target;
    if (job.stage === 'creating') {
      if (job.folderId !== '' || !folderEvidence?.startsWith(job.marker + '/')
          || ss.getSheets().some(sheet => sheet.getLastRow() !== 0)) throw Error();
      const folderId = folderEvidence.slice(job.marker.length + 1);
      setupFolder_(folderId, active, true);
      const raw = JSON.stringify({ ...job, stage: 'folder', folderId });
      properties.setProperties({ [WEB_SETUP_KEY_]: raw });
      return properties.getProperty(WEB_SETUP_KEY_) === raw;
    }
    const ready = job.marker.replace(/^initializing\//, 'members/');
    if (job.stage !== 'sheets' && !(job.stage === 'verified' && job.revision === 0 && job.ready === ready)) throw Error();
    const config = ss.getSheetByName(CONFIG_SHEET_NAME);
    const range = config.getDataRange();
    const rows = range.getValues();
    const url = normalizeWebAppUrl_(ScriptApp.getService().getUrl());
    if (rows.length !== 6 || config.getLastColumn() !== 3 || range.getFormulas().some(row => row.some(Boolean))
        || JSON.stringify(rows[0]) !== JSON.stringify(CONFIG_HEADERS_)
        || rows[1][0] !== ACCESS_KEY_ || (rows[1][1] !== job.marker && rows[1][1] !== job.ready)
        || rows[2][0] !== 'MAP_NAME' || rows[3][0] !== 'IMAGE_DRIVE_URL' || rows[3][1] !== getDriveFolderUrl_(job.folderId)
        || rows[4][0] !== 'RENAME_FILE_WITH_TITLE' || ![false, 'false'].includes(rows[4][1])
        || rows[5][0] !== WEB_APP_URL_CONFIG_KEY || rows[5][1] !== url) throw Error();
    const matches = (mode, id) => sha256Hex_(JSON.stringify([rows[2][1], mode, id, url, binding])) === job.fingerprint;
    const auto = matches('auto', '');
    if (!auto && !matches('existing', job.folderId)) throw Error();
    setupFolder_(job.folderId, active, auto);
    for (const [name, headers] of [
      [SHEET_NAME, MAP_INFO_HEADERS], [SHARE_LINKS_SHEET_NAME, SHARE_LINKS_HEADERS],
      [ROUTES_SHEET_NAME, ROUTES_HEADERS], [ROUTE_PINS_SHEET_NAME, ROUTE_PINS_HEADERS],
      [ROUTE_CACHE_SHEET_NAME, ROUTE_CACHE_HEADERS], [TRACKS_SHEET_NAME, TRACKS_HEADERS],
      [TRACK_SEGMENTS_SHEET_NAME, TRACK_SEGMENTS_HEADERS], [INPUT_PRESETS_SHEET_NAME, INPUT_PRESET_HEADERS],
      [IMPORT_RECEIPTS_SHEET_NAME, IMPORT_RECEIPT_HEADERS]
    ]) {
      const sheet = ss.getSheetByName(name);
      if (sheet.getLastRow() !== 1 || sheet.getLastColumn() !== headers.length) throw Error();
      const header = sheet.getRange(1, 1, 1, headers.length);
      if (header.getFormulas()[0].some(Boolean) || JSON.stringify(header.getValues()[0]) !== JSON.stringify(headers)) throw Error();
    }
    if (ss.getSheetByName('pin_owners') || readMemberRoster_(ss).revision !== 0) throw Error();
    if (job.stage === 'sheets') {
      Object.assign(job, { stage: 'verified', revision: 0, ready });
      properties.setProperties({ [WEB_SETUP_KEY_]: JSON.stringify(job) });
      if (properties.getProperty(WEB_SETUP_KEY_) !== JSON.stringify(job)) throw Error();
    }
    completeWebSetup_(ss, properties, job);
    return true;
  }, 'SETUP_RECOVERY_UNAVAILABLE');
}

// A trusted operator must match the original installation record independently.
// Neither bindContainer_ nor any web request can provision these attestations.
const MIGRATION_INSTALLER_KEY_ = 'DTP_MIGRATION_INSTALLER_V1';

function privateInstallation_() {
  const { active, effective } = readIdentity_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scriptId = ScriptApp.getScriptId();
  const spreadsheetId = ss.getId();
  if (!active || active !== effective || !validContainerId_(scriptId) || !validContainerId_(spreadsheetId)) throw Error();
  const binding = { scriptId, spreadsheetId, installerHash: sha256Hex_(active) };
  const current = readContainerBinding_();
  if ((current && JSON.stringify(current) !== JSON.stringify(binding))
      || SpreadsheetApp.openById(spreadsheetId).getId() !== spreadsheetId) throw Error();
  return { ss, binding, current, active, properties: PropertiesService.getScriptProperties() };
}

// The editor's active parent is required before waiting and again inside the lock.
// Avoid returning provider messages, user identifiers or the contents of config.
function privateInstallationStep_(argumentCount, inspect, apply, failure) {
  try {
    if (argumentCount) throw Error();
    const before = inspect(privateInstallation_());
    const result = withSpreadsheetMutationLock_(function() {
      const target = privateInstallation_();
      const now = inspect(target);
      if (JSON.stringify(before) !== JSON.stringify(now)) throw Error();
      return apply(target, now);
    });
    if (result === true) return true;
  } catch (_error) {
    // A failed call may already have committed its last checkpoint.
  }
  throw new Error(failure);
}

function migrationLayout_(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2);
  const values = range.getValues();
  const formulas = range.getFormulas();
  const rows = {};
  values.forEach(([key], i) => {
    if (![EDIT_KEY_CONFIG_KEY, EDIT_URL_CONFIG_KEY, ACCESS_KEY_, 'IMAGE_DRIVE_URL',
          'RENAME_FILE_WITH_TITLE', WEB_APP_URL_CONFIG_KEY].includes(key)) return;
    if (rows[key] || formulas[i][0] || (formulas[i][1] && key !== EDIT_URL_CONFIG_KEY)) throw Error();
    rows[key] = i + 2;
    // Validate this value separately. The rest must match even after the
    // final sheet write succeeds but the corresponding property write fails.
    // A legacy edit URL formula can recalculate when the key disappears.
    if (key === ACCESS_KEY_ || formulas[i][1]) values[i][1] = '';
  });
  const history = ss.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME);
  if (ss.getSheetByName('pin_owners')
      || checkedPinHeaders_(ss.getSheetByName(SHEET_NAME), SHEET_NAME).length !== MAP_INFO_COLUMN_COUNT
      || inspectImportReceiptSchemaForSave_(history, true).state !== 'current') throw Error();
  // A legacy Drive reservation has no member identity, even before a pin exists.
  for (const row of readFixedWidthDataRows_(history, IMPORT_RECEIPT_COLUMN_COUNT)) {
    if (row[16] !== '' && row[17] !== 'audio' && row[4] !== IMPORT_RECEIPT_STATES.COMPLETED) throw Error();
  }
  function fingerprint() {
    // Clearing a last URL row may shorten the used range.
    while (values.length && values[values.length - 1].every(v => v === '')
        && formulas[formulas.length - 1].every(v => v === '')) {
      values.pop();
      formulas.pop();
    }
    return sha256Hex_(JSON.stringify([values, formulas]));
  }
  const layout = { rows, fingerprint: fingerprint() };
  if (rows[EDIT_KEY_CONFIG_KEY]) {
    values[rows[EDIT_KEY_CONFIG_KEY] - 2] = [ACCESS_KEY_, ''];
    layout.afterKey = fingerprint();
    if (rows[EDIT_URL_CONFIG_KEY]) {
      const index = rows[EDIT_URL_CONFIG_KEY] - 2;
      values[index] = ['', ''];
      formulas[index] = ['', ''];
    }
    layout.retired = fingerprint();
  }
  return layout;
}

function migrationInspection_(target) {
  const { ss, binding, current, properties } = target;
  const identity = sha256Hex_(JSON.stringify(binding));
  if (setupAnchor_(ss) !== null || properties.getProperty(MIGRATION_INSTALLER_KEY_) !== identity
      || properties.getProperty(WEB_SETUP_KEY_) !== null) throw Error();
  const marker = properties.getProperty(ACCESS_KEY_);
  const job = readMigrationJob_(properties.getProperty(MIGRATION_KEY_));
  if (job && job.marker.split('/')[2] !== identity) throw Error();
  const layout = migrationLayout_(ss);
  return { identity, current, marker, job, layout, sheetMarker: readAccessConfig_(ss).marker,
    hasRoster: !!ss.getSheetByName('members'), stopped: properties.getProperty(LEGACY_STOPPED_KEY_) };
}

function migrationReadyMarker_(job) {
  return job.marker.replace(/^migrating\//, 'members/') + '/migrated';
}

// Private checkpoints only. Never run Drive setup here: it can move legacy files.
function migrationPhotos_(ss) {
  const selected = new Map();
  const pins = new Set();
  for (const row of readMapSnapshot_(ss.getSheetByName(SHEET_NAME)).slice(1)) {
    const fileId = row[MAP_PHOTO_INDEX];
    if (fileId === '') continue;
    const pin = row[MAP_ID_INDEX];
    if (!isValidDrivePhotoImportId_(fileId) || !pin || pins.has(pin) || selected.has(fileId)) throw Error();
    selected.set(fileId, { pin, kind: 'photo' });
    pins.add(pin);
  }
  if (!selected.size) return '';
  checkFileReceipts_(selected);
  const entries = Array.from(selected.keys(), fileId => ({ fileId }));
  const protection = requirePinPhotoProtection_(entries);
  const rootId = getMediaDriveRootId_();
  const root = DriveApp.getFolderById(rootId);
  if (!mediaDriveIsActive_(root) || root.getId() !== rootId) throw Error();
  const photos = mediaDriveInspectFolder_(root, MEDIA_DRIVE_NAMES.photos);
  if (!photos || !isValidDrivePhotoImportId_(photos.getId())) throw Error();
  for (const entry of entries) {
    if (pinDriveFileIsProtectedSource_(entry, protection)) throw Error();
    const file = DriveApp.getFileById(entry.fileId);
    if (file.getId() !== entry.fileId || !readPinPhotoFileBlob_(file, photos)) throw Error();
  }
  return sha256Hex_(JSON.stringify([photos.getId(), Array.from(selected)]));
}

// Drive reads can outlast a manual change to the release evidence. Check
// the active installation again before committing the inspected state.
function checkedMigrationPhotos_(ss, state) {
  const photos = migrationPhotos_(ss);
  if (JSON.stringify(migrationInspection_(privateInstallation_())) !== JSON.stringify(state)
      || (state.job && photos !== state.job.photos)) throw Error();
  return photos;
}

// Detect accidental edits (including stage or shutdown time). Script editors
// remain trusted. Never recreate a missing checkpoint from a sheet marker.
function readMigrationJob_(raw, allowPreviousComplete = false) {
  if (raw === null) return null;
  const { checksum, ...job } = JSON.parse(raw);
  if (!/^migrating\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\/[0-9a-f]{64}$/.test(job.marker)) throw Error();
  // Preserve an already completed pair from the previous build. Never use
  // this format for a transition, including repair of a partial completion.
  if (allowPreviousComplete && checksum === undefined && job.stage === 'complete'
      && Object.keys(job).length === 4 && /^[0-9a-f]{64}$/.test(job.fingerprint)
      && Number.isSafeInteger(job.stoppedAt) && job.stoppedAt > 0
      && Date.now() - job.stoppedAt >= EDIT_TOKEN_TTL_SECONDS * 1000) return job;
  if (checksum !== sha256Hex_(JSON.stringify(job))) throw Error();
  return job;
}

function migrationCheckpoint_(properties, job, marker) {
  const raw = JSON.stringify({ ...job, checksum: sha256Hex_(JSON.stringify(job)) });
  const records = { [MIGRATION_KEY_]: raw };
  if (marker) records[ACCESS_KEY_] = marker;
  properties.setProperties(records);
  if (Object.keys(records).some(key => properties.getProperty(key) !== records[key])) throw Error();
}

function checkMigrationReview_(ss, job, properties) {
  if (properties.getProperty(MIGRATION_INSTALLER_KEY_) !== job.marker.split('/')[2]
      || properties.getProperty(WEB_SETUP_KEY_) !== null
      || migrationLayout_(ss).fingerprint !== job.fingerprint || readMemberRoster_(ss).revision !== 0) throw Error();
}

function prepareMigrationReview_(target, job) {
  const { ss, properties } = target;
  if (!ss.getSheetByName('members')) createMemberRoster_(ss);
  checkMigrationReview_(ss, job, properties);
  migrationCheckpoint_(properties, { ...job, stage: 'review' });
  return readAccessContext_()?.migration?.stage === 'review';
}

function startAccessMigration_() {
  return privateInstallationStep_(arguments.length, migrationInspection_, (target, state) => {
    const { ss, properties } = target;
    const { identity, marker, sheetMarker, layout, hasRoster, stopped } = state;
    if (marker !== null || sheetMarker !== null || hasRoster || stopped !== null
        || properties.getProperty(MIGRATION_KEY_) !== null || !readAccessConfig_(ss).key) throw Error();
    const job = { stage: 'retiring', marker: 'migrating/' + Utilities.getUuid() + '/' + identity,
      bound: !!state.current, original: layout.fingerprint, afterKey: layout.afterKey,
      fingerprint: layout.retired, photos: checkedMigrationPhotos_(ss, state) };
    // One durable record blocks this version's legacy paths before any sheet write.
    migrationCheckpoint_(properties, job);
    return retireLegacyAccess_(target, state, job);
  }, 'MIGRATION_UNAVAILABLE');
}

function retireLegacyAccess_(target, state, job) {
  const { ss, binding, properties } = target;
  const { current, identity, sheetMarker, marker, layout, hasRoster, stopped } = state;
  const urlRow = layout.rows[EDIT_URL_CONFIG_KEY];
  if (hasRoster || stopped !== null) throw Error();
  if (sheetMarker === null) {
    if (marker !== null || layout.fingerprint !== job.original || (!current && job.bound)) throw Error();
  } else if (!current || sheetMarker !== job.marker
      || layout.fingerprint !== (urlRow ? job.afterKey : job.fingerprint)
      || (marker !== null && (urlRow || marker !== job.marker))) throw Error();
  if (state.job) checkedMigrationPhotos_(ss, state);
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (sheetMarker === null) {
    if (!current) {
      properties.setProperties({ [CONTAINER_KEY_]: JSON.stringify(binding), [CONTAINER_CHECK_KEY_]: identity });
      if (JSON.stringify(readContainerBinding_()) !== JSON.stringify(binding)) throw Error();
    }
    sheet.getRange(layout.rows[EDIT_KEY_CONFIG_KEY], 1, 1, 2).setValues([[ACCESS_KEY_, job.marker]]);
  }
  if (urlRow) sheet.getRange(urlRow, 1, 1, 2).setValues([['', '']]);
  SpreadsheetApp.flush();
  if (readAccessConfig_(ss).marker !== job.marker || migrationLayout_(ss).fingerprint !== job.fingerprint) throw Error();
  if (marker === null) {
    properties.setProperties({ [ACCESS_KEY_]: job.marker });
    if (properties.getProperty(ACCESS_KEY_) !== job.marker) throw Error();
  }
  const preparing = { stage: 'preparing', marker: job.marker, fingerprint: job.fingerprint, photos: job.photos };
  migrationCheckpoint_(properties, preparing);
  return prepareMigrationReview_(target, preparing);
}

// Confirmation records the installer’s review only. No deployment assertion,
// timestamp, destination or mode can be supplied by the browser.
function confirmAccessMigration(payload) {
  requireActionContext_('migration.confirm', payload);
  if (!memberFields_(payload, ['__editToken', 'confirmed']) || payload.confirmed !== true) throw Error('EDIT_ACCESS_DENIED');
  return withSpreadsheetMutationLock_(function() {
    const { migration } = requireActionContext_('migration.confirm', payload);
    try {
      migrationCheckpoint_(PropertiesService.getScriptProperties(), { ...migration, stage: 'confirmed' });
      return { ok: true };
    } catch (_error) {
      return serverFailure_('MIGRATION_INTERRUPTED');
    }
  });
}

// After all old deployments and in-flight executions have been retired,
// the release operator independently records this migration's marker.
function recordLegacyShutdown_() {
  return privateInstallationStep_(arguments.length, migrationInspection_, (target, state) => {
    const { job, marker, stopped } = state;
    if (job?.stage !== 'confirmed' || stopped !== marker || readAccessContext_()?.migration?.stage !== 'confirmed') throw Error();
    migrationCheckpoint_(target.properties, { ...job, stage: 'waiting', stoppedAt: Date.now() });
    return true;
  }, 'MIGRATION_UNAVAILABLE');
}

function commitAccessMigration_(target, state) {
  const { ss, properties } = target;
  const { job, marker, stopped, sheetMarker, layout } = state;
  const ready = migrationReadyMarker_(job);
  if (stopped !== job.marker || !Number.isSafeInteger(job.stoppedAt) || job.stoppedAt <= 0
      || Date.now() - job.stoppedAt < EDIT_TOKEN_TTL_SECONDS * 1000) throw Error();
  // Sheet first, then the two properties. Accept either partial result only
  // with the exact ready sheet for this job, never a completed pair.
  if (sheetMarker === job.marker) {
    if (marker !== job.marker || job.stage === 'complete') throw Error();
  } else if (sheetMarker !== ready || !(
    (job.stage === 'finishing' && (marker === job.marker || marker === ready))
    || (job.stage === 'complete' && marker === job.marker)
  )) throw Error();
  checkMigrationReview_(ss, job, properties);
  checkedMigrationPhotos_(ss, state);
  if (sheetMarker === job.marker) {
    const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
    const row = layout.rows[ACCESS_KEY_];
    const finishing = { ...job, stage: 'finishing' };
    migrationCheckpoint_(properties, finishing);
    sheet.getRange(row, 2).setValue(ready);
    SpreadsheetApp.flush();
    checkedMigrationPhotos_(ss, { ...state, job: finishing, sheetMarker: ready });
  }
  checkMigrationReview_(ss, job, properties);
  if (readAccessConfig_(ss).marker !== ready
      || layout.rows[EDIT_KEY_CONFIG_KEY] || layout.rows[EDIT_URL_CONFIG_KEY]) throw Error();
  migrationCheckpoint_(properties, { ...job, stage: 'complete' }, ready);
  return readAccessContext_()?.marker === ready;
}

function finishAccessMigration_() {
  return privateInstallationStep_(arguments.length, migrationInspection_, (target, state) => {
    if (state.job?.stage !== 'waiting' || readAccessContext_()?.migration?.stage !== 'waiting') throw Error();
    return commitAccessMigration_(target, state);
  }, 'MIGRATION_UNAVAILABLE');
}

function resumeAccessMigration_() {
  return privateInstallationStep_(arguments.length, migrationInspection_, (target, state) => {
    const { current, job, marker, sheetMarker, layout, stopped } = state;
    if (job?.stage === 'retiring') return retireLegacyAccess_(target, state, job);
    if (!current || !job) throw Error();
    if (job.stage === 'preparing' && stopped === null && marker === job.marker
        && marker === sheetMarker && layout.fingerprint === job.fingerprint) {
      checkedMigrationPhotos_(target.ss, state);
      return prepareMigrationReview_(target, job);
    }
    if (job.stage === 'finishing' || job.stage === 'complete') return commitAccessMigration_(target, state);
    throw Error();
  }, 'MIGRATION_UNAVAILABLE');
}

// ============================================================
// Input presets
// ============================================================

function normalizeInputPresetEnabled_(value) {
  if (value === false) return false;
  const normalized = String(value == null ? '' : value).trim().toLowerCase();
  if (normalized === 'false' || normalized === '0') return false;
  return true;
}

function normalizeInputPresetMode_(value, allowedModes, errorCode) {
  const mode = String(value || '').trim().toLowerCase();
  if (allowedModes.indexOf(mode) === -1) {
    return serverFailure_(errorCode);
  }
  return { ok: true, value: mode };
}

function normalizeInputPresetForSave_(source) {
  const data = source || {};
  const name = String(data.name || '').trim();
  if (!name) return serverFailure_('PRESET_NAME_REQUIRED');
  if (name.length > INPUT_PRESET_NAME_MAX_LENGTH) {
    return serverFailure_('PRESET_NAME_TOO_LONG', { limit: INPUT_PRESET_NAME_MAX_LENGTH });
  }

  const tagsModeResult = normalizeInputPresetMode_(data.tagsMode, ['keep', 'set', 'clear'], 'PRESET_TAGS_MODE_INVALID');
  if (!tagsModeResult.ok) return tagsModeResult;
  const colorModeResult = normalizeInputPresetMode_(data.colorMode, ['keep', 'set'], 'PRESET_COLOR_MODE_INVALID');
  if (!colorModeResult.ok) return colorModeResult;
  const iconModeResult = normalizeInputPresetMode_(data.iconMode, ['keep', 'set'], 'PRESET_ICON_MODE_INVALID');
  if (!iconModeResult.ok) return iconModeResult;
  const statusModeResult = normalizeInputPresetMode_(data.statusMode, ['keep', 'set', 'clear'], 'PRESET_STATUS_MODE_INVALID');
  if (!statusModeResult.ok) return statusModeResult;

  const tagsMode = tagsModeResult.value;
  const colorMode = colorModeResult.value;
  const iconMode = iconModeResult.value;
  const statusMode = statusModeResult.value;
  if (tagsMode === 'keep' && colorMode === 'keep' && iconMode === 'keep' && statusMode === 'keep') {
    return serverFailure_('PRESET_NO_CHANGES');
  }

  let tags = [];
  if (tagsMode === 'set') {
    try {
      tags = PinData.normalizeTags(data.tags);
    } catch (_error) {
      return serverFailure_('PRESET_TAG_LIMIT');
    }
  }

  let color = null;
  if (colorMode === 'set') {
    color = String(data.color || '').trim().toLowerCase();
    if (!SAFE_COLOR_RE.test(color)) {
      return serverFailure_('PRESET_COLOR_INVALID');
    }
  }

  let icon = null;
  if (iconMode === 'set') {
    icon = String(data.icon || '').trim().toLowerCase();
    if (PinData.ICON_OPTIONS.indexOf(icon) === -1) {
      return serverFailure_('PRESET_ICON_INVALID');
    }
  }

  let status = null;
  if (statusMode === 'set') {
    try {
      status = PinData.normalizeStatus(data.status);
    } catch (_error) {
      return serverFailure_('PRESET_STATUS_INVALID');
    }
    if (!status) return serverFailure_('PRESET_STATUS_REQUIRED');
  }

  return {
    ok: true,
    preset: {
      presetId: String(data.presetId || '').trim(),
      name: name,
      enabled: normalizeInputPresetEnabled_(data.enabled),
      orderIndex: Number(data.orderIndex),
      tagsMode: tagsMode,
      tags: tags,
      colorMode: colorMode,
      color: color,
      iconMode: iconMode,
      icon: icon,
      statusMode: statusMode,
      status: status,
      createdAt: data.createdAt ? String(data.createdAt) : '',
      updatedAt: data.updatedAt ? String(data.updatedAt) : ''
    }
  };
}

function inputPresetRowToSource_(row, fallbackOrderIndex) {
  return {
    presetId: row[0],
    name: row[1],
    enabled: row[2],
    orderIndex: Number.isFinite(Number(row[3])) ? Number(row[3]) : fallbackOrderIndex,
    tagsMode: row[4],
    tags: PinData.deserializeTags(row[5] || ''),
    colorMode: row[6],
    color: row[7] || null,
    iconMode: row[8],
    icon: row[9] || null,
    statusMode: row[10],
    status: row[11] || null,
    createdAt: row[12],
    updatedAt: row[13]
  };
}

function inputPresetRowToModel_(row, fallbackOrderIndex) {
  const result = normalizeInputPresetForSave_(inputPresetRowToSource_(row, fallbackOrderIndex));
  if (!result.ok) {
    throw new Error('Invalid input_presets row: ' + result.errorCode);
  }
  return result.preset;
}

function inputPresetToRow_(preset) {
  return [
    preset.presetId,
    preset.name,
    preset.enabled,
    preset.orderIndex,
    preset.tagsMode,
    preset.tagsMode === 'set' ? PinData.serializeTags(preset.tags) : '',
    preset.colorMode,
    preset.colorMode === 'set' ? preset.color : '',
    preset.iconMode,
    preset.iconMode === 'set' ? preset.icon : '',
    preset.statusMode,
    preset.statusMode === 'set' ? preset.status : '',
    preset.createdAt,
    preset.updatedAt
  ];
}

function readInputPresetRows_(sheet) {
  const rowCount = Math.max(0, sheet.getLastRow() - 1);
  if (rowCount === 0) return [];
  return sheet.getRange(2, 1, rowCount, INPUT_PRESET_COLUMN_COUNT).getValues();
}

function inputPresetEntriesFromRows_(rows) {
  const entries = [];
  const seenIds = {};
  rows.forEach(function(row, index) {
    const presetId = String(row && row[0] || '').trim();
    if (!presetId) return;
    if (seenIds[presetId]) {
      throw new Error('Duplicate presetId in input_presets.');
    }
    seenIds[presetId] = true;
    entries.push({ rowIndex: index, rowNumber: index + 2, model: inputPresetRowToModel_(row, index) });
  });
  return entries;
}

function compareInputPresets_(left, right) {
  const orderDifference = Number(left.orderIndex) - Number(right.orderIndex);
  if (orderDifference !== 0) return orderDifference;
  const nameDifference = String(left.name).localeCompare(String(right.name), 'ja');
  if (nameDifference !== 0) return nameDifference;
  return String(left.presetId).localeCompare(String(right.presetId), 'ja');
}

function sortedInputPresetModels_(entries) {
  return entries.map(function(entry) { return entry.model; }).sort(compareInputPresets_);
}

function listInputPresets(data) {
  requireAction_('pin.create', data);
  const sheet = openInputPresetsSheet_();
  const entries = inputPresetEntriesFromRows_(readInputPresetRows_(sheet));
  return { ok: true, presets: sortedInputPresetModels_(entries) };
}

function saveInputPreset(data) {
  requireAction_('map.manage', data);
  const payload = data || {};
  const requestedPresetId = String(payload.presetId || '').trim();

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openInputPresetsSheet_();
    const rows = readInputPresetRows_(sheet);
    const entries = inputPresetEntriesFromRows_(rows);
    let existing = null;
    for (var i = 0; i < entries.length; i += 1) {
      if (entries[i].model.presetId === requestedPresetId) {
        existing = entries[i];
        break;
      }
    }
    if (requestedPresetId && !existing) {
      return serverFailure_('PRESET_NOT_FOUND');
    }
    if (!existing && entries.length >= MAX_INPUT_PRESETS) {
      return serverFailure_('PRESET_LIMIT', { limit: MAX_INPUT_PRESETS });
    }

    const source = Object.assign({}, existing ? existing.model : {}, payload);
    const normalized = normalizeInputPresetForSave_(source);
    if (!normalized.ok) return normalized;

    const now = currentUpdatedAt_();
    const preset = normalized.preset;
    preset.presetId = existing ? existing.model.presetId : Utilities.getUuid();
    preset.createdAt = existing ? existing.model.createdAt : now;
    preset.updatedAt = now;
    if (existing) {
      preset.orderIndex = existing.model.orderIndex;
    } else {
      const requestedOrderIndex = Number(payload.orderIndex);
      const tailOrderIndex = entries.reduce(function(maximum, entry) {
        const savedOrderIndex = Number(entry.model.orderIndex);
        return Number.isFinite(savedOrderIndex) ? Math.max(maximum, savedOrderIndex) : maximum;
      }, -1) + 1;
      preset.orderIndex = Number.isInteger(requestedOrderIndex) && requestedOrderIndex >= 0
        ? requestedOrderIndex
        : tailOrderIndex;
    }

    const rowNumber = existing ? existing.rowNumber : rows.length + 2;
    if (rowNumber > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), rowNumber - sheet.getMaxRows());
    }
    sheet.getRange(rowNumber, 1, 1, INPUT_PRESET_COLUMN_COUNT).setValues([inputPresetToRow_(preset)]);
    return { ok: true, preset: preset };
  });
}

function deleteInputPreset(data) {
  requireAction_('map.manage', data);
  const presetId = String(data && data.presetId || '').trim();
  if (!presetId) return serverFailure_('PRESET_ID_REQUIRED');

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openInputPresetsSheet_();
    const snapshot = readFormulaPreservingDataRows_(sheet, INPUT_PRESET_COLUMN_COUNT);
    const entries = inputPresetEntriesFromRows_(snapshot.values);
    let deleted = null;
    entries.forEach(function(entry) {
      entry.outputRow = snapshot.outputRows[entry.rowIndex].slice();
      if (entry.model.presetId === presetId) deleted = entry;
    });
    if (!deleted) return serverFailure_('PRESET_NOT_FOUND');

    const keptEntries = entries.filter(function(entry) {
      return entry.model.presetId !== presetId;
    }).sort(function(left, right) {
      return compareInputPresets_(left.model, right.model);
    });
    const outputRows = keptEntries.map(function(entry, index) {
      entry.model.orderIndex = index;
      const fixedWidth = inputPresetToRow_(entry.model);
      fixedWidth.forEach(function(value, columnIndex) {
        entry.outputRow[columnIndex] = value;
      });
      return entry.outputRow;
    });
    rewriteFixedWidthDataRows_(sheet, INPUT_PRESET_COLUMN_COUNT, snapshot.values.length, outputRows);
    return {
      ok: true,
      preset: deleted.model,
      presets: keptEntries.map(function(entry) { return entry.model; })
    };
  });
}

function updateInputPresetOrder(data) {
  requireAction_('map.manage', data);
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openInputPresetsSheet_();
    const rows = readInputPresetRows_(sheet);
    const entries = inputPresetEntriesFromRows_(rows);
    const requestedIds = data && data.presetIds;
    if (!Array.isArray(requestedIds)) {
      return serverFailure_('PRESET_ORDER_INVALID');
    }

    const normalizedIds = [];
    const requestedIdSet = {};
    for (var i = 0; i < requestedIds.length; i += 1) {
      const presetId = String(requestedIds[i] || '').trim();
      if (!presetId || requestedIdSet[presetId]) {
        return serverFailure_('PRESET_DUPLICATE_ID');
      }
      requestedIdSet[presetId] = true;
      normalizedIds.push(presetId);
    }

    const savedIdSet = {};
    entries.forEach(function(entry) { savedIdSet[entry.model.presetId] = true; });
    if (normalizedIds.length !== entries.length || normalizedIds.some(function(presetId) { return !savedIdSet[presetId]; })) {
      return serverFailure_('PRESET_ORDER_MISMATCH');
    }

    const orderById = {};
    normalizedIds.forEach(function(presetId, index) { orderById[presetId] = index; });
    const orderValues = rows.map(function(row) {
      const presetId = String(row && row[0] || '').trim();
      return [presetId ? orderById[presetId] : row[3]];
    });
    if (orderValues.length > 0) {
      sheet.getRange(2, 4, orderValues.length, 1).setValues(orderValues);
    }
    entries.forEach(function(entry) {
      entry.model.orderIndex = orderById[entry.model.presetId];
    });
    return { ok: true, presets: sortedInputPresetModels_(entries) };
  });
}

function ensureShareLinksSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(SHARE_LINKS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHARE_LINKS_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, SHARE_LINKS_HEADERS.length).setValues([SHARE_LINKS_HEADERS]);
  } else {
    const columnCount = Math.max(
      SHARE_LINKS_LEGACY_HEADERS.length,
      typeof sheet.getLastColumn === 'function' ? sheet.getLastColumn() : SHARE_LINKS_LEGACY_HEADERS.length
    );
    const headerValues = sheet.getRange(1, 1, 1, columnCount).getValues()[0];
    SHARE_LINKS_LEGACY_HEADERS.forEach(function(header, index) {
      if (headerValues[index] === '' || headerValues[index] == null) {
        sheet.getRange(1, index + 1).setValue(header);
        headerValues[index] = header;
      }
    });
    if (headerValues.indexOf(SHARE_ROUTE_TARGETS_HEADER) === -1) {
      const targetColumn = columnCount + 1;
      sheet.getRange(1, targetColumn).setValue(SHARE_ROUTE_TARGETS_HEADER);
    }
  }
  const styleColumnCount = Math.max(
    SHARE_LINKS_HEADERS.length,
    typeof sheet.getLastColumn === 'function' ? sheet.getLastColumn() : SHARE_LINKS_HEADERS.length
  );
  sheet.getRange(1, 1, 1, styleColumnCount)
    .setBackground('#1565c0')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  if (typeof sheet.setFrozenRows === 'function') sheet.setFrozenRows(1);
  return sheet;
}

function ensureHeaderSheet_(spreadsheet, sheetName, headers) {
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1565c0')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else {
    const headerValues = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    headers.forEach(function(header, index) {
      if (headerValues[index] === '' || headerValues[index] == null) {
        sheet.getRange(1, index + 1).setValue(header);
      }
    });
  }
  return sheet;
}

function normalizeShareLinkLabel_(value) {
  var label = String(value || '').trim();
  return label || DEFAULT_SHARE_LINK_LABEL;
}

function normalizeShareToken_(value) {
  if (value && typeof value === 'object' && value.token != null) {
    value = value.token;
  }
  return String(value || '').trim();
}

function normalizeShareColors_(values) {
  if (!Array.isArray(values)) return [];
  var seen = {};
  var result = [];
  values.forEach(function(value) {
    var color = String(value || '').trim();
    if (!SAFE_COLOR_RE.test(color)) return;
    color = color.toLowerCase();
    var key = color.toLowerCase();
    if (seen[key]) return;
    seen[key] = true;
    result.push(color);
  });
  return result;
}

function serializeShareColors_(values) {
  return normalizeShareColors_(values).join('|');
}

function deserializeShareColors_(value) {
  return normalizeShareColors_(String(value || '').split('|'));
}

function normalizeShareRouteIdsWithSet_(values) {
  if (!Array.isArray(values)) return [];
  for (var i = 0; i < values.length; i += 1) {
    if (isShareRouteNoneSentinel_(values[i])) return [SHARE_ROUTE_NONE_SENTINEL];
  }
  var seen = {};
  var result = [];
  values.forEach(function(value) {
    var routeId = normalizeRouteId_(value);
    if (!routeId || seen[routeId]) return;
    seen[routeId] = true;
    result.push(routeId);
  });
  return result;
}

function isShareRouteNoneSentinel_(value) {
  return String(value || '').trim() === SHARE_ROUTE_NONE_SENTINEL;
}

function isShareRouteSelectionNone_(routeIds) {
  return Array.isArray(routeIds) && routeIds.length === 1 && isShareRouteNoneSentinel_(routeIds[0]);
}

function deserializeShareRouteIds_(value) {
  return normalizeShareRouteIdsWithSet_(String(value || '').split('|'));
}

function isShareLinkEnabled_(value) {
  if (value === '' || value == null) return true;
  if (value === false) return false;
  return String(value).trim().toLowerCase() === 'true';
}

function shareLinksHeaderIndexMap_(headerRow) {
  const map = {};
  (Array.isArray(headerRow) ? headerRow : []).forEach(function(header, index) {
    const name = String(header || '').trim();
    if (name && map[name] == null) map[name] = index;
  });
  SHARE_LINKS_LEGACY_HEADERS.forEach(function(header, index) {
    if (map[header] == null) map[header] = index;
  });
  return map;
}

function shareRowValue_(row, headerMap, name) {
  const index = headerMap && headerMap[name];
  return index == null ? '' : row[index];
}

function normalizeShareRouteTargetId_(value) {
  const id = String(value == null ? '' : value).trim();
  if (!id || id.length > TRACK_ID_MAX_LENGTH || /[\u0000-\u001f\u007f]/.test(id)
      || /^[=+\-@]/.test(id)) return '';
  return id;
}

function shareRouteTargetKey_(type, id) {
  return String(type || '') + '\0' + String(id || '');
}

function normalizeShareRouteTargetsWithSet_(values, allowedKeySet) {
  if (!Array.isArray(values)) return null;
  const seen = {};
  const targets = [];
  for (const value of values) {
    if (!value || typeof value.type !== 'string' || typeof value.id !== 'string') return null;
    const type = value.type.trim();
    const id = normalizeShareRouteTargetId_(value.id);
    if (SHARE_ROUTE_TARGET_TYPES[type] !== true || !id) return null;
    const key = shareRouteTargetKey_(type, id);
    if (allowedKeySet && !allowedKeySet[key]) return null;
    if (seen[key]) continue;
    seen[key] = true;
    targets.push({ type: type, id: id });
  }
  return targets;
}

function getExistingShareRouteTargetKeySet_() {
  const allowed = {};
  try {
    getRouteGroups().forEach(function(group) {
      const id = normalizeShareRouteTargetId_(group && (group.routeId || group.id));
      if (id) allowed[shareRouteTargetKey_('pin-route', id)] = true;
    });
  } catch (_routeError) {
    // A missing route sheet must not broaden the selection.
  }
  try {
    const sheets = openValidatedTrackSheets_();
    readTrackMetadataEntries_(sheets.tracksSheet).forEach(function(entry) {
      try {
        const metadata = trackMetadataFromRow_(entry.row, entry.rowNumber);
        const type = metadata.sourceType === 'gpx' ? 'gpx-route'
          : (metadata.sourceType === 'geojson' ? 'geojson-route' : '');
        if (type) allowed[shareRouteTargetKey_(type, metadata.trackId)] = true;
      } catch (_metadataError) {
        // Corrupted tracks are never selectable for sharing.
      }
    });
  } catch (_trackError) {
    // Track storage is optional for legacy installations.
  }
  return allowed;
}

function normalizeShareRouteTargets_(values) {
  const allowed = Array.isArray(values) && values.length ? getExistingShareRouteTargetKeySet_() : null;
  return normalizeShareRouteTargetsWithSet_(values, allowed);
}

function parseShareRouteTargetsJson_(value) {
  const raw = String(value == null ? '' : value).trim();
  if (!raw) return { state: 'invalid', targets: [] };
  try {
    const parsed = JSON.parse(raw);
    const targets = parsed && parsed.v === 1 && normalizeShareRouteTargetsWithSet_(parsed.targets, null);
    const selection = targets ? { state: 'valid', targets: targets } : { state: 'invalid', targets: [] };
    if (parsed && parsed.journey !== undefined) selection.journey = parsed.journey;
    return selection;
  } catch (_error) {
    return { state: 'invalid', targets: [] };
  }
}

function shareRowToLink_(row, headerMap, targetSelection) {
  headerMap = headerMap || shareLinksHeaderIndexMap_(SHARE_LINKS_HEADERS);
  targetSelection = targetSelection || parseShareRouteTargetsJson_(shareRowValue_(row, headerMap, SHARE_ROUTE_TARGETS_HEADER));
  const tags = shareRowValue_(row, headerMap, 'tags');
  return {
    createdAt: shareRowValue_(row, headerMap, 'createdAt') ? String(shareRowValue_(row, headerMap, 'createdAt')) : '',
    label: normalizeShareLinkLabel_(shareRowValue_(row, headerMap, 'label')),
    token: shareRowValue_(row, headerMap, 'token') ? String(shareRowValue_(row, headerMap, 'token')) : '',
    // A numeric zero must never mean "no tag filter".
    tags: PinData.deserializeTags(tags === 0 ? '0' : tags),
    tagMode: String(shareRowValue_(row, headerMap, 'tagMode') || 'or') === 'and' ? 'and' : 'or',
    enabled: isShareLinkEnabled_(shareRowValue_(row, headerMap, 'enabled')),
    revokedAt: shareRowValue_(row, headerMap, 'revokedAt') ? String(shareRowValue_(row, headerMap, 'revokedAt')) : '',
    colors: deserializeShareColors_(shareRowValue_(row, headerMap, 'colors') || ''),
    routeIds: deserializeShareRouteIds_(shareRowValue_(row, headerMap, 'routeIds') || ''),
    routeTargetsState: targetSelection.state,
    routeTargets: targetSelection.targets
  };
}

// Check a journey link before projecting even its pins. A lost leading zero
// could otherwise select a different set of pins, including photos and audio.
function shareRowAccess_(row, index) {
  const selection = parseShareRouteTargetsJson_(shareRowValue_(row, index, SHARE_ROUTE_TARGETS_HEADER));
  const grant = selection.journey;
  const tags = row[index.tags];
  // Without an issued scope even 2026 could have been "02026". Never guess.
  if (grant === undefined && typeof tags !== 'string') return null;
  const link = shareRowToLink_(row, index, selection);
  if (grant === undefined) return { link };
  const tagText = Number.isSafeInteger(tags) && tags >= 0 && !Object.is(tags, -0) ? String(tags) : tags;
  if (!grant || selection.state !== 'valid'
      || grant.scope !== journeyGrantHash_(link, grant.id, grant.revision)
      || tagText !== PinData.serializeTags(link.tags)
      || row[index.tagMode] !== link.tagMode || row[index.colors] !== serializeShareColors_(link.colors)
      || row[index.routeIds] !== link.routeIds.join('|')) return null;
  return { link, grant };
}

function findPinRowIndex_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow === 0) return -1;
  const ids = sheet.getRange(1, MAP_ID_INDEX + 1, lastRow, 1).getValues();
  const index = ids.findIndex(function(row, i) {
    return i > 0 && row[0] === id;
  });
  return index < 0 && ids[0][0] === id ? 0 : index;
}

function currentUpdatedAt_(previous) {
  const now = new Date();
  // Advance the version even for same-millisecond saves. Compare legacy rows as stored strings.
  const prior = typeof previous === 'string' && /^\d{4}-\d\d-\d\dT/.test(previous)
    ? Date.parse(previous) : NaN;
  return prior >= now.getTime() ? new Date(prior + 1).toISOString() : now.toISOString();
}

function pinVersionConflict_(data, current) {
  if (Object.prototype.hasOwnProperty.call(data, 'expectedUpdatedAt')
      && data.expectedUpdatedAt === String(current || '')) return null;
  return { ok: false, errorCode: 'PIN_UPDATE_CONFLICT', error: translate_('edit.concurrentUpdate') };
}

// ============================================================
// Folder navigation
// ============================================================

function getFolderContents_(folderId) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const imageMimeTypes = ['image/jpeg', 'image/png', 'image/gif', 'image/webp'];
    const folders = [];
    const subFolders = folder.getFolders();
    while (subFolders.hasNext()) {
      const current = subFolders.next();
      folders.push({
        id: current.getId(),
        name: current.getName(),
        type: 'folder',
        url: getDriveFolderUrl_(current.getId())
      });
    }
    folders.sort(function(a, b) { return a.name.localeCompare(b.name, 'ja'); });

    const images = [];
    const files = folder.getFiles();
    while (files.hasNext()) {
      const currentFile = files.next();
      if (imageMimeTypes.indexOf(currentFile.getMimeType()) === -1) continue;
      images.push({
        id: currentFile.getId(),
        name: currentFile.getName(),
        type: 'image',
        url: currentFile.getUrl()
      });
    }
    images.sort(function(a, b) { return a.name.localeCompare(b.name, 'ja'); });

    return {
      items: folders.concat(images),
      folderId: folderId,
      folderName: folder.getName(),
      folderUrl: getDriveFolderUrl_(folderId)
    };
  } catch (error) {
    return { items: [], errorCode: 'DRIVE_IMPORT_FOLDER_READ_FAILED', error: translate_('import.drive.list') };
  }
}

function navigateToFolder(payload) {
  const context = requireActionContext_('settings', payload);
  if (context.mode !== 'legacy') {
    const root = getMediaDriveRootId_();
    const visited = new Set();
    let id = payload.folderId;
    try {
      while (id !== root) {
        if (!isValidDrivePhotoImportId_(id) || visited.has(id)) denyPinAccess_();
        visited.add(id);
        const folder = DriveApp.getFolderById(id);
        const parents = mediaDriveDirectParentIds_(folder);
        if (!mediaDriveIsActive_(folder) || parents.length !== 1) denyPinAccess_();
        id = parents[0];
      }
    } catch (_) { denyPinAccess_(); }
  }
  return getFolderContents_(payload.folderId);
}

function getRootFolderContents(payload) {
  assertEditToken_(payload);
  const folderId = getRootFolderId_();
  if (!folderId) {
    return { items: [], errorCode: 'DRIVE_FOLDER_MISSING', error: translate_('server.error.DRIVE_FOLDER_MISSING') };
  }
  return getFolderContents_(folderId);
}

// ============================================================
// Drive photo import source (Phase 9-1)
// ============================================================

const DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES = 15 * 1024 * 1024;
const DRIVE_PHOTO_IMPORT_MAX_FOLDER_ENTRIES = 500;
const DRIVE_PHOTO_IMPORT_ID_PATTERN = /^[A-Za-z0-9_-]{10,200}$/;
const DRIVE_PHOTO_IMPORT_DANGEROUS_IDS = {
  '__proto__': true,
  'constructor': true,
  'prototype': true
};
const DRIVE_PHOTO_IMPORT_SHORTCUT_MIME = 'application/vnd.google-apps.shortcut';
const DRIVE_PHOTO_IMPORT_UNSAFE_DISPLAY_NAME_PATTERN = /[\x00-\x1f\x7f-\x9f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]/;

const DRIVE_PHOTO_IMPORT_ERROR_MESSAGES = {
  DRIVE_IMPORT_ACCESS_DENIED: 'import.drive.access',
  DRIVE_IMPORT_ROOT_MISSING: 'import.drive.root',
  DRIVE_IMPORT_FOLDER_ID_INVALID: 'import.drive.folder',
  DRIVE_IMPORT_FOLDER_READ_FAILED: 'import.drive.list',
  DRIVE_IMPORT_FOLDER_OUTSIDE_ROOT: 'import.drive.outside',
  DRIVE_IMPORT_FOLDER_TOO_LARGE: 'import.drive.overflow',
  DRIVE_IMPORT_FILE_ID_INVALID: 'import.drive.photo',
  DRIVE_IMPORT_FILE_NOT_FOUND: 'import.drive.openPhoto',
  DRIVE_IMPORT_FILE_OUTSIDE_ROOT: 'import.drive.outsidePhoto',
  DRIVE_IMPORT_FILE_TYPE_UNSUPPORTED: 'import.drive.format',
  DRIVE_IMPORT_FILE_TOO_LARGE: 'import.drive.size',
  DRIVE_IMPORT_FILE_READ_FAILED: 'import.drive.read'
};

function drivePhotoImportHasOwn_(value, key) {
  return !!value && Object.prototype.hasOwnProperty.call(value, key);
}

function drivePhotoImportFailure_(code) {
  const safeCode = drivePhotoImportHasOwn_(DRIVE_PHOTO_IMPORT_ERROR_MESSAGES, code)
    ? code : 'DRIVE_IMPORT_FILE_READ_FAILED';
  return {
    ok: false,
    errorCode: safeCode,
    error: translate_(DRIVE_PHOTO_IMPORT_ERROR_MESSAGES[safeCode])
  };
}

function drivePhotoImportError_(code) {
  const error = new Error(code);
  error.code = code;
  return error;
}

function drivePhotoImportFailureFromError_(error, fallbackCode) {
  let code = fallbackCode;
  try {
    if (error
        && drivePhotoImportHasOwn_(error, 'code')
        && typeof error.code === 'string'
        && drivePhotoImportHasOwn_(DRIVE_PHOTO_IMPORT_ERROR_MESSAGES, error.code)) {
      code = error.code;
    }
  } catch (_error) {
    code = fallbackCode;
  }
  return drivePhotoImportFailure_(code);
}

function isValidDrivePhotoImportId_(value) {
  if (typeof value !== 'string') return false;
  if (!DRIVE_PHOTO_IMPORT_ID_PATTERN.test(value)) return false;
  return !drivePhotoImportHasOwn_(DRIVE_PHOTO_IMPORT_DANGEROUS_IDS, value);
}

function getDrivePhotoImportRootId_() {
  const rootFolderId = getRootFolderId_();
  if (!isValidDrivePhotoImportId_(rootFolderId)) {
    throw drivePhotoImportError_('DRIVE_IMPORT_ROOT_MISSING');
  }
  return rootFolderId;
}

function drivePhotoImportExtensionOf_(name) {
  const match = String(name || '').trim().match(/\.([^.\s]+)$/);
  return match ? match[1].toLowerCase() : '';
}

function classifyDrivePhotoImportFile_(value) {
  const mimeKinds = {
    'image/jpeg': 'jpeg',
    'image/jpg': 'jpeg',
    'image/png': 'png',
    'image/webp': 'webp',
    'image/heic': 'heic',
    'image/heif': 'heic'
  };
  const extensionKinds = {
    jpg: 'jpeg', jpeg: 'jpeg', png: 'png', webp: 'webp', heic: 'heic', heif: 'heic'
  };
  const deniedExtensions = {
    svg: true, gif: true, bmp: true, tif: true, tiff: true, pdf: true
  };
  const name = value && typeof value.name === 'string' ? value.name : '';
  const type = value && typeof value.type === 'string' ? value.type.trim().toLowerCase() : '';
  const extension = drivePhotoImportExtensionOf_(name);
  const mimeKind = mimeKinds[type] || '';
  const extensionKind = extensionKinds[extension] || '';
  const genericMime = !type || type === 'application/octet-stream' || type === 'binary/octet-stream';
  const explicitlyDenied = !!deniedExtensions[extension]
    || type === 'image/svg+xml'
    || type === 'image/gif'
    || type === 'image/bmp'
    || type === 'image/tiff'
    || type === 'application/pdf'
    || /^video\//.test(type);
  if (explicitlyDenied || (type && !mimeKind && !genericMime)) {
    return { supported: false, kind: '', normalizedMimeType: '', extension: '' };
  }
  if (extension && !extensionKind && !mimeKind) {
    return { supported: false, kind: '', normalizedMimeType: '', extension: '' };
  }
  if (mimeKind && extensionKind && mimeKind !== extensionKind) {
    return { supported: false, kind: '', normalizedMimeType: '', extension: '' };
  }
  const kind = mimeKind || extensionKind;
  if (!kind) return { supported: false, kind: '', normalizedMimeType: '', extension: '' };
  const normalizedMimeType = mimeKind
    ? (type === 'image/jpg' ? 'image/jpeg' : type)
    : (kind === 'jpeg' ? 'image/jpeg' : 'image/' + extension);
  return {
    supported: true,
    kind: kind,
    normalizedMimeType: normalizedMimeType,
    extension: extension === 'jpeg' ? 'jpg' : extension
  };
}

function isValidDrivePhotoImportFileName_(value) {
  return typeof value === 'string'
    && value.length > 0
    && value.length <= 255
    && !DRIVE_PHOTO_IMPORT_UNSAFE_DISPLAY_NAME_PATTERN.test(value)
    && !/[\\/]/.test(value);
}

function drivePhotoImportSort_(values) {
  values.sort(function(a, b) {
    const left = a.name.toLocaleLowerCase();
    const right = b.name.toLocaleLowerCase();
    if (left < right) return -1;
    if (left > right) return 1;
    return a.id < b.id ? -1 : (a.id > b.id ? 1 : 0);
  });
  return values;
}

function drivePhotoImportModifiedAt_(file) {
  try {
    const value = file.getLastUpdated();
    const date = value instanceof Date ? value : new Date(value);
    return Number.isFinite(date.getTime()) ? date.toISOString() : '';
  } catch (_error) {
    return '';
  }
}

function listDrivePhotoImportFolder(payload) {
  try {
    try {
      assertEditToken_(payload);
    } catch (_error) {
      throw drivePhotoImportError_('DRIVE_IMPORT_ACCESS_DENIED');
    }
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
      throw drivePhotoImportError_('DRIVE_IMPORT_FOLDER_ID_INVALID');
    }
    let inheritedFolderId = false;
    try {
      inheritedFolderId = !drivePhotoImportHasOwn_(payload, 'folderId') && 'folderId' in payload;
    } catch (_error) {
      inheritedFolderId = true;
    }
    if (inheritedFolderId) throw drivePhotoImportError_('DRIVE_IMPORT_FOLDER_ID_INVALID');
    if (drivePhotoImportHasOwn_(payload, 'folderId') && payload.folderId !== '') {
      if (!isValidDrivePhotoImportId_(payload.folderId)) {
        throw drivePhotoImportError_('DRIVE_IMPORT_FOLDER_ID_INVALID');
      }
      throw drivePhotoImportError_('DRIVE_IMPORT_FOLDER_OUTSIDE_ROOT');
    }
    const inbox = listDriveMediaInbox({
      __editToken: payload.__editToken,
      mediaKind: 'photo'
    });
    if (!inbox || inbox.ok !== true) {
      const mediaCode = inbox && String(inbox.errorCode || '');
      const mappedCode = mediaCode === 'DRIVE_MEDIA_ACCESS_DENIED'
        ? 'DRIVE_IMPORT_ACCESS_DENIED'
        : (mediaCode === 'DRIVE_MEDIA_ROOT_MISSING'
          ? 'DRIVE_IMPORT_ROOT_MISSING'
          : (mediaCode === 'DRIVE_MEDIA_INBOX_TOO_LARGE'
            ? 'DRIVE_IMPORT_FOLDER_TOO_LARGE' : 'DRIVE_IMPORT_FOLDER_READ_FAILED'));
      throw drivePhotoImportError_(mappedCode);
    }
    const photos = Array.isArray(inbox.items) ? inbox.items.map(function(item) {
      return Object.assign({}, item, { imported: false });
    }) : [];
    return {
      ok: true,
      folder: { id: '', name: 'Import inbox', isRoot: true },
      parent: null,
      folders: [],
      photos: photos,
      ignoredUnsupportedFileCount: 0,
      counts: { folders: 0, photos: photos.length }
    };
  } catch (error) {
    return drivePhotoImportFailureFromError_(error, 'DRIVE_IMPORT_FOLDER_READ_FAILED');
  }
}

function readDrivePhotoImportFile(payload) {
  try {
    assertEditToken_(payload);
  } catch (_error) {
    return drivePhotoImportFailureFromError_(
      drivePhotoImportError_('DRIVE_IMPORT_ACCESS_DENIED'),
      'DRIVE_IMPORT_FILE_READ_FAILED'
    );
  }
  return readDriveMediaImportFile_(payload, 'photo');
}

// ============================================================
// Pin data access
// ============================================================

function startupTimingNow_() {
  if (typeof performance !== 'undefined' && performance
      && typeof performance.now === 'function') return performance.now();
  return Date.now();
}

function logStartupGasStage_(operation, stage, result, startedAt) {
  const durationMs = Math.max(0, Math.round(startupTimingNow_() - startedAt));
  if (typeof Logger !== 'undefined' && Logger && typeof Logger.log === 'function') {
    Logger.log('[startup] gas=' + operation + ' stage=' + stage
      + ' result=' + result + ' durationMs=' + durationMs);
  }
}

function measureStartupGasStage_(operation, stage, callback) {
  const startedAt = startupTimingNow_();
  try {
    const result = callback();
    logStartupGasStage_(operation, stage, 'success', startedAt);
    return result;
  } catch (caught) {
    logStartupGasStage_(operation, stage, 'failure', startedAt);
    throw caught;
  }
}

function getMapData(payload) {
  const context = payload && Object.prototype.hasOwnProperty.call(payload, '__editToken')
    ? requireActionContext_('pin.create', payload) : null;
  const totalStartedAt = startupTimingNow_();
  try {
    const sheetData = measureStartupGasStage_('getMapData', 'sheet-read', function() {
      const sheet = openMapInfoSheet_();
      if (sheet.getLastRow() === 0) return { empty: true, rows: [] };
      return { empty: false, rows: sheet.getDataRange().getValues() };
    });
    const pins = measureStartupGasStage_('getMapData', 'row-convert', function() {
      return sheetData.empty ? [] : PinData.rowsToPins(sheetData.rows);
    });
    const enrichedPins = measureStartupGasStage_('getMapData', 'drive-info', function() {
      return pins.map(function(pin) { return enrichPinWithDriveMeta_(pin); });
    });
    const response = measureStartupGasStage_('getMapData', 'response-build', function() {
      const index = context && pinAccessIndex_(context, sheetData.rows);
      return enrichedPins.map(function(pin) {
        const projected = toClientPin_(pin);
        if (index) projected.permissions = index.permissions(pin.id);
        return projected;
      });
    });
    logStartupGasStage_('getMapData', 'total', 'success', totalStartedAt);
    return response;
  } catch (caught) {
    logStartupGasStage_('getMapData', 'total', 'failure', totalStartedAt);
    throw caught;
  }
}

function toClientPin_(pin) {
  const projected = Object.assign({}, pin, { hasAudio: Boolean(pin.audioId) });
  delete projected.audioId;
  return projected;
}

function getPinDriveMeta(payload) {
  assertEditToken_(payload);
  const pinId = String(payload && payload.pinId || '').trim();
  if (!pinId) return { ok: false, folderUrl: '', error: 'missing_pin_id' };

  const sheet = openMapInfoSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { ok: false, folderUrl: '', error: 'pin_not_found' };

  const pinDriveRows = sheet.getRange(2, 7, lastRow - 1, 3).getValues();
  const pinDriveRow = pinDriveRows.find(function(row) {
    return row[2] === pinId;
  });
  if (!pinDriveRow) return { ok: false, folderUrl: '', error: 'pin_not_found' };

  const fileId = String(pinDriveRow[0] || '').trim();
  if (!fileId) return { ok: true, folderUrl: '' };

  try {
    return { ok: true, folderUrl: getParentFolderUrlByFileId_(fileId) };
  } catch (error) {
    if (typeof Logger !== 'undefined' && Logger.log) {
      Logger.log('getPinDriveMeta: drive lookup failed');
    }
    return { ok: false, folderUrl: '', error: 'drive_meta_unavailable' };
  }
}

function normalizeRouteId_(value) {
  return String(value || '').trim();
}

function logRouteNormalize_(reason, routeId) {
  const suffix = routeId ? ' for routeId=' + routeId : '';
  Logger.log('route_normalize: ' + reason + suffix);
}

function normalizeRouteName_(value, routeId) {
  const trimmed = String(value || '').trim();
  if (!trimmed) return { ok: false, error: 'route_name_required' };
  if (trimmed.length > 100) {
    logRouteNormalize_('name truncated to 100 chars', routeId);
    return { ok: true, value: trimmed.slice(0, 100) };
  }
  return { ok: true, value: trimmed };
}

function normalizeRouteColor_(value, routeId) {
  const color = String(value || '').trim();
  if (SAFE_COLOR_RE.test(color)) return color.toLowerCase();
  logRouteNormalize_('color "' + color + '" -> ' + DEFAULT_ROUTE_COLOR, routeId);
  return DEFAULT_ROUTE_COLOR;
}

function normalizeRouteMode_(value, routeId) {
  const mode = String(value || 'straight').trim();
  if (mode === 'straight' || mode === 'road') return mode;
  logRouteNormalize_('routeMode "' + mode + '" -> straight', routeId);
  return 'straight';
}

function normalizeRouteLineStyle_(value, routeId) {
  const style = String(value || '').trim().toLowerCase();
  if (ROUTE_LINE_STYLES[style]) return style;
  if (style) logRouteNormalize_('lineStyle "' + style + '" -> solid', routeId);
  return 'solid';
}

function normalizeRouteClosed_(value) {
  return value === true || String(value || '').trim().toLowerCase() === 'true';
}

function normalizeRouteDisplayEnabled_(value) {
  if (value === '' || value == null) return true;
  if (value === false) return false;
  return String(value).trim().toLowerCase() !== 'false';
}

function normalizeRoutePinId_(value) {
  const id = String(value || '').trim();
  return id || null;
}

function routeRowToGroup_(row, pinIds, hasProfile) {
  const routeId = normalizeRouteId_(row[0]);
  const closed = normalizeRouteClosed_(row[4]);
  const orderIndex = Number(row[9]);
  return {
    id: routeId,
    routeId: routeId,
    name: String(row[1] || ''),
    color: normalizeRouteColor_(row[2], routeId),
    routeMode: normalizeRouteMode_(row[3], routeId),
    ...(hasProfile && row[14] !== '' && row[14] != null ? { profile: String(row[14]) } : {}),
    closed: closed,
    startPinId: normalizeRoutePinId_(row[5]),
    endPinId: closed ? null : normalizeRoutePinId_(row[6]),
    createdAt: row[7] ? String(row[7]) : '',
    updatedAt: row[8] ? String(row[8]) : '',
    orderIndex: Number.isFinite(orderIndex) ? orderIndex : 0,
    visible: normalizeRouteDisplayEnabled_(row[10]),
    showNumbers: normalizeRouteDisplayEnabled_(row[11]),
    showLine: normalizeRouteDisplayEnabled_(row[12]),
    lineStyle: normalizeRouteLineStyle_(row[13], routeId),
    pinIds: Array.isArray(pinIds) ? pinIds.slice() : []
  };
}

function readRoutePinIdsByRoute_() {
  const sheet = openRoutePinsSheet_();
  if (sheet.getLastRow() < 2) return {};

  const rows = sheet.getDataRange().getValues().slice(1);
  const byRoute = {};
  rows.forEach(function(row, index) {
    const routeId = normalizeRouteId_(row[0]);
    const pinId = normalizeRoutePinId_(row[1]);
    if (!routeId || !pinId) return;
    const pinOrder = Number(row[2]);
    if (!byRoute[routeId]) byRoute[routeId] = [];
    byRoute[routeId].push({
      pinId: pinId,
      pinOrder: Number.isFinite(pinOrder) ? pinOrder : index
    });
  });
  Object.keys(byRoute).forEach(function(routeId) {
    byRoute[routeId].sort(function(a, b) {
      return a.pinOrder - b.pinOrder;
    });
    byRoute[routeId] = byRoute[routeId].map(function(item) {
      return item.pinId;
    });
  });
  return byRoute;
}

function readRouteRows_() {
  const sheet = openRoutesSheet_();
  if (sheet.getLastRow() < 2) return [];

  const pinIdsByRoute = readRoutePinIdsByRoute_();
  const rows = sheet.getDataRange().getValues();
  return rows.slice(1).map(function(row, index) {
    const routeId = normalizeRouteId_(row[0]);
    return {
      rowNumber: index + 2,
      row: row,
      group: routeRowToGroup_(row, pinIdsByRoute[routeId] || [], rows[0][14] === 'profile')
    };
  }).filter(function(entry) {
    return entry.group.routeId;
  });
}

function findRouteRow_(routeId) {
  const normalizedRouteId = normalizeRouteId_(routeId);
  const rows = readRouteRows_();
  for (var i = 0; i < rows.length; i += 1) {
    if (rows[i].group.routeId === normalizedRouteId) return rows[i];
  }
  return null;
}

function findRouteSheetRow_(routeId) {
  const normalizedRouteId = normalizeRouteId_(routeId);
  if (!normalizedRouteId) return null;
  const sheet = openRoutesSheet_();
  const rows = readFixedWidthDataRows_(sheet, ROUTES_HEADERS.length);
  for (var i = 0; i < rows.length; i += 1) {
    if (normalizeRouteId_(rows[i][0]) === normalizedRouteId) {
      return { rowNumber: i + 2, row: rows[i] };
    }
  }
  return null;
}

function getRouteGroups() {
  const startedAt = startupTimingNow_();
  try {
    const response = readRouteRows_().map(function(entry, index) {
      const group = entry.group;
      group.orderIndex = Number.isFinite(Number(entry.row[9])) ? Number(entry.row[9]) : index;
      return group;
    }).sort(function(a, b) {
      return a.orderIndex - b.orderIndex;
    });
    logStartupGasStage_('getRouteGroups', 'total', 'success', startedAt);
    return response;
  } catch (caught) {
    logStartupGasStage_('getRouteGroups', 'total', 'failure', startedAt);
    throw caught;
  }
}

function routeGroupToRow_(group) {
  return [
    group.routeId,
    group.name,
    group.color,
    group.routeMode,
    group.closed,
    group.startPinId || '',
    group.closed ? '' : (group.endPinId || ''),
    group.createdAt,
    group.updatedAt,
    group.orderIndex,
    group.visible !== false,
    group.showNumbers !== false,
    group.showLine !== false,
    normalizeRouteLineStyle_(group.lineStyle, group.routeId)
  ];
}

function saveRouteGroup(payload) {
  requireAction_('map.manage', payload);
  const data = payload || {};
  const requestedRouteId = normalizeRouteId_(data.routeId || data.id);
  if (data.routeId !== undefined && data.routeId !== null && !requestedRouteId) {
    return { ok: false, error: 'missing_route_id' };
  }

  const routeId = requestedRouteId || Utilities.getUuid();
  const nameResult = normalizeRouteName_(data.name, routeId);
  if (!nameResult.ok) return { ok: false, error: nameResult.error };
  const closed = normalizeRouteClosed_(data.closed);
  const rawStartPinId = normalizeRoutePinId_(data.startPinId);
  const rawEndPinId = normalizeRoutePinId_(data.endPinId);
  if (closed && rawEndPinId) {
    logRouteNormalize_('closed route endPinId cleared', routeId);
  }
  const endPinId = closed ? null : rawEndPinId;
  const orderIndex = Number(data.orderIndex);

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const existing = requestedRouteId ? findRouteRow_(routeId) : null;

    const existingPinIds = existing ? existing.group.pinIds : [];
    const pinIdSet = {};
    existingPinIds.forEach(function(pinId) { pinIdSet[pinId] = true; });
    if (rawStartPinId && !pinIdSet[rawStartPinId]) {
      return { ok: false, error: 'invalid_start_pin', pinId: rawStartPinId };
    }
    if (endPinId && !pinIdSet[endPinId]) {
      return { ok: false, error: 'invalid_end_pin', pinId: endPinId };
    }

    const sheet = openRoutesSheet_();
    const now = currentUpdatedAt_();
    const existingOrderIndex = existing ? Number(existing.row[9]) : NaN;
    const group = {
      routeId: routeId,
      name: nameResult.value,
      color: normalizeRouteColor_(data.color, routeId),
      routeMode: normalizeRouteMode_(data.routeMode, routeId),
      closed: closed,
      startPinId: rawStartPinId,
      endPinId: endPinId,
      createdAt: existing ? String(existing.row[7] || now) : now,
      updatedAt: now,
      orderIndex: Number.isFinite(orderIndex)
        ? orderIndex
        : (Number.isFinite(existingOrderIndex) ? existingOrderIndex : readRouteRows_().length),
      visible: normalizeRouteDisplayEnabled_(data.visible),
      showNumbers: normalizeRouteDisplayEnabled_(data.showNumbers),
      showLine: normalizeRouteDisplayEnabled_(data.showLine),
      lineStyle: normalizeRouteLineStyle_(data.lineStyle, routeId)
    };

    const profile = data.profile === undefined ? existing && existing.group.profile : data.profile;
    const values = routeGroupToRow_(group);
    if (profile != null) {
      if (!['driving', 'walking', 'cycling'].includes(profile)
          || (group.routeMode === 'road' && profile !== 'driving')) {
        return { ok: false, error: 'invalid_profile' };
      }
      if (sheet.getMaxColumns && sheet.getMaxColumns() < 15) sheet.insertColumnAfter(14);
      const header = sheet.getRange(1, 15);
      const key = header.getValues()[0][0];
      if (!key && sheet.getLastColumn() < 15) {
        header.setValue('profile');
        header.setNote(translate_('server.journey.profile', {}, sheetLanguage_()));
      } else if (key !== 'profile') return { ok: false, error: 'profile_column_in_use' };
      values.push(profile);
    } else if (existing && existing.group.profile) return { ok: false, error: 'invalid_profile' };
    if (existing) sheet.getRange(existing.rowNumber, 1, 1, values.length).setValues([values]);
    else sheet.appendRow(values);

    const saved = routeRowToGroup_(values, existingPinIds, true);
    return { ok: true, routeGroup: saved };
  });
}

function validateRoutePinIds_(pinIds) {
  if (!Array.isArray(pinIds)) return { ok: false, error: 'pin_ids_invalid' };
  if (pinIds.length > MAX_ROUTE_PINS) return { ok: false, error: 'too_many_pins' };

  const sheet = openMapInfoSheet_();
  const pinsById = Object.create(null);
  if (sheet.getLastRow() >= 2) {
    PinData.rowsToPins(sheet.getDataRange().getValues()).forEach(function(pin) {
      if (pin.id) pinsById[String(pin.id)] = pin;
    });
  }
  const seen = Object.create(null);
  const normalizedPinIds = [];
  for (var i = 0; i < pinIds.length; i += 1) {
    const pinId = normalizeRoutePinId_(pinIds[i]);
    if (!pinId || !Object.prototype.hasOwnProperty.call(pinsById, pinId)) {
      return { ok: false, error: 'pin_not_found', pinId: pinId || '' };
    }
    if (seen[pinId]) {
      return { ok: false, error: 'pin_ids_duplicated', pinId: pinId };
    }
    const pin = pinsById[pinId];
    const lat = pin && pin.lat;
    const lng = pin && pin.lng;
    if (lat == null || lng == null
        || typeof lat !== 'number' || !Number.isFinite(lat) || lat < -90 || lat > 90
        || typeof lng !== 'number' || !Number.isFinite(lng) || lng < -180 || lng > 180) {
      return { ok: false, error: 'pin_unplaced', pinId: pinId };
    }
    seen[pinId] = true;
    normalizedPinIds.push(pinId);
  }
  return { ok: true, pinIds: normalizedPinIds };
}

function setRoutePins(data) {
  requireAction_('map.manage', data);
  const routeId = normalizeRouteId_(data && data.routeId);
  if (!routeId) return { ok: false, error: 'missing_route_id' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    if (!findRouteSheetRow_(routeId)) return { ok: false, error: 'route_not_found' };

    const validation = validateRoutePinIds_(data && data.pinIds);
    if (!validation.ok) return validation;

    const sheet = openRoutePinsSheet_();
    const snapshot = readFormulaPreservingDataRows_(sheet, ROUTE_PINS_HEADERS.length);
    const keptRows = snapshot.outputRows.filter(function(_row, index) {
      const row = snapshot.values[index];
      return normalizeRouteId_(row[0]) !== routeId;
    });
    const now = currentUpdatedAt_();
    const replacementRows = validation.pinIds.map(function(pinId, index) {
      return [routeId, pinId, index, now, now];
    });
    rewriteFixedWidthDataRows_(
      sheet,
      ROUTE_PINS_HEADERS.length,
      snapshot.values.length,
      keptRows.concat(replacementRows)
    );
    return { ok: true, routeId: routeId, pinIds: validation.pinIds };
  });
}

function deleteRoutePinsForRoute_(routeId) {
  const normalizedRouteId = normalizeRouteId_(routeId);
  if (!normalizedRouteId) return [];

  const sheet = openRoutePinsSheet_();
  const result = filterAndRewriteFixedWidthDataRows_(
    sheet,
    ROUTE_PINS_HEADERS.length,
    function(row) { return normalizeRouteId_(row[0]) === normalizedRouteId; }
  );
  return result.removedRows.length > 0 ? [normalizedRouteId] : [];
}

function prepareRoutePinDeletionForPinIdSet_(pinIdSet) {
  const affectedRouteIds = Object.create(null);
  const sheet = openRoutePinsSheet_();
  const snapshot = readFormulaPreservingDataRows_(sheet, ROUTE_PINS_HEADERS.length);
  const keptRows = [];
  let removedCount = 0;
  snapshot.values.forEach(function(row, index) {
    const routeId = normalizeRouteId_(row[0]);
    const pinId = normalizeRoutePinId_(row[1]);
    if (pinId && pinIdSet[pinId]) {
      removedCount += 1;
      if (routeId) affectedRouteIds[routeId] = true;
    } else {
      keptRows.push(snapshot.outputRows[index]);
    }
  });
  return {
    sheet: sheet,
    previousRowCount: snapshot.values.length,
    keptRows: keptRows,
    removedCount: removedCount,
    affectedRouteIds: Object.keys(affectedRouteIds)
  };
}

function commitPreparedRoutePinDeletion_(prepared) {
  if (!prepared || prepared.removedCount === 0) return;
  rewriteFixedWidthDataRows_(
    prepared.sheet,
    ROUTE_PINS_HEADERS.length,
    prepared.previousRowCount,
    prepared.keptRows
  );
}

function deletePinRelationsAndCaches_(pinIds) {
  if (!Array.isArray(pinIds) || pinIds.length === 0) return [];
  const pinIdSet = Object.create(null);
  pinIds.forEach(function(pinId) {
    const normalizedPinId = normalizeRoutePinId_(pinId);
    if (normalizedPinId) pinIdSet[normalizedPinId] = true;
  });
  if (Object.keys(pinIdSet).length === 0) return [];

  const prepared = prepareRoutePinDeletionForPinIdSet_(pinIdSet);
  // Old clients can request cleanup of arbitrary missing IDs without a
  // deletion receipt. Keep endpoint changes limited to verified member work.
  const routes = pinOperation_?.locked ? openRoutesSheet_() : null;
  const endpoints = [];
  const affected = new Set(prepared.affectedRouteIds);
  if (routes) readFixedWidthDataRows_(routes, ROUTES_HEADERS.length).forEach(function(row, index) {
    for (const column of [5, 6]) {
      const id = normalizeRoutePinId_(row[column]);
      if (!id || !pinIdSet[id]) continue;
      endpoints.push({ row: index + 2, column: column + 1 });
      const routeId = normalizeRouteId_(row[0]);
      if (routeId) affected.add(routeId);
    }
  });
  prepared.affectedRouteIds = Array.from(affected);
  // Clear caches while both endpoint-only and membership references are still discoverable.
  invalidateRouteCacheForRoutes_(prepared.affectedRouteIds);
  if (pinOperation_?.locked && affected.size && readFixedWidthDataRows_(openRouteCacheSheet_(), ROUTE_CACHE_HEADERS.length)
      .some(row => affected.has(normalizeRouteId_(row[1])))) throw new Error('PIN_DELETE_CONFLICT');
  for (const cell of endpoints) {
    const range = routes.getRange(cell.row, cell.column);
    range.setValue('');
    if (range.getValue() !== '') throw new Error('PIN_DELETE_CONFLICT');
  }
  commitPreparedRoutePinDeletion_(prepared);
  if (pinOperation_?.locked && prepared.removedCount && readFixedWidthDataRows_(prepared.sheet, ROUTE_PINS_HEADERS.length)
      .some(row => row[1] && pinIdSet[normalizeRoutePinId_(row[1])])) throw new Error('PIN_DELETE_CONFLICT');
  return prepared.affectedRouteIds;
}

function findRouteIdsByPinIds_(pinIds) {
  if (!Array.isArray(pinIds) || pinIds.length === 0) return [];

  const pinIdSet = Object.create(null);
  pinIds.forEach(function(pinId) {
    const normalizedPinId = normalizeRoutePinId_(pinId);
    if (normalizedPinId) pinIdSet[normalizedPinId] = true;
  });
  if (Object.keys(pinIdSet).length === 0) return [];

  const sheet = openRoutePinsSheet_();
  if (sheet.getLastRow() < 2) return [];

  const routeIds = Object.create(null);
  const rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i += 1) {
    const pinId = normalizeRoutePinId_(rows[i][1]);
    const routeId = normalizeRouteId_(rows[i][0]);
    if (pinId && pinIdSet[pinId] && routeId) {
      routeIds[routeId] = true;
    }
  }
  return Object.keys(routeIds);
}

function normalizeRouteCacheKey_(value) {
  return String(value || '').trim();
}

function normalizeRouteCacheProvider_(value) {
  return String(value || '').trim() || 'unknown';
}

function normalizeRouteCacheCoords_(coords) {
  if (!Array.isArray(coords) || !coords.every(pair => Array.isArray(pair) && pair.length === 2
      && Number.isFinite(pair[0]) && Math.abs(pair[0]) <= 90
      && Number.isFinite(pair[1]) && Math.abs(pair[1]) <= 180)) return [];
  return coords;
}

function routeCacheRowToEntry_(row) {
  if (!row || row[3] !== SHARED_ROAD_ROUTE_CACHE_PROVIDER
      || (row[5] !== '' && row[5] != null && parseRouteCacheTimestamp_(row[5]) <= Date.now())) return null;
  let coords;
  try {
    coords = JSON.parse(String(row[2] || '[]'));
  } catch (_error) {
    return null;
  }
  const normalizedCoords = normalizeRouteCacheCoords_(coords);
  if (normalizedCoords.length < 2) return null;
  return {
    cacheKey: normalizeRouteCacheKey_(row[0]),
    routeId: normalizeRouteId_(row[1]),
    coords: normalizedCoords,
    provider: normalizeRouteCacheProvider_(row[3]),
    createdAt: row[4] ? String(row[4]) : ''
  };
}

function getRouteCache(data) {
  const cacheKey = normalizeRouteCacheKey_(data && data.cacheKey);
  if (!cacheKey) return { ok: false, error: 'missing_cache_key' };

  const entry = readLatestRouteCacheEntryByCacheKey_(cacheKey, normalizeRouteId_(data.routeId));
  return entry ? Object.assign({ ok: true }, entry) : { ok: false, miss: true };
}

function putRouteCache(data) {
  requireAction_('map.manage', data);
  const cacheKey = normalizeRouteCacheKey_(data && data.cacheKey);
  const routeId = normalizeRouteId_(data && data.routeId);
  const provider = normalizeRouteCacheProvider_(data && data.provider);
  const coords = normalizeRouteCacheCoords_(data && data.coords);
  if (!cacheKey) return { ok: false, error: 'missing_cache_key' };
  if (!routeId) return { ok: false, error: 'missing_route_id' };
  if (coords.length < 2) return { ok: false, error: 'invalid_coords' };

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const group = findRouteRow_(routeId)?.group;
    if (provider !== SHARED_ROAD_ROUTE_CACHE_PROVIDER || !group
        || cacheKey !== buildSharedRoadRouteCacheKey_(group, indexSharedPinsById_(getMapPinsForShare_()), provider)) {
      return { ok: false, error: 'stale_route' };
    }
    const sheet = openRouteCacheSheet_();
    const createdAt = currentUpdatedAt_();
    const row = [cacheKey, routeId, JSON.stringify(coords), provider, createdAt, ''];
    const rows = sheet.getLastRow() > 0 ? sheet.getDataRange().getValues() : [];
    for (var i = 1; i < rows.length; i += 1) {
      if (normalizeRouteCacheKey_(rows[i][0]) === cacheKey && rows[i][1] === routeId) {
        sheet.getRange(i + 1, 1, 1, ROUTE_CACHE_HEADERS.length).setValues([row]);
        return { ok: true, cacheKey: cacheKey, routeId: routeId, provider: provider, createdAt: createdAt };
      }
    }
    sheet.appendRow(row);
    return { ok: true, cacheKey: cacheKey, routeId: routeId, provider: provider, createdAt: createdAt };
  });
}

function deleteRouteCacheRowsForRouteIds_(routeIds) {
  if (!Array.isArray(routeIds) || routeIds.length === 0) return 0;

  const routeIdSet = Object.create(null);
  routeIds.forEach(function(routeId) {
    const normalizedRouteId = normalizeRouteId_(routeId);
    if (normalizedRouteId) routeIdSet[normalizedRouteId] = true;
  });
  if (Object.keys(routeIdSet).length === 0) return 0;

  const sheet = openRouteCacheSheet_();
  const result = filterAndRewriteFixedWidthDataRows_(
    sheet,
    ROUTE_CACHE_HEADERS.length,
    function(row) { return Boolean(routeIdSet[normalizeRouteId_(row[1])]); }
  );
  return result.removedRows.length;
}

function invalidateRouteCacheForRoutes_(routeIds) {
  return deleteRouteCacheRowsForRouteIds_(routeIds);
}

function invalidateRouteCacheForPins_(pinIds) {
  return invalidateRouteCacheForRoutes_(findRouteIdsByPinIds_(pinIds));
}

function invalidateRouteCacheForPin(data) {
  requireAction_('map.manage', data);
  const pinId = normalizeRoutePinId_(data && data.pinId);
  if (!pinId) return { ok: false, error: 'missing_pin_id' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    return { ok: true, deleted: invalidateRouteCacheForPins_([pinId]) };
  });
}

function invalidateRouteCacheForRoute(data) {
  requireAction_('map.manage', data);
  const routeId = normalizeRouteId_(data && data.routeId);
  if (!routeId) return { ok: false, error: 'missing_route_id' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    return { ok: true, deleted: invalidateRouteCacheForRoutes_([routeId]) };
  });
}

function getRouteCacheSheetForRead_() {
  return getRequiredSheet_(ROUTE_CACHE_SHEET_NAME);
}

function parseRouteCacheTimestamp_(value) {
  if (value instanceof Date && Number.isFinite(value.getTime())) return value.getTime();
  const parsed = Date.parse(String(value || ''));
  return Number.isFinite(parsed) ? parsed : 0;
}

function readLatestRouteCacheEntryByCacheKey_(cacheKey, routeId) {
  const normalizedCacheKey = normalizeRouteCacheKey_(cacheKey);
  if (!normalizedCacheKey) return null;

  const sheet = getRouteCacheSheetForRead_();
  if (!sheet || sheet.getLastRow() < 2) return null;

  const rows = sheet.getDataRange().getValues();
  let latestRow = null;
  let latestTimestamp = -1;
  let latestIndex = -1;
  for (var i = 1; i < rows.length; i += 1) {
    if (normalizeRouteCacheKey_(rows[i][0]) !== normalizedCacheKey) continue;
    if (routeId && rows[i][1] !== routeId) continue;
    if (!routeId && latestRow && latestRow[1] !== rows[i][1]) return null;
    const timestamp = parseRouteCacheTimestamp_(rows[i][4]);
    if (!latestRow || timestamp > latestTimestamp || (timestamp === latestTimestamp && i > latestIndex)) {
      latestRow = rows[i];
      latestTimestamp = timestamp;
      latestIndex = i;
    }
  }
  return latestRow ? routeCacheRowToEntry_(latestRow) : null;
}

function logSharedRoadRouteCache_(routeId, group, expectedCacheKey, hit, reason) {
  if (typeof Logger === 'undefined' || !Logger.log) return;
  Logger.log('shared_road_route_cache:'
    + ' cache ' + (hit ? 'hit' : 'miss')
    + (reason ? ' miss reason=' + reason : ''));
}

function getSharedRoutePinIdsForDisplay_(group) {
  if (!group || !Array.isArray(group.pinIds)) return [];
  const basePinIds = group.pinIds.map(function(pinId) {
    return normalizeRoutePinId_(pinId);
  }).filter(Boolean);

  const seen = {};
  return basePinIds.filter(function(pinId) {
    if (seen[pinId]) return false;
    seen[pinId] = true;
    return true;
  });
}

function roundSharedRouteCacheCoord_(value) {
  const num = Number(value);
  if (!Number.isFinite(num)) return '';
  const rounded = Math.round(num * 100000) / 100000;
  return (Object.is(rounded, -0) ? 0 : rounded).toFixed(5);
}

function buildSharedRoadRouteCacheKey_(group, pinById, provider, legacy) {
  if (provider !== SHARED_ROAD_ROUTE_CACHE_PROVIDER || (group?.profile != null && group.profile !== 'driving')) return '';
  if (!group || group.routeMode !== 'road') return '';
  const entries = getSharedRoutePinIdsForDisplay_(group).map(function(pinId) {
    const pin = pinById[pinId];
    if (!pin) return null;
    const { lat, lng } = pin;
    if (!Number.isFinite(lat) || !Number.isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) return null;
    return { pinId: pinId, latLng: [lat, lng] };
  }).filter(Boolean);
  if (entries.length < 2 || entries.length !== getSharedRoutePinIdsForDisplay_(group).length
      || entries.length + Number(!!group.closed) > 25) return '';

  const waypointKey = entries.map(function(entry) {
    return encodeURIComponent(entry.pinId) + ':'
      + (legacy ? entry.latLng.map(roundSharedRouteCacheCoord_) : entry.latLng).join(',');
  }).join('>');
  return [
    legacy ? provider : provider + '|driving',
    'road',
    group.closed === true ? 'true' : 'false',
    waypointKey
  ].join('|');
}

function getSharedPinsForShareLink_(shareLink, routeGroups) {
  return getMapPinsForShare_().filter(function(pin) {
    return matchesTagFilter_(pin, shareLink.tags, shareLink.tagMode)
      && matchesColorFilter_(pin, shareLink.colors);
  }).map(function(pin) {
    return toSharedPin_(pin, shareLink.tags);
  });
}

function isShareRouteIdAllowed_(routeId, routeIds) {
  routeId = normalizeRouteId_(routeId);
  return !!routeId && Array.isArray(routeIds) && !isShareRouteSelectionNone_(routeIds)
    && routeIds.indexOf(routeId) !== -1;
}

function getSharePinRouteIds_(shareLink) {
  if (!shareLink || shareLink.routeTargetsState !== 'valid') return [];
  return shareLink.routeTargets.filter(function(target) {
    return target.type === 'pin-route';
  }).map(function(target) { return target.id; });
}

function isSharePinRouteAllowedForLink_(routeId, shareLink) {
  return isShareRouteIdAllowed_(routeId, getSharePinRouteIds_(shareLink));
}

function filterSharedRouteGroupsForShareLink_(routeGroups, shareLink) {
  const routeIds = getSharePinRouteIds_(shareLink);
  if (!routeIds.length) return [];
  return routeGroups.filter(function(group) {
    return isShareRouteIdAllowed_(group && (group.routeId || group.id), routeIds);
  });
}

function buildSharedAllowedPinIdSet_(pins) {
  const allowedPinIdSet = {};
  (Array.isArray(pins) ? pins : []).forEach(function(pin) {
    const pinId = normalizeRoutePinId_(pin && pin.id);
    if (pinId) allowedPinIdSet[pinId] = true;
  });
  return allowedPinIdSet;
}

function indexSharedPinsById_(pins) {
  const pinById = {};
  (Array.isArray(pins) ? pins : []).forEach(function(pin) {
    const pinId = normalizeRoutePinId_(pin && pin.id);
    if (pinId) pinById[pinId] = pin;
  });
  return pinById;
}

function isRouteClosedToAllowedPins_(group, allowedPinIdSet) {
  const pinIds = getSharedRoutePinIdsForDisplay_(group);
  if (pinIds.length < 2) return false;
  for (var i = 0; i < pinIds.length; i += 1) {
    if (!allowedPinIdSet[pinIds[i]]) return false;
  }
  return true;
}

function getSharedRoadRouteCache_(token, routeId) {
  const shareLink = getShareLinkByToken_(token);
  if (!shareLink) return { ok: false };
  if (!shareLink.enabled || shareLink.revokedAt) return { ok: false };

  routeId = normalizeRouteId_(routeId);
  if (!routeId) return { ok: false };
  if (!isShareRouteIdAllowed_(routeId, shareLink.routeIds)) return { ok: false };
  if (!isSharePinRouteAllowedForLink_(routeId, shareLink)) return { ok: false };
  function miss(reason, group, expectedCacheKey) {
    logSharedRoadRouteCache_(routeId, group, expectedCacheKey, false, reason);
    return { ok: false };
  }

  const allRouteGroups = getRouteGroups();
  const sharedPins = getSharedPinsForShareLink_(shareLink, allRouteGroups);
  const allowedPinIdSet = buildSharedAllowedPinIdSet_(sharedPins);
  let rawGroup = null;
  for (var rawIndex = 0; rawIndex < allRouteGroups.length; rawIndex += 1) {
    if (normalizeRouteId_(allRouteGroups[rawIndex].routeId) === routeId) {
      rawGroup = allRouteGroups[rawIndex];
      break;
    }
  }
  if (!rawGroup || !isRouteClosedToAllowedPins_(rawGroup, allowedPinIdSet)) return miss('no_group', rawGroup, '');

  const sharedRouteGroups = getSharedRouteGroups_(sharedPins, allRouteGroups);
  let group = null;
  for (var i = 0; i < sharedRouteGroups.length; i += 1) {
    if (normalizeRouteId_(sharedRouteGroups[i].routeId) === routeId) {
      group = sharedRouteGroups[i];
      break;
    }
  }
  if (!group) return miss('no_group', null, '');
  if (group.routeMode !== 'road') return miss('not_road', group, '');
  if (!isRouteClosedToAllowedPins_(group, allowedPinIdSet)) return miss('no_group', group, '');

  const pinById = indexSharedPinsById_(sharedPins);
  const expectedCacheKey = buildSharedRoadRouteCacheKey_(group, pinById, SHARED_ROAD_ROUTE_CACHE_PROVIDER);
  if (!expectedCacheKey) return miss('no_expected_key', group, expectedCacheKey);

  let entry = readLatestRouteCacheEntryByCacheKey_(expectedCacheKey, routeId);
  if (!entry && rawGroup.profile == null) {
    const legacy = buildSharedRoadRouteCacheKey_(group, pinById, SHARED_ROAD_ROUTE_CACHE_PROVIDER, true);
    entry = readLatestRouteCacheEntryByCacheKey_(legacy, routeId);
  }
  if (!entry) return miss('no_cache', group, expectedCacheKey);
  if (entry.routeId !== routeId) return miss('route_id_mismatch', group, expectedCacheKey);
  if (!Array.isArray(entry.coords) || entry.coords.length < 2) return miss('invalid_coords', group, expectedCacheKey);

  logSharedRoadRouteCache_(routeId, group, expectedCacheKey, true, '');
  return { ok: true, routeId: routeId, coords: entry.coords };
}

function getSharedRoadRouteCache(data) {
  if (!data || typeof data.token !== 'string' || !data.token.trim()
      || typeof data.routeId !== 'string') return { ok: false };
  try {
    return getSharedRoadRouteCache_(data.token, data.routeId);
  } catch (error) {
    if (typeof Logger !== 'undefined' && Logger.log) {
      Logger.log('shared_road_route_cache_failed: unavailable');
    }
    return { ok: false };
  }
}

function deleteRouteGroup(data) {
  requireAction_('map.manage', data);
  const routeId = typeof data.routeId === 'string' ? normalizeRouteId_(data.routeId) : '';
  if (!routeId) return { ok: false, error: 'missing_route_id' };

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openRoutesSheet_();
    const existing = findRouteSheetRow_(routeId);
    if (!existing) {
      invalidateRouteCacheForRoutes_([routeId]);
      deleteRoutePinsForRoute_(routeId);
      return { ok: false, error: 'route_not_found' };
    }

    sheet.deleteRow(existing.rowNumber);
    invalidateRouteCacheForRoutes_([routeId]);
    deleteRoutePinsForRoute_(routeId);
    return { ok: true };
  });
}

function updateRoutesOrder(data) {
  requireAction_('map.manage', data);
  if (!data || !Array.isArray(data.orderedIds)) {
    return { ok: false, error: 'ordered_ids_required' };
  }

  const seen = {};
  const orderedIds = [];
  for (var i = 0; i < data.orderedIds.length; i += 1) {
    const routeId = normalizeRouteId_(data.orderedIds[i]);
    if (!routeId) return { ok: false, error: 'missing_route_id' };
    if (seen[routeId]) return { ok: false, error: 'duplicate_route_id', routeId: routeId };
    seen[routeId] = true;
    orderedIds.push(routeId);
  }

  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openRoutesSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      if (orderedIds.length > 0) {
        return { ok: false, error: 'route_not_found', routeId: orderedIds[0] };
      }
      return { ok: true, routeGroups: getRouteGroups() };
    }

    const routeValues = sheet.getRange(2, 1, lastRow - 1, ROUTES_HEADERS.length).getValues();
    const entries = [];
    const byId = {};
    routeValues.forEach(function(row, index) {
      const routeId = normalizeRouteId_(row[0]);
      if (!routeId) return;
      const entry = { routeId: routeId, rowOffset: index };
      entries.push(entry);
      byId[routeId] = entry;
    });
    for (var j = 0; j < orderedIds.length; j += 1) {
      if (!byId[orderedIds[j]]) {
        return { ok: false, error: 'route_not_found', routeId: orderedIds[j] };
      }
    }
    if (entries.length === 0) {
      return { ok: true, routeGroups: getRouteGroups() };
    }

    const orderedEntries = orderedIds.map(function(routeId) {
      return byId[routeId];
    });
    entries.forEach(function(entry) {
      if (!seen[entry.routeId]) orderedEntries.push(entry);
    });

    const orderRange = sheet.getRange(2, 10, lastRow - 1, 1);
    const orderValues = orderRange.getValues();
    const orderFormulas = orderRange.getFormulas();
    const output = orderValues.map(function(row, index) {
      return [orderFormulas[index][0] || row[0]];
    });
    orderedEntries.forEach(function(entry, index) {
      output[entry.rowOffset][0] = index;
    });
    orderRange.setValues(output);

    return { ok: true, routeGroups: getRouteGroups() };
  });
}

// ============================================================
//  Track storage
// ============================================================

function trackStorageError_(code, message, retryable) {
  const error = new Error(message);
  error.code = code;
  error.retryable = !!retryable;
  error.isTrackStorageError = true;
  return error;
}

function trackStorageFailureFromError_(error) {
  const known = error && error.isTrackStorageError === true;
  const candidate = known ? String(error.code || '') : '';
  const messages = {
    INVALID_TRACK_PAYLOAD: 'import.track.check',
    TRACK_REVISION_PAYLOAD_CONFLICT: 'server.error.TRACK_REVISION_PAYLOAD_CONFLICT',
    TRACK_LIMIT_EXCEEDED: 'import.track.limit',
    TRACK_STORAGE_BUSY: 'server.error.SPREADSHEET_MUTATION_BUSY',
    TRACK_NOT_FOUND: 'server.error.TRACK_NOT_FOUND',
    TRACK_SHEETS_MISSING: 'server.error.TRACK_SHEETS_MISSING',
    TRACK_STORAGE_CORRUPTED: 'import.track.storage',
    TRACK_METADATA_UPDATE_FAILED: 'server.error.TRACK_METADATA_UPDATE_FAILED',
    TRACK_METADATA_DELETE_FAILED: 'server.error.TRACK_METADATA_DELETE_FAILED',
    TRACK_SEGMENTS_DELETE_FAILED: 'server.error.TRACK_SEGMENTS_DELETE_FAILED',
    TRACK_SHARE_REFERENCES_DELETE_FAILED: 'server.error.TRACK_SHARE_REFERENCES_DELETE_FAILED',
    TRACK_STORAGE_FAILED: 'import.track.failed'
  };
  const code = Object.prototype.hasOwnProperty.call(messages, candidate) ? candidate : 'TRACK_STORAGE_FAILED';
  const retryableCodes = {
    TRACK_STORAGE_BUSY: true,
    TRACK_METADATA_UPDATE_FAILED: true,
    TRACK_METADATA_DELETE_FAILED: true,
    TRACK_SEGMENTS_DELETE_FAILED: true,
    TRACK_SHARE_REFERENCES_DELETE_FAILED: true,
    TRACK_STORAGE_FAILED: true
  };
  const failure = {
    ok: false,
    error: translate_(messages[code]),
    errorCode: code,
    retryable: known && typeof error.retryable === 'boolean'
      ? error.retryable : !!retryableCodes[code]
  };
  if (known && error.serverDeleted === true) failure.serverDeleted = true;
  return failure;
}

function normalizeTrackIdentifier_(value, field, maxLength) {
  if (typeof value !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', field + ' is invalid.', false);
  }
  const raw = value;
  const normalized = raw.trim();
  if (!normalized || normalized.length > maxLength
      || /[\u0000-\u001f\u007f]/.test(normalized)
      || /^[=+\-@\t\r]/.test(raw)
      || /^[=+\-@]/.test(normalized)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', field + ' is invalid.', false);
  }
  return normalized;
}

function normalizeTrackTime_(value) {
  if (value === '') return '';
  if (typeof value !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  const source = value;
  const match = source.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d{1,9}))?(Z|[+\-]\d{2}:\d{2})$/);
  if (!match) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const hour = Number(match[4]);
  const minute = Number(match[5]);
  const second = Number(match[6]);
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const monthDays = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  const offset = match[8];
  const offsetHour = offset === 'Z' ? 0 : Number(offset.slice(1, 3));
  const offsetMinute = offset === 'Z' ? 0 : Number(offset.slice(4, 6));
  if (year < 1 || month < 1 || month > 12 || day < 1 || day > monthDays[month - 1]
      || hour > 23 || minute > 59 || second > 59
      || offsetHour > 14 || offsetMinute > 59 || (offsetHour === 14 && offsetMinute !== 0)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  const milliseconds = ((match[7] || '') + '000').slice(0, 3);
  const canonical = match[1] + '-' + match[2] + '-' + match[3]
    + 'T' + match[4] + ':' + match[5] + ':' + match[6] + '.' + milliseconds + offset;
  const parsed = new Date(canonical);
  if (!Number.isFinite(parsed.getTime())) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  const normalized = parsed.toISOString();
  if (!/^\d{4}-/.test(normalized) || normalized.slice(0, 4) === '0000') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point time is invalid.', false);
  }
  return normalized;
}

function normalizeTrackPoint_(point) {
  if (!point || typeof point !== 'object' || Array.isArray(point)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point is invalid.', false);
  }
  const lat = point.lat;
  const lng = point.lng;
  if (typeof lat !== 'number' || !Number.isFinite(lat) || lat < -90 || lat > 90
      || typeof lng !== 'number' || !Number.isFinite(lng) || lng < -180 || lng > 180) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point coordinate is invalid.', false);
  }
  let elevation = point.elevation;
  if (elevation !== null && (typeof elevation !== 'number' || !Number.isFinite(elevation))) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point elevation is invalid.', false);
  }
  return {
    lat: lat,
    lng: lng,
    elevation: elevation,
    time: normalizeTrackTime_(point.time)
  };
}

function normalizeTrackSegments_(segments) {
  if (!Array.isArray(segments) || segments.length > MAX_TRACK_SEGMENTS) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track segments are invalid.', false);
  }
  let pointCount = 0;
  return segments.map(function(segment, segmentIndex) {
    if (!segment || typeof segment !== 'object' || Array.isArray(segment)
        || !Array.isArray(segment.points) || segment.points.length === 0) {
      throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track segment is invalid.', false);
    }
    const points = segment.points.map(normalizeTrackPoint_);
    pointCount += points.length;
    if (pointCount > MAX_TRACK_POINTS) {
      throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point limit exceeded.', false);
    }
    return { index: segmentIndex, points: points };
  });
}

function haversineTrackMeters_(a, b) {
  const radius = 6371008.8;
  const toRadians = Math.PI / 180;
  const lat1 = a.lat * toRadians;
  const lat2 = b.lat * toRadians;
  const deltaLat = (b.lat - a.lat) * toRadians;
  const deltaLng = (b.lng - a.lng) * toRadians;
  const sinLat = Math.sin(deltaLat / 2);
  const sinLng = Math.sin(deltaLng / 2);
  const h = sinLat * sinLat + Math.cos(lat1) * Math.cos(lat2) * sinLng * sinLng;
  return radius * 2 * Math.atan2(Math.sqrt(h), Math.sqrt(Math.max(0, 1 - h)));
}

function computeTrackSummary_(segments) {
  let pointCount = 0;
  let distanceMeters = 0;
  let minElevation = null;
  let maxElevation = null;
  let startTime = '';
  let endTime = '';
  let south = null;
  let west = null;
  let north = null;
  let east = null;
  (Array.isArray(segments) ? segments : []).forEach(function(segment) {
    const points = segment && Array.isArray(segment.points) ? segment.points : [];
    points.forEach(function(point, pointIndex) {
      pointCount += 1;
      if (pointIndex > 0) distanceMeters += haversineTrackMeters_(points[pointIndex - 1], point);
      if (point.elevation != null) {
        minElevation = minElevation == null ? point.elevation : Math.min(minElevation, point.elevation);
        maxElevation = maxElevation == null ? point.elevation : Math.max(maxElevation, point.elevation);
      }
      if (point.time) {
        if (!startTime) startTime = point.time;
        endTime = point.time;
      }
      south = south == null ? point.lat : Math.min(south, point.lat);
      north = north == null ? point.lat : Math.max(north, point.lat);
      west = west == null ? point.lng : Math.min(west, point.lng);
      east = east == null ? point.lng : Math.max(east, point.lng);
    });
  });
  return {
    segmentCount: Array.isArray(segments) ? segments.length : 0,
    pointCount: pointCount,
    distanceMeters: distanceMeters,
    minElevation: minElevation,
    maxElevation: maxElevation,
    startTime: startTime,
    endTime: endTime,
    bounds: south == null ? null : { south: south, west: west, north: north, east: east }
  };
}

function isInvalidTrackSourceName_(value) {
  return value.length > TRACK_SOURCE_NAME_MAX_LENGTH
    || /[\u0000-\u001f\u007f]/.test(value)
    || /[\\/]/.test(value)
    || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(value);
}

function normalizeTrackBundle_(data) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track payload is invalid.', false);
  }
  const trackId = normalizeTrackIdentifier_(data.trackId, 'trackId', TRACK_ID_MAX_LENGTH);
  const revisionId = normalizeTrackIdentifier_(data.revisionId, 'revisionId', TRACK_REVISION_ID_MAX_LENGTH);
  const name = typeof data.name === 'string' ? data.name.trim() : '';
  if (!name || name.length > TRACK_NAME_MAX_LENGTH) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track name is invalid.', false);
  }
  if (data.description != null && typeof data.description !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track description is invalid.', false);
  }
  const description = data.description == null ? '' : data.description;
  if (description.length > TRACK_DESCRIPTION_MAX_LENGTH) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track description is invalid.', false);
  }
  if (typeof data.color !== 'string'
      || PinData.COLOR_OPTIONS.indexOf(data.color.trim().toLowerCase()) === -1) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track color is invalid.', false);
  }
  const color = data.color.trim().toLowerCase();
  const sourceType = typeof data.sourceType === 'string' ? data.sourceType.trim().toLowerCase() : '';
  if (['gpx', 'geojson', 'manual'].indexOf(sourceType) === -1) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track sourceType is invalid.', false);
  }
  if (data.sourceName != null && typeof data.sourceName !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track sourceName is invalid.', false);
  }
  const sourceName = data.sourceName == null ? '' : data.sourceName.trim();
  if (isInvalidTrackSourceName_(sourceName)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track sourceName is invalid.', false);
  }
  const visible = data.visible === undefined ? true : data.visible;
  if (typeof visible !== 'boolean') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track visible is invalid.', false);
  }
  const lineStyle = data.lineStyle === undefined ? 'solid'
    : (typeof data.lineStyle === 'string' ? data.lineStyle.trim().toLowerCase() : '');
  if (!ROUTE_LINE_STYLES[lineStyle]) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track lineStyle is invalid.', false);
  }
  let orderIndex = null;
  if (data.orderIndex !== undefined && data.orderIndex !== null && data.orderIndex !== '') {
    if (!Number.isInteger(data.orderIndex) || data.orderIndex < 0) {
      throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track orderIndex is invalid.', false);
    }
    orderIndex = data.orderIndex;
  }
  const segments = normalizeTrackSegments_(data.segments);
  const summary = computeTrackSummary_(segments);
  return {
    id: trackId,
    trackId: trackId,
    revisionId: revisionId,
    name: name,
    description: description,
    color: color,
    sourceType: sourceType,
    sourceName: sourceName,
    segments: segments,
    segmentCount: summary.segmentCount,
    pointCount: summary.pointCount,
    distanceMeters: summary.distanceMeters,
    minElevation: summary.minElevation,
    maxElevation: summary.maxElevation,
    startTime: summary.startTime,
    endTime: summary.endTime,
    bounds: summary.bounds,
    orderIndex: orderIndex,
    visible: visible,
    lineStyle: lineStyle,
    lineWidth: 4
  };
}

function compactTrackPoint_(point) {
  return [point.lat, point.lng, point.elevation == null ? null : point.elevation, point.time || ''];
}

function hashTrackPayload_(normalized) {
  return sha256Hex_(JSON.stringify({
    kind: 'track',
    trackId: normalized.trackId,
    revisionId: normalized.revisionId,
    name: normalized.name,
    description: normalized.description,
    color: normalized.color,
    sourceType: normalized.sourceType,
    sourceName: normalized.sourceName,
    segments: normalized.segments.map(function(segment) {
      return segment.points.map(compactTrackPoint_);
    }),
    visible: normalized.visible,
    lineStyle: normalized.lineStyle,
    lineWidth: normalized.lineWidth
  }));
}

function getTrackStagePropertyKey_(trackId) {
  return TRACK_STAGE_PROPERTY_PREFIX_ + sha256Hex_('track-stage:' + trackId);
}

function getTrackRetiredRevisionPropertyPrefix_(trackId) {
  return TRACK_RETIRED_REVISION_PROPERTY_PREFIX_ + sha256Hex_('track:' + trackId) + '_';
}

function getTrackRetiredRevisionPropertyKey_(trackId, revisionId) {
  return getTrackRetiredRevisionPropertyPrefix_(trackId)
    + sha256Hex_('revision:' + revisionId);
}

function readTrackRetiredRevisionHash_(trackId, revisionId) {
  const value = PropertiesService.getScriptProperties().getProperty(
    getTrackRetiredRevisionPropertyKey_(trackId, revisionId)
  );
  if (!value) return null;
  if (!/^[0-9a-f]{64}$/.test(value)) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'retired track revision is invalid.', false);
  }
  return value;
}

function writeTrackRetiredRevisionHash_(trackId, revisionId, payloadHash) {
  PropertiesService.getScriptProperties().setProperty(
    getTrackRetiredRevisionPropertyKey_(trackId, revisionId),
    payloadHash
  );
}

function clearTrackRetiredRevisionHashes_(trackId) {
  const scriptProperties = PropertiesService.getScriptProperties();
  const prefix = getTrackRetiredRevisionPropertyPrefix_(trackId);
  Object.keys(scriptProperties.getProperties()).forEach(function(key) {
    if (key.indexOf(prefix) === 0) scriptProperties.deleteProperty(key);
  });
}

function readTrackStageJournal_(trackId) {
  const raw = PropertiesService.getScriptProperties().getProperty(getTrackStagePropertyKey_(trackId));
  if (!raw) return null;
  let journal;
  try {
    journal = JSON.parse(raw);
  } catch (_error) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track stage journal is invalid.', false);
  }
  if (!journal || typeof journal !== 'object' || Array.isArray(journal)
      || typeof journal.revisionId !== 'string'
      || typeof journal.payloadHash !== 'string'
      || !/^[0-9a-f]{64}$/.test(journal.payloadHash)) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track stage journal is invalid.', false);
  }
  try {
    journal.revisionId = normalizeTrackIdentifier_(journal.revisionId, 'revisionId', TRACK_REVISION_ID_MAX_LENGTH);
  } catch (_error) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track stage journal is invalid.', false);
  }
  return journal;
}

function writeTrackStageJournal_(trackId, revisionId, payloadHash) {
  PropertiesService.getScriptProperties().setProperty(
    getTrackStagePropertyKey_(trackId),
    JSON.stringify({ revisionId: revisionId, payloadHash: payloadHash })
  );
}

function clearTrackStageJournal_(trackId) {
  PropertiesService.getScriptProperties().deleteProperty(getTrackStagePropertyKey_(trackId));
}

function chunkTrackSegments_(normalized) {
  const chunks = [];
  normalized.segments.forEach(function(segment, segmentIndex) {
    let current = [];
    let chunkIndex = 0;
    function pushCurrent() {
      if (!current.length) return;
      const pointsJson = JSON.stringify(current);
      if (pointsJson.length > TRACK_POINTS_JSON_MAX_LENGTH) {
        throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track chunk is too large.', false);
      }
      chunks.push({
        trackId: normalized.trackId,
        revisionId: normalized.revisionId,
        segmentIndex: segmentIndex,
        chunkIndex: chunkIndex,
        pointsJson: pointsJson,
        pointCount: current.length
      });
      chunkIndex += 1;
      current = [];
    }
    segment.points.forEach(function(point) {
      const compact = compactTrackPoint_(point);
      const singleJson = JSON.stringify([compact]);
      if (singleJson.length > TRACK_POINTS_JSON_MAX_LENGTH) {
        throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track point is too large.', false);
      }
      const candidate = current.concat([compact]);
      if (current.length >= TRACK_POINTS_PER_CHUNK
          || JSON.stringify(candidate).length > TRACK_POINTS_JSON_MAX_LENGTH) {
        pushCurrent();
      }
      current.push(compact);
    });
    pushCurrent();
  });
  return chunks;
}

function validateTrackSheetHeaders_(sheet, headers) {
  if (!sheet || sheet.getLastRow() < 1) {
    throw trackStorageError_('TRACK_SHEETS_MISSING', 'track sheet is missing.', false);
  }
  const values = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  if (!headers.every(function(header, index) { return values[index] === header; })) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track headers are invalid.', false);
  }
}

function openValidatedTrackSheets_() {
  const spreadsheet = openDataSpreadsheet_();
  const tracksSheet = spreadsheet.getSheetByName(TRACKS_SHEET_NAME);
  const segmentsSheet = spreadsheet.getSheetByName(TRACK_SEGMENTS_SHEET_NAME);
  if (!tracksSheet || !segmentsSheet) {
    throw trackStorageError_('TRACK_SHEETS_MISSING', 'track sheets are missing.', false);
  }
  validateTrackSheetHeaders_(tracksSheet, TRACKS_HEADERS);
  validateTrackSheetHeaders_(segmentsSheet, TRACK_SEGMENTS_HEADERS);
  return { tracksSheet: tracksSheet, segmentsSheet: segmentsSheet };
}

function trackMetadataToRow_(track, payloadHash) {
  return [
    track.trackId,
    encodeSpreadsheetLiteral_(track.name),
    encodeSpreadsheetLiteral_(track.description),
    track.color,
    track.sourceType,
    encodeSpreadsheetLiteral_(track.sourceName),
    track.revisionId,
    payloadHash,
    track.segmentCount,
    track.pointCount,
    track.distanceMeters,
    track.minElevation == null ? '' : track.minElevation,
    track.maxElevation == null ? '' : track.maxElevation,
    track.startTime,
    track.endTime,
    JSON.stringify(track.bounds),
    track.createdAt,
    track.updatedAt,
    track.orderIndex,
    track.visible,
    track.lineStyle,
    track.lineWidth
  ];
}

function safeTrackWarningId_(value) {
  const raw = String(value == null ? '' : value);
  const trimmed = raw.trim();
  if (!trimmed || trimmed.length > TRACK_ID_MAX_LENGTH || /[\u0000-\u001f\u007f]/.test(trimmed)
      || /^[=+\-@]/.test(trimmed)) return '';
  return trimmed;
}

function trackMetadataFromRow_(row, rowNumber) {
  const trackId = normalizeTrackIdentifier_(String(row[0] == null ? '' : row[0]), 'trackId', TRACK_ID_MAX_LENGTH);
  const revisionId = normalizeTrackIdentifier_(String(row[6] == null ? '' : row[6]), 'revisionId', TRACK_REVISION_ID_MAX_LENGTH);
  const name = decodeSpreadsheetLiteral_(row[1]);
  const description = decodeSpreadsheetLiteral_(row[2]);
  const color = String(row[3] || '').toLowerCase();
  const sourceType = String(row[4] || '');
  const sourceName = decodeSpreadsheetLiteral_(row[5]);
  const segmentCount = Number(row[8]);
  const pointCount = Number(row[9]);
  const distanceMeters = Number(row[10]);
  const orderIndex = Number(row[18]);
  const lineWidth = Number(row[21]);
  if (!Number.isInteger(segmentCount) || segmentCount < 0 || segmentCount > MAX_TRACK_SEGMENTS
      || !Number.isInteger(pointCount) || pointCount < 0 || pointCount > MAX_TRACK_POINTS
      || !Number.isFinite(distanceMeters) || distanceMeters < 0
      || !Number.isInteger(orderIndex) || orderIndex < 0
      || !Number.isInteger(lineWidth) || lineWidth < 1 || lineWidth > 10
      || !/^[0-9a-f]{64}$/.test(String(row[7] || ''))
      || !ROUTE_LINE_STYLES[String(row[20] || '')]
      || !name || name !== name.trim() || name.length > TRACK_NAME_MAX_LENGTH
      || description.length > TRACK_DESCRIPTION_MAX_LENGTH
      || sourceName !== sourceName.trim() || isInvalidTrackSourceName_(sourceName)
      || PinData.COLOR_OPTIONS.indexOf(color) === -1
      || ['gpx', 'geojson', 'manual'].indexOf(sourceType) === -1
      || typeof row[19] !== 'boolean') {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track metadata is invalid.', false);
  }
  let bounds = null;
  try {
    bounds = JSON.parse(String(row[15] || 'null'));
  } catch (_error) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track bounds are invalid.', false);
  }
  if (pointCount > 0 && (!bounds || ['south', 'west', 'north', 'east'].some(function(key) {
    return typeof bounds[key] !== 'number' || !Number.isFinite(bounds[key]);
  }))) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track bounds are invalid.', false);
  }
  const minElevation = row[11] === '' || row[11] == null ? null : Number(row[11]);
  const maxElevation = row[12] === '' || row[12] == null ? null : Number(row[12]);
  if ((minElevation != null && !Number.isFinite(minElevation))
      || (maxElevation != null && !Number.isFinite(maxElevation))) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track elevation summary is invalid.', false);
  }
  const lineStyle = String(row[20] || '');
  return {
    rowNumber: rowNumber,
    id: trackId,
    trackId: trackId,
    revisionId: revisionId,
    name: name,
    description: description,
    color: color,
    sourceType: sourceType,
    sourceName: sourceName,
    payloadHash: String(row[7] || ''),
    segmentCount: segmentCount,
    pointCount: pointCount,
    distanceMeters: distanceMeters,
    minElevation: minElevation,
    maxElevation: maxElevation,
    startTime: String(row[13] || ''),
    endTime: String(row[14] || ''),
    bounds: bounds,
    createdAt: String(row[16] || ''),
    updatedAt: String(row[17] || ''),
    orderIndex: orderIndex,
    visible: row[19],
    lineStyle: lineStyle,
    lineWidth: 4
  };
}

function readTrackMetadataEntries_(sheet) {
  const rows = readFixedWidthDataRows_(sheet, TRACKS_HEADERS.length);
  return rows.map(function(row, index) {
    return { row: row, rowNumber: index + 2 };
  }).filter(function(entry) { return String(entry.row[0] || '').trim() !== ''; });
}

function maxTrackOrderIndex_(entries) {
  let max = -1;
  entries.forEach(function(entry) {
    const value = Number(entry.row[18]);
    if (Number.isInteger(value) && value >= 0) max = Math.max(max, value);
  });
  return max;
}

function writeTrackRows_(sheet, startRow, rows) {
  if (!rows.length) return;
  const lastRow = startRow + rows.length - 1;
  const capacity = sheet.getMaxRows();
  if (lastRow > capacity) sheet.insertRowsAfter(capacity, lastRow - capacity);
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
}

function writeTrackSegmentsRevision_(sheet, normalized, chunks, now) {
  // Check retries and legacy rows too. A normal append needs no existing coordinate JSON.
  const lastRow = sheet.getLastRow();
  const keys = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 2).getValues() : [];
  let hasSameRevision = false;
  let hasOtherRevision = false;
  keys.forEach(function(row) {
    if (String(row[0] || '').trim() !== normalized.trackId) return;
    if (String(row[1] || '').trim() === normalized.revisionId) hasSameRevision = true;
    else hasOtherRevision = true;
  });
  const replacement = chunks.map(function(chunk) {
    return [
      normalized.trackId, normalized.revisionId, chunk.segmentIndex, chunk.chunkIndex,
      chunk.pointsJson, chunk.pointCount, now, now
    ];
  });
  if (hasSameRevision) {
    // Replace only the uncommitted revision. Keep the active revision until its summary is saved.
    const snapshot = readFormulaPreservingDataRows_(sheet, TRACK_SEGMENTS_HEADERS.length);
    const kept = snapshot.outputRows.filter(function(_outputRow, index) {
      const row = snapshot.values[index];
      return !(String(row[0] || '').trim() === normalized.trackId
        && String(row[1] || '').trim() === normalized.revisionId);
    });
    rewriteFixedWidthDataRows_(sheet, TRACK_SEGMENTS_HEADERS.length, snapshot.values.length, kept.concat(replacement));
  } else {
    writeTrackRows_(sheet, lastRow + 1, replacement);
  }
  return hasOtherRevision;
}

function cleanupTrackSegmentRevisions_(sheet, trackId, activeRevision) {
  const result = filterAndRewriteFixedWidthDataRows_(
    sheet,
    TRACK_SEGMENTS_HEADERS.length,
    function(row) {
      return String(row[0] || '').trim() === trackId
        && String(row[1] || '').trim() !== activeRevision;
    }
  );
  return result.removedRows.length;
}

function savedTrackFromNormalized_(normalized, metadata) {
  return {
    id: normalized.trackId,
    trackId: normalized.trackId,
    name: normalized.name,
    description: normalized.description,
    color: normalized.color,
    sourceType: normalized.sourceType,
    sourceName: normalized.sourceName,
    revisionId: normalized.revisionId,
    segments: normalized.segments.map(function(segment) {
      return { index: segment.index, points: segment.points.map(function(point) {
        return { lat: point.lat, lng: point.lng, elevation: point.elevation, time: point.time };
      }) };
    }),
    segmentCount: normalized.segmentCount,
    pointCount: normalized.pointCount,
    distanceMeters: normalized.distanceMeters,
    minElevation: normalized.minElevation,
    maxElevation: normalized.maxElevation,
    startTime: normalized.startTime,
    endTime: normalized.endTime,
    bounds: normalized.bounds,
    createdAt: metadata.createdAt,
    updatedAt: metadata.updatedAt,
    orderIndex: metadata.orderIndex,
    visible: normalized.visible,
    lineStyle: normalized.lineStyle,
    lineWidth: normalized.lineWidth
  };
}

// A transport can omit null object fields. Mark their exact positions only on
// outgoing tracks, after point validation and outside the stored payload/hash.
function trackForResponse_(track) {
  track.segments.forEach(function(segment) {
    const mask = segment.points.map(function(point) {
      return point.elevation === null ? '1' : '0';
    }).join('');
    if (mask.indexOf('1') !== -1) segment.nullElevationMask = mask;
  });
  return track;
}

function withTrackStorageLock_(callback) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    acquired = lock.tryLock(SPREADSHEET_MUTATION_LOCK_TIMEOUT_MS);
    if (!acquired) {
      throw trackStorageError_('TRACK_STORAGE_BUSY', 'track storage is busy.', true);
    }
    return callback();
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function saveTrackBundle(data) {
  requireAction_('map.manage', data);
  try {
    const normalized = normalizeTrackBundle_(data);
    const payloadHash = hashTrackPayload_(normalized);
    const chunks = chunkTrackSegments_(normalized);
    return withTrackStorageLock_(function() {
      requireAction_('map.manage', data);
      const sheets = openValidatedTrackSheets_();
      const entries = readTrackMetadataEntries_(sheets.tracksSheet);
      const matches = entries.filter(function(entry) {
        return String(entry.row[0] || '').trim() === normalized.trackId;
      });
      if (matches.length > 1) {
        throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'duplicate track metadata.', false);
      }
      const existing = matches.length ? trackMetadataFromRow_(matches[0].row, matches[0].rowNumber) : null;
      if (existing && existing.revisionId === normalized.revisionId) {
        if (existing.payloadHash !== payloadHash) {
          throw trackStorageError_('TRACK_REVISION_PAYLOAD_CONFLICT', 'track revision conflict.', false);
        }
        const removed = cleanupTrackSegmentRevisions_(sheets.segmentsSheet, normalized.trackId, normalized.revisionId);
        if (removed > 0) SpreadsheetApp.flush();
        if (readTrackStageJournal_(normalized.trackId)) clearTrackStageJournal_(normalized.trackId);
        return {
          ok: true,
          deduplicated: true,
          track: trackForResponse_(savedTrackFromNormalized_(normalized, existing))
        };
      }
      if (!existing) {
        const uniqueIds = Object.create(null);
        entries.forEach(function(entry) {
          const id = safeTrackWarningId_(entry.row[0]);
          if (id) uniqueIds[id] = true;
        });
        if (Object.keys(uniqueIds).length >= MAX_TRACKS) {
          throw trackStorageError_('TRACK_LIMIT_EXCEEDED', 'track limit exceeded.', false);
        }
      }
      const staged = readTrackStageJournal_(normalized.trackId);
      if (staged && staged.revisionId === normalized.revisionId && staged.payloadHash !== payloadHash) {
        throw trackStorageError_('TRACK_REVISION_PAYLOAD_CONFLICT', 'staged track revision conflict.', false);
      }
      if (readTrackRetiredRevisionHash_(normalized.trackId, normalized.revisionId)) {
        throw trackStorageError_('TRACK_REVISION_PAYLOAD_CONFLICT', 'retired track revision cannot be reused.', false);
      }
      if (existing) {
        writeTrackRetiredRevisionHash_(
          normalized.trackId, existing.revisionId, existing.payloadHash
        );
      }
      const now = currentUpdatedAt_();
      const orderIndex = normalized.orderIndex == null
        ? (existing ? existing.orderIndex : maxTrackOrderIndex_(entries) + 1)
        : normalized.orderIndex;
      const metadata = {
        createdAt: existing ? existing.createdAt : now,
        updatedAt: now,
        orderIndex: orderIndex
      };
      const savedTrack = savedTrackFromNormalized_(normalized, metadata);
      writeTrackStageJournal_(normalized.trackId, normalized.revisionId, payloadHash);
      const needsCleanup = writeTrackSegmentsRevision_(sheets.segmentsSheet, normalized, chunks, now);
      SpreadsheetApp.flush();
      const metadataRow = existing ? matches[0].rowNumber : sheets.tracksSheet.getLastRow() + 1;
      writeTrackRows_(sheets.tracksSheet, metadataRow, [trackMetadataToRow_(savedTrack, payloadHash)]);
      SpreadsheetApp.flush();
      if (needsCleanup) {
        cleanupTrackSegmentRevisions_(sheets.segmentsSheet, normalized.trackId, normalized.revisionId);
        SpreadsheetApp.flush();
      }
      clearTrackStageJournal_(normalized.trackId);
      return { ok: true, deduplicated: false, track: trackForResponse_(savedTrack) };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return trackStorageFailureFromError_(error);
  }
}

function compactStoredTrackPoint_(value) {
  if (!Array.isArray(value) || value.length !== 4) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track point is invalid.', false);
  }
  return normalizeTrackPoint_({ lat: value[0], lng: value[1], elevation: value[2], time: value[3] });
}

function reconstructTrackSegments_(metadata, segmentRows) {
  let reconstructedPointCount = 0;
  const relevant = segmentRows.filter(function(row) {
    return String(row[0] || '').trim() === metadata.trackId
      && String(row[1] || '').trim() === metadata.revisionId;
  }).map(function(row) {
    const segmentIndex = Number(row[2]);
    const chunkIndex = Number(row[3]);
    const pointCount = Number(row[5]);
    const pointsJson = String(row[4] || '');
    if (!Number.isInteger(segmentIndex) || segmentIndex < 0 || segmentIndex >= metadata.segmentCount
        || !Number.isInteger(chunkIndex) || chunkIndex < 0
        || !Number.isInteger(pointCount) || pointCount < 1 || pointCount > TRACK_POINTS_PER_CHUNK
        || pointsJson.length > TRACK_POINTS_JSON_MAX_LENGTH) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track chunk is invalid.', false);
    }
    let compactPoints;
    try {
      compactPoints = JSON.parse(pointsJson);
    } catch (_error) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track JSON is invalid.', false);
    }
    if (!Array.isArray(compactPoints) || compactPoints.length !== pointCount) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track count is invalid.', false);
    }
    reconstructedPointCount += pointCount;
    if (reconstructedPointCount > metadata.pointCount || reconstructedPointCount > MAX_TRACK_POINTS) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'stored track point limit is invalid.', false);
    }
    return {
      segmentIndex: segmentIndex,
      chunkIndex: chunkIndex,
      points: compactPoints.map(compactStoredTrackPoint_)
    };
  }).sort(function(a, b) {
    return a.segmentIndex - b.segmentIndex || a.chunkIndex - b.chunkIndex;
  });
  if (metadata.segmentCount === 0) {
    if (relevant.length !== 0) throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'unexpected track chunks.', false);
    return [];
  }
  const segments = [];
  relevant.forEach(function(chunk) {
    while (segments.length <= chunk.segmentIndex) segments.push(null);
    if (!segments[chunk.segmentIndex]) {
      if (chunk.chunkIndex !== 0) throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track chunk gap.', false);
      segments[chunk.segmentIndex] = { index: chunk.segmentIndex, points: [], nextChunkIndex: 0 };
    }
    const segment = segments[chunk.segmentIndex];
    if (chunk.chunkIndex !== segment.nextChunkIndex) {
      throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track chunk order is invalid.', false);
    }
    segment.points = segment.points.concat(chunk.points);
    segment.nextChunkIndex += 1;
  });
  if (segments.length !== metadata.segmentCount || segments.some(function(segment, index) {
    return !segment || segment.index !== index || segment.points.length === 0;
  })) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track segment count is invalid.', false);
  }
  return segments.map(function(segment) { return { index: segment.index, points: segment.points }; });
}

function trackFromStoredRows_(metadata, segmentRows, startupTimings) {
  const restoreStartedAt = startupTimingNow_();
  let segments;
  try {
    segments = reconstructTrackSegments_(metadata, segmentRows);
  } catch (caught) {
    if (startupTimings) startupTimings.jsonRestoreFailed = true;
    throw caught;
  } finally {
    if (startupTimings) {
      startupTimings.jsonRestoreDurationMs += startupTimingNow_() - restoreStartedAt;
    }
  }
  const summaryStartedAt = startupTimingNow_();
  let summary;
  try {
    summary = computeTrackSummary_(segments);
  } catch (caught) {
    if (startupTimings) startupTimings.summaryCalculateFailed = true;
    throw caught;
  } finally {
    if (startupTimings) {
      startupTimings.summaryCalculateDurationMs += startupTimingNow_() - summaryStartedAt;
    }
  }
  if (summary.segmentCount !== metadata.segmentCount || summary.pointCount !== metadata.pointCount) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track summary count is invalid.', false);
  }
  if (PinData.COLOR_OPTIONS.indexOf(metadata.color) === -1
      || ['gpx', 'geojson', 'manual'].indexOf(metadata.sourceType) === -1) {
    throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track metadata value is invalid.', false);
  }
  return {
    id: metadata.trackId,
    trackId: metadata.trackId,
    name: metadata.name,
    description: metadata.description,
    color: metadata.color,
    sourceType: metadata.sourceType,
    sourceName: metadata.sourceName,
    revisionId: metadata.revisionId,
    segments: segments,
    segmentCount: summary.segmentCount,
    pointCount: summary.pointCount,
    distanceMeters: summary.distanceMeters,
    minElevation: summary.minElevation,
    maxElevation: summary.maxElevation,
    startTime: summary.startTime,
    endTime: summary.endTime,
    bounds: summary.bounds,
    createdAt: metadata.createdAt,
    updatedAt: metadata.updatedAt,
    orderIndex: metadata.orderIndex,
    visible: metadata.visible,
    lineStyle: metadata.lineStyle,
    lineWidth: metadata.lineWidth
  };
}

function getTracks() {
  const totalStartedAt = startupTimingNow_();
  const startupTimings = {
    jsonRestoreDurationMs: 0,
    jsonRestoreFailed: false,
    summaryCalculateDurationMs: 0,
    summaryCalculateFailed: false
  };
  try {
    const sheets = measureStartupGasStage_('getTracks', 'sheets-read', function() {
      return openValidatedTrackSheets_();
    });
    const metadataEntries = measureStartupGasStage_('getTracks', 'tracks-read', function() {
      return readTrackMetadataEntries_(sheets.tracksSheet);
    });
    const segmentRows = measureStartupGasStage_('getTracks', 'track-segments-read', function() {
      return readFixedWidthDataRows_(sheets.segmentsSheet, TRACK_SEGMENTS_HEADERS.length);
    });
    const segmentsByRevision = Object.create(null);
    segmentRows.forEach(function(row) {
      const key = sharedTrackRevisionKey_(String(row[0] || '').trim(), String(row[1] || '').trim());
      if (!segmentsByRevision[key]) segmentsByRevision[key] = [];
      segmentsByRevision[key].push(row);
    });
    const tracks = [];
    const warnings = [];
    const rawGroups = Object.create(null);
    const rawOrder = [];
    metadataEntries.forEach(function(entry) {
      const warningTrackId = safeTrackWarningId_(entry.row[0]);
      if (!warningTrackId) {
        warnings.push({ code: 'TRACK_METADATA_CORRUPTED', trackId: warningTrackId });
        return;
      }
      if (!rawGroups[warningTrackId]) {
        rawGroups[warningTrackId] = [];
        rawOrder.push(warningTrackId);
      }
      rawGroups[warningTrackId].push(entry);
    });
    rawOrder.forEach(function(trackId) {
      const matches = rawGroups[trackId];
      if (matches.length !== 1) {
        warnings.push({ code: 'TRACK_METADATA_CORRUPTED', trackId: trackId });
        return;
      }
      let metadata;
      try {
        metadata = trackMetadataFromRow_(matches[0].row, matches[0].rowNumber);
      } catch (_error) {
        warnings.push({ code: 'TRACK_METADATA_CORRUPTED', trackId: trackId });
        return;
      }
      try {
        const key = sharedTrackRevisionKey_(metadata.trackId, metadata.revisionId);
        const track = trackFromStoredRows_(metadata, segmentsByRevision[key] || [], startupTimings);
        tracks.push(trackForResponse_(track));
      } catch (_error) {
        warnings.push({ code: 'TRACK_SEGMENTS_CORRUPTED', trackId: trackId });
      }
    });
    logStartupGasStage_(
      'getTracks', 'json-restore', startupTimings.jsonRestoreFailed ? 'failure' : 'success',
      startupTimingNow_() - startupTimings.jsonRestoreDurationMs
    );
    logStartupGasStage_(
      'getTracks', 'summary-calculate', startupTimings.summaryCalculateFailed ? 'failure' : 'success',
      startupTimingNow_() - startupTimings.summaryCalculateDurationMs
    );
    const response = measureStartupGasStage_('getTracks', 'response-build', function() {
      tracks.sort(function(a, b) {
        const orderDifference = a.orderIndex - b.orderIndex;
        if (orderDifference) return orderDifference;
        return a.trackId < b.trackId ? -1 : (a.trackId > b.trackId ? 1 : 0);
      });
      return { ok: true, tracks: tracks, warnings: warnings };
    });
    logStartupGasStage_('getTracks', 'total', 'success', totalStartedAt);
    return response;
  } catch (error) {
    logStartupGasStage_('getTracks', 'total', 'failure', totalStartedAt);
    return trackStorageFailureFromError_(error);
  }
}

function normalizeTrackDisplaySettings_(data) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track settings payload is invalid.', false);
  }
  const trackId = normalizeTrackIdentifier_(data.trackId, 'trackId', TRACK_ID_MAX_LENGTH);
  const name = typeof data.name === 'string' ? data.name.trim() : '';
  if (!name || name.length > TRACK_NAME_MAX_LENGTH) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track name is invalid.', false);
  }
  if (data.description != null && typeof data.description !== 'string') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track description is invalid.', false);
  }
  const description = data.description == null ? '' : data.description;
  if (description.length > TRACK_DESCRIPTION_MAX_LENGTH) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track description is invalid.', false);
  }
  if (typeof data.color !== 'string'
      || PinData.COLOR_OPTIONS.indexOf(data.color.trim().toLowerCase()) === -1) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track color is invalid.', false);
  }
  if (typeof data.visible !== 'boolean') {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track visible is invalid.', false);
  }
  const lineStyle = typeof data.lineStyle === 'string'
    ? data.lineStyle.trim().toLowerCase() : '';
  if (!ROUTE_LINE_STYLES[lineStyle]) {
    throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'track lineStyle is invalid.', false);
  }
  return {
    trackId: trackId,
    name: name,
    description: description,
    color: data.color.trim().toLowerCase(),
    visible: data.visible,
    lineStyle: lineStyle,
    lineWidth: 4
  };
}

function updateTrackDisplaySettings(data) {
  requireAction_('map.manage', data);
  try {
    const settings = normalizeTrackDisplaySettings_(data);
    return withTrackStorageLock_(function() {
      requireAction_('map.manage', data);
      const sheets = openValidatedTrackSheets_();
      const matches = readTrackMetadataEntries_(sheets.tracksSheet).filter(function(entry) {
        return String(entry.row[0] || '').trim() === settings.trackId;
      });
      if (matches.length > 1) {
        throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'duplicate track metadata.', false);
      }
      if (matches.length === 0) {
        throw trackStorageError_('TRACK_NOT_FOUND', 'track was not found.', false);
      }
      const entry = matches[0];
      trackMetadataFromRow_(entry.row, entry.rowNumber);
      const lastColumn = Math.max(TRACKS_HEADERS.length, sheets.tracksSheet.getLastColumn());
      const range = sheets.tracksSheet.getRange(entry.rowNumber, 1, 1, lastColumn);
      const values = range.getValues()[0];
      const formulas = range.getFormulas()[0];
      const output = values.map(function(value, index) {
        return (formulas && formulas[index]) || value;
      });
      const updatedAt = currentUpdatedAt_();
      output[1] = encodeSpreadsheetLiteral_(settings.name);
      output[2] = encodeSpreadsheetLiteral_(settings.description);
      output[3] = settings.color;
      output[17] = updatedAt;
      output[19] = settings.visible;
      output[20] = settings.lineStyle;
      output[21] = 4;
      try {
        range.setValues([output]);
        SpreadsheetApp.flush();
      } catch (_writeError) {
        throw trackStorageError_(
          'TRACK_METADATA_UPDATE_FAILED', 'track metadata update failed.', true
        );
      }
      return {
        ok: true,
        track: {
          trackId: settings.trackId,
          name: settings.name,
          description: settings.description,
          color: settings.color,
          visible: settings.visible,
          lineStyle: settings.lineStyle,
          lineWidth: 4,
          updatedAt: updatedAt
        }
      };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return trackStorageFailureFromError_(error);
  }
}

function updateTracksOrder(data) {
  requireAction_('map.manage', data);
  try {
    if (!data || !Array.isArray(data.orderedIds)) {
      throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'orderedIds is required.', false);
    }
    const seen = Object.create(null);
    const orderedIds = data.orderedIds.map(function(value) {
      const trackId = normalizeTrackIdentifier_(value, 'trackId', TRACK_ID_MAX_LENGTH);
      if (seen[trackId]) {
        throw trackStorageError_('INVALID_TRACK_PAYLOAD', 'trackId is duplicated.', false);
      }
      seen[trackId] = true;
      return trackId;
    });

    return withTrackStorageLock_(function() {
      requireAction_('map.manage', data);
      const sheets = openValidatedTrackSheets_();
      const metadataEntries = readTrackMetadataEntries_(sheets.tracksSheet);
      const entries = [];
      const byId = Object.create(null);
      metadataEntries.forEach(function(entry) {
        let metadata;
        try {
          metadata = trackMetadataFromRow_(entry.row, entry.rowNumber);
        } catch (_error) {
          throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track metadata is invalid.', false);
        }
        if (byId[metadata.trackId]) {
          throw trackStorageError_('TRACK_STORAGE_CORRUPTED', 'track metadata is duplicated.', false);
        }
        const orderedEntry = {
          trackId: metadata.trackId,
          orderIndex: metadata.orderIndex,
          rowNumber: entry.rowNumber
        };
        entries.push(orderedEntry);
        byId[metadata.trackId] = orderedEntry;
      });
      orderedIds.forEach(function(trackId) {
        if (!byId[trackId]) {
          throw trackStorageError_('TRACK_NOT_FOUND', 'track was not found.', false);
        }
      });
      if (entries.length === 0) return { ok: true, tracks: [] };

      entries.sort(function(left, right) {
        const orderDifference = left.orderIndex - right.orderIndex;
        if (orderDifference) return orderDifference;
        return left.trackId < right.trackId ? -1 : (left.trackId > right.trackId ? 1 : 0);
      });
      const nextEntries = orderedIds.map(function(trackId) { return byId[trackId]; });
      entries.forEach(function(entry) {
        if (!seen[entry.trackId]) nextEntries.push(entry);
      });

      const dataRowCount = sheets.tracksSheet.getLastRow() - 1;
      const orderRange = sheets.tracksSheet.getRange(2, 19, dataRowCount, 1);
      const orderValues = orderRange.getValues();
      const orderFormulas = orderRange.getFormulas();
      const output = orderValues.map(function(row, index) {
        return [(orderFormulas[index] && orderFormulas[index][0]) || row[0]];
      });
      nextEntries.forEach(function(entry, index) {
        output[entry.rowNumber - 2][0] = index;
      });
      orderRange.setValues(output);

      const result = getTracks();
      if (!result || result.ok !== true || !Array.isArray(result.tracks)) {
        throw trackStorageError_('TRACK_STORAGE_FAILED', 'ordered tracks could not be read.', true);
      }
      return { ok: true, tracks: result.tracks };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return trackStorageFailureFromError_(error);
  }
}

function removeTrackShareRouteTargets_(trackId) {
  const spreadsheet = openDataSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(SHARE_LINKS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 1) {
    return { removedReferences: 0, updatedRows: 0 };
  }
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) return { removedReferences: 0, updatedRows: 0 };
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const targetColumns = [];
  headers.forEach(function(header, index) {
    if (String(header || '').trim() === SHARE_ROUTE_TARGETS_HEADER) targetColumns.push(index + 1);
  });
  if (targetColumns.length === 0) return { removedReferences: 0, updatedRows: 0 };
  if (targetColumns.length !== 1) {
    throw trackStorageError_(
      'TRACK_SHARE_REFERENCES_DELETE_FAILED',
      'duplicate routeTargetsJson headers.',
      true
    );
  }
  const dataRowCount = Math.max(0, sheet.getLastRow() - 1);
  if (dataRowCount === 0) return { removedReferences: 0, updatedRows: 0 };

  const range = sheet.getRange(2, targetColumns[0], dataRowCount, 1);
  const values = range.getValues();
  const formulas = typeof range.getFormulas === 'function' ? range.getFormulas() : [];
  const output = values.map(function(row, index) {
    return [(formulas[index] && formulas[index][0]) || row[0]];
  });
  let removedReferences = 0;
  let updatedRows = 0;
  values.forEach(function(row, index) {
    const raw = String(row[0] == null ? '' : row[0]).trim();
    if (!raw || parseShareRouteTargetsJson_(raw).state !== 'valid') return;
    let parsed;
    try {
      parsed = JSON.parse(raw);
    } catch (_error) {
      return;
    }
    let rowRemoved = 0;
    const keptTargets = parsed.targets.filter(function(target) {
      const type = String(target && target.type || '').trim();
      const id = normalizeShareRouteTargetId_(target && target.id);
      const matches = id === trackId && (type === 'gpx-route' || type === 'geojson-route');
      if (matches) rowRemoved += 1;
      return !matches;
    });
    if (rowRemoved === 0) return;
    parsed.targets = keptTargets;
    output[index][0] = JSON.stringify(parsed);
    removedReferences += rowRemoved;
    updatedRows += 1;
  });
  if (updatedRows > 0) range.setValues(output);
  return { removedReferences: removedReferences, updatedRows: updatedRows };
}

function deleteTrack(data) {
  requireAction_('map.manage', data);
  try {
    const trackId = normalizeTrackIdentifier_(data && data.trackId, 'trackId', TRACK_ID_MAX_LENGTH);
    return withTrackStorageLock_(function() {
      requireAction_('map.manage', data);
      const sheets = openValidatedTrackSheets_();
      let metadataResult;
      try {
        metadataResult = filterAndRewriteFixedWidthDataRows_(
          sheets.tracksSheet,
          TRACKS_HEADERS.length,
          function(row) { return String(row[0] || '').trim() === trackId; }
        );
        if (metadataResult.removedRows.length > 0) SpreadsheetApp.flush();
      } catch (_metadataError) {
        throw trackStorageError_(
          'TRACK_METADATA_DELETE_FAILED', 'track metadata deletion failed.', true
        );
      }
      let segmentResult;
      try {
        segmentResult = filterAndRewriteFixedWidthDataRows_(
          sheets.segmentsSheet,
          TRACK_SEGMENTS_HEADERS.length,
          function(row) { return String(row[0] || '').trim() === trackId; }
        );
        if (segmentResult.removedRows.length > 0) SpreadsheetApp.flush();
      } catch (_segmentError) {
        throw trackStorageError_(
          'TRACK_SEGMENTS_DELETE_FAILED', 'track segment deletion failed.', true
        );
      }
      if (readTrackStageJournal_(trackId)) clearTrackStageJournal_(trackId);
      clearTrackRetiredRevisionHashes_(trackId);
      let shareCleanup;
      try {
        shareCleanup = removeTrackShareRouteTargets_(trackId);
        if (shareCleanup.updatedRows > 0) SpreadsheetApp.flush();
      } catch (_shareError) {
        const error = trackStorageError_(
          'TRACK_SHARE_REFERENCES_DELETE_FAILED', 'track share cleanup failed.', true
        );
        error.serverDeleted = true;
        throw error;
      }
      return {
        ok: true,
        deleted: metadataResult.removedRows.length > 0 || segmentResult.removedRows.length > 0,
        removedShareReferences: shareCleanup.removedReferences
      };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return trackStorageFailureFromError_(error);
  }
}

function buildSharedViewUrl_(token) {
  return getConfiguredWebAppUrl_() + '?view=shared&token=' + encodeURIComponent(token);
}

function utf8JsonByteLength_(value) {
  const text = String(value == null ? '' : value);
  let byteLength = 0;
  for (var i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i);
    if (code <= 0x7f) {
      byteLength += 1;
    } else if (code <= 0x7ff) {
      byteLength += 2;
    } else if (code >= 0xd800 && code <= 0xdbff
        && i + 1 < text.length
        && text.charCodeAt(i + 1) >= 0xdc00 && text.charCodeAt(i + 1) <= 0xdfff) {
      byteLength += 4;
      i += 1;
    } else {
      byteLength += 3;
    }
  }
  return byteLength;
}

function sharedPayloadBudgetFailure_() {
  return { ok: false, errorCode: SHARED_PAYLOAD_TOO_LARGE_CODE };
}

function validateSharedPayloadBudget_(dto, metrics) {
  const counts = metrics || {};
  const pinCount = Number(counts.pinCount);
  const routeCount = Number(counts.routeCount);
  const coordinateCount = Number(counts.coordinateCount);
  if (!Number.isSafeInteger(pinCount) || pinCount < 0 || pinCount > SHARED_PAYLOAD_MAX_PINS
      || !Number.isSafeInteger(routeCount) || routeCount < 0 || routeCount > SHARED_PAYLOAD_MAX_ROUTES
      || !Number.isSafeInteger(coordinateCount) || coordinateCount < 0
      || coordinateCount > SHARED_PAYLOAD_MAX_COORDINATE_POINTS) {
    return sharedPayloadBudgetFailure_();
  }
  if (dto == null) return { ok: true, jsonBytes: null };

  let json;
  try {
    json = JSON.stringify(dto);
  } catch (_error) {
    return sharedPayloadBudgetFailure_();
  }
  if (typeof json !== 'string') return sharedPayloadBudgetFailure_();
  const jsonBytes = utf8JsonByteLength_(json);
  if (jsonBytes > SHARED_PAYLOAD_MAX_JSON_BYTES) return sharedPayloadBudgetFailure_();
  return { ok: true, jsonBytes: jsonBytes };
}

function sharedPayloadTooLargeReadResult_() {
  return {
    ok: false,
    error: 'shared_payload_too_large',
    errorCode: SHARED_PAYLOAD_TOO_LARGE_CODE
  };
}

function createShareLink(data) {
  requireAction_('map.manage', data);
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    return createShareLinkLocked_(data);
  });
}

function createShareLinkLocked_(data) {
  const label = normalizeShareLinkLabel_(data && data.label);
  const tags = PinData.normalizeTags(data && data.tags || []);
  const tagMode = String(data && data.tagMode || 'or') === 'and' ? 'and' : 'or';
  const colors = normalizeShareColors_(data && data.colors || []);
  const routeTargets = normalizeShareRouteTargets_(data.routeTargets);
  if (!routeTargets) return serverFailure_('SHARE_ROUTE_TARGETS_INVALID');
  const selectedPinRouteIds = routeTargets.filter(function(target) {
    return target.type === 'pin-route';
  }).map(function(target) { return target.id; });
  const routeIds = selectedPinRouteIds.length ? selectedPinRouteIds : [SHARE_ROUTE_NONE_SENTINEL];
  const token = Utilities.getUuid();
  const createdAt = new Date().toISOString();
  const shareLink = {
    createdAt: createdAt,
    label: label,
    token: token,
    tags: tags,
    tagMode: tagMode,
    colors: colors,
    routeIds: routeIds,
    routeTargets: routeTargets,
    routeTargetsState: 'valid',
    enabled: true,
    revokedAt: ''
  };
  const sharedViewResult = buildSharedViewDataForLink_(shareLink);
  if (!sharedViewResult.ok && sharedViewResult.errorCode === SHARED_PAYLOAD_TOO_LARGE_CODE) {
    return {
      ok: false,
      errorCode: SHARED_PAYLOAD_TOO_LARGE_CODE,
      error: translate_('server.error.SHARED_PAYLOAD_TOO_LARGE')
    };
  }

  let targetsJson = JSON.stringify({ v: 1, targets: routeTargets });
  if (data.journey !== undefined) {
    try { targetsJson = journeyShareTargetsJson_(shareLink, data.journey); }
    catch (_) { return serverFailure_('JOURNEY_NOT_SHARED'); }
  }
  const spreadsheet = openDataSpreadsheet_();
  const sheet = ensureShareLinksSheet_(spreadsheet);
  const currentRows = sheet.getDataRange().getValues();
  const headerRow = currentRows.length ? currentRows[0] : SHARE_LINKS_HEADERS;
  const headerMap = shareLinksHeaderIndexMap_(headerRow);
  const row = new Array(Math.max(headerRow.length, SHARE_LINKS_HEADERS.length)).fill('');
  row[headerMap.createdAt] = createdAt;
  row[headerMap.label] = label;
  row[headerMap.token] = token;
  // Protect signed numbers and date-like text with digits after a prefix too.
  const tagText = PinData.serializeTags(tags);
  row[headerMap.tags] = /\d/.test(tagText) ? "'" + tagText : pinTextCellInput_(tagText);
  row[headerMap.tagMode] = tagMode;
  row[headerMap.enabled] = true;
  row[headerMap.revokedAt] = '';
  row[headerMap.colors] = serializeShareColors_(colors);
  row[headerMap.routeIds] = routeIds.join('|');
  row[headerMap[SHARE_ROUTE_TARGETS_HEADER]] = targetsJson;
  sheet.appendRow(row);

  return {
    ok: true,
    token: token,
    url: buildSharedViewUrl_(token),
    shareLink: shareLink
  };
}

function listShareLinks(data) {
  requireAction_('map.manage', data);
  const rows = openShareLinksSheet_().getDataRange().getValues();
  const headerMap = shareLinksHeaderIndexMap_(rows[0] || SHARE_LINKS_HEADERS);
  const items = rows.slice(1).reverse().map(function(row) {
    let access;
    try { access = shareRowAccess_(row, headerMap); } catch (_) { access = null; }
    if (!access) {
      // Retain management state for disabling/deleting, without suggesting a replacement filter.
      const managementRow = row.slice();
      managementRow[headerMap.tags] = '';
      const item = shareRowToLink_(managementRow, headerMap);
      item.scopeUnverified = true;
      item.url = '';
      return item;
    }
    const item = access.link;
    item.url = buildSharedViewUrl_(item.token);
    return item;
  });
  return { ok: true, items: items };
}

function getShareLinkByToken_(token) {
  var normalizedToken = normalizeShareToken_(token);
  if (!normalizedToken) return null;
  const rows = openShareLinksSheet_().getDataRange().getValues();
  const headerMap = shareLinksHeaderIndexMap_(rows[0] || SHARE_LINKS_HEADERS);
  for (var i = 1; i < rows.length; i += 1) {
    if (String(shareRowValue_(rows[i], headerMap, 'token')) === normalizedToken) {
      const access = shareRowAccess_(rows[i], headerMap);
      return access && access.link;
    }
  }
  return null;
}

function resolveShareLinkMutationTarget_(rows, requiredHeaders, normalizedToken) {
  const headerRow = Array.isArray(rows) && Array.isArray(rows[0]) ? rows[0] : [];
  const headerIndexes = {};
  const headerCounts = {};
  headerRow.forEach(function(header, index) {
    const name = String(header || '').trim();
    if (!name) return;
    headerCounts[name] = (headerCounts[name] || 0) + 1;
    if (headerIndexes[name] == null) headerIndexes[name] = index;
  });
  for (var i = 0; i < requiredHeaders.length; i += 1) {
    const requiredHeader = requiredHeaders[i];
    if (headerCounts[requiredHeader] !== 1) {
      return { ok: false, error: 'share_links header is invalid' };
    }
  }

  const matchingRowNumbers = [];
  for (var rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
    if (normalizeShareToken_(rows[rowIndex][headerIndexes.token]) === normalizedToken) {
      matchingRowNumbers.push(rowIndex + 1);
    }
  }
  if (matchingRowNumbers.length === 0) return { ok: false, error: 'token not found' };
  if (matchingRowNumbers.length > 1) return { ok: false, error: 'duplicate token' };
  return { ok: true, rowNumber: matchingRowNumbers[0], headerIndexes: headerIndexes };
}

function setShareLinkEnabled(data) {
  requireAction_('map.manage', data);
  const normalizedToken = normalizeShareToken_(data.token);
  const enabled = !!data.enabled;
  if (!normalizedToken) return { ok: false, error: 'token not found' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openShareLinksSheet_();
    const rows = sheet.getDataRange().getValues();
    const target = resolveShareLinkMutationTarget_(rows, ['token', 'enabled', 'revokedAt'], normalizedToken);
    if (!target.ok) return target;
    sheet.getRange(target.rowNumber, target.headerIndexes.enabled + 1).setValue(enabled);
    sheet.getRange(target.rowNumber, target.headerIndexes.revokedAt + 1).setValue(enabled ? '' : new Date().toISOString());
    return { ok: true };
  });
}

function deleteShareLink(data) {
  requireAction_('map.manage', data);
  const normalizedToken = normalizeShareToken_(data.token);
  if (!normalizedToken) return { ok: false, error: 'token not found' };
  return withSpreadsheetMutationLock_(function() {
    requireAction_('map.manage', data);
    const sheet = openShareLinksSheet_();
    const rows = sheet.getDataRange().getValues();
    const target = resolveShareLinkMutationTarget_(rows, ['token'], normalizedToken);
    if (!target.ok) return target;
    sheet.deleteRow(target.rowNumber);
    return { ok: true };
  });
}

function matchesTagFilter_(pin, tags, mode) {
  if (!tags || !tags.length) return true;
  const pinTags = (pin.tags || []).map(function(tag) {
    return String(tag).toLowerCase();
  });
  if (mode === 'and') {
    return tags.every(function(tag) {
      return pinTags.indexOf(String(tag).toLowerCase()) !== -1;
    });
  }
  return tags.some(function(tag) {
    return pinTags.indexOf(String(tag).toLowerCase()) !== -1;
  });
}

function matchesColorFilter_(pin, colors) {
  if (!colors || !colors.length) return true;
  return colors.indexOf(String(pin.color || '').toLowerCase()) !== -1;
}

function getMapPinsForShare_() {
  const sheet = openMapInfoSheet_();
  if (sheet.getLastRow() === 0) return [];
  return PinData.rowsToPins(sheet.getDataRange().getValues());
}

function filterPinTagsForShare_(pin, allowedTags) {
  if (!allowedTags || !allowedTags.length) {
    return (pin.tags || []).slice();
  }
  var allowed = {};
  allowedTags.forEach(function(tag) {
    allowed[String(tag).toLowerCase()] = true;
  });
  return (pin.tags || []).filter(function(tag) {
    return !!allowed[String(tag).toLowerCase()];
  });
}

function toSharedPin_(pin, allowedTags) {
  const clientPin = toClientPin_(pin);
  return {
    id: pin.id,
    title: pin.title || '',
    description: pin.description || '',
    lat: pin.lat,
    lng: pin.lng,
    color: pin.color || '#e53935',
    icon: PinData.normalizeIcon(pin.icon),
    imageUrl: pin.imageUrl || '',
    timestamp: pin.timestamp || '',
    eventAt: PinData.normalizeEventAt(pin.eventAt),
    links: Array.isArray(pin.links) ? pin.links.slice() : [],
    tags: filterPinTagsForShare_(pin, allowedTags),
    hasAudio: clientPin.hasAudio
  };
}

function toSharedRouteGroup_(group, allowedPinIdSet) {
  var routeId = normalizeRouteId_(group && (group.routeId || group.id));
  if (!routeId) return null;

  var filteredPinIds = [];
  var filteredPinIdSet = {};
  (Array.isArray(group.pinIds) ? group.pinIds : []).forEach(function(pinId) {
    var normalizedPinId = normalizeRoutePinId_(pinId);
    if (!normalizedPinId || !allowedPinIdSet[normalizedPinId] || filteredPinIdSet[normalizedPinId]) return;
    filteredPinIdSet[normalizedPinId] = true;
    filteredPinIds.push(normalizedPinId);
  });
  if (filteredPinIds.length === 0) return null;

  var closed = group && group.closed === true;
  var startPinId = normalizeRoutePinId_(group && group.startPinId);
  var endPinId = normalizeRoutePinId_(group && group.endPinId);
  return {
    id: routeId,
    routeId: routeId,
    name: String(group && group.name || ''),
    color: normalizeRouteColor_(group && group.color, routeId),
    visible: group && group.visible === false ? false : true,
    showNumbers: group && group.showNumbers === false ? false : true,
    showLine: group && group.showLine === false ? false : true,
    lineStyle: normalizeRouteLineStyle_(group && group.lineStyle, routeId),
    ...(group && group.profile ? { profile: group.profile } : {}),
    routeMode: group && group.routeMode === 'road' ? 'road' : 'straight',
    closed: closed,
    startPinId: startPinId && filteredPinIdSet[startPinId] ? startPinId : null,
    endPinId: closed ? null : (endPinId && filteredPinIdSet[endPinId] ? endPinId : null),
    pinIds: filteredPinIds
  };
}

function getSharedRouteGroups_(pins, routeGroups) {
  var allowedPinIdSet = {};
  (Array.isArray(pins) ? pins : []).forEach(function(pin) {
    var pinId = normalizeRoutePinId_(pin && pin.id);
    if (pinId) allowedPinIdSet[pinId] = true;
  });
  if (Object.keys(allowedPinIdSet).length === 0) return [];

  var sourceRouteGroups = Array.isArray(routeGroups) ? routeGroups : getRouteGroups();
  return sourceRouteGroups.map(function(group) {
    return toSharedRouteGroup_(group, allowedPinIdSet);
  }).filter(function(group) {
    return !!group;
  });
}

function toSharedPinRoute_(group) {
  return {
    type: 'pin-route',
    id: group.routeId || group.id,
    routeId: group.routeId || group.id,
    name: group.name,
    color: group.color,
    visible: group.visible,
    showNumbers: group.showNumbers,
    showLine: group.showLine,
    lineStyle: group.lineStyle,
    ...(group.profile ? { profile: group.profile } : {}),
    routeMode: group.routeMode,
    closed: group.closed,
    startPinId: group.startPinId,
    endPinId: group.endPinId,
    pinIds: Array.isArray(group.pinIds) ? group.pinIds.slice() : []
  };
}

function toSharedTrackRoute_(track, type) {
  return {
    type: type,
    id: track.trackId || track.id,
    name: track.name,
    description: track.description,
    color: track.color,
    visible: track.visible !== false,
    lineStyle: track.lineStyle,
    lineWidth: 4,
    distanceMeters: track.distanceMeters,
    bounds: track.bounds,
    segments: (Array.isArray(track.segments) ? track.segments : []).map(function(segment) {
      return (Array.isArray(segment.points) ? segment.points : []).map(function(point) {
        return { lat: Number(point.lat), lng: Number(point.lng) };
      });
    })
  };
}

function prepareSharedTrackRoutes_(targets) {
  const selectedKeySet = {};
  (Array.isArray(targets) ? targets : []).forEach(function(target) {
    if (target.type === 'gpx-route' || target.type === 'geojson-route') {
      selectedKeySet[shareRouteTargetKey_(target.type, target.id)] = true;
    }
  });
  if (Object.keys(selectedKeySet).length === 0) return { entries: [], segmentsSheet: null };

  try {
    const sheets = openValidatedTrackSheets_();
    const metadataEntries = readTrackMetadataEntries_(sheets.tracksSheet);
    const groupedEntries = Object.create(null);
    metadataEntries.forEach(function(entry) {
      const id = safeTrackWarningId_(entry.row[0]);
      if (!id) return;
      if (!groupedEntries[id]) groupedEntries[id] = [];
      groupedEntries[id].push(entry);
    });
    const orderedMetadata = [];
    Object.keys(groupedEntries).forEach(function(id) {
      const entries = groupedEntries[id];
      if (entries.length !== 1) return;
      try {
        const metadata = trackMetadataFromRow_(entries[0].row, entries[0].rowNumber);
        const type = metadata.sourceType === 'gpx' ? 'gpx-route'
          : (metadata.sourceType === 'geojson' ? 'geojson-route' : '');
        const key = shareRouteTargetKey_(type, metadata.trackId);
        if (type) orderedMetadata.push({ key: key, metadata: metadata, type: type });
      } catch (_metadataError) {
        // Invalid storage never becomes public data.
      }
    });
    orderedMetadata.sort(function(left, right) {
      const orderDifference = left.metadata.orderIndex - right.metadata.orderIndex;
      if (orderDifference) return orderDifference;
      return left.metadata.trackId < right.metadata.trackId
        ? -1 : (left.metadata.trackId > right.metadata.trackId ? 1 : 0);
    });
    const selectedMetadata = orderedMetadata.filter(function(entry) {
      return selectedKeySet[entry.key] === true;
    });
    return { entries: selectedMetadata, segmentsSheet: sheets.segmentsSheet };
  } catch (_trackError) {
    // Existing installations without valid track sheets remain pin-route compatible.
    return { entries: [], segmentsSheet: null };
  }
}

function sharedTrackRevisionKey_(trackId, revisionId) {
  return String(trackId || '') + '\0' + String(revisionId || '');
}

function prepareSharedTrackSegmentIndex_(sheet, entries) {
  const groups = Object.create(null);
  const dataRowCount = Math.max(0, sheet.getLastRow() - 1);
  if (dataRowCount === 0 || !entries.length) return groups;

  const selectedKeys = Object.create(null);
  entries.forEach(function(entry) {
    const metadata = entry.metadata;
    selectedKeys[sharedTrackRevisionKey_(metadata.trackId, metadata.revisionId)] = true;
  });
  const identityRows = sheet.getRange(2, 1, dataRowCount, 4).getValues();
  const pointCountRows = sheet.getRange(2, 6, dataRowCount, 1).getValues();
  identityRows.forEach(function(identity, index) {
    const key = sharedTrackRevisionKey_(String(identity[0] || '').trim(), String(identity[1] || '').trim());
    if (!selectedKeys[key]) return;
    if (!groups[key]) groups[key] = [];
    groups[key].push({
      rowNumber: index + 2,
      identity: identity.slice(),
      pointCount: pointCountRows[index][0]
    });
  });
  return groups;
}

function readSharedTrackSegmentRows_(sheet, indexedRows) {
  const rows = [];
  const source = Array.isArray(indexedRows) ? indexedRows : [];
  for (var index = 0; index < source.length;) {
    const runStart = index;
    while (index + 1 < source.length
        && source[index + 1].rowNumber === source[index].rowNumber + 1) {
      index += 1;
    }
    const runLength = index - runStart + 1;
    const jsonValues = sheet.getRange(source[runStart].rowNumber, 5, runLength, 1).getValues();
    for (var offset = 0; offset < runLength; offset += 1) {
      const indexed = source[runStart + offset];
      rows.push(indexed.identity.concat([jsonValues[offset][0], indexed.pointCount]));
    }
    index += 1;
  }
  return rows;
}

function getSharedTrackRouteMap_(prepared, metrics) {
  const result = Object.create(null);
  const entries = prepared && Array.isArray(prepared.entries) ? prepared.entries : [];
  if (entries.length === 0 || !prepared.segmentsSheet) {
    return { ok: true, routesByKey: result, coordinateCount: metrics.coordinateCount };
  }

  let segmentIndex;
  try {
    segmentIndex = prepareSharedTrackSegmentIndex_(prepared.segmentsSheet, entries);
  } catch (_trackError) {
    return { ok: true, routesByKey: result, coordinateCount: metrics.coordinateCount };
  }
  let coordinateCount = metrics.coordinateCount;
  for (var i = 0; i < entries.length; i += 1) {
    const entry = entries[i];
    const nextCoordinateCount = coordinateCount + entry.metadata.pointCount;
    const nextBudget = validateSharedPayloadBudget_(null, {
      pinCount: metrics.pinCount,
      routeCount: metrics.routeCount,
      coordinateCount: nextCoordinateCount
    });
    if (!nextBudget.ok) return { ok: false };
    try {
      const revisionKey = sharedTrackRevisionKey_(entry.metadata.trackId, entry.metadata.revisionId);
      const segmentRows = readSharedTrackSegmentRows_(prepared.segmentsSheet, segmentIndex[revisionKey]);
      const track = trackFromStoredRows_(entry.metadata, segmentRows);
      result[entry.key] = toSharedTrackRoute_(track, entry.type);
      coordinateCount = nextCoordinateCount;
    } catch (_segmentError) {
      // An incomplete selected track is omitted instead of leaking partial storage.
    }
  }
  return { ok: true, routesByKey: result, coordinateCount: coordinateCount };
}

function getSharedPinRouteMap_(routeGroups) {
  const pinRouteMap = Object.create(null);
  (Array.isArray(routeGroups) ? routeGroups : []).forEach(function(group) {
    const route = toSharedPinRoute_(group);
    pinRouteMap[shareRouteTargetKey_('pin-route', route.id)] = route;
  });
  return pinRouteMap;
}

function buildSharedTypedRoutes_(shareLink, pinRouteMap, trackRouteMap) {
  if (!shareLink || shareLink.routeTargetsState !== 'valid') return [];
  const selectedKeySet = Object.create(null);
  shareLink.routeTargets.forEach(function(target) {
    selectedKeySet[shareRouteTargetKey_(target.type, target.id)] = true;
  });
  const pinRoutes = Object.keys(pinRouteMap).filter(function(key) {
    return selectedKeySet[key] === true;
  }).map(function(key) { return pinRouteMap[key]; });
  const trackRoutes = Object.keys(trackRouteMap).filter(function(key) {
    return selectedKeySet[key] === true;
  }).map(function(key) { return trackRouteMap[key]; });
  return pinRoutes.concat(trackRoutes);
}

function sharedPinHasCoordinates_(pin) {
  return !!pin && pin.lat != null && pin.lng != null
    && Number.isFinite(Number(pin.lat)) && Number.isFinite(Number(pin.lng));
}

function buildSharedViewDataForLink_(shareLink) {
  var allRouteGroups = getRouteGroups();
  var pins = getSharedPinsForShareLink_(shareLink, allRouteGroups);
  var coordinateCount = pins.reduce(function(count, pin) {
    return count + (sharedPinHasCoordinates_(pin) ? 1 : 0);
  }, 0);
  var metrics = { pinCount: pins.length, routeCount: 0, coordinateCount: coordinateCount };
  if (!validateSharedPayloadBudget_(null, metrics).ok) return sharedPayloadTooLargeReadResult_();

  var routeGroups = filterSharedRouteGroupsForShareLink_(getSharedRouteGroups_(pins, allRouteGroups), shareLink);
  var pinRouteMap = getSharedPinRouteMap_(routeGroups);
  var preparedTracks = shareLink && shareLink.routeTargetsState === 'valid'
    ? prepareSharedTrackRoutes_(shareLink.routeTargets)
    : { entries: [], segmentsSheet: null };
  metrics.routeCount = Object.keys(pinRouteMap).length + preparedTracks.entries.length;
  if (!validateSharedPayloadBudget_(null, metrics).ok) return sharedPayloadTooLargeReadResult_();

  var trackResult = getSharedTrackRouteMap_(preparedTracks, metrics);
  if (!trackResult.ok) return sharedPayloadTooLargeReadResult_();
  metrics.coordinateCount = trackResult.coordinateCount;
  var routes = buildSharedTypedRoutes_(shareLink, pinRouteMap, trackResult.routesByKey);
  metrics.routeCount = routes.length;

  var noRoutes = shareLink.routeTargetsState !== 'valid' || shareLink.routeTargets.length === 0;
  var allowedPinRouteIds = getSharePinRouteIds_(shareLink);
  var dto = {
    ok: true,
    noRoutes: noRoutes,
    shareLink: {
      label: shareLink.label,
      token: shareLink.token,
      tags: shareLink.tags,
      tagMode: shareLink.tagMode,
      colors: shareLink.colors.slice(),
      routeIds: allowedPinRouteIds.length ? allowedPinRouteIds.slice() : [SHARE_ROUTE_NONE_SENTINEL],
      routeTargets: shareLink.routeTargetsState === 'valid' ? shareLink.routeTargets.slice() : null
    },
    allowedTags: shareLink.tags.slice(),
    allowedColors: shareLink.colors.slice(),
    allowedRouteIds: allowedPinRouteIds,
    pins: pins,
    routeGroups: routeGroups,
    routes: routes
  };
  if (!validateSharedPayloadBudget_(dto, metrics).ok) return sharedPayloadTooLargeReadResult_();
  return dto;
}

function resolveSharedProjection_(shareToken) {
  var shareLink = getShareLinkByToken_(shareToken);
  if (!shareLink) {
    return { ok: false, result: { ok: false, error: 'invalid_share_link' } };
  }
  if (!shareLink.enabled || shareLink.revokedAt) {
    return { ok: false, result: { ok: false, error: 'revoked_share_link' } };
  }
  var data = buildSharedViewDataForLink_(shareLink);
  if (!data || data.ok !== true) {
    return { ok: false, result: data || { ok: false, error: 'invalid_share_link' } };
  }
  var pinIds = new Set();
  data.pins.forEach(function(pin) {
    var pinId = String(pin && pin.id || '').trim();
    if (pinId) pinIds.add(pinId);
  });
  return { ok: true, data: data, pinIds: pinIds };
}

function createSafeSharedAudioError_() {
  return importItemError_(
    'SHARED_PIN_AUDIO_UNAVAILABLE',
    'shared pin audio is unavailable.',
    false
  );
}

function getSharedPinAudioData(payload) {
  try {
    if (!payload || typeof payload !== 'object') throw new Error('invalid payload');
    var projection = resolveSharedProjection_(payload.shareToken);
    if (!projection.ok) throw new Error('invalid projection');
    var pinId = normalizeImportIdentifier_(
      payload.pinId,
      'pinId',
      IMPORT_ITEM_ID_MAX_LENGTH
    );
    if (!projection.pinIds.has(pinId)) throw new Error('pin is outside projection');
    var sharedPin = projection.data.pins.find(function(pin) {
      return String(pin && pin.id || '') === pinId;
    });
    if (!sharedPin || sharedPin.hasAudio !== true) throw new Error('pin audio is unavailable');
    return pinAudioDataFromBlob_(readPinAudioBlobByPinId_(pinId));
  } catch (_error) {
    throw createSafeSharedAudioError_();
  }
}

function getSharedViewData(token) {
  var projection = resolveSharedProjection_(token);
  if (!projection.ok) return projection.result;
  const journey = readJourney_('', { shareToken: token });
  if (journey) projection.data.journey = journey;
  return projection.data;
}

// getJourney and saveJourney are RPCs. Read scopes are built by the server, never passed
// through from the client. See docs/journey-storage.md for integration and recovery.
const JOURNEY_HEADERS_ = ['journeyId', 'revision', 'nameJson', 'planJson', 'actualJson',
  'attempt', 'requestKey', 'requestHash', 'checksum', 'state'];
const JOURNEY_STOP_HEADERS_ = ['journeyId', 'revision', 'order', 'pinIdJson',
  'occurrence', 'segmentIndex', 'pointIndex', 'match', 'attempt'];

function journeyCheck_(condition, code) {
  if (!condition) {
    const error = new Error(code || 'JOURNEY_INVALID');
    error.journeyCode = error.message;
    throw error;
  }
}

function journeyHash_(value) {
  return sha256Hex_(JSON.stringify(value));
}

function journeyFields_(value, keys) {
  journeyCheck_(value && typeof value === 'object' && !Array.isArray(value)
    && Object.keys(value).every(key => keys.includes(key)));
}

function journeyIdValid_(value) {
  return typeof value === 'string' && value !== '' && normalizeShareRouteTargetId_(value) === value;
}

function journeyNameValid_(name) {
  return typeof name === 'string' && name.trim() !== '' && name.length <= TRACK_NAME_MAX_LENGTH;
}

function journeyRef_(value, isPlan) {
  if (value == null) return null;
  journeyFields_(value, ['kind', 'sourceType', 'sourceId', 'sourceRevision']);
  const { kind, sourceType, sourceId, sourceRevision } = value;
  journeyCheck_(journeyIdValid_(sourceId) && typeof sourceRevision === 'string'
    && /^[a-f0-9]{64}$/.test(sourceRevision)
    && (isPlan ? kind === 'plan' : kind === 'recorded' || kind === 'imported')
    && (['gpx-route', 'geojson-route', 'manual-route'].includes(sourceType)
      || (isPlan && sourceType === 'pin-route')));
  return { kind, sourceType, sourceId, sourceRevision };
}

function normalizeJourney_(data) {
  journeyFields_(data, ['__editToken', 'expectedRevision', 'requestId', 'journey']);
  const input = data.journey;
  journeyFields_(input, ['id', 'name', 'plan', 'actual', 'stops']);
  const revision = data.expectedRevision;
  journeyCheck_(journeyIdValid_(data.requestId) && Number.isSafeInteger(revision) && revision >= 0
    && revision < Number.MAX_SAFE_INTEGER && (revision ? journeyIdValid_(input.id) : input.id == null)
    && journeyNameValid_(input.name)
    && Array.isArray(input.stops) && input.stops.length <= MAX_ROUTE_PINS);
  const plan = journeyRef_(input.plan, true);
  const actual = journeyRef_(input.actual, false);
  journeyCheck_((revision || plan || actual || input.stops.length)
    && !(plan && actual && plan.sourceType === actual.sourceType && plan.sourceId === actual.sourceId));
  const visits = new Map();
  const stops = input.stops.map(stop => {
    journeyFields_(stop, ['pinId', 'occurrence', 'match', 'segmentIndex', 'pointIndex']);
    const { pinId, occurrence, match, segmentIndex, pointIndex } = stop;
    journeyCheck_(journeyIdValid_(pinId) && occurrence === (visits.get(pinId) || 0) + 1);
    visits.set(pinId, occurrence);
    if (match === 'pending') {
      journeyCheck_(segmentIndex === undefined && pointIndex === undefined);
      return { pinId, occurrence, match };
    }
    journeyCheck_(['manual', 'time', 'position'].includes(match)
      && Number.isSafeInteger(segmentIndex) && segmentIndex >= 0
      && Number.isSafeInteger(pointIndex) && pointIndex >= 0);
    return { pinId, occurrence, match, segmentIndex, pointIndex };
  });
  return { id: input.id || '', revision, name: input.name, plan, actual, stops };
}

function journeyPins_() {
  const pins = Object.create(null);
  for (const pin of getMapPinsForShare_()) {
    const id = String(pin.id);
    pins[id] = id in pins ? null : pin;
  }
  return pins;
}

function journeyRoute_(id, pins) {
  validateTrackSheetHeaders_(openRoutesSheet_(), ROUTES_HEADERS);
  validateTrackSheetHeaders_(openRoutePinsSheet_(), ROUTE_PINS_HEADERS);
  const rows = readRouteRows_().filter(entry => entry.group.routeId === id);
  if (rows.length !== 1) return null;
  const { group, row } = rows[0];
  if (!['straight', 'road'].includes(row[3]) || group.pinIds.length < 2
      || group.pinIds.length > MAX_ROUTE_PINS || new Set(group.pinIds).size !== group.pinIds.length) return null;
  const points = [];
  for (const key of group.pinIds) {
    const pin = pins[key];
    if (!pin || !Number.isFinite(pin.lat) || !Number.isFinite(pin.lng)
        || Math.abs(pin.lat) > 90 || Math.abs(pin.lng) > 180) return null;
    points.push({ lat: pin.lat, lng: pin.lng });
  }
  const fields = [id, group.createdAt, group.routeMode, group.closed, group.pinIds, points];
  if (group.profile) fields.push(group.profile);
  const inputs = journeyHash_(fields);
  return { group, points, inputs };
}

// Use the same key and provider as the existing shared road reader. Unlike
// display normalization, a snapshot must not drop malformed vertices.
function journeyRoutePlan_(route, pins) {
  if (!route) return null;
  const { group, inputs, points } = route;
  let line = points.slice();
  const road = group.routeMode === 'road';
  if (road) {
    const provider = SHARED_ROAD_ROUTE_CACHE_PROVIDER;
    const key = buildSharedRoadRouteCacheKey_(group, pins, provider);
    const sheet = openDataSpreadsheet_().getSheetByName(ROUTE_CACHE_SHEET_NAME);
    if (!key || !sheet) return null;
    validateTrackSheetHeaders_(sheet, ROUTE_CACHE_HEADERS);
    const rows = readFixedWidthDataRows_(sheet, ROUTE_CACHE_HEADERS.length).filter(row => row[0] === key && row[1] === group.routeId);
    if (rows.length !== 1 || rows[0][1] !== group.routeId || rows[0][3] !== provider) return null;
    const expiry = rows[0][5];
    if (expiry !== '' && expiry != null && parseRouteCacheTimestamp_(expiry) <= Date.now()) return null;
    let coords;
    try { coords = JSON.parse(rows[0][2]); } catch (_) { return null; }
    if (!Array.isArray(coords) || coords.length < 2 || coords.length > MAX_TRACK_POINTS
        || !coords.every(pair => Array.isArray(pair) && pair.length === 2
          && Number.isFinite(pair[0]) && Number.isFinite(pair[1])
          && Math.abs(pair[0]) <= 90 && Math.abs(pair[1]) <= 180)) return null;
    line = coords.map(pair => ({ lat: pair[0], lng: pair[1] }));
  } else if (group.closed) {
    line.push(points[0]);
  }
  const profile = road ? 'driving' : (group.profile || 'straight');
  return { kind: 'plan', sourceType: 'pin-route', sourceId: group.routeId,
    sourceRevision: journeyHash_([inputs, profile, line]), profile, segments: [line] };
}

function journeyTrack_(id, kind) {
  try {
    return journeyStoredTrack_(id, kind);
  } catch (error) {
    if (error.isTrackStorageError) return null;
    throw error;
  }
}

function journeyStoredTrack_(id, kind) {
  const sheets = openValidatedTrackSheets_();
  const entries = readTrackMetadataEntries_(sheets.tracksSheet).filter(entry => String(entry.row[0]).trim() === id);
  if (entries.length !== 1) return null;
  const meta = trackMetadataFromRow_(entries[0].row, entries[0].rowNumber);
  if (!meta.pointCount) return null;
  const index = prepareSharedTrackSegmentIndex_(sheets.segmentsSheet, [{ metadata: meta }]);
  const rows = readSharedTrackSegmentRows_(sheets.segmentsSheet, index[sharedTrackRevisionKey_(id, meta.revisionId)]);
  const track = trackFromStoredRows_(meta, rows);
  const segments = track.segments.map(segment => segment.points.map(point => {
    const p = { lat: point.lat, lng: point.lng };
    if (point.time) p.time = point.time;
    if (point.elevation != null) p.elevation = point.elevation;
    return p;
  }));
  const sourceType = track.sourceType + '-route';
  return { name: track.name, path: { kind, sourceType, sourceId: id,
    sourceRevision: journeyHash_([id, sourceType, meta.createdAt, meta.revisionId, segments]), segments } };
}

function journeyLegacy_(id, pins) {
  if (id.startsWith('track:')) {
    const track = journeyTrack_(id.slice(6), 'imported');
    return track && { id, name: track.name, revision: 0, actual: track.path, stops: [] };
  }
  const route = journeyRoute_(id.slice(10), pins);
  const plan = journeyRoutePlan_(route, pins);
  return plan && { id, name: route.group.name, revision: 0, plan,
    stops: route.group.pinIds.map(pinId => ({ pinId, occurrence: 1, match: 'pending' })) };
}

function journeySheet_(name, headers, create) {
  const book = openDataSpreadsheet_();
  let sheet = book.getSheetByName(name);
  if (!sheet || sheet.getLastRow() === 0) {
    if (!create) return null;
    sheet = ensureHeaderSheet_(book, name, headers);
    sheet.getRange(1, 1).setNote(translate_({
      journeys: 'server.journey.history', journey_stops: 'server.journey.stops', journey_plans: 'server.journey.plans'
    }[name], {}, sheetLanguage_()));
  }
  validateTrackSheetHeaders_(sheet, headers);
  return sheet;
}

function journeyHistory_() {
  const sheet = journeySheet_('journeys', JOURNEY_HEADERS_, false);
  return sheet ? readFixedWidthDataRows_(sheet, JOURNEY_HEADERS_.length) : [];
}

function journeyLatest_(rows) {
  const latest = new Map();
  for (const row of rows) {
    if (row[9] !== 'committed') continue;
    const previous = latest.get(row[0]);
    journeyCheck_(Number.isSafeInteger(row[1]) && row[1] > 0 && (!previous || previous[1] !== row[1]), 'JOURNEY_STORAGE');
    if (!previous || row[1] > previous[1]) latest.set(row[0], row);
  }
  return latest;
}

function journeyStoredName_(cell) {
  if (typeof cell !== 'string') return null;
  let name;
  try { name = JSON.parse(cell); } catch (_) { return null; }
  return journeyNameValid_(name) ? name : null;
}

function journeyList_() {
  return Array.from(journeyLatest_(journeyHistory_()).values(), row => {
    const [id, revision, cell] = row;
    const name = journeyStoredName_(cell);
    return name === null ? { id, revision, name: '', storageError: true } : { id, revision, name };
  });
}

function journeyDetails_(row) {
  const name = journeyStoredName_(row[2]);
  journeyCheck_(name !== null, 'JOURNEY_STORAGE');
  const sheet = journeySheet_('journey_stops', JOURNEY_STOP_HEADERS_, false);
  journeyCheck_(sheet, 'JOURNEY_STORAGE');
  const details = readFixedWidthDataRows_(sheet, JOURNEY_STOP_HEADERS_.length)
    .filter(stop => stop[8] === row[5]).map(stop => stop.slice(0, JOURNEY_STOP_HEADERS_.length));
  journeyCheck_(journeyHash_([row.slice(0, 8), details]) === row[8], 'JOURNEY_STORAGE');
  const stops = details.map(cells => {
    const stop = { pinId: JSON.parse(cells[3]), occurrence: cells[4], match: cells[7] };
    if (stop.match !== 'pending') Object.assign(stop, { segmentIndex: cells[5], pointIndex: cells[6] });
    return stop;
  });
  return { id: row[0], revision: row[1], name,
    plan: JSON.parse(row[3]), actual: JSON.parse(row[4]), stops };
}

// Snapshot chunks use the track codec but never enter the editable track list
// or its deletion/cleanup paths. A rename reuses the original snapshot.
function journeySnapshot_(id, ref) {
  const sheet = journeySheet_('journey_plans', TRACK_SEGMENTS_HEADERS, false);
  journeyCheck_(sheet, 'JOURNEY_STORAGE');
  const metadata = { trackId: id, revisionId: ref.snapshot, segmentCount: 1, pointCount: ref.pointCount };
  const index = prepareSharedTrackSegmentIndex_(sheet, [{ metadata }]);
  const rows = readSharedTrackSegmentRows_(sheet, index[sharedTrackRevisionKey_(id, ref.snapshot)]);
  const line = reconstructTrackSegments_(metadata, rows)[0].points.map(p => ({ lat: p.lat, lng: p.lng }));
  journeyCheck_(line.length === ref.pointCount && journeyHash_([ref.inputs, ref.profile, line]) === ref.sourceRevision,
    'JOURNEY_STORAGE');
  return { kind: 'plan', sourceType: 'pin-route', sourceId: ref.sourceId,
    sourceRevision: ref.sourceRevision, profile: ref.profile, segments: [line] };
}

function journeySameSource_(a, b) {
  return !!a && !!b && a.sourceId === b.sourceId && a.sourceType === b.sourceType
    && a.sourceRevision === b.sourceRevision;
}

function journeyReadStored_(row, pins) {
  const record = journeyDetails_(row);
  const result = { id: record.id, revision: record.revision, name: record.name };
  for (const slot of ['plan', 'actual']) {
    const ref = record[slot];
    if (!ref) continue;
    if (ref.sourceType === 'pin-route') {
      const route = journeyRoute_(ref.sourceId, pins);
      if (route) result.plan = journeySnapshot_(record.id, ref);
      if (!route || route.inputs !== ref.inputs) result.planChanged = true;
    } else {
      const track = journeyTrack_(ref.sourceId, ref.kind);
      if (track && journeySameSource_(ref, track.path)) result[slot] = track.path;
      else result[slot + 'Changed'] = true;
    }
  }
  const reset = record.actual ? !result.actual : !result.plan;
  result.stops = record.stops.filter(stop => pins[stop.pinId]).map(stop => reset
    ? { pinId: stop.pinId, occurrence: stop.occurrence, match: 'pending' } : stop);
  if (result.stops.length !== record.stops.length) result.stopsChanged = true;
  return result;
}

// Separate capability for ordinary map pages. Never accept audio or share credentials here.
function issueJourneyToken_() {
  try {
    const cache = CacheService.getScriptCache();
    const current = cache.get('journey-current');
    if (current && cache.get('journey-' + current) === '1') return current;
    const token = Utilities.getUuid();
    cache.put('journey-' + token, '1', 21600);
    cache.put('journey-current', token, 1800);
    return token;
  } catch (_) { return ''; }
}

function getJourney(data) {
  if (data && Object.prototype.hasOwnProperty.call(data, '__editToken')) requireAction_('pin.create', data);
  else {
    const token = data && data.journeyToken;
    let valid = false;
    try {
      valid = typeof token === 'string' && /^[a-f0-9-]{36}$/i.test(token)
        && CacheService.getScriptCache().get('journey-' + token) === '1';
    } catch (_) {}
    if (!valid) throw new Error('JOURNEY_ACCESS_DENIED');
  }
  return data.id === undefined ? journeyList_() : readJourney_(data.id, { mode: 'viewer' });
}

function readJourney_(id, allowedTargets) {
  if (!allowedTargets || typeof id !== 'string') return null;
  if ('shareToken' in allowedTargets) {
    try { return journeyShared_(id, allowedTargets.shareToken); } catch (_) { return null; }
  }
  if (allowedTargets.mode !== 'viewer') return null;
  const pins = journeyPins_();
  if (id.startsWith('pin-route:') || id.startsWith('track:')) return journeyLegacy_(id, pins);
  const row = journeyLatest_(journeyHistory_()).get(id);
  return row ? journeyReadStored_(row, pins) : null;
}

function journeyPrepare_(input, previous, attempt) {
  const pins = journeyPins_();
  let snapshot = null;
  let target = null;
  for (const slot of ['plan', 'actual']) {
    const ref = input[slot];
    if (!ref) continue;
    if (ref.sourceType === 'pin-route') {
      const route = journeyRoute_(ref.sourceId, pins);
      journeyCheck_(route, 'JOURNEY_SOURCE_CHANGED');
      if (previous && journeySameSource_(previous.plan, ref)) {
        input.plan = previous.plan;
        target = journeySnapshot_(input.id, previous.plan);
      } else {
        target = journeyRoutePlan_(route, pins);
        journeyCheck_(journeySameSource_(target, ref), 'JOURNEY_SOURCE_CHANGED');
        Object.assign(ref, { inputs: route.inputs, profile: target.profile,
          snapshot: attempt, pointCount: target.segments[0].length });
        snapshot = chunkTrackSegments_({ trackId: input.id, revisionId: attempt,
          segments: [{ points: target.segments[0] }] });
      }
    } else {
      const track = journeyTrack_(ref.sourceId, ref.kind);
      target = track && track.path;
      journeyCheck_(journeySameSource_(target, ref), 'JOURNEY_SOURCE_CHANGED');
    }
  }
  const changed = previous && !journeySameSource_(previous.actual || previous.plan, target);
  for (const stop of input.stops) {
    journeyCheck_(pins[stop.pinId], 'JOURNEY_SOURCE_CHANGED');
    if (stop.match === 'pending') continue;
    journeyCheck_(!changed, 'JOURNEY_SOURCE_CHANGED');
    const segment = target && target.segments[stop.segmentIndex];
    journeyCheck_(segment && segment[stop.pointIndex]);
  }
  return snapshot;
}

function journeyWrite_(input, attempt, requestKey, requestHash, snapshot) {
  const history = journeySheet_('journeys', JOURNEY_HEADERS_, true);
  const stops = journeySheet_('journey_stops', JOURNEY_STOP_HEADERS_, true);
  const plans = snapshot && journeySheet_('journey_plans', TRACK_SEGMENTS_HEADERS, true);
  const revision = input.revision + 1;
  const details = input.stops.map((stop, index) => [input.id, revision, index,
    JSON.stringify(stop.pinId), stop.occurrence, stop.segmentIndex ?? '', stop.pointIndex ?? '', stop.match, attempt]);
  const row = [input.id, revision, JSON.stringify(input.name), JSON.stringify(input.plan),
    JSON.stringify(input.actual), attempt, requestKey, requestHash];
  row.push(journeyHash_([row, details]), 'pending');
  const number = history.getLastRow() + 1;
  writeTrackRows_(history, number, [row]);
  writeTrackRows_(stops, stops.getLastRow() + 1, details);
  if (snapshot) {
    const now = new Date().toISOString();
    writeTrackRows_(plans, plans.getLastRow() + 1, snapshot.map(chunk =>
      [input.id, attempt, chunk.segmentIndex, chunk.chunkIndex, chunk.pointsJson, chunk.pointCount, now, now]));
  }
  SpreadsheetApp.flush();
  const stored = history.getRange(number, 1, 1, JOURNEY_HEADERS_.length).getValues()[0];
  journeyCheck_(JSON.stringify(stored) === JSON.stringify(row), 'JOURNEY_STORAGE');
  const verified = journeyDetails_(stored);
  if (snapshot) journeySnapshot_(input.id, verified.plan);
  const marker = history.getRange(number, JOURNEY_HEADERS_.length);
  marker.setValue('committed');
  SpreadsheetApp.flush();
  journeyCheck_(marker.getValues()[0][0] === 'committed', 'JOURNEY_STORAGE');
  return { ok: true, id: input.id, revision };
}

function saveJourney(data) {
  requireAction_('map.manage', data);
  try {
    const input = normalizeJourney_(data);
    const requestKey = journeyHash_(data.requestId);
    const requestHash = journeyHash_(input);
    return withSpreadsheetMutationLock_(function() {
      requireAction_('map.manage', data);
      const rows = journeyHistory_();
      const retries = rows.filter(row => row[6] === requestKey);
      journeyCheck_(retries.every(row => row[7] === requestHash), 'JOURNEY_REQUEST_MISMATCH');
      const receipt = retries.find(row => row[9] === 'committed');
      if (receipt) {
        journeyDetails_(receipt);
        return { ok: true, id: receipt[0], revision: receipt[1] };
      }
      if (!input.id) input.id = retries.length ? retries[0][0] : 'j-' + Utilities.getUuid();
      const latest = journeyLatest_(rows).get(input.id);
      journeyCheck_((latest ? latest[1] : 0) === input.revision, 'JOURNEY_CONFLICT');
      const attempt = Utilities.getUuid();
      const snapshot = journeyPrepare_(input, latest && journeyDetails_(latest), attempt);
      try {
        return journeyWrite_(input, attempt, requestKey, requestHash, snapshot);
      } catch (error) {
        // Drain deferred stage writes before another writer gets this lock.
        SpreadsheetApp.flush();
        throw error;
      }
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return serverFailure_(error.journeyCode || 'JOURNEY_STORAGE');
  }
}

// Opt in on a NEW link only. The grant is part of its existing v1 JSON cell.
// Binding the link, selection and filters prevents a copied/stale grant widening access.
function journeyGrantHash_(link, id, revision) {
  return journeyHash_([link.token, link.tags, link.tagMode, link.colors, link.routeIds, link.routeTargets, id, revision]);
}

function journeyProject_(selection, link, dto) {
  if (!dto || !dto.ok || link.routeTargetsState !== 'valid') return null;
  const row = journeyLatest_(journeyHistory_()).get(selection.id);
  if (!row || row[1] !== selection.revision) return null;
  const pins = journeyPins_();
  const journey = journeyReadStored_(row, pins);
  if (journey.planChanged || journey.actualChanged || journey.stopsChanged) return null;
  const allowed = new Set(dto.pins.map(pin => String(pin.id)));
  if (!journey.stops.every(stop => allowed.has(stop.pinId))) return null;
  const result = { stops: journey.stops.map(stop => ({ pinId: stop.pinId, occurrence: stop.occurrence })) };
  let coordinates = dto.pins.filter(sharedPinHasCoordinates_).length;
  for (const route of dto.routes) {
    for (const segment of route.segments || []) coordinates += segment.length;
  }
  for (const slot of ['plan', 'actual']) {
    const path = journey[slot];
    if (!path) continue;
    const visible = dto.routes.find(route => route.type === path.sourceType && route.id === path.sourceId);
    if (!visible) return null;
    let segments;
    if (path.sourceType === 'pin-route') {
      if (!isShareRouteIdAllowed_(path.sourceId, link.routeIds)) return null;
      const route = journeyRoute_(path.sourceId, pins);
      if (!route || !route.group.pinIds.every(id => allowed.has(id))
          || !journeySameSource_(path, journeyRoutePlan_(route, pins))) return null;
      segments = path.segments;
    } else {
      // Never add track time, elevation or any vertex the share projection omitted.
      segments = visible.segments;
      const line = path.segments.map(segment => segment.map(p => ({ lat: p.lat, lng: p.lng })));
      if (JSON.stringify(line) !== JSON.stringify(segments)) return null;
    }
    result[slot] = { kind: path.kind, sourceId: path.sourceId, sourceType: path.sourceType, segments };
    for (const segment of segments) coordinates += segment.length;
  }
  const budget = validateSharedPayloadBudget_(Object.assign({}, dto, { journey: result }), {
    pinCount: dto.pins.length, routeCount: dto.routes.length, coordinateCount: coordinates
  });
  return budget.ok ? result : null;
}

function journeyShareTargetsJson_(link, selection) {
  journeyFields_(selection, ['id', 'revision']);
  journeyCheck_(link.enabled === true && !link.revokedAt && journeyIdValid_(selection.id)
    && Number.isSafeInteger(selection.revision) && selection.revision > 0
    && journeyProject_(selection, link, buildSharedViewDataForLink_(link)), 'JOURNEY_NOT_SHARED');
  return JSON.stringify({ v: 1, targets: link.routeTargets, journey: {
    id: selection.id, revision: selection.revision, scope: journeyGrantHash_(link, selection.id, selection.revision)
  } });
}

function journeyShared_(id, token) {
  if (typeof token !== 'string' || !token || token !== token.trim()) return null;
  const rows = openShareLinksSheet_().getDataRange().getValues();
  const headers = rows[0].map(name => String(name).trim());
  if (!SHARE_LINKS_HEADERS.every(name => headers.indexOf(name) >= 0 && headers.indexOf(name) === headers.lastIndexOf(name))) return null;
  const index = shareLinksHeaderIndexMap_(headers);
  const matches = rows.slice(1).filter(row => row[index.token] === token);
  if (matches.length !== 1 || matches[0][index.enabled] !== true || matches[0][index.revokedAt] !== '') return null;
  const access = shareRowAccess_(matches[0], index);
  if (!access || !access.grant || (id && access.grant.id !== id)) return null;
  return journeyProject_(access.grant, access.link, buildSharedViewDataForLink_(access.link));
}

// Setup only. Never overwrite history that changed during confirmation or preparation.
function ensureImportReceiptsSheet_(spreadsheet, previousState) {
  const schema = inspectImportReceiptSchemaForSave_(spreadsheet.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), true);
  if (schema.state !== previousState || schema.state === 'corrupted') {
    throw new SheetNotice_('server.history');
  }
  const sheet = schema.sheet || spreadsheet.insertSheet(IMPORT_RECEIPTS_SHEET_NAME);
  if (!schema.sheet) {
    const maxColumns = sheet.getMaxColumns();
    if (maxColumns < IMPORT_RECEIPT_COLUMN_COUNT) {
      sheet.insertColumnsAfter(maxColumns, IMPORT_RECEIPT_COLUMN_COUNT - maxColumns);
    }
  }
  const header = sheet.getRange(1, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT);
  if (!schema.sheet) header.setValues([IMPORT_RECEIPT_HEADERS]);
  header
    .setBackground('#1565c0')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function importItemError_(code, message, retryable) {
  const error = new Error(message);
  error.code = code;
  error.retryable = !!retryable;
  error.isImportItemError = true;
  return error;
}

function isImportItemError_(error) {
  return !!(error && error.isImportItemError === true && error.code);
}

function importItemFailure_(code, message, retryable) {
  return { ok: false, error: message, errorCode: code, retryable: !!retryable };
}

function importItemFailureFromError_(error) {
  if (error && error.message === 'EDIT_ACCESS_DENIED') throw error;
  const candidate = isImportItemError_(error) ? String(error.code) : '';
  const messages = {
    INVALID_IMPORT_PAYLOAD: 'server.error.INVALID_IMPORT_PAYLOAD',
    INVALID_AUDIO_PAYLOAD: 'server.error.INVALID_AUDIO_PAYLOAD',
    INVALID_IDEMPOTENCY_KEY: 'server.error.INVALID_IDEMPOTENCY_KEY',
    IDEMPOTENCY_PAYLOAD_CONFLICT: 'server.error.IDEMPOTENCY_PAYLOAD_CONFLICT',
    DRIVE_PHOTO_RECOVERY_REQUIRED: 'import.save.photoRecovery',
    IMPORT_RECEIPT_SHEET_MISSING: 'server.history',
    IMPORT_ITEM_IN_PROGRESS: 'server.error.IMPORT_ITEM_IN_PROGRESS',
    IMPORT_ITEM_LEASE_LOST: 'server.error.IMPORT_ITEM_LEASE_LOST',
    IMPORT_RECEIPT_CORRUPTED: 'server.history',
    PIN_PHOTO_PROTECTION_UNAVAILABLE: 'server.error.PIN_PHOTO_PROTECTION_UNAVAILABLE',
    IMPORT_DRIVE_FILE_FAILED: 'import.save.managed',
    IMPORT_DRIVE_SOURCE_INVALID: 'import.save.select',
    IMPORT_DRIVE_SOURCE_DELETE_FAILED: 'import.save.previous',
    DRIVE_SOURCE_NOT_EDITABLE: 'import.save.display',
    DRIVE_SOURCE_CHECK_FAILED: 'import.save.verify',
    DRIVE_LINK_SHARING_DENIED: 'import.save.sharing',
    DRIVE_LINK_SHARING_FAILED: 'import.save.checkSharing',
    DRIVE_MANAGED_COPY_CREATE_FAILED: 'import.save.copy',
    DRIVE_MANAGED_COPY_FINALIZE_FAILED: 'import.save.finalize',
    DRIVE_MEDIA_ROOT_MISSING: 'server.error.DRIVE_MEDIA_ROOT_MISSING',
    DRIVE_MEDIA_INBOX_READ_FAILED: 'server.error.DRIVE_MEDIA_INBOX_READ_FAILED',
    DRIVE_MEDIA_STRUCTURE_AMBIGUOUS: 'server.error.DRIVE_MEDIA_STRUCTURE_AMBIGUOUS',
    DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT: 'server.error.DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT',
    DRIVE_MEDIA_STRUCTURE_PARENT_INVALID: 'server.error.DRIVE_MEDIA_STRUCTURE_PARENT_INVALID',
    DRIVE_MEDIA_STRUCTURE_FAILED: 'server.error.DRIVE_MEDIA_STRUCTURE_FAILED',
    DRIVE_SOURCE_ALREADY_LINKED: 'import.save.linked',
    DRIVE_SOURCE_MOVE_FAILED: 'import.save.move',
    DRIVE_SOURCE_MOVE_VERIFY_FAILED: 'import.save.moveUnknown',
    IMPORT_MAP_ROW_FAILED_AFTER_SOURCE_MOVE: 'import.save.afterMove',
    PIN_PHOTO_ATTACH_TARGET_NOT_FOUND: 'import.save.target',
    PIN_PHOTO_ATTACH_ALREADY_HAS_PHOTO: 'import.save.attached',
    PIN_PHOTO_ATTACH_CONFLICT: 'import.save.changed',
    PIN_PHOTO_ATTACH_FILE_CREATE_FAILED: 'import.save.displayCopy',
    PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED: 'import.save.attachMove',
    PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED: 'import.save.attach',
    PIN_AUDIO_TARGET_NOT_FOUND: 'server.error.PIN_AUDIO_TARGET_NOT_FOUND',
    PIN_AUDIO_ALREADY_ATTACHED: 'server.error.PIN_AUDIO_ALREADY_ATTACHED',
    PIN_AUDIO_MISSING: 'server.error.PIN_AUDIO_MISSING',
    PIN_AUDIO_CONFLICT: 'import.save.changed',
    IMPORT_AUDIO_SOURCE_INVALID: 'server.error.IMPORT_AUDIO_SOURCE_INVALID',
    IMPORT_AUDIO_SOURCE_CHECK_FAILED: 'server.error.IMPORT_AUDIO_SOURCE_CHECK_FAILED',
    IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED: 'server.error.IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED',
    IMPORT_AUDIO_FILE_INVALID: 'server.error.IMPORT_AUDIO_FILE_INVALID',
    IMPORT_AUDIO_FILE_SAVE_FAILED: 'server.error.IMPORT_AUDIO_FILE_SAVE_FAILED',
    IMPORT_AUDIO_MAP_UPDATE_FAILED: 'server.error.IMPORT_AUDIO_MAP_UPDATE_FAILED',
    IMPORT_AUDIO_CLEANUP_FAILED: 'server.error.IMPORT_AUDIO_CLEANUP_FAILED',
    PIN_AUDIO_NOT_FOUND: 'server.error.PIN_AUDIO_NOT_FOUND',
    IMPORT_MAP_ROW_FAILED: 'import.save.pinRetry',
    IMPORT_ITEM_SAVE_FAILED: 'server.error.IMPORT_ITEM_SAVE_FAILED'
  };
  const code = Object.prototype.hasOwnProperty.call(messages, candidate) ? candidate : 'IMPORT_ITEM_SAVE_FAILED';
  const retryableCodes = {
    IMPORT_ITEM_IN_PROGRESS: true,
    IMPORT_ITEM_LEASE_LOST: true,
    IMPORT_DRIVE_FILE_FAILED: true,
    IMPORT_DRIVE_SOURCE_DELETE_FAILED: true,
    DRIVE_SOURCE_CHECK_FAILED: true,
    DRIVE_LINK_SHARING_FAILED: true,
    DRIVE_MANAGED_COPY_CREATE_FAILED: true,
    DRIVE_MANAGED_COPY_FINALIZE_FAILED: true,
    DRIVE_MEDIA_STRUCTURE_PARENT_INVALID: true,
    DRIVE_MEDIA_STRUCTURE_FAILED: true,
    DRIVE_SOURCE_MOVE_FAILED: true,
    DRIVE_SOURCE_MOVE_VERIFY_FAILED: true,
    IMPORT_MAP_ROW_FAILED_AFTER_SOURCE_MOVE: true,
    PIN_PHOTO_ATTACH_FILE_CREATE_FAILED: true,
    PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED: true,
    PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED: true,
    IMPORT_AUDIO_SOURCE_CHECK_FAILED: true,
    IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED: true,
    IMPORT_AUDIO_FILE_SAVE_FAILED: true,
    IMPORT_AUDIO_MAP_UPDATE_FAILED: true,
    IMPORT_AUDIO_CLEANUP_FAILED: true,
    IMPORT_MAP_ROW_FAILED: true,
    IMPORT_ITEM_SAVE_FAILED: true
  };
  return importItemFailure_(
    code,
    translate_(messages[code]),
    isImportItemError_(error) && typeof error.retryable === 'boolean'
      ? error.retryable : !!retryableCodes[code]
  );
}

function importProviderErrorField_(error, field) {
  try {
    const value = error && error[field];
    return value == null ? '' : String(value);
  } catch (_error) {
    return '';
  }
}

function isDriveProviderPermissionDenied_(error) {
  const detail = (
    importProviderErrorField_(error, 'name') + ' '
    + importProviderErrorField_(error, 'message')
  ).toLowerCase();
  return /access denied|permission denied|insufficient permissions?|do not have permission|not authorized|not permitted|forbidden|polic(?:y|ies)|disabled by (?:your )?administrator|shar(?:e|ing)[^\n]{0,40}(?:disabled|prohibited|not allowed)|organization[^\n]{0,40}(?:restrict|does not allow)|権限|ポリシー|管理者[^\n]{0,20}(?:無効|禁止|制限)|共有[^\n]{0,30}(?:禁止|制限|許可され)|アクセス[^\s。]*(?:拒否|許可され)|許可されていません/i.test(detail);
}

function sanitizeProviderMessage_(value) {
  try {
    const message = String(value == null ? '' : value).toLowerCase();
    if (!message) return '';
    if (/access denied|permission denied|insufficient permissions?|do not have permission|not authorized|not permitted|forbidden|polic(?:y|ies)|disabled by (?:your )?administrator|shar(?:e|ing)[^\n]{0,40}(?:disabled|prohibited|not allowed)|organization[^\n]{0,40}(?:restrict|does not allow)|権限|ポリシー|管理者[^\n]{0,20}(?:無効|禁止|制限)|共有[^\n]{0,30}(?:禁止|制限|許可され)|許可されていません/i.test(message)) {
      return 'permission_or_policy_denied';
    }
    if (/quota|rate limit|too many requests|resource exhausted|容量|上限/i.test(message)) {
      return 'quota_or_rate_limited';
    }
    if (/timeout|timed out|temporar|service unavailable|internal error|再試行/i.test(message)) {
      return 'transient_provider_failure';
    }
    if (/not found|missing|unavailable|見つかりません|利用できません/i.test(message)) {
      return 'resource_unavailable';
    }
    return 'provider_error';
  } catch (_error) {
    return '';
  }
}

function sanitizeProviderErrorName_(value) {
  const name = importProviderErrorField_({ value: value }, 'value');
  if (!name) return '';
  return /^(?:Error|Exception|TypeError|RangeError|ServiceException)$/.test(name)
    ? name : 'ProviderError';
}

function logDrivePhotoImportFailure_(stage, error) {
  try {
    console.error(JSON.stringify({
      operation: 'drive-photo-import',
      stage: String(stage || 'unknown'),
      errorName: sanitizeProviderErrorName_(importProviderErrorField_(error, 'name')),
      errorMessage: sanitizeProviderMessage_(importProviderErrorField_(error, 'message'))
    }));
  } catch (_error) {
    // Diagnostics must never change the import result.
  }
}

function sha256Hex_(value) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(value),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function(byte) {
    return ((Number(byte) + 256) % 256).toString(16).padStart(2, '0');
  }).join('');
}

function normalizeImportIdentifier_(value, field, maxLength) {
  const normalized = String(value == null ? '' : value).trim();
  if (!normalized || normalized.length > maxLength || /[\u0000-\u001f\u007f]/.test(normalized)
      || /^[=+\-@]/.test(normalized)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', field + ' is invalid.', false);
  }
  return normalized;
}

function isValidImportHttpUrl_(value) {
  const source = String(value || '');
  if (!source || /[\u0000-\u001f\u007f-\u009f]/.test(source)
      || !/^https?:\/\/\S+$/i.test(source)) return false;
  if (typeof URL === 'function') {
    try {
      const parsed = new URL(source);
      return (parsed.protocol === 'http:' || parsed.protocol === 'https:') && !!parsed.hostname;
    } catch (_error) {
      return false;
    }
  }
  const match = source.match(/^https?:\/\/([^\s\/?#]+)(?:[\/?#][^\s]*)?$/i);
  if (!match) return false;
  let authority = String(match[1] || '');
  const atIndex = authority.lastIndexOf('@');
  if (atIndex !== -1) {
    if (atIndex === authority.length - 1) return false;
    authority = authority.slice(atIndex + 1);
  }
  let hostname = authority;
  let port = '';
  let bracketedIpv6 = false;
  if (authority.charAt(0) === '[') {
    bracketedIpv6 = true;
    const closing = authority.indexOf(']');
    if (closing <= 1) return false;
    hostname = authority.slice(1, closing);
    const suffix = authority.slice(closing + 1);
    if (suffix) {
      if (suffix.charAt(0) !== ':') return false;
      port = suffix.slice(1);
    }
    let ipv6ForValidation = hostname;
    const embeddedIpv4 = hostname.match(/^(.*:)(\d{1,3}(?:\.\d{1,3}){3})$/);
    if (embeddedIpv4) {
      const ipv4Parts = embeddedIpv4[2].split('.');
      if (ipv4Parts.some(function(part) {
        return !/^(?:0|[1-9]\d{0,2})$/.test(part) || Number(part) > 255;
      })) return false;
      ipv6ForValidation = embeddedIpv4[1] + '0:0';
    }
    if (!ipv6ForValidation.includes(':') || !/^[0-9a-f:]+$/i.test(ipv6ForValidation)) return false;
    const halves = ipv6ForValidation.split('::');
    if (halves.length > 2) return false;
    const groups = halves.reduce(function(result, half) {
      return result.concat(half ? half.split(':') : []);
    }, []);
    if (groups.some(function(group) { return !/^[0-9a-f]{1,4}$/i.test(group); })) return false;
    if (halves.length === 1 ? groups.length !== 8 : groups.length >= 8) return false;
  } else {
    const colon = authority.lastIndexOf(':');
    if (colon !== -1) {
      if (authority.indexOf(':') !== colon) return false;
      hostname = authority.slice(0, colon);
      port = authority.slice(colon + 1);
    }
  }
  if (!hostname) return false;
  if (port && (!/^\d+$/.test(port) || Number(port) > 65535)) return false;
  if (authority.endsWith(':') && !port) return false;
  if (/%(?![0-9a-f]{2})/i.test(hostname)) return false;
  let decodedHostname = hostname;
  if (!bracketedIpv6) {
    try {
      decodedHostname = decodeURIComponent(hostname);
    } catch (_error) {
      return false;
    }
    if (/[\u0000-\u0020\u007f-\u009f<>\\^|]/.test(decodedHostname)
        || /[#\/:?@\[\]]/.test(decodedHostname)) return false;
  }
  if (/^[0-9.]+$/.test(decodedHostname)) {
    const parts = decodedHostname.split('.');
    if (parts.length !== 4 || parts.some(function(part) {
      return !/^\d{1,3}$/.test(part) || Number(part) > 255;
    })) return false;
  }
  if (!bracketedIpv6) {
    const labels = decodedHostname.replace(/\.$/, '').split('.');
    if (labels.some(function(label) { return !label || /[\[\]@:\s]/.test(label); })) return false;
  }
  return true;
}

function normalizeNewPinPayload_(data, options) {
  const source = data || {};
  const config = options || {};
  const title = String(source.title == null ? '' : source.title).trim();
  if (!title || (config.strict && title.length > PIN_TITLE_MAX_LENGTH)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'title is invalid.', false);
  }
  const description = String(source.description == null ? '' : source.description);
  if (config.strict && description.length > 400) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'description is invalid.', false);
  }
  const color = config.strict ? source.color : (source.color || DEFAULT_COLOR);
  if (config.strict && (typeof color !== 'string'
      || !SAFE_COLOR_RE.test(color)
      || PinData.COLOR_OPTIONS.indexOf(color.toLowerCase()) === -1)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'color is invalid.', false);
  }
  const rawIcon = String(source.icon == null ? '' : source.icon).trim().toLowerCase();
  if (config.strict && PinData.ICON_OPTIONS.indexOf(rawIcon) === -1) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'icon is invalid.', false);
  }
  const normalizedColor = config.strict && config.normalizeColor === true
    ? color.toLowerCase() : color;
  const icon = config.strict ? rawIcon : PinData.normalizeIcon(source.icon);
  const hasStatus = Object.prototype.hasOwnProperty.call(source, 'status');
  let status;
  try {
    status = hasStatus
      ? PinData.normalizeStatus(String(source.status == null ? '' : source.status))
      : (config.defaultMissingStatus == null ? '' : String(config.defaultMissingStatus));
  } catch (error) {
    if (!config.strict) throw error;
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'status is invalid.', false);
  }
  const latMissing = source.lat == null;
  const lngMissing = source.lng == null;
  let lat = latMissing ? null : Number(source.lat);
  let lng = lngMissing ? null : Number(source.lng);
  if (config.strict) {
    if (latMissing !== lngMissing
        || (!latMissing && (typeof source.lat !== 'number' || typeof source.lng !== 'number'
          || !Number.isFinite(lat) || !Number.isFinite(lng)
          || lat < -90 || lat > 90 || lng < -180 || lng > 180))) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'coordinates are invalid.', false);
    }
  }
  let tags;
  try {
    if (config.strict && !Array.isArray(source.tags)) {
      throw new Error('tags must be an array');
    }
    tags = PinData.normalizeTags(source.tags || []);
  } catch (error) {
    if (!config.strict) throw error;
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'tags are invalid.', false);
  }
  let links;
  if (config.strict) {
    if (!Array.isArray(source.links)) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'links are invalid.', false);
    }
    const seenLinks = {};
    links = [];
    source.links.forEach(function(value) {
      if (typeof value !== 'string') {
        throw importItemError_('INVALID_IMPORT_PAYLOAD', 'links are invalid.', false);
      }
      const link = value.trim();
      if (!link) return;
      if (!isValidImportHttpUrl_(link)) {
        throw importItemError_('INVALID_IMPORT_PAYLOAD', 'links are invalid.', false);
      }
      if (!seenLinks[link]) {
        seenLinks[link] = true;
        links.push(link);
      }
    });
  } else {
    links = PinData.normalizeLinks(source.links || source.referenceUrls || []);
  }
  const rawEventAt = String(source.eventAt == null ? '' : source.eventAt).trim();
  const eventAt = PinData.normalizeEventAt(rawEventAt);
  if (config.strict && rawEventAt && !eventAt) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'eventAt is invalid.', false);
  }
  return {
    title: title,
    description: description,
    lat: lat,
    lng: lng,
    color: normalizedColor,
    icon: icon,
    status: status,
    tags: tags,
    links: links,
    eventAt: eventAt
  };
}

function buildMapInfoRow_(normalized, resultMeta) {
  const meta = resultMeta || {};
  return [
    meta.timestamp || '',
    normalized.title,
    normalized.description,
    normalized.lat == null ? '' : normalized.lat,
    normalized.lng == null ? '' : normalized.lng,
    normalized.color,
    meta.fileId || '',
    meta.imageUrl || '',
    meta.pinId || '',
    PinData.serializeLinks(normalized.links),
    normalized.status,
    PinData.serializeTags(normalized.tags),
    normalized.eventAt,
    meta.updatedAt || '',
    normalized.icon,
    ''
  ];
}

function spreadsheetLiteral_(value) {
  return encodeSpreadsheetLiteral_(value);
}

// Sheets consumes the leading apostrophe on input. Keep it out of API responses,
// stored-value comparisons and the existing formula escape format.
function pinTextCellInput_(value) {
  return typeof value === 'string' && /^\s*(?:['=\d]|[.,]\d|(?:true|false)\s*$)/i.test(value)
    ? "'" + value : value;
}

function pinRowInput_(row, formulas) {
  const input = row.slice();
  [1, 2, 11].forEach(function(index) {
    if (formulas && formulas[index] && formulas[index] === input[index]) return;
    input[index] = pinTextCellInput_(input[index]);
  });
  return input;
}

function mapInfoStorageRow_(row) {
  const storageRow = row.slice();
  storageRow[1] = spreadsheetLiteral_(storageRow[1]);
  storageRow[2] = spreadsheetLiteral_(storageRow[2]);
  storageRow[11] = spreadsheetLiteral_(storageRow[11]);
  return storageRow;
}

function appendMapInfoRow_(sheet, row) {
  const storageRow = mapInfoStorageRow_(row);
  sheet.appendRow(pinRowInput_(storageRow));
  return storageRow;
}

function mapInfoRowToPinResult_(row, folderUrl) {
  const pin = PinData.rowToPin(row || []);
  pin.folderUrl = String(folderUrl || '');
  return toClientPin_(pin);
}

function normalizeImportPhotoPayload_(data) {
  const source = data || {};
  const operationMode = source.operationMode == null || source.operationMode === ''
    ? 'create-pin' : String(source.operationMode);
  if (operationMode !== 'create-pin' && operationMode !== 'attach-existing-pin') {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'operationMode is invalid.', false);
  }
  const jobId = normalizeImportIdentifier_(source.jobId, 'jobId', IMPORT_ITEM_ID_MAX_LENGTH);
  const itemId = normalizeImportIdentifier_(source.itemId, 'itemId', IMPORT_ITEM_ID_MAX_LENGTH);
  const idempotencyKey = normalizeImportIdentifier_(
    source.idempotencyKey,
    'idempotencyKey',
    IMPORT_IDEMPOTENCY_KEY_MAX_LENGTH
  );
  if (idempotencyKey !== jobId + ':' + itemId) {
    throw importItemError_('INVALID_IDEMPOTENCY_KEY', 'idempotency key mismatch.', false);
  }
  const base64 = String(source.base64 || '');
  if (!/^data:image\/jpeg;base64,[A-Za-z0-9+/]+={0,2}$/.test(base64)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'base64 must be JPEG.', false);
  }
  let jpegBytes;
  try {
    jpegBytes = Utilities.base64Decode(base64.replace(/^data:image\/jpeg;base64,/, ''));
  } catch (_error) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'base64 must be JPEG.', false);
  }
  const signature = (jpegBytes || []).slice(0, 3).map(function(byte) {
    return (Number(byte) + 256) % 256;
  });
  if (signature.length !== 3 || signature[0] !== 0xff || signature[1] !== 0xd8 || signature[2] !== 0xff) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'base64 must be JPEG.', false);
  }
  const filename = String(source.filename == null ? '' : source.filename).trim();
  if (!filename || filename.length > 255 || /[\u0000-\u001f\u007f]/.test(filename)) {
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'filename is invalid.', false);
  }
  let pin;
  let targetPinId = '';
  let expectedUpdatedAt = '';
  if (operationMode === 'attach-existing-pin') {
    targetPinId = normalizeImportIdentifier_(
      source.targetPinId,
      'targetPinId',
      IMPORT_ITEM_ID_MAX_LENGTH
    );
    if (typeof source.expectedUpdatedAt !== 'string'
        || source.expectedUpdatedAt.length > 64
        || /[\u0000-\u001f\u007f]/.test(source.expectedUpdatedAt)) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'expectedUpdatedAt is invalid.', false);
    }
    expectedUpdatedAt = source.expectedUpdatedAt;
    pin = {
      title: '', description: '', eventAt: '', lat: null, lng: null,
      color: DEFAULT_COLOR, icon: 'default', links: [], status: '', tags: []
    };
  } else {
    pin = normalizeNewPinPayload_(source, { strict: true, defaultMissingStatus: '' });
  }
  let sourceDriveFileId = '';
  let hasSourceDriveFileId = false;
  try {
    hasSourceDriveFileId = Object.prototype.hasOwnProperty.call(source, 'sourceDriveFileId');
    if (!hasSourceDriveFileId && 'sourceDriveFileId' in Object(source)) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'sourceDriveFileId is invalid.', false);
    }
  } catch (error) {
    if (isImportItemError_(error)) throw error;
    throw importItemError_('INVALID_IMPORT_PAYLOAD', 'sourceDriveFileId is invalid.', false);
  }
  if (hasSourceDriveFileId) {
    if (typeof source.sourceDriveFileId !== 'string') {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'sourceDriveFileId is invalid.', false);
    }
    sourceDriveFileId = source.sourceDriveFileId.trim();
    if (sourceDriveFileId && !isValidDrivePhotoImportId_(sourceDriveFileId)) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'sourceDriveFileId is invalid.', false);
    }
  }
  return Object.assign({}, pin, {
    jobId: jobId,
    itemId: itemId,
    idempotencyKey: idempotencyKey,
    idempotencyKeyHash: sha256Hex_(idempotencyKey),
    base64: base64,
    jpegBytes: jpegBytes,
    filename: filename,
    targetFolderId: String(source.targetFolderId || '').trim(),
    sourceDriveFileId: sourceDriveFileId,
    operationMode: operationMode,
    targetPinId: targetPinId,
    expectedUpdatedAt: expectedUpdatedAt
  });
}

function hashImportPayload_(normalized) {
  if (normalized.operationMode === 'attach-existing-pin') {
    const attachPayload = {
      operationMode: normalized.operationMode,
      jobId: normalized.jobId,
      itemId: normalized.itemId,
      targetPinId: normalized.targetPinId,
      expectedUpdatedAt: normalized.expectedUpdatedAt,
      base64: normalized.base64,
      filename: normalized.filename,
      targetFolderId: normalized.targetFolderId
    };
    if (normalized.sourceDriveFileId) {
      attachPayload.sourceDriveFileId = normalized.sourceDriveFileId;
    }
    return sha256Hex_(JSON.stringify(attachPayload));
  }
  const hashPayload = {
    jobId: normalized.jobId,
    itemId: normalized.itemId,
    base64: normalized.base64,
    filename: normalized.filename,
    title: normalized.title,
    description: normalized.description,
    eventAt: normalized.eventAt,
    lat: normalized.lat,
    lng: normalized.lng,
    color: normalized.color,
    icon: normalized.icon,
    links: normalized.links.slice(),
    targetFolderId: normalized.targetFolderId,
    status: PinData.receiptStatus(normalized.status),
    tags: normalized.tags.slice()
  };
  if (normalized.sourceDriveFileId) {
    hashPayload.sourceDriveFileId = normalized.sourceDriveFileId;
  }
  return sha256Hex_(JSON.stringify(hashPayload));
}

function normalizeImportPinPayload_(data) {
  const source = data || {};
  const jobId = normalizeImportIdentifier_(source.jobId, 'jobId', IMPORT_ITEM_ID_MAX_LENGTH);
  const itemId = normalizeImportIdentifier_(source.itemId, 'itemId', IMPORT_ITEM_ID_MAX_LENGTH);
  const idempotencyKey = normalizeImportIdentifier_(
    source.idempotencyKey,
    'idempotencyKey',
    IMPORT_IDEMPOTENCY_KEY_MAX_LENGTH
  );
  if (idempotencyKey !== jobId + ':' + itemId) {
    throw importItemError_('INVALID_IDEMPOTENCY_KEY', 'idempotency key mismatch.', false);
  }
  const pin = normalizeNewPinPayload_(source, {
    strict: true,
    normalizeColor: true,
    defaultMissingStatus: ''
  });
  return Object.assign({}, pin, {
    jobId: jobId,
    itemId: itemId,
    idempotencyKey: idempotencyKey,
    idempotencyKeyHash: sha256Hex_(idempotencyKey)
  });
}

function hashImportPinPayload_(normalized) {
  return sha256Hex_(JSON.stringify({
    kind: 'pin',
    jobId: normalized.jobId,
    itemId: normalized.itemId,
    title: normalized.title,
    description: normalized.description,
    eventAt: normalized.eventAt,
    lat: normalized.lat,
    lng: normalized.lng,
    color: normalized.color,
    icon: normalized.icon,
    links: normalized.links.slice(),
    status: PinData.receiptStatus(normalized.status),
    tags: normalized.tags.slice()
  }));
}

function getImportNow_() {
  return new Date();
}

function formatMapTimestamp_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss');
}

function inspectImportReceiptSchemaForSave_(sheet, allowExtraColumns) {
  if (!sheet) return { state: 'missing', sheet: null };
  const width = sheet.getLastColumn();
  if (width < IMPORT_RECEIPT_COLUMN_COUNT || (!allowExtraColumns && width > IMPORT_RECEIPT_COLUMN_COUNT)) {
    return { state: 'corrupted', sheet: sheet };
  }
  const headers = sheet.getRange(1, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).getValues()[0];
  const current = IMPORT_RECEIPT_HEADERS.every(function(header, index) {
    return headers[index] === header;
  });
  return { state: current ? 'current' : 'corrupted', sheet: sheet };
}

// Normal operations cannot distinguish a new installation from lost history. Never create or repair it here.
function ensureImportReceiptSchemaForSave_(allowExtraColumns) {
  const inspection = inspectImportReceiptSchemaForSave_(
    openDataSpreadsheet_().getSheetByName(IMPORT_RECEIPTS_SHEET_NAME), allowExtraColumns
  );
  if (inspection.state === 'missing') {
    throw importItemError_('IMPORT_RECEIPT_SHEET_MISSING', 'receipt sheet is missing.', false);
  }
  if (inspection.state === 'corrupted') {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt headers are invalid.', false);
  }
  return inspection.sheet;
}

function inspectExistingImportReceiptForSave_(keyHash) {
  return findImportReceipt_(ensureImportReceiptSchemaForSave_(), keyHash);
}

function importReceiptFromRow_(row, rowNumber) {
  const source = row || [];
  const receipt = { rowNumber: rowNumber };
  IMPORT_RECEIPT_HEADERS.forEach(function(header, index) { receipt[header] = source[index] || ''; });
  if (!receipt.mediaKind) receipt.mediaKind = 'photo';
  return receipt;
}

function importReceiptToRow_(receipt) {
  return IMPORT_RECEIPT_HEADERS.map(function(header) {
    return receipt[header] == null ? '' : receipt[header];
  });
}

function findImportReceipt_(sheet, keyHash) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const matchingRows = [];
  keys.forEach(function(row, index) {
    if (String(row[0] || '') === keyHash) matchingRows.push(index + 2);
  });
  if (matchingRows.length > 1) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'duplicate receipts.', false);
  }
  if (matchingRows.length === 0) return null;
  const rowNumber = matchingRows[0];
  const row = sheet.getRange(rowNumber, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).getValues()[0];
  return importReceiptFromRow_(row, rowNumber);
}

function writeImportReceipt_(sheet, receipt) {
  const row = importReceiptToRow_(receipt);
  if (receipt.rowNumber) {
    sheet.getRange(receipt.rowNumber, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).setValues([row]);
  } else {
    sheet.appendRow(row);
    receipt.rowNumber = sheet.getLastRow();
  }
  return receipt;
}

function findMapInfoRowByPinId_(sheet, pinId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const ids = sheet.getRange(2, 9, lastRow - 1, 1).getValues();
  let foundRow = 0;
  ids.forEach(function(row, index) {
    if (String(row[0] || '') === pinId) {
      if (foundRow) throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'duplicate map pin ids.', false);
      foundRow = index + 2;
    }
  });
  return foundRow
    ? { rowNumber: foundRow, row: sheet.getRange(foundRow, 1, 1, MAP_INFO_COLUMN_COUNT).getValues()[0] }
    : null;
}

function importLeaseIsActive_(receipt, now) {
  if (!receipt.leaseOwner || !receipt.leaseUntil) return false;
  const until = new Date(receipt.leaseUntil);
  return Number.isFinite(until.getTime()) && until.getTime() > now.getTime();
}

function withImportReceiptLock_(callback) {
  if (pinOperation_?.locked) {
    pinOperation_.recheck();
    try { return callback(); } finally { SpreadsheetApp.flush(); }
  }
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    acquired = lock.tryLock(SPREADSHEET_MUTATION_LOCK_TIMEOUT_MS);
    if (!acquired) {
      throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'receipt lock is busy.', true);
    }
    pinOperation_?.recheck();
    let result;
    let callbackError = null;
    try {
      result = callback();
    } catch (error) {
      callbackError = error;
    }
    try {
      SpreadsheetApp.flush();
    } catch (flushError) {
      if (!callbackError) callbackError = flushError;
    }
    if (callbackError) throw callbackError;
    return result;
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function importTempFileName_(pinId) {
  return '__drop_pin_import_' + String(pinId) + '.jpg';
}

function importPhotoAttachTempFileName_(idempotencyKeyHash) {
  const digest = String(idempotencyKeyHash || '').toLowerCase();
  if (!/^[0-9a-f]{64}$/.test(digest)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo attach key is invalid.', false);
  }
  return '__drop_pin_attach_' + digest.slice(0, 32) + '.jpg';
}

function isImportPhotoAttachTempFileName_(value) {
  return /^__drop_pin_attach_[0-9a-f]{32}\.jpg$/.test(String(value || ''));
}

function assertImportReceiptStorage_(receipt, expected) {
  if (String(receipt.targetFolderId) !== expected.targetFolderId
      || String(receipt.tempFileName) !== expected.tempFileName
      || String(receipt.sourceDriveFileId || '') !== String(expected.sourceDriveFileId || '')) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt storage metadata changed.', false);
  }
}

function assertImportPinReceiptStorage_(receipt) {
  const storageColumns = [
    'targetFolderId', 'tempFileName', 'fileId', 'imageUrl', 'folderUrl', 'sourceDriveFileId'
  ];
  if (storageColumns.some(function(column) { return String(receipt[column] || '') !== ''; })) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo-less receipt contains storage metadata.', false);
  }
}

function assertImportPinMapRow_(mapResult) {
  if (mapResult && (String(mapResult.row[6] || '') || String(mapResult.row[7] || ''))) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo-less map row contains storage metadata.', false);
  }
}

function assertImportReceiptOwner_(receipt, expected) {
  if (!receipt || !receipt.pinId) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
  }
  if (String(receipt.payloadHash) !== expected.payloadHash) {
    throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
  }
  if (String(receipt.pinId) !== expected.pinId) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin changed.', false);
  }
  assertImportReceiptStorage_(receipt, expected);
  if (String(receipt.leaseOwner) !== expected.leaseOwner) {
    throw importItemError_('IMPORT_ITEM_LEASE_LOST', 'lease owner changed.', true);
  }
}

function recoverableDriveReceipt_(receipt) {
  return receipt.state === IMPORT_RECEIPT_STATES.FAILED || receipt.state === (receipt.fileId
    ? IMPORT_RECEIPT_STATES.FILE_SAVED : IMPORT_RECEIPT_STATES.RESERVED);
}

function assertDriveSourceAvailableForReceipt_(receiptSheet, mapSheet, normalized, now, inspectPending) {
  const sourceDriveFileId = String(normalized.sourceDriveFileId || '');
  if (!sourceDriveFileId) return null;
  const receiptLastRow = receiptSheet.getLastRow();
  const receiptRows = receiptLastRow < 2 ? [] : receiptSheet
    .getRange(2, 1, receiptLastRow - 1, IMPORT_RECEIPT_COLUMN_COUNT)
    .getValues();
  const mapLastRow = mapSheet.getLastRow();
  const livePinIds = new Set();
  if (mapLastRow >= 2) {
    mapSheet.getRange(2, 7, mapLastRow - 1, 3).getValues().forEach(function(row) {
      const pinId = String(row[2] || '');
      if (pinId) livePinIds.add(pinId);
    });
  }
  let recoverableReceipt = null;
  receiptRows.forEach(function(row, index) {
    const receipt = importReceiptFromRow_(row, index + 2);
    if (String(receipt.idempotencyKey || '') === normalized.idempotencyKeyHash
        || String(receipt.sourceDriveFileId || '') !== sourceDriveFileId) return;
    const state = String(receipt.state || '');
    if (state === IMPORT_RECEIPT_STATES.COMPLETED) {
      if (livePinIds.has(String(receipt.pinId || ''))) {
        throw importItemError_(
          'DRIVE_SOURCE_ALREADY_LINKED',
          'Drive source is already linked.',
          false
        );
      }
      return;
    }
    const activeLease = importLeaseIsActive_(receipt, now);
    if (activeLease) {
      throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'Drive source is in progress.', true);
    }
    if (recoverableDriveReceipt_(receipt)) {
      if (pinOperation_?.locked && !inspectPending) denyPinAccess_();
      if (recoverableReceipt) {
        throw importItemError_(
          'IMPORT_RECEIPT_CORRUPTED',
          'multiple stale Drive source owners exist.',
          false
        );
      }
      recoverableReceipt = receipt;
      return;
    }
    if (pinOperation_?.locked || receipt.fileId || state === IMPORT_RECEIPT_STATES.FILE_SAVED) {
      throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'Drive source ownership is unresolved.', true);
    }
  });
  return recoverableReceipt;
}

function claimImportReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner) {
  return withImportReceiptLock_(function() {
    const now = getImportNow_();
    let receipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    let recoverableReceipt = assertDriveSourceAvailableForReceipt_(
      receiptSheet,
      mapSheet,
      normalized,
      now
    );
    if (receipt && recoverableReceipt) {
      if (String(receipt.jobId) !== normalized.jobId
          || String(receipt.itemId) !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt ids mismatch.', false);
      }
      if (String(receipt.payloadHash) !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
      }
      if (!receipt.pinId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
      }
      assertImportReceiptStorage_(receipt, {
        targetFolderId: normalized.targetFolderId,
        tempFileName: importTempFileName_(receipt.pinId),
        sourceDriveFileId: normalized.sourceDriveFileId
      });
      const currentMap = findMapInfoRowByPinId_(mapSheet, String(receipt.pinId));
      if (!currentMap) {
        if (importLeaseIsActive_(receipt, now)) {
          throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'item is in progress.', true);
        }
        const currentState = String(receipt.state || '');
        const recoverableHasFile = !!String(recoverableReceipt.fileId || '');
        if (!recoverableHasFile && String(receipt.fileId || '')) {
          recoverableReceipt = null;
        } else if (!recoverableHasFile) {
          throw importItemError_(
            'IMPORT_RECEIPT_CORRUPTED',
            'multiple unjournaled Drive files may exist.',
            false
          );
        } else if (String(receipt.fileId || '')
            || (currentState !== IMPORT_RECEIPT_STATES.RESERVED
              && currentState !== IMPORT_RECEIPT_STATES.FAILED)) {
          throw importItemError_(
            'IMPORT_RECEIPT_CORRUPTED',
            'multiple Drive source owners cannot be reconciled.',
            false
          );
        } else {
          receiptSheet.getRange(
            receipt.rowNumber,
            1,
            1,
            IMPORT_RECEIPT_COLUMN_COUNT
          ).setValues([new Array(IMPORT_RECEIPT_COLUMN_COUNT).fill('')]);
          receipt = null;
        }
      }
    }
    if (!receipt && recoverableReceipt) {
      receipt = recoverableReceipt;
      const sourceDriveFileId = String(normalized.sourceDriveFileId || '');
      const recoveredFileId = String(receipt.fileId || '');
      if (!receipt.pinId
          || String(receipt.tempFileName || '') !== importTempFileName_(String(receipt.pinId))
          || String(receipt.sourceDriveFileId || '') !== sourceDriveFileId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'stale Drive receipt is invalid.', false);
      }
      const recoveredTargetFolderId = String(receipt.targetFolderId || '');
      if (recoveredFileId === sourceDriveFileId) {
        receipt.fileId = '';
        receipt.imageUrl = '';
        receipt.folderUrl = '';
        receipt.targetFolderId = normalized.targetFolderId;
      } else if (recoveredTargetFolderId) {
        normalized.targetFolderId = recoveredTargetFolderId;
      } else {
        receipt.targetFolderId = normalized.targetFolderId;
      }
      payloadHash = hashImportPayload_(normalized);
      receipt.idempotencyKey = normalized.idempotencyKeyHash;
      receipt.jobId = normalized.jobId;
      receipt.itemId = normalized.itemId;
      receipt.payloadHash = payloadHash;
      receipt.sourceDriveFileId = sourceDriveFileId;
    }
    if (receipt) {
      if (String(receipt.jobId) !== normalized.jobId || String(receipt.itemId) !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt ids mismatch.', false);
      }
      if (String(receipt.payloadHash) !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
      }
      if (!receipt.pinId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
      }
      assertImportReceiptStorage_(receipt, {
        targetFolderId: normalized.targetFolderId,
        tempFileName: importTempFileName_(receipt.pinId),
        sourceDriveFileId: normalized.sourceDriveFileId
      });
      const existingMap = findMapInfoRowByPinId_(mapSheet, String(receipt.pinId));
      // A pending creation may repair its own appended row, never adopt a
      // different photo or replay a completed creation whose row disappeared.
      if (pinOperation_?.locked && normalized.sourceDriveFileId
          && (existingMap ? (!receipt.fileId || existingMap.row[6] !== receipt.fileId)
            : receipt.state === IMPORT_RECEIPT_STATES.COMPLETED)) denyPinAccess_();
      if (existingMap) {
        const mapFileId = existingMap.row[6] || receipt.fileId || '';
        const mapImageUrl = existingMap.row[7] || receipt.imageUrl || '';
        const needsReceiptRepair = receipt.state !== IMPORT_RECEIPT_STATES.COMPLETED
          || String(receipt.leaseOwner || '') !== ''
          || String(receipt.leaseUntil || '') !== ''
          || String(receipt.lastErrorCode || '') !== ''
          || String(receipt.fileId || '') !== String(mapFileId)
          || String(receipt.imageUrl || '') !== String(mapImageUrl);
        if (needsReceiptRepair) {
          receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
          receipt.leaseOwner = '';
          receipt.leaseUntil = '';
          receipt.fileId = mapFileId;
          receipt.imageUrl = mapImageUrl;
          receipt.updatedAt = now.toISOString();
          receipt.lastErrorCode = '';
          writeImportReceipt_(receiptSheet, receipt);
        }
        return {
          completed: true,
          receipt: receipt,
          payloadHash: payloadHash,
          pin: mapInfoRowToPinResult_(existingMap.row, receipt.folderUrl)
        };
      }
      if (importLeaseIsActive_(receipt, now) && String(receipt.leaseOwner) !== leaseOwner) {
        throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'item is in progress.', true);
      }
    } else {
      const pinId = normalized.newPinId || Utilities.getUuid();
      receipt = {
        rowNumber: 0,
        idempotencyKey: normalized.idempotencyKeyHash,
        jobId: normalized.jobId,
        itemId: normalized.itemId,
        payloadHash: payloadHash,
        state: IMPORT_RECEIPT_STATES.RESERVED,
        leaseOwner: '',
        leaseUntil: '',
        pinId: pinId,
        targetFolderId: normalized.targetFolderId,
        tempFileName: importTempFileName_(pinId),
        fileId: '', imageUrl: '', folderUrl: '',
        createdAt: now.toISOString(), updatedAt: now.toISOString(), lastErrorCode: '',
        sourceDriveFileId: normalized.sourceDriveFileId,
        mediaKind: 'photo', operationMode: 'create-pin', targetPinId: '', cleanupFileId: ''
      };
    }
    receipt.state = receipt.fileId ? IMPORT_RECEIPT_STATES.FILE_SAVED : IMPORT_RECEIPT_STATES.RESERVED;
    receipt.leaseOwner = leaseOwner;
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.updatedAt = now.toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return { completed: false, receipt: receipt, payloadHash: payloadHash };
  });
}

function photoAttachTarget_(mapSheet, normalized, receipt) {
  const target = findMapInfoRowByPinId_(mapSheet, String(normalized.targetPinId || ''));
  if (!target) {
    throw importItemError_(
      'PIN_PHOTO_ATTACH_TARGET_NOT_FOUND',
      'photo attach target is missing.',
      false
    );
  }
  const fileId = String(target.row[6] || '');
  const imageUrl = String(target.row[7] || '');
  const receiptMatchesPhoto = !!receipt
    && !!String(receipt.fileId || '')
    && fileId === String(receipt.fileId || '')
    && imageUrl === String(receipt.imageUrl || '');
  if (fileId || imageUrl) {
    if (receiptMatchesPhoto) {
      return { target: target, attachedByReceipt: true };
    }
    throw importItemError_(
      'PIN_PHOTO_ATTACH_ALREADY_HAS_PHOTO',
      'photo attach target already has a photo.',
      false
    );
  }
  if (String(target.row[13] || '') !== String(normalized.expectedUpdatedAt || '')) {
    throw importItemError_(
      'PIN_PHOTO_ATTACH_CONFLICT',
      'photo attach target was updated.',
      false
    );
  }
  return { target: target, attachedByReceipt: false };
}

function claimImportPhotoAttachReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner) {
  return withImportReceiptLock_(function() {
    const now = getImportNow_();
    let receipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    const recoverableReceipt = assertDriveSourceAvailableForReceipt_(
      receiptSheet,
      mapSheet,
      normalized,
      now
    );
    if (!receipt && recoverableReceipt) {
      if (String(recoverableReceipt.pinId || '') !== normalized.targetPinId
          || !isImportPhotoAttachTempFileName_(recoverableReceipt.tempFileName)) {
        throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'Drive source belongs to another item.', true);
      }
      receipt = recoverableReceipt;
      receipt.idempotencyKey = normalized.idempotencyKeyHash;
      receipt.jobId = normalized.jobId;
      receipt.itemId = normalized.itemId;
      receipt.payloadHash = payloadHash;
      receipt.targetFolderId = normalized.targetFolderId;
      receipt.sourceDriveFileId = normalized.sourceDriveFileId;
    } else if (receipt && recoverableReceipt
        && recoverableReceipt.rowNumber !== receipt.rowNumber) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'multiple photo attach receipts exist.', false);
    }
    if (receipt) {
      if (String(receipt.jobId) !== normalized.jobId || String(receipt.itemId) !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt ids mismatch.', false);
      }
      if (String(receipt.payloadHash) !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
      }
      if (String(receipt.pinId || '') !== normalized.targetPinId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo attach target changed.', false);
      }
      assertImportReceiptStorage_(receipt, {
        targetFolderId: normalized.targetFolderId,
        tempFileName: String(receipt.tempFileName || ''),
        sourceDriveFileId: normalized.sourceDriveFileId
      });
      if (!isImportPhotoAttachTempFileName_(receipt.tempFileName)) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo attach temp file is invalid.', false);
      }
    }
    const targetState = photoAttachTarget_(mapSheet, normalized, receipt);
    normalized.title = decodeSpreadsheetLiteral_(targetState.target.row[1]);
    if (targetState.attachedByReceipt) {
      let updatedAt = String(targetState.target.row[13] || '');
      if (updatedAt === normalized.expectedUpdatedAt) {
        updatedAt = currentUpdatedAt_();
        try {
          mapSheet.getRange(targetState.target.rowNumber, 14, 1, 1).setValue(updatedAt);
          targetState.target.row[13] = updatedAt;
        } catch (error) {
          logDrivePhotoImportFailure_('pin-photo-attach-map', error);
          throw importItemError_(
            'PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED',
            'photo attach timestamp repair failed.',
            true
          );
        }
      }
      receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = now.toISOString();
      receipt.lastErrorCode = '';
      writeImportReceipt_(receiptSheet, receipt);
      return {
        completed: true,
        receipt: receipt,
        payloadHash: payloadHash,
        pin: mapInfoRowToPinResult_(targetState.target.row, receipt.folderUrl)
      };
    }
    if (receipt && receipt.state === IMPORT_RECEIPT_STATES.COMPLETED) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'completed attachment is missing.', false);
    }
    if (receipt && importLeaseIsActive_(receipt, now)
        && String(receipt.leaseOwner || '') !== leaseOwner) {
      throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'item is in progress.', true);
    }
    if (!receipt) {
      receipt = {
        rowNumber: 0,
        idempotencyKey: normalized.idempotencyKeyHash,
        jobId: normalized.jobId,
        itemId: normalized.itemId,
        payloadHash: payloadHash,
        state: IMPORT_RECEIPT_STATES.RESERVED,
        leaseOwner: '', leaseUntil: '',
        pinId: normalized.targetPinId,
        targetFolderId: normalized.targetFolderId,
        tempFileName: importPhotoAttachTempFileName_(normalized.idempotencyKeyHash),
        fileId: '', imageUrl: '', folderUrl: '',
        createdAt: now.toISOString(), updatedAt: now.toISOString(), lastErrorCode: '',
        sourceDriveFileId: normalized.sourceDriveFileId,
        mediaKind: 'photo', operationMode: normalized.operationMode,
        targetPinId: normalized.targetPinId, cleanupFileId: ''
      };
    }
    receipt.state = receipt.fileId ? IMPORT_RECEIPT_STATES.FILE_SAVED : IMPORT_RECEIPT_STATES.RESERVED;
    receipt.leaseOwner = leaseOwner;
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.updatedAt = now.toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return {
      completed: false,
      receipt: receipt,
      payloadHash: payloadHash,
      target: targetState.target
    };
  });
}

function assertPhotoAttachTargetReady_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportReceiptOwner_(receipt, expected);
    const targetState = photoAttachTarget_(mapSheet, normalized, null);
    normalized.title = decodeSpreadsheetLiteral_(targetState.target.row[1]);
    return targetState.target;
  });
}

function finalizeImportPhotoAttach_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportReceiptOwner_(receipt, expected);
    const targetState = photoAttachTarget_(mapSheet, normalized, receipt);
    const target = targetState.target;
    let updatedAt = String(target.row[13] || '');
    if (!targetState.attachedByReceipt) {
      updatedAt = currentUpdatedAt_();
      try {
        mapSheet.getRange(target.rowNumber, 7, 1, 2).setValues([[
          String(receipt.fileId || ''),
          String(receipt.imageUrl || '')
        ]]);
        target.row[6] = String(receipt.fileId || '');
        target.row[7] = String(receipt.imageUrl || '');
        mapSheet.getRange(target.rowNumber, 14, 1, 1).setValue(updatedAt);
        target.row[13] = updatedAt;
      } catch (error) {
        logDrivePhotoImportFailure_('pin-photo-attach-map', error);
        throw importItemError_(
          'PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED',
          'photo attach map update failed.',
          true
        );
      }
    } else if (updatedAt === normalized.expectedUpdatedAt) {
      updatedAt = currentUpdatedAt_();
      try {
        mapSheet.getRange(target.rowNumber, 14, 1, 1).setValue(updatedAt);
        target.row[13] = updatedAt;
      } catch (error) {
        logDrivePhotoImportFailure_('pin-photo-attach-map', error);
        throw importItemError_(
          'PIN_PHOTO_ATTACH_MAP_UPDATE_FAILED',
          'photo attach timestamp update failed.',
          true
        );
      }
    }
    receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return mapInfoRowToPinResult_(target.row, receipt.folderUrl);
  });
}

function importPhotoImageUrl_(fileId) {
  return 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1920';
}

function resolveImportDriveFile_(receipt, normalized) {
  let file = null;
  let folder = null;
  let created = false;
  if (receipt.fileId) {
    try {
      file = DriveApp.getFileById(String(receipt.fileId));
      const parents = file.getParents();
      let belongsToTarget = false;
      while (parents.hasNext()) {
        if (String(parents.next().getId()) === String(receipt.targetFolderId)) {
          belongsToTarget = true;
          break;
        }
      }
      if (!belongsToTarget) {
        throw importItemError_(
          'DRIVE_MANAGED_COPY_FINALIZE_FAILED',
          'saved managed file parent changed.',
          true
        );
      }
    } catch (error) {
      if (isImportItemError_(error)) throw error;
      logDrivePhotoImportFailure_('managed-copy-finalize', error);
      throw importItemError_(
        'DRIVE_MANAGED_COPY_FINALIZE_FAILED',
        'saved managed file is unavailable.',
        !isDriveProviderPermissionDenied_(error)
      );
    }
  } else {
    try {
      folder = DriveApp.getFolderById(String(receipt.targetFolderId));
      const iterator = folder.getFilesByName(String(receipt.tempFileName));
      const matches = [];
      while (iterator.hasNext() && matches.length < 2) matches.push(iterator.next());
      if (matches.length > 1) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'multiple temporary files.', false);
      }
      if (matches.length === 1) {
        file = matches[0];
      } else {
        const blob = Utilities.newBlob(
          normalized.jpegBytes,
          'image/jpeg',
          String(receipt.tempFileName)
        );
        pinOperation_?.recheck();
        file = folder.createFile(blob);
        created = true;
      }
    } catch (error) {
      if (isImportItemError_(error)) throw error;
      logDrivePhotoImportFailure_('managed-copy-create', error);
      throw importItemError_(
        'DRIVE_MANAGED_COPY_CREATE_FAILED',
        'managed file operation failed.',
        !isDriveProviderPermissionDenied_(error)
      );
    }
  }
  const fileId = String(file.getId());
  if (normalized.sourceDriveFileId && fileId === String(normalized.sourceDriveFileId)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'managed file matches Drive source.', false);
  }
  return {
    file: file,
    created: created,
    managed: true,
    fileId: fileId,
    imageUrl: importPhotoImageUrl_(fileId),
    folderUrl: getDriveFolderUrl_(receipt.targetFolderId),
    parentFolderId: String(receipt.targetFolderId)
  };
}

function driveSourceProviderError_(stage, error) {
  logDrivePhotoImportFailure_(stage, error);
  const permissionDenied = isDriveProviderPermissionDenied_(error);
  return importItemError_(
    permissionDenied ? 'DRIVE_SOURCE_NOT_EDITABLE' : 'DRIVE_SOURCE_CHECK_FAILED',
    permissionDenied ? 'Drive source access was denied.' : 'Drive source check failed.',
    !permissionDenied
  );
}

function getDriveSourceParentForImport_(file, rootFolderId) {
  try {
    const parents = file.getParents();
    const directParents = [];
    while (parents.hasNext()) {
      const parent = parents.next();
      const parentId = String(parent.getId());
      if (!isValidDrivePhotoImportId_(parentId) || parent.isTrashed()) {
        throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'Drive source parent is invalid.', false);
      }
      directParents.push({ folder: parent, folderId: parentId });
    }
    if (directParents.length === 1 && directParents[0].folderId === String(rootFolderId)) {
      return directParents[0];
    }
  } catch (error) {
    if (isImportItemError_(error)) throw error;
    throw driveSourceProviderError_('source-validation', error);
  }
  throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'Drive source parent is invalid.', false);
}

function validateDriveSourceForImport_(sourceDriveFileId) {
  let rootFolderId;
  let file;
  try {
    rootFolderId = getDrivePhotoImportRootId_();
    file = DriveApp.getFileById(String(sourceDriveFileId));
  } catch (error) {
    if (error && error.code === 'DRIVE_IMPORT_ROOT_MISSING') {
      throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'Drive import root is unavailable.', false);
    }
    throw driveSourceProviderError_('source-validation', error);
  }
  let id;
  let name;
  let mimeType;
  let sizeBytes;
  let parent;
  let trashed;
  try {
    id = String(file.getId());
    name = String(file.getName());
    mimeType = String(file.getMimeType());
    sizeBytes = Number(file.getSize());
    trashed = file.isTrashed();
    parent = getDriveSourceParentForImport_(file, rootFolderId);
  } catch (error) {
    if (isImportItemError_(error)) throw error;
    throw driveSourceProviderError_('source-validation', error);
  }
  const classification = classifyDrivePhotoImportFile_({
    name: name,
    type: mimeType,
    size: sizeBytes
  });
  if (trashed
      || mimeType === DRIVE_PHOTO_IMPORT_SHORTCUT_MIME
      || id !== String(sourceDriveFileId)
      || !isValidDrivePhotoImportFileName_(name)
      || !classification.supported
      || !Number.isSafeInteger(sizeBytes)
      || sizeBytes <= 0
      || sizeBytes > DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES) {
    throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'Drive source metadata is invalid.', false);
  }
  return {
    file: file,
    fileId: id,
    name: name,
    kind: classification.kind,
    parentFolder: parent.folder,
    parentFolderId: parent.folderId,
    rootFolderId: rootFolderId
  };
}

function validateUnownedDriveSourceForImport_(sourceDriveFileId) {
  try {
    const associations = getMediaDriveAssociations_();
    const sourceId = String(sourceDriveFileId || '');
    if (associations.managedPhotoIds.has(sourceId)
        || associations.completedSourceIds.has(sourceId)) {
      throw importItemError_(
        'DRIVE_SOURCE_ALREADY_LINKED',
        'Drive source is already managed or completed.',
        false
      );
    }
  } catch (error) {
    if (isImportItemError_(error)) throw error;
    throw driveSourceProviderError_('source-association', error);
  }
  return validateDriveSourceForImport_(sourceDriveFileId);
}

function driveItemDirectParentIds_(item) {
  const ids = [];
  const seen = Object.create(null);
  const parents = item.getParents();
  while (parents.hasNext()) {
    const id = String(parents.next().getId());
    if (!isValidDrivePhotoImportId_(id) || drivePhotoImportHasOwn_(seen, id)) continue;
    seen[id] = true;
    ids.push(id);
  }
  return ids;
}

function moveDriveSourceToOriginal_(source, originalFolder) {
  if (!source || !source.file || !originalFolder) {
    throw importItemError_('DRIVE_SOURCE_MOVE_FAILED', 'Drive source move input is invalid.', true);
  }
  const sourceFile = source.file;
  const sourceFileId = String(source.fileId || '');
  const originalFolderId = String(originalFolder.getId());
  let parentsBefore;
  try {
    parentsBefore = driveItemDirectParentIds_(sourceFile);
  } catch (error) {
    logDrivePhotoImportFailure_('source-move-check', error);
    throw importItemError_(
      'DRIVE_SOURCE_MOVE_VERIFY_FAILED',
      'Drive source parents could not be checked.',
      true
    );
  }
  if (parentsBefore.indexOf(originalFolderId) === -1) {
    try {
      pinOperation_?.recheck();
      sourceFile.moveTo(originalFolder);
    } catch (error) {
      logDrivePhotoImportFailure_('source-move', error);
      throw importItemError_(
        'DRIVE_SOURCE_MOVE_FAILED',
        'Drive source move failed.',
        true
      );
    }
  }
  try {
    if (sourceFile.isTrashed() || String(sourceFile.getId()) !== sourceFileId
        || driveItemDirectParentIds_(sourceFile).indexOf(originalFolderId) === -1) {
      throw new Error('Drive source parent did not change');
    }
  } catch (error) {
    logDrivePhotoImportFailure_('source-move-verify', error);
    throw importItemError_(
      'DRIVE_SOURCE_MOVE_VERIFY_FAILED',
      'Drive source move verification failed.',
      true
    );
  }
  return { moved: parentsBefore.indexOf(originalFolderId) === -1 };
}

function archiveCompletedDriveSourceIfPending_(sourceDriveFileId, mediaStructure) {
  const sourceId = String(sourceDriveFileId || '');
  const rootFolderId = String(mediaStructure && mediaStructure.root || '');
  const originalPhotosId = String(mediaStructure && mediaStructure.originalPhotos || '');
  if (!isValidDrivePhotoImportId_(sourceId)
      || !isValidDrivePhotoImportId_(rootFolderId)
      || !isValidDrivePhotoImportId_(originalPhotosId)) {
    throw importItemError_('IMPORT_DRIVE_SOURCE_INVALID', 'completed Drive source archive input is invalid.', false);
  }
  let file;
  let parentIds;
  try {
    file = DriveApp.getFileById(sourceId);
    if (!file || file.isTrashed() || String(file.getId()) !== sourceId) return { moved: false };
    parentIds = driveItemDirectParentIds_(file);
  } catch (error) {
    if (sanitizeProviderMessage_(importProviderErrorField_(error, 'message')) === 'resource_unavailable') {
      return { moved: false };
    }
    throw driveSourceProviderError_('source-archive-replay', error);
  }
  if (parentIds.length === 1 && parentIds[0] === originalPhotosId) return { moved: false };
  if (parentIds.length !== 1 || parentIds[0] !== rootFolderId) return { moved: false };
  const source = validateDriveSourceForImport_(sourceId);
  return moveDriveSourceToOriginal_(
    source,
    DriveApp.getFolderById(originalPhotosId)
  );
}

function finalizeImportDisplayFile_(driveResult, normalized) {
  if (!driveResult || !driveResult.managed) return driveResult;
  let sharingWasConfirmedDenied = false;
  try {
    let access = driveResult.file.getSharingAccess();
    let hasAnonymousViewAccess = (
      access === DriveApp.Access.ANYONE || access === DriveApp.Access.ANYONE_WITH_LINK
    ) && driveResult.file.getSharingPermission() === DriveApp.Permission.VIEW;
    if (!hasAnonymousViewAccess) {
      pinOperation_?.recheck();
      driveResult.file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      access = driveResult.file.getSharingAccess();
      hasAnonymousViewAccess = (
        access === DriveApp.Access.ANYONE || access === DriveApp.Access.ANYONE_WITH_LINK
      ) && driveResult.file.getSharingPermission() === DriveApp.Permission.VIEW;
    }
    if (!hasAnonymousViewAccess) {
      sharingWasConfirmedDenied = true;
      throw new Error('anonymous view sharing was not applied');
    }
  } catch (error) {
    logDrivePhotoImportFailure_('sharing', error);
    const sharingWasDenied = sharingWasConfirmedDenied || isDriveProviderPermissionDenied_(error);
    throw importItemError_(
      sharingWasDenied ? 'DRIVE_LINK_SHARING_DENIED' : 'DRIVE_LINK_SHARING_FAILED',
      sharingWasDenied
        ? 'managed JPEG sharing denied.' : 'managed JPEG sharing verification failed.',
      !sharingWasDenied
    );
  }

  return driveResult;
}

function renameManagedImportDisplayFile_(driveResult, normalized) {
  if (!driveResult || !driveResult.managed) return driveResult;
  try {
    const finalName = PinData.buildFileNameForSave(
      normalized.title,
      normalized.filename,
      getRenameFileWithTitle_()
    );
    pinOperation_?.recheck();
    driveResult.file.setName(finalName);
  } catch (error) {
    logDrivePhotoImportFailure_('managed-copy-finalize', error);
    throw importItemError_(
      'DRIVE_MANAGED_COPY_FINALIZE_FAILED',
      'managed JPEG finalize failed.',
      !isDriveProviderPermissionDenied_(error)
    );
  }
  return driveResult;
}

function compensateUnpersistedImportDriveFile_(receiptSheet, expected, driveResult) {
  if (!driveResult || !driveResult.created || !driveResult.file) return false;
  try {
    return withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.leaseOwner) !== expected.leaseOwner
          || String(receipt.state) !== IMPORT_RECEIPT_STATES.RESERVED
          || String(receipt.fileId || '')) return false;
      if (String(receipt.targetFolderId) !== expected.targetFolderId
          || String(receipt.tempFileName) !== expected.tempFileName) return false;

      const file = driveResult.file;
      if (String(file.getId()) !== String(driveResult.fileId)
          || String(file.getName()) !== expected.tempFileName
          || !driveResult.managed) return false;
      const parents = file.getParents();
      let belongsToTarget = false;
      while (parents.hasNext()) {
        if (String(parents.next().getId()) === String(driveResult.parentFolderId || expected.targetFolderId)) {
          belongsToTarget = true;
          break;
        }
      }
      if (!belongsToTarget) return false;
      pinOperation_?.recheck();
      file.setTrashed(true);
      return true;
    });
  } catch (error) {
    logDrivePhotoImportFailure_('managed-copy-compensation', error);
    return false;
  }
}

function compensatePersistedImportDriveFile_(receiptSheet, expected, driveResult, errorCode) {
  if (!driveResult || !driveResult.file || !driveResult.managed) return false;
  let owned = false;
  try {
    owned = withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.leaseOwner) !== expected.leaseOwner
          || String(receipt.state) !== IMPORT_RECEIPT_STATES.FILE_SAVED
          || String(receipt.fileId || '') !== String(driveResult.fileId)) return false;
      return true;
    });
  } catch (_error) {
    return false;
  }
  if (!owned) return false;
  try {
    pinOperation_?.recheck();
    driveResult.file.setTrashed(true);
  } catch (error) {
    logDrivePhotoImportFailure_('managed-copy-compensation', error);
    return false;
  }
  try {
    return withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.leaseOwner) !== expected.leaseOwner
          || String(receipt.state) !== IMPORT_RECEIPT_STATES.FILE_SAVED
          || String(receipt.fileId || '') !== String(driveResult.fileId)) return false;
      receipt.state = IMPORT_RECEIPT_STATES.FAILED;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.fileId = '';
      receipt.imageUrl = '';
      receipt.folderUrl = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_ITEM_SAVE_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
      return true;
    });
  } catch (error) {
    logDrivePhotoImportFailure_('managed-copy-compensation-journal', error);
    return false;
  }
}

function persistImportDriveResult_(receiptSheet, expected, driveResult) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportReceiptOwner_(receipt, expected);
    const now = getImportNow_();
    receipt.state = IMPORT_RECEIPT_STATES.FILE_SAVED;
    receipt.fileId = driveResult.fileId;
    receipt.imageUrl = driveResult.imageUrl;
    receipt.folderUrl = driveResult.folderUrl;
    receipt.updatedAt = now.toISOString();
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return receipt;
  });
}

function finalizeImportItem_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportReceiptOwner_(receipt, expected);
    let existingMap = findMapInfoRowByPinId_(mapSheet, expected.pinId);
    if (!existingMap) {
      const row = buildMapInfoRow_(normalized, {
        timestamp: formatMapTimestamp_(getImportNow_()),
        pinId: expected.pinId,
        fileId: receipt.fileId,
        imageUrl: receipt.imageUrl,
        updatedAt: ''
      });
      try {
        appendMapInfoRow_(mapSheet, row);
      } catch (error) {
        logDrivePhotoImportFailure_('map-row', error);
        throw importItemError_('IMPORT_MAP_ROW_FAILED', 'map row append failed.', true);
      }
      existingMap = { rowNumber: mapSheet.getLastRow(), row: row };
    }
    receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return mapInfoRowToPinResult_(existingMap.row, receipt.folderUrl);
  });
}

function markImportReceiptFailed_(receiptSheet, expected, errorCode) {
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.leaseOwner) !== expected.leaseOwner) return;
      receipt.state = IMPORT_RECEIPT_STATES.FAILED;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_ITEM_SAVE_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    // The original safe error remains the response when failure journaling is unavailable.
  }
}

function isImportSourceMoveFailureCode_(errorCode) {
  return errorCode === 'DRIVE_SOURCE_MOVE_FAILED'
    || errorCode === 'DRIVE_SOURCE_MOVE_VERIFY_FAILED'
    || errorCode === 'PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED';
}

function markCompletedImportSourceMoveFailed_(receiptSheet, expected, errorCode) {
  if (!isImportSourceMoveFailureCode_(errorCode)) return;
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash) !== expected.payloadHash
          || String(receipt.pinId) !== expected.pinId
          || String(receipt.state) !== IMPORT_RECEIPT_STATES.COMPLETED
          || String(receipt.sourceDriveFileId || '') !== expected.sourceDriveFileId) return;
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode);
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    // The completed pin remains authoritative if cleanup journaling is unavailable.
  }
}

function claimImportPinReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner) {
  return withImportReceiptLock_(function() {
    const now = getImportNow_();
    let receipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    const wasCompleted = !!receipt && receipt.state === IMPORT_RECEIPT_STATES.COMPLETED;
    if (receipt) {
      if (String(receipt.jobId) !== normalized.jobId || String(receipt.itemId) !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt ids mismatch.', false);
      }
      if (String(receipt.payloadHash) !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
      }
      if (!receipt.pinId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
      }
      const validStates = [
        IMPORT_RECEIPT_STATES.RESERVED,
        IMPORT_RECEIPT_STATES.FAILED,
        IMPORT_RECEIPT_STATES.COMPLETED
      ];
      if (validStates.indexOf(String(receipt.state)) === -1) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo-less receipt state is invalid.', false);
      }
      assertImportPinReceiptStorage_(receipt);
      const existingMap = findMapInfoRowByPinId_(mapSheet, String(receipt.pinId));
      if (existingMap) {
        assertImportPinMapRow_(existingMap);
        const needsReceiptRepair = !wasCompleted
          || String(receipt.leaseOwner || '') !== ''
          || String(receipt.leaseUntil || '') !== ''
          || String(receipt.lastErrorCode || '') !== '';
        if (needsReceiptRepair) {
          receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
          receipt.leaseOwner = '';
          receipt.leaseUntil = '';
          receipt.updatedAt = now.toISOString();
          receipt.lastErrorCode = '';
          writeImportReceipt_(receiptSheet, receipt);
        }
        return {
          completed: true,
          deduplicated: true,
          receipt: receipt,
          pin: mapInfoRowToPinResult_(existingMap.row, '')
        };
      }
      if (importLeaseIsActive_(receipt, now) && String(receipt.leaseOwner) !== leaseOwner) {
        throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'item is in progress.', true);
      }
    } else {
      receipt = {
        rowNumber: 0,
        idempotencyKey: normalized.idempotencyKeyHash,
        jobId: normalized.jobId,
        itemId: normalized.itemId,
        payloadHash: payloadHash,
        state: IMPORT_RECEIPT_STATES.RESERVED,
        leaseOwner: '',
        leaseUntil: '',
        pinId: normalized.newPinId || Utilities.getUuid(),
        targetFolderId: '', tempFileName: '', fileId: '', imageUrl: '', folderUrl: '',
        createdAt: now.toISOString(), updatedAt: now.toISOString(), lastErrorCode: '',
        sourceDriveFileId: '',
        mediaKind: 'photo', operationMode: 'create-pin', targetPinId: '', cleanupFileId: ''
      };
    }
    receipt.state = IMPORT_RECEIPT_STATES.RESERVED;
    receipt.leaseOwner = leaseOwner;
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.updatedAt = now.toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return { completed: false, deduplicated: wasCompleted, receipt: receipt };
  });
}

function assertImportPinReceiptOwner_(receipt, expected) {
  if (!receipt || !receipt.pinId) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin is missing.', false);
  }
  if (String(receipt.payloadHash) !== expected.payloadHash) {
    throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'payload conflict.', false);
  }
  if (String(receipt.pinId) !== expected.pinId) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt pin changed.', false);
  }
  assertImportPinReceiptStorage_(receipt);
  if (String(receipt.leaseOwner) !== expected.leaseOwner) {
    throw importItemError_('IMPORT_ITEM_LEASE_LOST', 'lease owner changed.', true);
  }
}

function finalizeImportPinItem_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertImportPinReceiptOwner_(receipt, expected);
    let existingMap = findMapInfoRowByPinId_(mapSheet, expected.pinId);
    assertImportPinMapRow_(existingMap);
    if (!existingMap) {
      const row = buildMapInfoRow_(normalized, {
        timestamp: formatMapTimestamp_(getImportNow_()),
        pinId: expected.pinId,
        fileId: '', imageUrl: '', updatedAt: ''
      });
      try {
        appendMapInfoRow_(mapSheet, row);
      } catch (_error) {
        throw importItemError_('IMPORT_MAP_ROW_FAILED', 'map row append failed.', true);
      }
      existingMap = { rowNumber: mapSheet.getLastRow(), row: row };
    }
    receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return mapInfoRowToPinResult_(existingMap.row, '');
  });
}

function saveImportPinItem(data) {
  const context = requireActionContext_('map.manage', data);
  return withPinOperation_(context, data, 'map.manage', saveImportPinItemRequest_);
}

function saveImportPinItemRequest_(data, context) {
  let normalized;
  let receiptSheet;
  let expected = null;
  try {
    normalized = normalizeImportPinPayload_(data);
    const payloadHash = hashImportPinPayload_(normalized);
    // As with CSV and GeoJSON imports, preserve extensions after the 21 standard columns.
    receiptSheet = ensureImportReceiptSchemaForSave_(true);
    const mapSheet = openMapInfoSheet_();
    const leaseOwner = Utilities.getUuid();
    if (context.mode !== 'legacy') {
      prepareMemberImport_(context, normalized, findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash), mapSheet);
    }
    const claim = claimImportPinReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner);
    if (claim.completed) {
      return { ok: true, deduplicated: true, pin: claim.pin };
    }
    expected = {
      idempotencyKeyHash: normalized.idempotencyKeyHash,
      payloadHash: payloadHash,
      pinId: String(claim.receipt.pinId),
      leaseOwner: leaseOwner
    };
    const pin = finalizeImportPinItem_(receiptSheet, mapSheet, expected, normalized);
    return { ok: true, deduplicated: claim.deduplicated === true, pin: pin };
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    const code = isImportItemError_(error) ? String(error.code) : 'IMPORT_ITEM_SAVE_FAILED';
    if (receiptSheet && expected && code !== 'IMPORT_ITEM_LEASE_LOST') {
      markImportReceiptFailed_(receiptSheet, expected, code);
    }
    return importItemFailureFromError_(error);
  }
}

function saveImportPhotoItem(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', saveImportPhotoItemRequest_);
}

function saveImportPhotoItemRequest_(data, context) {
  checkMediaRequest_(context, data, false);
  let normalized;
  let receiptSheet;
  let expected = null;
  let unpersistedDriveResult = null;
  let persistedDriveResult = null;
  let sourceMoveCompleted = false;
  let pinLinked = false;
  let finalized = false;
  try {
    normalized = normalizeImportPhotoPayload_(data);
    const preflightReceipt = inspectExistingImportReceiptForSave_(
      normalized.idempotencyKeyHash
    );
    let preflightDriveSource = null;
    if (normalized.sourceDriveFileId
        && (!preflightReceipt || !String(preflightReceipt.fileId || ''))) {
      preflightDriveSource = validateUnownedDriveSourceForImport_(
        normalized.sourceDriveFileId
      );
    }
    receiptSheet = ensureImportReceiptSchemaForSave_();
    let existingReceipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    let mediaStructure;
    try {
      mediaStructure = ensureMediaDriveStructure_();
    } catch (error) {
      const structureCode = error && typeof error.code === 'string'
        ? String(error.code) : 'DRIVE_MEDIA_STRUCTURE_FAILED';
      const knownStructureCodes = {
        DRIVE_MEDIA_STRUCTURE_AMBIGUOUS: true,
        DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT: true,
        DRIVE_MEDIA_STRUCTURE_PARENT_INVALID: true,
        DRIVE_MEDIA_STRUCTURE_FAILED: true
      };
      throw importItemError_(
        knownStructureCodes[structureCode] ? structureCode : 'DRIVE_MEDIA_STRUCTURE_FAILED',
        'media Drive structure is unavailable.',
        structureCode !== 'DRIVE_MEDIA_STRUCTURE_AMBIGUOUS'
          && structureCode !== 'DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT'
      );
    }
    const managedPhotosFolderId = String(mediaStructure.photos || '');
    normalized.targetFolderId = managedPhotosFolderId;
    if (context.mode !== 'legacy' && existingReceipt && existingReceipt.targetFolderId !== managedPhotosFolderId) denyPinAccess_();
    if (existingReceipt && String(existingReceipt.targetFolderId || '')) {
      const receiptTargetFolderId = String(existingReceipt.targetFolderId);
      if (receiptTargetFolderId !== managedPhotosFolderId) {
        const managedTargetPayloadHash = hashImportPayload_(normalized);
        normalized.targetFolderId = receiptTargetFolderId;
        if (String(existingReceipt.payloadHash || '') === managedTargetPayloadHash) {
          normalized.targetFolderId = managedPhotosFolderId;
        }
      }
    }
    if (!normalized.targetFolderId) {
      throw importItemError_('INVALID_IMPORT_PAYLOAD', 'target folder is missing.', false);
    }
    const mapSheet = openMapInfoSheet_();
    let driveSource = preflightDriveSource;
    if (normalized.sourceDriveFileId && !driveSource
        && (!existingReceipt || !String(existingReceipt.fileId || ''))) {
      driveSource = validateUnownedDriveSourceForImport_(normalized.sourceDriveFileId);
    }
    let resumedHash;
    if (context.mode !== 'legacy' && normalized.sourceDriveFileId) {
      const pending = assertDriveSourceAvailableForReceipt_(receiptSheet, mapSheet, normalized, getImportNow_(), true);
      if (pending && existingReceipt) denyPinAccess_();
      if (pending || (existingReceipt && existingReceipt.state !== IMPORT_RECEIPT_STATES.COMPLETED)) {
        existingReceipt = pending || existingReceipt;
        resumedHash = resumeMemberDrivePhoto_(context, normalized, existingReceipt, receiptSheet, mapSheet);
      }
    }
    let payloadHash = memberMediaHash_(context, normalized, resumedHash || hashImportPayload_(normalized), existingReceipt);
    const leaseOwner = Utilities.getUuid();
    prepareMemberImport_(context, normalized, existingReceipt, mapSheet, managedPhotosFolderId);
    const claim = normalized.operationMode === 'attach-existing-pin'
      ? claimImportPhotoAttachReceipt_(
        receiptSheet, mapSheet, normalized, payloadHash, leaseOwner
      )
      : claimImportReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner);
    payloadHash = String(claim.payloadHash || payloadHash);
    if (claim.completed) {
      if (normalized.sourceDriveFileId) {
        const archiveResult = archiveCompletedDriveSourceIfPending_(
          normalized.sourceDriveFileId,
          mediaStructure
        );
        sourceMoveCompleted = archiveResult.moved === true;
      }
      return { ok: true, deduplicated: true, pin: claim.pin };
    }
    if (normalized.sourceDriveFileId && !driveSource
        && !String(claim.receipt.fileId || '')) {
      driveSource = validateUnownedDriveSourceForImport_(normalized.sourceDriveFileId);
    }
    expected = {
      idempotencyKeyHash: normalized.idempotencyKeyHash,
      payloadHash: payloadHash,
      pinId: String(claim.receipt.pinId),
      leaseOwner: leaseOwner,
      targetFolderId: normalized.targetFolderId,
      tempFileName: String(claim.receipt.tempFileName || ''),
      sourceDriveFileId: normalized.sourceDriveFileId
    };
    const driveResult = resolveImportDriveFile_(claim.receipt, normalized);
    unpersistedDriveResult = driveResult;
    finalizeImportDisplayFile_(driveResult, normalized);
    const receipt = persistImportDriveResult_(receiptSheet, expected, driveResult);
    unpersistedDriveResult = null;
    persistedDriveResult = driveResult;
    renameManagedImportDisplayFile_(driveResult, normalized);
    expected.pinId = String(receipt.pinId);
    if (normalized.operationMode === 'attach-existing-pin') {
      assertPhotoAttachTargetReady_(receiptSheet, mapSheet, expected, normalized);
    }
    let pin;
    pin = normalized.operationMode === 'attach-existing-pin'
      ? finalizeImportPhotoAttach_(receiptSheet, mapSheet, expected, normalized)
      : finalizeImportItem_(receiptSheet, mapSheet, expected, normalized);
    pinLinked = true;
    if (normalized.sourceDriveFileId) {
      if (driveSource) {
        moveDriveSourceToOriginal_(
          driveSource,
          DriveApp.getFolderById(String(mediaStructure.originalPhotos))
        );
        sourceMoveCompleted = true;
      } else {
        const archiveResult = archiveCompletedDriveSourceIfPending_(
          normalized.sourceDriveFileId,
          mediaStructure
        );
        sourceMoveCompleted = archiveResult.moved === true;
      }
    }
    finalized = true;
    return { ok: true, deduplicated: false, pin: pin };
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    let mappedError = error;
    let code = isImportItemError_(mappedError)
      ? String(mappedError.code) : 'IMPORT_ITEM_SAVE_FAILED';
    if (normalized && normalized.operationMode === 'attach-existing-pin') {
      if (code === 'DRIVE_MANAGED_COPY_CREATE_FAILED') {
        mappedError = importItemError_(
          'PIN_PHOTO_ATTACH_FILE_CREATE_FAILED',
          'photo attach managed file creation failed.',
          !!(error && error.retryable)
        );
      } else if (code === 'DRIVE_SOURCE_MOVE_FAILED'
          || code === 'DRIVE_SOURCE_MOVE_VERIFY_FAILED') {
        mappedError = importItemError_(
          'PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED',
          'photo attach source move failed.',
          true
        );
      }
      code = isImportItemError_(mappedError)
        ? String(mappedError.code) : 'IMPORT_ITEM_SAVE_FAILED';
    }
    if (receiptSheet && expected && pinLinked && isImportSourceMoveFailureCode_(code)) {
      markCompletedImportSourceMoveFailed_(receiptSheet, expected, code);
    }
    if (receiptSheet && expected && unpersistedDriveResult) {
      compensateUnpersistedImportDriveFile_(receiptSheet, expected, unpersistedDriveResult);
    }
    const preMoveCompensationCodes = {
      DRIVE_SOURCE_MOVE_FAILED: true,
      DRIVE_SOURCE_MOVE_VERIFY_FAILED: true,
      PIN_PHOTO_ATTACH_TARGET_NOT_FOUND: true,
      PIN_PHOTO_ATTACH_ALREADY_HAS_PHOTO: true,
      PIN_PHOTO_ATTACH_CONFLICT: true,
      PIN_PHOTO_ATTACH_SOURCE_MOVE_FAILED: true
    };
    if (receiptSheet && expected && persistedDriveResult && !sourceMoveCompleted && !pinLinked
        && preMoveCompensationCodes[code]) {
      compensatePersistedImportDriveFile_(
        receiptSheet,
        expected,
        persistedDriveResult,
        code
      );
    }
    if (receiptSheet && expected && !finalized && code !== 'IMPORT_ITEM_LEASE_LOST') {
      markImportReceiptFailed_(receiptSheet, expected, code);
    }
    return importItemFailureFromError_(mappedError);
  }
}

function normalizeImportAudioPayload_(data) {
  const source = data || {};
  if (!source || typeof source !== 'object' || Array.isArray(source)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audio payload is invalid.', false);
  }
  const jobId = normalizeImportIdentifier_(source.jobId, 'jobId', IMPORT_ITEM_ID_MAX_LENGTH);
  const itemId = normalizeImportIdentifier_(source.itemId, 'itemId', IMPORT_ITEM_ID_MAX_LENGTH);
  const idempotencyKey = normalizeImportIdentifier_(
    source.idempotencyKey,
    'idempotencyKey',
    IMPORT_IDEMPOTENCY_KEY_MAX_LENGTH
  );
  if (idempotencyKey !== jobId + ':' + itemId) {
    throw importItemError_('INVALID_IDEMPOTENCY_KEY', 'idempotency key mismatch.', false);
  }
  const operationMode = String(source.operationMode || '');
  if (['create-pin', 'attach-existing-pin', 'replace-existing-audio'].indexOf(operationMode) === -1) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'operationMode is invalid.', false);
  }
  const sourceKind = String(source.sourceKind || '');
  if (sourceKind !== 'local' && sourceKind !== 'drive') {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'sourceKind is invalid.', false);
  }
  if (source.audioMimeType !== 'audio/mpeg') {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audioMimeType is invalid.', false);
  }
  const audioBase64 = String(source.audioBase64 || '');
  if (!audioBase64 || audioBase64.length % 4 !== 0
      || !/^[A-Za-z0-9+/]*={0,2}$/.test(audioBase64)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audioBase64 is invalid.', false);
  }
  let audioBytes;
  try {
    audioBytes = Utilities.base64Decode(audioBase64);
    if (Utilities.base64Encode(audioBytes) !== audioBase64) throw new Error('non-canonical base64');
  } catch (_error) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audioBase64 is invalid.', false);
  }
  const byteLength = audioBytes && Number.isSafeInteger(audioBytes.length) ? audioBytes.length : -1;
  const first = byteLength > 0 ? ((Number(audioBytes[0]) + 256) % 256) : -1;
  const second = byteLength > 1 ? ((Number(audioBytes[1]) + 256) % 256) : -1;
  const third = byteLength > 2 ? ((Number(audioBytes[2]) + 256) % 256) : -1;
  const hasId3 = first === 0x49 && second === 0x44 && third === 0x33;
  const hasMpegFrameSync = first === 0xff && (second & 0xe0) === 0xe0;
  if (byteLength < IMPORT_AUDIO_MIN_BYTES || byteLength > IMPORT_AUDIO_MAX_BYTES
      || (!hasId3 && !hasMpegFrameSync)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'MP3 bytes are invalid.', false);
  }
  const sourceFileName = String(source.sourceFileName == null ? '' : source.sourceFileName).trim();
  if (!sourceFileName || sourceFileName.length > 255
      || /[\u0000-\u001f\u007f]/.test(sourceFileName)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'sourceFileName is invalid.', false);
  }
  const sourceDriveFileId = String(source.sourceDriveFileId || '').trim();
  if ((sourceKind === 'local' && sourceDriveFileId)
      || (sourceKind === 'drive' && !isValidDrivePhotoImportId_(sourceDriveFileId))) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'sourceDriveFileId is invalid.', false);
  }

  let targetPinId = '';
  let expectedUpdatedAt = '';
  let pin;
  if (operationMode === 'create-pin') {
    if (!source.pin || typeof source.pin !== 'object' || Array.isArray(source.pin)) {
      throw importItemError_('INVALID_AUDIO_PAYLOAD', 'pin is invalid.', false);
    }
    const pinSource = Object.assign({}, source.pin);
    if (pinSource.lat === '') pinSource.lat = null;
    if (pinSource.lng === '') pinSource.lng = null;
    pinSource.eventAt = pinSource.eventTime == null ? '' : pinSource.eventTime;
    try {
      pin = normalizeNewPinPayload_(pinSource, {
        strict: true,
        normalizeColor: true,
        defaultMissingStatus: ''
      });
    } catch (_error) {
      throw importItemError_('INVALID_AUDIO_PAYLOAD', 'pin is invalid.', false);
    }
  } else {
    targetPinId = normalizeImportIdentifier_(
      source.targetPinId,
      'targetPinId',
      IMPORT_ITEM_ID_MAX_LENGTH
    );
    if (typeof source.expectedUpdatedAt !== 'string'
        || source.expectedUpdatedAt.length > 64
        || /[\u0000-\u001f\u007f]/.test(source.expectedUpdatedAt)) {
      throw importItemError_('INVALID_AUDIO_PAYLOAD', 'expectedUpdatedAt is invalid.', false);
    }
    expectedUpdatedAt = source.expectedUpdatedAt;
    pin = {
      title: '', description: '', lat: null, lng: null, color: DEFAULT_COLOR,
      icon: 'default', status: '', tags: [], links: [], eventAt: ''
    };
  }
  return Object.assign({}, pin, {
    jobId: jobId,
    itemId: itemId,
    idempotencyKey: idempotencyKey,
    idempotencyKeyHash: sha256Hex_(idempotencyKey),
    operationMode: operationMode,
    targetPinId: targetPinId,
    expectedUpdatedAt: expectedUpdatedAt,
    sourceKind: sourceKind,
    sourceDriveFileId: sourceDriveFileId,
    sourceFileName: sourceFileName,
    audioMimeType: 'audio/mpeg',
    audioBase64: audioBase64,
    audioBytes: audioBytes
  });
}

function hashImportAudioPayload_(normalized) {
  const hashPayload = {
    mediaKind: 'audio',
    jobId: normalized.jobId,
    itemId: normalized.itemId,
    operationMode: normalized.operationMode,
    targetPinId: normalized.targetPinId,
    expectedUpdatedAt: normalized.expectedUpdatedAt,
    sourceKind: normalized.sourceKind,
    sourceDriveFileId: normalized.sourceDriveFileId,
    sourceFileName: normalized.sourceFileName,
    audioMimeType: normalized.audioMimeType,
    audioBase64: normalized.audioBase64
  };
  if (normalized.operationMode === 'create-pin') {
    hashPayload.pin = {
      title: normalized.title,
      description: normalized.description,
      lat: normalized.lat,
      lng: normalized.lng,
      color: normalized.color,
      icon: normalized.icon,
      status: PinData.receiptStatus(normalized.status),
      tags: normalized.tags.slice(),
      links: normalized.links.slice(),
      eventAt: normalized.eventAt
    };
  }
  return sha256Hex_(JSON.stringify(hashPayload));
}

function preflightImportAudioTarget_(mapSheet, normalized, preflightReceipt, payloadHash) {
  if (preflightReceipt) {
    if (String(preflightReceipt.payloadHash || '') !== payloadHash) {
      throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'audio payload conflict.', false);
    }
    if (String(preflightReceipt.mediaKind || '') !== 'audio') {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'receipt media kind changed.', false);
    }
  }
  if (normalized.operationMode === 'create-pin') return;
  audioReceiptMapTarget_(mapSheet, normalized, preflightReceipt || null);
}

function importAudioTempFileName_(idempotencyKeyHash) {
  const digest = String(idempotencyKeyHash || '').toLowerCase();
  if (!/^[0-9a-f]{64}$/.test(digest)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt key is invalid.', false);
  }
  return '__drop_pin_audio_' + digest.slice(0, 32) + '.mp3';
}

function audioReceiptMapTarget_(mapSheet, normalized, receipt) {
  const pinId = normalized.operationMode === 'create-pin'
    ? String(receipt && receipt.pinId || '') : normalized.targetPinId;
  const target = pinId ? findMapInfoRowByPinId_(mapSheet, pinId) : null;
  const receiptFileId = String(receipt && receipt.fileId || '');
  if (target && receiptFileId && String(target.row[15] || '') === receiptFileId) {
    return { target: target, linked: true, cleanupFileId: String(receipt.cleanupFileId || '') };
  }
  if (normalized.operationMode === 'create-pin') {
    if (target) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio create pin already exists.', false);
    }
    return { target: null, linked: false, cleanupFileId: '' };
  }
  if (!target) {
    throw importItemError_('PIN_AUDIO_TARGET_NOT_FOUND', 'audio target is missing.', false);
  }
  const currentAudioId = String(target.row[15] || '');
  if (String(target.row[13] || '') !== normalized.expectedUpdatedAt) {
    throw importItemError_('PIN_AUDIO_CONFLICT', 'audio target was updated.', false);
  }
  if (normalized.operationMode === 'attach-existing-pin' && currentAudioId) {
    throw importItemError_('PIN_AUDIO_ALREADY_ATTACHED', 'audio target already has audio.', false);
  }
  if (normalized.operationMode === 'replace-existing-audio' && !currentAudioId) {
    throw importItemError_('PIN_AUDIO_MISSING', 'audio target has no audio.', false);
  }
  return {
    target: target,
    linked: false,
    cleanupFileId: normalized.operationMode === 'replace-existing-audio' ? currentAudioId : ''
  };
}

function assertAudioReceiptMetadata_(receipt, normalized, targetFolderId) {
  if (!receipt
      || String(receipt.mediaKind || '') !== 'audio'
      || String(receipt.operationMode || '') !== normalized.operationMode
      || String(receipt.targetPinId || '') !== normalized.targetPinId
      || String(receipt.targetFolderId || '') !== String(targetFolderId || '')
      || String(receipt.tempFileName || '') !== importAudioTempFileName_(normalized.idempotencyKeyHash)
      || String(receipt.sourceDriveFileId || '') !== normalized.sourceDriveFileId
      || String(receipt.imageUrl || '') !== '') {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt metadata changed.', false);
  }
}

function assertAudioSourceReceiptAvailable_(receiptSheet, normalized) {
  if (!normalized.sourceDriveFileId || receiptSheet.getLastRow() < 2) return;
  const rows = receiptSheet.getRange(
    2, 1, receiptSheet.getLastRow() - 1, IMPORT_RECEIPT_COLUMN_COUNT
  ).getValues();
  rows.forEach(function(row, index) {
    const receipt = importReceiptFromRow_(row, index + 2);
    if (String(receipt.idempotencyKey || '') === normalized.idempotencyKeyHash
        || String(receipt.sourceDriveFileId || '') !== normalized.sourceDriveFileId) return;
    if (String(receipt.state || '') !== IMPORT_RECEIPT_STATES.FAILED) {
      throw importItemError_('DRIVE_SOURCE_ALREADY_LINKED', 'audio source is already owned.', false);
    }
  });
}

function claimImportAudioReceipt_(receiptSheet, mapSheet, normalized, payloadHash, leaseOwner, targetFolderId) {
  return withImportReceiptLock_(function() {
    const now = getImportNow_();
    assertAudioSourceReceiptAvailable_(receiptSheet, normalized);
    let receipt = findImportReceipt_(receiptSheet, normalized.idempotencyKeyHash);
    if (receipt) {
      if (String(receipt.jobId || '') !== normalized.jobId
          || String(receipt.itemId || '') !== normalized.itemId) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt ids changed.', false);
      }
      if (String(receipt.payloadHash || '') !== payloadHash) {
        throw importItemError_('IDEMPOTENCY_PAYLOAD_CONFLICT', 'audio payload conflict.', false);
      }
      if (!String(receipt.pinId || '')) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt pin is missing.', false);
      }
      assertAudioReceiptMetadata_(receipt, normalized, targetFolderId);
      if (importLeaseIsActive_(receipt, now) && String(receipt.leaseOwner || '') !== leaseOwner) {
        throw importItemError_('IMPORT_ITEM_IN_PROGRESS', 'audio item is in progress.', true);
      }
    } else {
      const targetState = audioReceiptMapTarget_(mapSheet, normalized, null);
      receipt = {
        rowNumber: 0,
        idempotencyKey: normalized.idempotencyKeyHash,
        jobId: normalized.jobId,
        itemId: normalized.itemId,
        payloadHash: payloadHash,
        state: IMPORT_RECEIPT_STATES.RESERVED,
        leaseOwner: '', leaseUntil: '',
        pinId: normalized.operationMode === 'create-pin' ? (normalized.newPinId || Utilities.getUuid()) : normalized.targetPinId,
        targetFolderId: String(targetFolderId || ''),
        tempFileName: importAudioTempFileName_(normalized.idempotencyKeyHash),
        fileId: '', imageUrl: '', folderUrl: '',
        createdAt: now.toISOString(), updatedAt: now.toISOString(), lastErrorCode: '',
        sourceDriveFileId: normalized.sourceDriveFileId,
        mediaKind: 'audio', operationMode: normalized.operationMode,
        targetPinId: normalized.targetPinId,
        cleanupFileId: targetState.cleanupFileId
      };
    }
    const targetState = audioReceiptMapTarget_(mapSheet, normalized, receipt);
    const currentState = String(receipt.state || '');
    if (targetState.linked) {
      if (normalized.operationMode !== 'create-pin'
          && String(targetState.target.row[13] || '') === normalized.expectedUpdatedAt) {
        const repairedUpdatedAt = currentUpdatedAt_();
        try {
          mapSheet.getRange(targetState.target.rowNumber, 14, 1, 1).setValue(repairedUpdatedAt);
          targetState.target.row[13] = repairedUpdatedAt;
        } catch (_error) {
          throw importItemError_(
            'IMPORT_AUDIO_MAP_UPDATE_FAILED',
            'audio timestamp repair failed.',
            true
          );
        }
      }
      if (currentState === IMPORT_RECEIPT_STATES.COMPLETED) {
        return {
          completed: true,
          cleanup: false,
          receipt: receipt,
          pin: mapInfoRowToPinResult_(targetState.target.row, ''),
          deduplicated: true
        };
      }
      if ([
        IMPORT_RECEIPT_STATES.FILE_SAVED,
        IMPORT_RECEIPT_STATES.LINKED,
        IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
        IMPORT_RECEIPT_STATES.FAILED
      ].indexOf(currentState) === -1) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio linked receipt state is invalid.', false);
      }
      receipt.state = IMPORT_RECEIPT_STATES.LINKED;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = now.toISOString();
      receipt.lastErrorCode = '';
      writeImportReceipt_(receiptSheet, receipt);
      return {
        completed: false,
        cleanup: true,
        receipt: receipt,
        pin: mapInfoRowToPinResult_(targetState.target.row, ''),
        deduplicated: true
      };
    }
    if (currentState === IMPORT_RECEIPT_STATES.COMPLETED
        || currentState === IMPORT_RECEIPT_STATES.LINKED
        || currentState === IMPORT_RECEIPT_STATES.CLEANUP_PENDING) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio receipt linkage is missing.', false);
    }
    if (String(receipt.cleanupFileId || '') !== targetState.cleanupFileId) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup owner changed.', false);
    }
    receipt.state = receipt.fileId ? IMPORT_RECEIPT_STATES.FILE_SAVED : IMPORT_RECEIPT_STATES.RESERVED;
    receipt.leaseOwner = leaseOwner;
    receipt.leaseUntil = new Date(now.getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.updatedAt = now.toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return {
      completed: false,
      cleanup: false,
      receipt: receipt,
      target: targetState.target,
      deduplicated: false
    };
  });
}

function assertAudioReceiptOwner_(receipt, expected) {
  if (!receipt
      || String(receipt.payloadHash || '') !== expected.payloadHash
      || String(receipt.pinId || '') !== expected.pinId
      || String(receipt.leaseOwner || '') !== expected.leaseOwner
      || String(receipt.mediaKind || '') !== 'audio') {
    throw importItemError_('IMPORT_ITEM_LEASE_LOST', 'audio receipt ownership changed.', true);
  }
}

function persistImportAudioFile_(receiptSheet, expected, driveResult) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertAudioReceiptOwner_(receipt, expected);
    receipt.state = IMPORT_RECEIPT_STATES.FILE_SAVED;
    receipt.fileId = String(driveResult.fileId || '');
    receipt.imageUrl = '';
    receipt.folderUrl = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.leaseUntil = new Date(getImportNow_().getTime() + IMPORT_ITEM_LEASE_MS).toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return receipt;
  });
}

function finalizeImportAudioLink_(receiptSheet, mapSheet, expected, normalized) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    assertAudioReceiptOwner_(receipt, expected);
    const targetState = audioReceiptMapTarget_(mapSheet, normalized, receipt);
    let mapResult = targetState.target;
    if (!targetState.linked) {
      if (normalized.operationMode === 'create-pin') {
        const row = buildMapInfoRow_(normalized, {
          timestamp: formatMapTimestamp_(getImportNow_()),
          pinId: expected.pinId,
          fileId: '', imageUrl: '', updatedAt: ''
        });
        row[15] = String(receipt.fileId || '');
        try {
          appendMapInfoRow_(mapSheet, row);
        } catch (_error) {
          throw importItemError_('IMPORT_AUDIO_MAP_UPDATE_FAILED', 'audio pin append failed.', true);
        }
        mapResult = { rowNumber: mapSheet.getLastRow(), row: row };
      } else {
        const target = targetState.target;
        const updatedAt = currentUpdatedAt_();
        try {
          mapSheet.getRange(target.rowNumber, 16, 1, 1).setValue(String(receipt.fileId || ''));
          target.row[15] = String(receipt.fileId || '');
          mapSheet.getRange(target.rowNumber, 14, 1, 1).setValue(updatedAt);
          target.row[13] = updatedAt;
        } catch (_error) {
          throw importItemError_('IMPORT_AUDIO_MAP_UPDATE_FAILED', 'audio map update failed.', true);
        }
        mapResult = target;
      }
    }
    receipt.state = IMPORT_RECEIPT_STATES.LINKED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return { pin: mapInfoRowToPinResult_(mapResult.row, ''), receipt: receipt };
  });
}

function completeImportAudioReceipt_(receiptSheet, expected) {
  return withImportReceiptLock_(function() {
    const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
    if (!receipt
        || String(receipt.payloadHash || '') !== expected.payloadHash
        || String(receipt.pinId || '') !== expected.pinId
        || String(receipt.mediaKind || '') !== 'audio') {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio completion owner changed.', false);
    }
    receipt.state = IMPORT_RECEIPT_STATES.COMPLETED;
    receipt.leaseOwner = '';
    receipt.leaseUntil = '';
    receipt.updatedAt = getImportNow_().toISOString();
    receipt.lastErrorCode = '';
    writeImportReceipt_(receiptSheet, receipt);
    return receipt;
  });
}

function markImportAudioCleanupPending_(receiptSheet, expected, errorCode) {
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash || '') !== expected.payloadHash
          || String(receipt.pinId || '') !== expected.pinId
          || String(receipt.mediaKind || '') !== 'audio') return;
      receipt.state = IMPORT_RECEIPT_STATES.CLEANUP_PENDING;
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_AUDIO_CLEANUP_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    // The linked map row remains authoritative if cleanup journaling is unavailable.
  }
}

function runImportAudioCleanup_(receipt, structure) {
  if (String(receipt.sourceDriveFileId || '')) {
    archiveAudioDriveSourceIfPending_(String(receipt.sourceDriveFileId), structure);
  }
  if (String(receipt.cleanupFileId || '')) {
    trashManagedAudioFileIfOwned_(String(receipt.cleanupFileId), structure);
  }
}

function audioReceiptFileIsReferenced_(mapSheet, fileId) {
  const targetId = String(fileId || '');
  if (!targetId || mapSheet.getLastRow() < 2) return false;
  return mapSheet.getRange(2, 16, mapSheet.getLastRow() - 1, 1).getValues().some(function(row) {
    return String(row[0] || '') === targetId;
  });
}

function compensateUnlinkedImportAudioFile_(receiptSheet, mapSheet, expected, driveResult, structure, errorCode) {
  if (!driveResult || !driveResult.created || !driveResult.fileId) return false;
  let owned = false;
  try {
    owned = withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash || '') !== expected.payloadHash
          || String(receipt.pinId || '') !== expected.pinId
          || String(receipt.fileId || '') !== String(driveResult.fileId)
          || String(receipt.mediaKind || '') !== 'audio'
          || audioReceiptFileIsReferenced_(mapSheet, driveResult.fileId)) return false;
      return true;
    });
  } catch (_error) {
    return false;
  }
  if (!owned) return false;
  try {
    trashManagedAudioFileIfOwned_(String(driveResult.fileId), structure);
  } catch (_error) {
    return false;
  }
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt || String(receipt.fileId || '') !== String(driveResult.fileId)
          || audioReceiptFileIsReferenced_(mapSheet, driveResult.fileId)) return;
      receipt.state = IMPORT_RECEIPT_STATES.FAILED;
      receipt.fileId = '';
      receipt.imageUrl = '';
      receipt.folderUrl = '';
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_AUDIO_MAP_UPDATE_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    return false;
  }
  return true;
}

function markImportAudioFailedIfUnlinked_(receiptSheet, mapSheet, expected, errorCode) {
  try {
    withImportReceiptLock_(function() {
      const receipt = findImportReceipt_(receiptSheet, expected.idempotencyKeyHash);
      if (!receipt
          || String(receipt.payloadHash || '') !== expected.payloadHash
          || String(receipt.pinId || '') !== expected.pinId
          || String(receipt.mediaKind || '') !== 'audio') return;
      if (receipt.fileId && audioReceiptFileIsReferenced_(mapSheet, receipt.fileId)) {
        receipt.state = IMPORT_RECEIPT_STATES.CLEANUP_PENDING;
      } else {
        receipt.state = IMPORT_RECEIPT_STATES.FAILED;
      }
      receipt.leaseOwner = '';
      receipt.leaseUntil = '';
      receipt.updatedAt = getImportNow_().toISOString();
      receipt.lastErrorCode = String(errorCode || 'IMPORT_ITEM_SAVE_FAILED');
      writeImportReceipt_(receiptSheet, receipt);
    });
  } catch (_error) {
    // Preserve the original safe failure if receipt journaling is unavailable.
  }
}

function saveImportAudioItem(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', saveImportAudioItemRequest_);
}

function saveImportAudioItemRequest_(data, context) {
  checkMediaRequest_(context, data, false);
  let normalized;
  let receiptSheet;
  let mapSheet;
  let expected = null;
  let driveResult = null;
  let structure = null;
  let currentPin = null;
  try {
    normalized = normalizeImportAudioPayload_(data);
    const preflightReceipt = inspectExistingImportReceiptForSave_(normalized.idempotencyKeyHash);
    const payloadHash = memberMediaHash_(context, normalized, hashImportAudioPayload_(normalized), preflightReceipt);
    mapSheet = openMapInfoSheet_();
    preflightImportAudioTarget_(mapSheet, normalized, preflightReceipt, payloadHash);
    if (context.actor.role === 'editor' && normalized.operationMode === 'replace-existing-audio') {
      const target = audioReceiptMapTarget_(mapSheet, normalized, preflightReceipt);
      checkPreviousAudio_(normalized.targetPinId, target.cleanupFileId);
    }
    structure = audioStorageStructureForImport_();
    if (normalized.sourceKind === 'drive'
        && (!preflightReceipt || !String(preflightReceipt.fileId || ''))) {
      validateAudioDriveSourceForImport_(normalized.sourceDriveFileId, structure);
    }
    receiptSheet = ensureImportReceiptSchemaForSave_();
    const leaseOwner = Utilities.getUuid();
    prepareMemberImport_(context, normalized, preflightReceipt, mapSheet, structure.audio);
    const claim = claimImportAudioReceipt_(
      receiptSheet,
      mapSheet,
      normalized,
      payloadHash,
      leaseOwner,
      String(structure.audio || '')
    );
    currentPin = claim.target ? mapInfoRowToPinResult_(claim.target.row, '') : claim.pin;
    expected = {
      idempotencyKeyHash: normalized.idempotencyKeyHash,
      payloadHash: payloadHash,
      pinId: String(claim.receipt.pinId || ''),
      leaseOwner: leaseOwner
    };
    if (claim.completed) {
      return {
        ok: true,
        deduplicated: true,
        cleanupRequired: false,
        pin: claim.pin
      };
    }
    let linkedPin = claim.pin || null;
    let cleanupReceipt = claim.receipt;
    if (!claim.cleanup) {
      driveResult = resolveManagedAudioFile_(claim.receipt, normalized, structure);
      persistImportAudioFile_(receiptSheet, expected, driveResult);
      const linked = finalizeImportAudioLink_(receiptSheet, mapSheet, expected, normalized);
      linkedPin = linked.pin;
      cleanupReceipt = linked.receipt;
    }
    try {
      runImportAudioCleanup_(cleanupReceipt, structure);
      completeImportAudioReceipt_(receiptSheet, expected);
      return {
        ok: true,
        deduplicated: claim.deduplicated === true,
        cleanupRequired: false,
        pin: linkedPin
      };
    } catch (cleanupError) {
      if (cleanupError.message === 'EDIT_ACCESS_DENIED') throw cleanupError;
      const cleanupCode = isImportItemError_(cleanupError)
        ? String(cleanupError.code) : 'IMPORT_AUDIO_CLEANUP_FAILED';
      markImportAudioCleanupPending_(receiptSheet, expected, cleanupCode);
      return {
        ok: true,
        deduplicated: claim.deduplicated === true,
        cleanupRequired: true,
        pin: linkedPin
      };
    }
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    const code = isImportItemError_(error) ? String(error.code) : 'IMPORT_ITEM_SAVE_FAILED';
    if (receiptSheet && mapSheet && expected && driveResult && structure) {
      compensateUnlinkedImportAudioFile_(
        receiptSheet, mapSheet, expected, driveResult, structure, code
      );
    }
    if (receiptSheet && mapSheet && expected && code !== 'IMPORT_ITEM_LEASE_LOST') {
      markImportAudioFailedIfUnlinked_(receiptSheet, mapSheet, expected, code);
    }
    const failure = importItemFailureFromError_(error);
    if (normalized && normalized.operationMode === 'replace-existing-audio' && currentPin) {
      failure.pin = currentPin;
    }
    return failure;
  }
}

function normalizePinAudioMutationPayload_(data) {
  const source = data || {};
  if (!source || typeof source !== 'object' || Array.isArray(source)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'audio mutation payload is invalid.', false);
  }
  const pinId = normalizeImportIdentifier_(source.pinId, 'pinId', IMPORT_ITEM_ID_MAX_LENGTH);
  if (typeof source.expectedUpdatedAt !== 'string'
      || source.expectedUpdatedAt.length > 64
      || /[\u0000-\u001f\u007f]/.test(source.expectedUpdatedAt)) {
    throw importItemError_('INVALID_AUDIO_PAYLOAD', 'expectedUpdatedAt is invalid.', false);
  }
  return { pinId: pinId, expectedUpdatedAt: source.expectedUpdatedAt };
}

function audioCleanupOwnerDigest_(domain, value) {
  return sha256Hex_(
    '\u0000audio-cleanup-owner:' + String(domain || '') + ':' + String(value || '')
  );
}

function audioCleanupFileDigest_(fileId) {
  return audioCleanupOwnerDigest_('file', String(fileId || ''));
}

function audioCleanupJournalIdentity_(operationMode, pinId, ownerValue) {
  const payload = {
    kind: 'audio-cleanup',
    operationMode: String(operationMode || ''),
    pinId: String(pinId || ''),
    ownerValue: String(ownerValue || '')
  };
  const payloadHash = sha256Hex_(JSON.stringify(payload));
  return {
    operationMode: payload.operationMode,
    pinId: payload.pinId,
    ownerValue: payload.ownerValue,
    receiptJobId: 'audio-cleanup',
    receiptItemId: payload.ownerValue,
    payloadHash: payloadHash,
    // External import identifiers reject NUL, so a client cannot generate this hash preimage.
    idempotencyKeyHash: sha256Hex_('\u0000audio-cleanup-key:' + JSON.stringify(payload))
  };
}

function newPinDeleteAudioCleanupIdentity_(pinId, cleanupFileId) {
  const identity = audioCleanupJournalIdentity_(
    'delete-pin-audio',
    pinId,
    audioCleanupOwnerDigest_('delete-attempt', Utilities.getUuid())
  );
  identity.receiptJobId = 'audio-cleanup-delete:' + audioCleanupFileDigest_(cleanupFileId);
  return identity;
}

function pinDeleteAudioCleanupIdentityFromReceipt_(receipt) {
  const pinId = String(receipt && receipt.targetPinId || '');
  const cleanupFileId = String(receipt && receipt.cleanupFileId || '');
  const ownerValue = String(receipt && receipt.itemId || '');
  if (!pinId || !cleanupFileId || !/^[0-9a-f]{64}$/.test(ownerValue)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup generation is invalid.', false);
  }
  const identity = audioCleanupJournalIdentity_('delete-pin-audio', pinId, ownerValue);
  identity.receiptJobId = 'audio-cleanup-delete:' + audioCleanupFileDigest_(cleanupFileId);
  return identity;
}

function assertAudioCleanupJournal_(receipt, identity) {
  if (!receipt
      || receipt.idempotencyKey !== identity.idempotencyKeyHash
      || (identity.operationMode === 'delete-pin-audio'
        && (identity.receiptJobId !== 'audio-cleanup-delete:' + audioCleanupFileDigest_(receipt.cleanupFileId)
          || ![IMPORT_RECEIPT_STATES.RESERVED, IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
            IMPORT_RECEIPT_STATES.COMPLETED].includes(receipt.state)))
      || String(receipt.payloadHash || '') !== identity.payloadHash
      || String(receipt.mediaKind || '') !== 'audio'
      || String(receipt.operationMode || '') !== identity.operationMode
      || String(receipt.pinId || '') !== identity.pinId
      || String(receipt.targetPinId || '') !== identity.pinId
      || String(receipt.jobId || '') !== identity.receiptJobId
      || String(receipt.itemId || '') !== identity.receiptItemId
      || String(receipt.fileId || '') !== ''
      || String(receipt.imageUrl || '') !== ''
      || String(receipt.sourceDriveFileId || '') !== '') {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup journal changed.', false);
  }
  return receipt;
}

function findAudioCleanupJournal_(receiptSheet, identity) {
  const receipt = findImportReceipt_(receiptSheet, identity.idempotencyKeyHash);
  return receipt ? assertAudioCleanupJournal_(receipt, identity) : null;
}

function claimAudioCleanupJournal_(receiptSheet, identity, cleanupFileId) {
  let receipt = findAudioCleanupJournal_(receiptSheet, identity);
  const normalizedCleanupFileId = String(cleanupFileId || '');
  if (receipt) {
    if (normalizedCleanupFileId
        && String(receipt.cleanupFileId || '') !== normalizedCleanupFileId) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup target changed.', false);
    }
    return receipt;
  }
  if (!normalizedCleanupFileId) {
    throw importItemError_('PIN_AUDIO_MISSING', 'audio cleanup target is missing.', false);
  }
  const now = getImportNow_().toISOString();
  receipt = {
    rowNumber: 0,
    idempotencyKey: identity.idempotencyKeyHash,
    jobId: identity.receiptJobId,
    itemId: identity.receiptItemId,
    payloadHash: identity.payloadHash,
    state: IMPORT_RECEIPT_STATES.RESERVED,
    leaseOwner: '', leaseUntil: '',
    pinId: identity.pinId,
    targetFolderId: '', tempFileName: '', fileId: '', imageUrl: '', folderUrl: '',
    createdAt: now, updatedAt: now, lastErrorCode: '', sourceDriveFileId: '',
    mediaKind: 'audio', operationMode: identity.operationMode,
    targetPinId: identity.pinId, cleanupFileId: normalizedCleanupFileId
  };
  writeImportReceipt_(receiptSheet, receipt);
  return receipt;
}

function markAudioCleanupJournalState_(receiptSheet, identity, state, errorCode) {
  const receipt = findAudioCleanupJournal_(receiptSheet, identity);
  if (!receipt) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'audio cleanup journal is missing.', false);
  }
  receipt.state = state;
  if (identity.operationMode === 'delete-pin-audio') {
    // Deletion records have no lease. Leave unrelated cells and formulas untouched on resume.
    receiptSheet.getRange(receipt.rowNumber, 5).setValue(state);
    return receipt;
  }
  receipt.leaseOwner = '';
  receipt.leaseUntil = '';
  receipt.updatedAt = getImportNow_().toISOString();
  receipt.lastErrorCode = String(errorCode || '');
  writeImportReceipt_(receiptSheet, receipt);
  return receipt;
}

function commitRemovePinAudio_(receiptSheet, mapSheet, normalized, identity) {
  return withImportReceiptLock_(function() {
    const target = findMapInfoRowByPinId_(mapSheet, normalized.pinId);
    if (!target) {
      throw importItemError_('PIN_AUDIO_TARGET_NOT_FOUND', 'audio target is missing.', false);
    }
    const currentAudioId = String(target.row[15] || '');
    let journal = findAudioCleanupJournal_(receiptSheet, identity);
    if (journal && currentAudioId
        && currentAudioId !== String(journal.cleanupFileId || '')) {
      if (String(journal.state || '') !== IMPORT_RECEIPT_STATES.COMPLETED) {
        journal = markAudioCleanupJournalState_(
          receiptSheet,
          identity,
          IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
          ''
        );
      }
      return { journal: journal, pin: mapInfoRowToPinResult_(target.row, '') };
    }
    if (currentAudioId) {
      if (String(target.row[13] || '') !== normalized.expectedUpdatedAt) {
        throw importItemError_('PIN_AUDIO_CONFLICT', 'audio target was updated.', false);
      }
      journal = claimAudioCleanupJournal_(receiptSheet, identity, currentAudioId);
      mapSheet.getRange(target.rowNumber, 16, 1, 1).setValue('');
      target.row[15] = '';
    } else if (!journal) {
      throw importItemError_('PIN_AUDIO_MISSING', 'audio target has no audio.', false);
    }
    if (String(target.row[13] || '') === normalized.expectedUpdatedAt) {
      const updatedAt = currentUpdatedAt_();
      mapSheet.getRange(target.rowNumber, 14, 1, 1).setValue(updatedAt);
      target.row[13] = updatedAt;
    }
    if (String(journal.state || '') !== IMPORT_RECEIPT_STATES.COMPLETED) {
      journal = markAudioCleanupJournalState_(
        receiptSheet,
        identity,
        IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
        ''
      );
    }
    return { journal: journal, pin: mapInfoRowToPinResult_(target.row, '') };
  });
}

function drainAudioCleanupJournal_(receiptSheet, identity, structure) {
  let receipt = findAudioCleanupJournal_(receiptSheet, identity);
  if (!receipt || String(receipt.state || '') === IMPORT_RECEIPT_STATES.COMPLETED) {
    return { cleanupRequired: false, receipt: receipt };
  }
  try {
    const fileId = String(receipt.cleanupFileId || '');
    if (identity.operationMode === 'delete-pin-audio') {
      const protection = inspectDriveImportSourceProtection_([{ fileId: fileId }]);
      if (protection.protectAll) return { cleanupRequired: true, receipt: receipt };
      if (!protection.fileIds[fileId] && !pinDeleteFileStillReferenced_(receipt)) {
        const removed = trashManagedAudioFileIfOwned_(fileId, structure);
        if (pinOperation_?.locked && !removed) return { cleanupRequired: true, receipt: receipt };
      }
    } else {
      trashManagedAudioFileIfOwned_(fileId, structure);
    }
  } catch (_error) {
    try {
      withImportReceiptLock_(function() {
        markAudioCleanupJournalState_(
          receiptSheet,
          identity,
          IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
          'IMPORT_AUDIO_CLEANUP_FAILED'
        );
      });
    } catch (_journalError) {
      // The existing cleanup journal remains authoritative for replay.
    }
    return { cleanupRequired: true, receipt: receipt };
  }
  receipt = withImportReceiptLock_(function() {
    return markAudioCleanupJournalState_(
      receiptSheet,
      identity,
      IMPORT_RECEIPT_STATES.COMPLETED,
      ''
    );
  });
  return { cleanupRequired: false, receipt: receipt };
}

function preparePinDeleteAudioCleanup_(snapshots, requestedPinIds, receiptSheet) {
  if (typeof audioStorageStructureForRead_ !== 'function'
      || typeof trashManagedAudioFileIfOwned_ !== 'function') return null;
  const audioByPinId = Object.create(null);
  (snapshots || []).forEach(function(snapshot) {
    if (snapshot && snapshot.pinId) {
      audioByPinId[String(snapshot.pinId)] = String(snapshot.audioId || '');
    }
  });
  const requestedIds = normalizePinDeleteRequestIds_(requestedPinIds);
  const requestedIdSet = Object.create(null);
  requestedIds.forEach(function(pinId) { requestedIdSet[pinId] = true; });
  const entries = requestedIds.map(function(pinId) {
    return {
      pinId: pinId,
      pendingJournals: [],
      completedJournals: [],
      hadJournal: false
    };
  });
  const byPinId = Object.create(null);
  entries.forEach(function(entry) { byPinId[entry.pinId] = entry; });
  let hasWork = requestedIds.some(function(pinId) { return !!audioByPinId[pinId]; });
  if (receiptSheet.getLastRow() >= 2) {
    receiptSheet.getRange(
      2, 1, receiptSheet.getLastRow() - 1, IMPORT_RECEIPT_COLUMN_COUNT
    ).getValues().forEach(function(row, index) {
      const receipt = importReceiptFromRow_(row, index + 2);
      if (String(receipt.operationMode || '') !== 'delete-pin-audio'
          || !requestedIdSet[String(receipt.targetPinId || '')]) return;
      const identity = pinDeleteAudioCleanupIdentityFromReceipt_(receipt);
      assertAudioCleanupJournal_(receipt, identity);
      const entry = byPinId[identity.pinId];
      const journal = { identity: identity, receipt: receipt };
      if (String(receipt.state || '') === IMPORT_RECEIPT_STATES.COMPLETED) {
        entry.completedJournals.push(journal);
        if (!Object.prototype.hasOwnProperty.call(audioByPinId, identity.pinId)) {
          entry.hadJournal = true;
        }
      } else {
        entry.pendingJournals.push(journal);
        entry.hadJournal = true;
        hasWork = true;
      }
    });
  }
  const hasReplayEvidence = entries.some(function(entry) {
    return entry.completedJournals.length > 0
      && !Object.prototype.hasOwnProperty.call(audioByPinId, entry.pinId);
  });
  const canDiscoverCurrentAudio = (snapshots || []).length > 0;
  if (!hasWork && !hasReplayEvidence && !canDiscoverCurrentAudio) return null;
  // Only check folders during cleanup after row deletion, outside the lock.
  return {
    structure: null,
    receiptSheet: receiptSheet,
    entries: entries,
    byPinId: byPinId
  };
}

function claimPinDeleteAudioCleanup_(preparation, pinId, cleanupFileId) {
  if (!preparation || !preparation.receiptSheet) return null;
  const entry = preparation.byPinId[String(pinId || '')];
  if (!entry) return null;
  const cleanupDigest = audioCleanupFileDigest_(cleanupFileId);
  let journal = entry.pendingJournals.find(function(candidate) {
    return candidate.identity.receiptJobId === 'audio-cleanup-delete:' + cleanupDigest;
  }) || null;
  const identity = journal
    ? journal.identity
    : newPinDeleteAudioCleanupIdentity_(String(pinId || ''), cleanupFileId);
  const receipt = claimAudioCleanupJournal_(
    preparation.receiptSheet,
    identity,
    cleanupFileId
  );
  journal = { identity: identity, receipt: receipt };
  if (!entry.pendingJournals.some(function(candidate) {
    return candidate.identity.idempotencyKeyHash === identity.idempotencyKeyHash;
  })) {
    entry.pendingJournals.push(journal);
  }
  entry.hadJournal = true;
  return journal;
}

function stagePinDeleteAudioCleanup_(preparation, journal) {
  if (!preparation || !journal) return null;
  journal.receipt = markAudioCleanupJournalState_(
    preparation.receiptSheet,
    journal.identity,
    IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
    ''
  );
  return journal;
}

function reconcilePinDeleteAudioCleanup_(preparation, identity) {
  if (!preparation || !identity) return false;
  return withImportReceiptLock_(function() {
    const receipt = findAudioCleanupJournal_(preparation.receiptSheet, identity);
    if (!receipt || String(receipt.state || '') === IMPORT_RECEIPT_STATES.COMPLETED) return !!receipt;
    const target = findMapInfoRowByPinId_(openMapInfoSheet_(), identity.pinId);
    if (target) return false;
    markAudioCleanupJournalState_(
      preparation.receiptSheet,
      identity,
      IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
      ''
    );
    return true;
  });
}

function drainPreparedPinDeleteAudioCleanup_(preparation, cleanupIds) {
  if (!preparation) return { cleanupRequired: false };
  const eligible = cleanupIds && new Set(cleanupIds);
  const queue = new Map();
  preparation.entries.forEach(function(entry) {
    if (eligible && !eligible.has(entry.pinId)) return;
    entry.pendingJournals.forEach(function(journal) {
      queue.set(journal.identity.idempotencyKeyHash, journal.identity);
    });
  });
  const pendingIds = new Set();
  queue.forEach(function(identity) {
    try {
      if (!reconcilePinDeleteAudioCleanup_(preparation, identity)) {
        pendingIds.add(identity.pinId);
        return;
      }
      if (!preparation.structure) preparation.structure = audioStorageStructureForRead_();
      const result = drainAudioCleanupJournal_(
        preparation.receiptSheet,
        identity,
        preparation.structure
      );
      if (result.cleanupRequired) pendingIds.add(identity.pinId);
    } catch (_error) {
      pendingIds.add(identity.pinId);
    }
  });
  return { cleanupRequired: pendingIds.size > 0, pendingIds: Array.from(pendingIds) };
}

function preflightPinAudioMutation_(mapSheet, normalized) {
  const target = findMapInfoRowByPinId_(mapSheet, normalized.pinId);
  if (!target) {
    throw importItemError_('PIN_AUDIO_TARGET_NOT_FOUND', 'audio target is missing.', false);
  }
  if (String(target.row[13] || '') !== normalized.expectedUpdatedAt) {
    throw importItemError_('PIN_AUDIO_CONFLICT', 'audio target was updated.', false);
  }
  if (!String(target.row[15] || '')) {
    throw importItemError_('PIN_AUDIO_MISSING', 'audio target has no audio.', false);
  }
  return target;
}

function removePinAudio(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', removePinAudioRequest_);
}

function removePinAudioRequest_(data, context) {
  checkMediaRequest_(context, data, true);
  try {
    const normalized = normalizePinAudioMutationPayload_(data);
    const mapSheet = openMapInfoSheet_();
    const identity = audioCleanupJournalIdentity_(
      'remove-pin-audio',
      normalized.pinId,
      audioCleanupOwnerDigest_('remove-request', normalized.expectedUpdatedAt)
    );
    const preflightReceipt = inspectExistingImportReceiptForSave_(identity.idempotencyKeyHash);
    if (preflightReceipt) {
      assertAudioCleanupJournal_(preflightReceipt, identity);
      if (context.actor.role === 'editor') checkPreviousAudio_(normalized.pinId, preflightReceipt.cleanupFileId);
    } else {
      preflightPinAudioMutation_(mapSheet, normalized);
    }
    const structure = audioStorageStructureForImport_();
    const receiptSheet = ensureImportReceiptSchemaForSave_();
    let mutation;
    try {
      mutation = commitRemovePinAudio_(receiptSheet, mapSheet, normalized, identity);
    } catch (error) {
      if (!findAudioCleanupJournal_(receiptSheet, identity)) throw error;
      mutation = commitRemovePinAudio_(receiptSheet, mapSheet, normalized, identity);
    }
    const cleanup = drainAudioCleanupJournal_(receiptSheet, identity, structure);
    return { ok: true, cleanupRequired: cleanup.cleanupRequired, pin: mutation.pin };
  } catch (error) {
    return importItemFailureFromError_(error);
  }
}


function validPinRequestId_(requestId) {
  return typeof requestId === 'string'
    && /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/.test(requestId);
}

function saveMapData(data) {
  const access = requireActionContext_('pin.create', data);
  if (!data || !String(data.title || '').trim()) {
    return { ok: false, error: 'title is required' };
  }

  if (data.base64 != null) {
    return serverFailure_('PIN_PHOTO_RESELECT');
  }

  const normalized = normalizeNewPinPayload_(data, {
    strict: false,
    defaultMissingStatus: 'pending'
  });
  // Only photo-free drafts have retry keys. The server issues a separate pin ID.
  const requestId = data.requestId;
  if (requestId && !validPinRequestId_(requestId)) {
    return { ok: false, error: 'invalid request id' };
  }
  const id = Utilities.getUuid();
  const created = new Date();
  const now = formatMapTimestamp_(created);

  const row = buildMapInfoRow_(normalized, { timestamp: now, pinId: id });
  const result = {
    ok: true,
    id: id,
    imageUrl: '',
    fileId: '',
    folderUrl: '',
    links: normalized.links
  };
  if (access.mode !== 'legacy' && (!requestId || data.targetFolderId
      || typeof normalized.color !== 'string' || !SAFE_COLOR_RE.test(normalized.color))) denyPinAccess_();
  if (!requestId) {
    return withSpreadsheetMutationLock_(function() {
      requireAction_('pin.create', data);
      appendMapInfoRow_(openMapInfoSheet_(), row);
      return result;
    });
  }
  try {
    return withSpreadsheetMutationLock_(function() {
      const context = requireActionContext_('pin.create', data);
      return saveMapDraft_(context, ensureImportReceiptSchemaForSave_(true), openMapInfoSheet_(), requestId, created, row, result);
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    if (error && (error.code === 'IMPORT_RECEIPT_CORRUPTED' || error.code === 'IMPORT_RECEIPT_SHEET_MISSING')) {
      return { ok: false, errorCode: error.code, error: translate_('server.history') };
    }
    return serverFailure_('PIN_HISTORY_UNAVAILABLE');
  }
}

// Under lock, prefix the key with NUL (invalid in external input) to separate photo and audio imports.
function saveMapDraft_(context, receipts, sheet, requestId, created, row, result, sourceId) {
  const domain = (sourceId ? 'duplicate-pin:' : 'save-map-pin:') + requestId;
  const key = sha256Hex_('\u0000' + domain);
  const states = IMPORT_RECEIPT_STATES;
  const uncertain = { ok: false, errorCode: 'PIN_SAVE_UNCERTAIN', error: translate_('edit.previousSaveUncertain') };
  let receipt = findImportReceipt_(receipts, key);
  if (context.mode !== 'legacy') {
    if (!receipt && findMapInfoRowByPinId_(sheet, requestId)) return uncertain;
    row[8] = result.id = reservePinOwner_(context, key, receipt, sheet);
  }
  function complete(response, savedRow) {
    if (context.mode !== 'legacy') {
      finishPinOwner_(context, key, response.id);
      response.pin = mapInfoRowToPinResult_(savedRow, '');
      projectSavedPin_(context, response);
      response.permissions = response.pin.permissions;
    }
    return response;
  }
  // Titles and locations can change. Match the creation time and server-issued ID instead.
  function identityHash(pinId, timestamp) {
    const identity = [key, pinId, timestamp];
    if (sourceId) identity.push(sourceId);
    return sha256Hex_(JSON.stringify(identity));
  }
  function setState(state) {
    receipts.getRange(receipt.rowNumber, IMPORT_RECEIPT_HEADERS.indexOf('state') + 1).setValue(state);
    SpreadsheetApp.flush();
  }
  if (receipt) {
    assertImportPinReceiptStorage_(receipt);
    if (receipt.jobId !== 'map-draft' || receipt.itemId !== requestId || receipt.operationMode !== 'save-map-pin'
        || receipt.mediaKind !== 'photo' || !receipt.pinId || !receipt.createdAt
        || receipt.targetPinId || receipt.cleanupFileId) return uncertain;
    const saved = findMapInfoRowByPinId_(sheet, receipt.pinId);
    if (saved) {
      const timestamp = saved.row[0] instanceof Date
        ? Utilities.formatDate(saved.row[0], openDataSpreadsheet_().getSpreadsheetTimeZone(), 'yyyy/MM/dd HH:mm:ss')
        : String(saved.row[0]);
      if ((receipt.state !== states.COMPLETED && receipt.state !== states.RESERVED)
          || receipt.payloadHash !== identityHash(receipt.pinId, timestamp)) return uncertain;
      if (receipt.state === states.RESERVED) setState(states.COMPLETED);
      return complete({ ok: true, id: receipt.pinId, deduplicated: true, pin: mapInfoRowToPinResult_(saved.row, '') }, saved.row);
    }
    // A reservation can outlive a pin deleted in another tab. Only resume a confirmed failure.
    if (receipt.state !== states.FAILED) return uncertain;
    row[0] = formatMapTimestamp_(new Date(receipt.createdAt));
    row[8] = result.id = receipt.pinId;
    if (receipt.payloadHash !== identityHash(receipt.pinId, row[0])) return uncertain;
    setState(states.RESERVED);
  } else {
    // An old client ID or an unrelated pin is never proof that this draft was saved.
    if (findMapInfoRowByPinId_(sheet, requestId) || findMapInfoRowByPinId_(sheet, result.id)) return uncertain;
    receipt = writeImportReceipt_(receipts, {
      idempotencyKey: key, jobId: 'map-draft', itemId: requestId,
      payloadHash: identityHash(result.id, row[0]),
      state: states.RESERVED, pinId: result.id, createdAt: created.toISOString(), updatedAt: created.toISOString(),
      mediaKind: 'photo', operationMode: 'save-map-pin'
    });
    SpreadsheetApp.flush();
  }
  const reservation = findImportReceipt_(receipts, key);
  if (!reservation || reservation.rowNumber !== receipt.rowNumber || reservation.state !== states.RESERVED
      || reservation.pinId !== result.id || reservation.payloadHash !== receipt.payloadHash
      || reservation.operationMode !== 'save-map-pin' || reservation.itemId !== requestId) return uncertain;
  let stored;
  try {
    stored = appendMapInfoRow_(sheet, row);
  } catch (_error) {
    SpreadsheetApp.flush();
    if (findMapInfoRowByPinId_(sheet, result.id)) return uncertain;
    setState(states.FAILED);
    return serverFailure_('PIN_ADD_FAILED');
  }
  SpreadsheetApp.flush();
  setState(states.COMPLETED);
  return complete(result, stored);
}

function buildDuplicatePinTitle_(title) {
  const suffix = ' (copy)';
  const base = String(title || '').trim() || 'Untitled';
  const maxBaseLength = Math.max(0, PIN_TITLE_MAX_LENGTH - suffix.length);
  return base.slice(0, maxBaseLength) + suffix;
}

function normalizeDuplicateLocation_(mode, sourcePin, data) {
  if (mode === 'unplaced') {
    return { ok: true, lat: null, lng: null };
  }
  if (mode === 'same') {
    return {
      ok: true,
      lat: sourcePin.lat == null || sourcePin.lng == null ? null : sourcePin.lat,
      lng: sourcePin.lat == null || sourcePin.lng == null ? null : sourcePin.lng
    };
  }
  if (mode === 'point') {
    const lat = Number(data && data.lat);
    const lng = Number(data && data.lng);
    if (!Number.isFinite(lat) || !Number.isFinite(lng) || lat < -90 || lat > 90 || lng < -180 || lng > 180) {
      return { ok: false, error: 'invalid_location' };
    }
    return { ok: true, lat: lat, lng: lng };
  }
  return { ok: false, error: 'invalid_location' };
}

function duplicatePin(data) {
  requireAction_('pin.create', data);
  return withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('pin.create', data);
    return duplicatePinLocked_(context, data);
  });
}

function duplicatePinLocked_(context, data) {
  const sourcePinId = String(data && data.sourcePinId || '').trim();
  const mode = String(data && data.mode || 'unplaced').trim();
  const sheet = openMapInfoSheet_();
  const rows = readMapSnapshot_(sheet);
  requirePinTargets_(context, [sourcePinId], rows, 'canDuplicate');
  const rowIndex = rows.findIndex(function(row, index) {
    return index > 0 && row && String(row[MAP_ID_INDEX] || '') === sourcePinId;
  });
  if (rowIndex === -1) return { ok: false, error: 'pin_not_found' };

  if (context.mode !== 'legacy') {
    if (!validPinRequestId_(data.requestId)) denyPinAccess_();
    const conflict = pinVersionConflict_(data, rows[rowIndex][13]);
    if (conflict) return conflict;
  }
  const sourcePin = PinData.rowToPin(rows[rowIndex]);
  const location = normalizeDuplicateLocation_(mode, sourcePin, data);
  if (!location.ok) return { ok: false, error: location.error };

  const title = buildDuplicatePinTitle_(sourcePin.title);
  const description = String(sourcePin.description || '');
  const color = SAFE_COLOR_RE.test(String(sourcePin.color || '')) ? sourcePin.color : DEFAULT_COLOR;
  const icon = PinData.normalizeIcon(sourcePin.icon);
  const eventAt = PinData.normalizeEventAt(sourcePin.eventAt);
  const links = PinData.normalizeLinks(sourcePin.links || []);
  const status = sourcePin.status ? PinData.normalizeStatus(String(sourcePin.status)) : '';
  const tags = PinData.normalizeTags(sourcePin.tags || []);
  const id = Utilities.getUuid();
  const created = new Date();
  const now = formatMapTimestamp_(created);

  const row = [
    now,
    title,
    description,
    location.lat != null ? location.lat : '',
    location.lng != null ? location.lng : '',
    color,
    '',
    '',
    id,
    PinData.serializeLinks(links),
    status,
    PinData.serializeTags(tags),
    eventAt,
    currentUpdatedAt_(),
    icon,
    ''
  ];
  if (context.mode !== 'legacy') {
    return saveMapDraft_(context, ensureImportReceiptSchemaForSave_(true), sheet, data.requestId,
      created, row, { ok: true, id }, sourcePinId);
  }
  const storageRow = appendMapInfoRow_(sheet, row);

  const pin = toClientPin_(PinData.rowToPin(storageRow));
  pin.folderUrl = '';
  return projectSavedPin_(context, { ok: true, pin }, rows.concat([storageRow]));
}

function updatePinDetails(data) {
  requireAction_('pin.create', data);
  if (!data || !data.id) return { ok: false, error: 'missing id' };
  if (!String(data.title || '').trim()) return { ok: false, error: 'title is required' };

  const title = String(data.title).trim();
  let renameFileId = '';
  const result = withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('pin.create', data);
    const sheet = openMapInfoSheet_(context.ss);
    requirePinTargets_(context, [data.id]);
    const rowIndex = findPinRowIndex_(sheet, data.id);
    if (rowIndex < 1) return { ok: false, error: 'id not found' };

    const sheetRow = rowIndex + 1;
    const range = sheet.getRange(sheetRow, 1, 1, MAP_INFO_COLUMN_COUNT);
    const row = range.getValues()[0];
    const conflict = pinVersionConflict_(data, row[13]);
    if (conflict) return conflict;
    const formulas = range.getFormulas()[0];
    const output = row.map(function(value, index) {
      return formulas[index] || value;
    });
    let links = PinData.normalizeLinks(row[9] || '');

    output[1] = spreadsheetLiteral_(title);
    if (Object.prototype.hasOwnProperty.call(data, 'description')) {
      output[2] = spreadsheetLiteral_(String(data.description || ''));
    }
    if (Object.prototype.hasOwnProperty.call(data, 'color')) {
      if (context.mode !== 'legacy' && data.color && (typeof data.color !== 'string'
          || !SAFE_COLOR_RE.test(data.color))) denyPinAccess_();
      output[5] = data.color || row[5] || DEFAULT_COLOR;
    }
    if (
      Object.prototype.hasOwnProperty.call(data, 'links') ||
      Object.prototype.hasOwnProperty.call(data, 'referenceUrls')
    ) {
      links = PinData.normalizeLinks(data.links || data.referenceUrls || []);
      output[9] = PinData.serializeLinks(links);
    }
    output[14] = PinData.normalizeIcon(data.icon != null ? data.icon : row[14]);
    if (Object.prototype.hasOwnProperty.call(data, 'eventAt') && data.eventAt != null) {
      output[12] = PinData.normalizeEventAt(data.eventAt);
    }
    if (Object.prototype.hasOwnProperty.call(data, 'status') && data.status != null) {
      output[MAP_STATUS_INDEX] = PinData.normalizeStatus(String(data.status));
    }
    if (Object.prototype.hasOwnProperty.call(data, 'tags') && data.tags != null) {
      output[11] = spreadsheetLiteral_(PinData.serializeTags(data.tags));
    }
    const updatedAt = currentUpdatedAt_(row[13]);
    output[13] = updatedAt;
    range.setValues([pinRowInput_(output, formulas)]);
    if (SpreadsheetApp.flush) SpreadsheetApp.flush();

    renameFileId = String(row[6] || '');
    return {
      ok: true,
      updatedAt: updatedAt,
      links: links,
      folderUrl: ''
    };
  });

  if (!result.ok || !renameFileId) return result;
  // The pin is committed. Only an explicit rename success confirms the
  // secondary operation (lock contention returns a failure object).
  try {
    if (!getRenameFileWithTitle_()) return result;
    const context = requireActionContext_('pin.create', data);
    const synced = context.mode === 'legacy' ? syncTitle_(false) : withSpreadsheetMutationLock_(function() {
      const current = requireActionContext_('pin.create', data);
      const index = requirePinTargets_(current, [data.id]);
      const row = index.pins.get(String(data.id));
      if (row[6] !== renameFileId || row[13] !== result.updatedAt || index.shared.has(renameFileId)) return false;
      return syncTitle_(true);
    });
    if (synced === true) return result;
  } catch (error) {
    if (error?.message === 'EDIT_ACCESS_DENIED') {
      return { ok: true, updatedAt: result.updatedAt, photoNameSyncIncomplete: true, accessExpired: true };
    }
  }
  result.photoNameSyncIncomplete = true;
  return result;

  function syncTitle_(managedOnly) {
    const sourceProtection = inspectDriveImportSourceProtection_([{
      pinId: String(data.id),
      fileId: renameFileId
    }]);
    if (pinDriveFileIsProtectedSource_(
      { pinId: String(data.id), fileId: renameFileId },
      sourceProtection
    )) return false;
    if (managedOnly && !photoIsManagedForPin_(data.id, renameFileId)) return false;
    requireAction_('pin.create', data);
    renameDriveFileForTitle_(renameFileId, title);
    return true;
  }
}

function writePinPosition_(sheet, sheetRow, data, coordinates) {
  const version = sheet.getRange(sheetRow, MAP_INFO_UPDATED_AT_COLUMN);
  const current = version.getValue();
  const conflict = pinVersionConflict_(data, current);
  if (conflict) return conflict;
  const updatedAt = currentUpdatedAt_(current);
  sheet.getRange(sheetRow, 4, 1, 2).setValues([coordinates]);
  version.setValue(updatedAt);
  invalidateRouteCacheForPins_([data.id]);
  SpreadsheetApp.flush();
  return { ok: true, updatedAt: updatedAt };
}

function movePin(data) {
  requireAction_('pin.create', data);
  if (!data || !data.id) return { ok: false, error: 'missing id' };
  if (data.lat == null || data.lng == null) return { ok: false, error: 'missing lat/lng' };

  return withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('pin.create', data);
    const sheet = openMapInfoSheet_(context.ss);
    requirePinTargets_(context, [data.id]);
    const rowIndex = findPinRowIndex_(sheet, data.id);
    if (rowIndex < 1) return { ok: false, error: 'id not found' };

    return writePinPosition_(sheet, rowIndex + 1, data, [Number(data.lat), Number(data.lng)]);
  });
}

function unplacePin(data) {
  requireAction_('pin.create', data);
  if (!data || !data.id) return { ok: false, error: 'missing id' };

  return withSpreadsheetMutationLock_(function() {
    const context = requireActionContext_('pin.create', data);
    const sheet = openMapInfoSheet_(context.ss);
    requirePinTargets_(context, [data.id]);
    const rowIndex = findPinRowIndex_(sheet, data.id);
    if (rowIndex < 1) return { ok: false, error: 'id not found' };

    return writePinPosition_(sheet, rowIndex + 1, data, ['', '']);
  });
}

function bulkUnplacePins(data) {
  requireAction_('pin.create', data);
  const pins = data.pins;
  const requested = new Map();
  if (!Array.isArray(pins) || !pins.length) return { ok: false, error: 'missing pins' };
  for (const pin of pins) {
    const id = pin && pin.id;
    if (!id || (typeof id === 'string' ? !id.trim() : !Number.isFinite(id))
        || !Object.prototype.hasOwnProperty.call(pin, 'id') || requested.has(id)
        || !Object.prototype.hasOwnProperty.call(pin, 'expectedUpdatedAt')
        || typeof pin.expectedUpdatedAt !== 'string') {
      return { ok: false, error: 'invalid pin or version' };
    }
    requested.set(id, pin);
  }

  return withSpreadsheetMutationLock_(function() {
    const sheet = openMapInfoSheet_();
    const context = requireActionContext_('pin.create', data);
    requirePinTargets_(context, Array.from(requested.keys()));
    const count = sheet.getLastRow() - 1;
    const rows = count > 0 ? sheet.getRange(2, 9, count, MAP_INFO_UPDATED_AT_COLUMN - 8).getValues() : [];
    const targets = new Map();
    rows.forEach(function(row, index) {
      const id = row[0];
      if (!requested.has(id)) return;
      const current = row[MAP_INFO_UPDATED_AT_COLUMN - 9];
      // Do not touch any rows for a duplicate ID.
      if (targets.has(id) || pinVersionConflict_(requested.get(id), current)) {
        targets.set(id, null);
        return;
      }
      targets.set(id, { id: id, rowNumber: index + 2, updatedAt: currentUpdatedAt_(current) });
    });

    if (context.mode !== 'legacy' && (targets.size !== requested.size || Array.from(targets.values()).includes(null))) {
      return serverFailure_('PIN_SELECTION_INVALID');
    }
    const saved = new Map();
    const uncertainIds = [];
    const runs = groupContiguousPinDeleteRows_(Array.from(targets.values()).filter(Boolean));
    runs.forEach(function(run) {
      const entries = run.entries;
      let coordinates;
      try {
        // Advance the version before coordinates to prevent stale overwrites. Preserve intervening formulas.
        sheet.getRange(run.startRow, MAP_INFO_UPDATED_AT_COLUMN, entries.length, 1)
          .setValues(entries.map(function(entry) { return [entry.updatedAt]; }));
        coordinates = sheet.getRange(run.startRow, 4, entries.length, 2);
        coordinates.setValues(entries.map(function() { return ['', '']; }));
        entries.forEach(function(entry) { saved.set(entry.id, entry.updatedAt); });
      } catch (_error) {
        if (!coordinates) return; // A version-only change cannot affect the route.
        // A write may succeed without a response. Confirm the ID, coordinates and version together.
        let actual;
        try {
          actual = sheet.getRange(run.startRow, 4, entries.length, MAP_INFO_UPDATED_AT_COLUMN - 3).getValues();
        } catch (_readError) {
          // The result is unknown. Invalidate this range along with previously confirmed changes.
          actual = [];
        }
        entries.forEach(function(entry, i) {
          const row = actual[i];
          if (row && row[5] === entry.id && row[0] === '' && row[1] === ''
              && row[MAP_INFO_UPDATED_AT_COLUMN - 4] === entry.updatedAt) {
            saved.set(entry.id, entry.updatedAt);
          } else if (!row || row[5] !== entry.id || row[0] === '' || row[1] === '') {
            uncertainIds.push(entry.id);
          }
        });
      }
    });
    try {
      if (saved.size || uncertainIds.length) invalidateRouteCacheForPins_(Array.from(saved.keys()).concat(uncertainIds));
    } finally {
      if (runs.length) SpreadsheetApp.flush();
    }
    const updated = [];
    const failedIds = [];
    pins.forEach(function(pin) {
      if (saved.has(pin.id)) updated.push({ id: pin.id, updatedAt: saved.get(pin.id) });
      else failedIds.push(pin.id);
    });
    return { ok: true, updated: updated, failedIds: failedIds };
  });
}

function normalizeBulkPinMetadataIds_(ids) {
  const seen = Object.create(null);
  const result = [];
  (Array.isArray(ids) ? ids : []).forEach(function(id) {
    const pinId = String(id == null ? '' : id);
    if (!pinId || seen[pinId]) return;
    seen[pinId] = true;
    result.push(pinId);
  });
  return result;
}

function writeBulkPinMetadataColumnRuns_(sheet, rows, rowIndexes, columnIndex) {
  if (!rowIndexes.length) return;
  const sortedRowIndexes = rowIndexes.slice().sort(function(a, b) { return a - b; });
  let runStart = sortedRowIndexes[0];
  let previous = runStart;

  function writeRun(start, end) {
    const values = [];
    for (var rowIndex = start; rowIndex <= end; rowIndex += 1) {
      const value = rows[rowIndex][columnIndex];
      values.push([columnIndex === 11 ? pinTextCellInput_(value) : value]);
    }
    sheet.getRange(start + 1, columnIndex + 1, values.length, 1).setValues(values);
  }

  for (var index = 1; index < sortedRowIndexes.length; index += 1) {
    const current = sortedRowIndexes[index];
    if (current === previous + 1) {
      previous = current;
      continue;
    }
    writeRun(runStart, previous);
    runStart = current;
    previous = current;
  }
  writeRun(runStart, previous);
}

function bulkUpdatePinMetadata(data) {
  requireAction_('pin.create', data);
  return updateBulkPinMetadata_(data);
}

function updateBulkPinMetadata_(data) {
  if (!data || !Array.isArray(data.ids) || data.ids.length === 0) {
    return { ok: false, error: 'ids must be a non-empty array' };
  }

  const tagMode = String(data && data.tagMode || 'none').trim().toLowerCase();
  if (['none', 'add', 'remove', 'replace'].indexOf(tagMode) === -1) {
    return { ok: false, error: 'invalid tagMode' };
  }

  let requestedTags = [];
  if (tagMode !== 'none') {
    try {
      requestedTags = PinData.normalizeTags(data && data.tags);
    } catch (error) {
      return { ok: false, error: 'tags must be 5 or fewer' };
    }
    if ((tagMode === 'add' || tagMode === 'remove') && requestedTags.length === 0) {
      return { ok: false, error: tagMode + ' requires at least one tag' };
    }
  }

  const hasIcon = !!(data && Object.prototype.hasOwnProperty.call(data, 'icon') && data.icon != null);
  let requestedIcon = null;
  if (hasIcon) {
    const rawIcon = String(data.icon || '').trim().toLowerCase();
    if (PinData.ICON_OPTIONS.indexOf(rawIcon) === -1) {
      return { ok: false, error: 'invalid icon' };
    }
    requestedIcon = PinData.normalizeIcon(rawIcon);
  }

  const hasStatus = !!(data && Object.prototype.hasOwnProperty.call(data, 'status') && data.status != null);
  let requestedStatus = null;
  if (hasStatus) {
    try {
      requestedStatus = PinData.normalizeStatus(String(data.status));
    } catch (_error) {
      return { ok: false, error: 'invalid status' };
    }
    if (!requestedStatus) return { ok: false, error: 'status is required' };
  }
  if (tagMode === 'none' && !hasIcon && !hasStatus) {
    return { ok: false, error: 'no metadata changes requested' };
  }

  return withSpreadsheetMutationLock_(function() {
    const targetIds = normalizeBulkPinMetadataIds_(data.ids);
    if (targetIds.length === 0) {
      return { ok: false, error: 'ids must be a non-empty array' };
    }
    const sheet = openMapInfoSheet_();
    const lastRow = sheet.getLastRow();
    const rows = lastRow > 0
      ? sheet.getRange(1, 1, lastRow, MAP_INFO_COLUMN_COUNT).getValues()
      : [];
    const context = requireActionContext_('pin.create', data);
    if (context.mode !== 'legacy' && data.ids.length !== targetIds.length) denyPinAccess_();
    requirePinTargets_(context, targetIds, rows);
    const requestedSet = new Set(targetIds);
    const rowIndexById = Object.create(null);
    const invalidSelection = serverFailure_('PIN_SELECTION_INVALID');

    for (var rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
      const pinId = String(rows[rowIndex][8] == null ? '' : rows[rowIndex][8]);
      if (!requestedSet.has(pinId)) continue;
      if (rowIndexById[pinId]) return invalidSelection;
      rowIndexById[pinId] = rowIndex;
    }

    if (!Object.prototype.hasOwnProperty.call(data, 'versions')
        || !Array.isArray(data.versions) || data.versions.length !== targetIds.length) return invalidSelection;
    for (const version of data.versions) {
      if (!version || !Object.prototype.hasOwnProperty.call(version, 'id')
          || (typeof version.id !== 'string' && !Number.isFinite(version.id))
          || typeof version.expectedUpdatedAt !== 'string'
          || !Object.prototype.hasOwnProperty.call(version, 'expectedUpdatedAt')
          || !requestedSet.delete(String(version.id)) || !rowIndexById[version.id]) return invalidSelection;
      const conflict = pinVersionConflict_(version, rows[rowIndexById[version.id]][13]);
      if (conflict) return conflict;
    }

    const changedTagRows = [];
    const changedIconRows = [];
    const changedStatusRows = [];
    const changedRowIndexes = [];
    const changedRowSet = {};
    const normalizedTagsById = Object.create(null);
    let validationError = null;

    targetIds.forEach(function(pinId) {
      if (validationError) return;
      const currentRowIndex = rowIndexById[pinId];
      const row = rows[currentRowIndex];
      let currentTags;
      try {
        currentTags = PinData.normalizeTags(PinData.deserializeTags(decodeSpreadsheetLiteral_(row[11])));
      } catch (error) {
        validationError = 'tags must be 5 or fewer';
        return;
      }
      normalizedTagsById[pinId] = currentTags;

      if (tagMode !== 'none') {
        let nextTags;
        try {
          if (tagMode === 'replace') {
            nextTags = requestedTags.slice();
          } else if (tagMode === 'add') {
            nextTags = PinData.normalizeTags(currentTags.concat(requestedTags));
          } else {
            const removeSet = {};
            requestedTags.forEach(function(tag) { removeSet[tag.toLowerCase()] = true; });
            nextTags = PinData.normalizeTags(currentTags.filter(function(tag) {
              return !removeSet[tag.toLowerCase()];
            }));
          }
        } catch (error) {
          validationError = 'tags must be 5 or fewer';
          return;
        }
        normalizedTagsById[pinId] = nextTags;
        const serializedTags = spreadsheetLiteral_(PinData.serializeTags(nextTags));
        if (String(row[11] || '') !== serializedTags) {
          row[11] = serializedTags;
          changedTagRows.push(currentRowIndex);
          changedRowSet[currentRowIndex] = true;
        }
      }

      if (hasIcon && String(row[14] || '').trim().toLowerCase() !== requestedIcon) {
        row[14] = requestedIcon;
        changedIconRows.push(currentRowIndex);
        changedRowSet[currentRowIndex] = true;
      }

      if (hasStatus && PinData.readStatus(row[MAP_STATUS_INDEX]) !== requestedStatus) {
        row[MAP_STATUS_INDEX] = requestedStatus;
        changedStatusRows.push(currentRowIndex);
        changedRowSet[currentRowIndex] = true;
      }
    });

    if (validationError) return { ok: false, error: validationError };

    Object.keys(changedRowSet).map(Number).sort(function(a, b) { return a - b; }).forEach(function(rowIndex) {
      rows[rowIndex][13] = currentUpdatedAt_(rows[rowIndex][13]);
      changedRowIndexes.push(rowIndex);
    });

    // Advance versions first so a partial failure cannot allow a stale overwrite.
    try {
      writeBulkPinMetadataColumnRuns_(sheet, rows, changedRowIndexes, 13);
      writeBulkPinMetadataColumnRuns_(sheet, rows, changedStatusRows, MAP_STATUS_INDEX);
      writeBulkPinMetadataColumnRuns_(sheet, rows, changedTagRows, 11);
      writeBulkPinMetadataColumnRuns_(sheet, rows, changedIconRows, 14);
    } finally {
      if (changedRowIndexes.length && SpreadsheetApp.flush) SpreadsheetApp.flush();
    }

    const updates = targetIds.map(function(pinId) {
      const row = rows[rowIndexById[pinId]];
      return {
        id: pinId,
        tags: normalizedTagsById[pinId].slice(),
        icon: PinData.normalizeIcon(row[14]),
        status: PinData.readStatus(row[MAP_STATUS_INDEX]),
        updatedAt: row[13] ? String(row[13]) : ''
      };
    });
    return {
      ok: true,
      updatedCount: changedRowIndexes.length,
      unchangedCount: targetIds.length - changedRowIndexes.length,
      updates: updates
    };
  });
}

function bulkUpdatePinStatus(data) {
  requireAction_('pin.create', data);
  return updateBulkPinMetadata_({
    __editToken: data.__editToken, ids: data.ids, status: data.status || '',
    versions: Object.prototype.hasOwnProperty.call(data, 'versions') ? data.versions : null
  });
}

function logPinDeleteStage_(pinId, stage) {
  if (typeof Logger === 'undefined' || !Logger.log) return;
  const safePinId = String(pinId || '').replace(/[\r\n]/g, ' ');
  Logger.log('pin_delete: stage=' + String(stage || '') + ' pinId=' + safePinId);
}

function normalizePinDeleteRequestIds_(requestedIds) {
  const seen = Object.create(null);
  const result = [];
  (Array.isArray(requestedIds) ? requestedIds : []).forEach(function(id) {
    const pinId = String(id == null ? '' : id);
    if (!pinId || seen[pinId]) return;
    seen[pinId] = true;
    result.push(pinId);
  });
  return result;
}

function buildPinDeleteSnapshots_(rows, requestedIds) {
  const targetIds = new Set(normalizePinDeleteRequestIds_(requestedIds));
  const seen = Object.create(null);
  const snapshots = [];
  for (var rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] || [];
    const pinId = String(row[MAP_ID_INDEX] == null ? '' : row[MAP_ID_INDEX]);
    if (!targetIds.has(pinId) || seen[pinId]) continue;
    seen[pinId] = true;
    snapshots.push({
      pinId: pinId,
      fileId: String(row[MAP_PHOTO_INDEX] || ''),
      audioId: String(row[MAP_AUDIO_INDEX] || ''),
      originalRowNumber: rowIndex + 1
    });
  }
  return snapshots.sort(function(a, b) {
    return b.originalRowNumber - a.originalRowNumber;
  });
}

function inspectDriveImportSourceProtection_(pinFiles) {
  const protection = {
    protectAll: false,
    fileIds: Object.create(null),
    uncertainFileIds: Object.create(null),
    managedFileIds: Object.create(null)
  };
  const requestedFileIds = Object.create(null);
  (pinFiles || []).forEach(function(pinFile) {
    if (!pinFile || !pinFile.fileId) return;
    requestedFileIds[String(pinFile.fileId)] = true;
  });
  if (Object.keys(requestedFileIds).length === 0) return protection;

  const sheet = openDataSpreadsheet_().getSheetByName(IMPORT_RECEIPTS_SHEET_NAME);
  if (!sheet) {
    logDrivePhotoImportFailure_(
      'source-ownership-check',
      new Error('import receipt ownership sheet is unavailable')
    );
    protection.protectAll = true;
    return protection;
  }
  try {
    const headers = sheet.getRange(1, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).getValues()[0];
    const validHeaders = IMPORT_RECEIPT_HEADERS.every(function(header, index) {
      return headers[index] === header;
    });
    if (!validHeaders) throw new Error('import receipt ownership schema is unavailable');
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return protection;

    sheet.getRange(2, 5, lastRow - 1, 14).getValues().forEach(function(row) {
      const targetFolderId = String(row[4] || '');
      const fileId = String(row[6] || '');
      const sourceDriveFileId = String(row[12] || '');
      const fileIdValid = isValidDrivePhotoImportId_(fileId);
      const sourceDriveFileIdValid = isValidDrivePhotoImportId_(sourceDriveFileId);
      const targetFolderIdValid = isValidDrivePhotoImportId_(targetFolderId);
      if (requestedFileIds[sourceDriveFileId.trim()]) {
        protection.fileIds[sourceDriveFileId.trim()] = true;
      }
      const managedFileConfirmed = fileIdValid && (sourceDriveFileId
        ? (sourceDriveFileIdValid
          && fileId !== sourceDriveFileId
          && (!targetFolderId || targetFolderIdValid))
        : targetFolderIdValid);
      if (fileId && requestedFileIds[fileId]) {
        if (managedFileConfirmed && row[0] === IMPORT_RECEIPT_STATES.COMPLETED
            && (!row[13] || row[13] === 'photo')) {
          protection.managedFileIds[fileId] = true;
        } else {
          // Conflicting records cannot establish that a file is managed.
          protection.uncertainFileIds[fileId] = true;
        }
      }
    });
  } catch (error) {
    logDrivePhotoImportFailure_('source-ownership-check', error);
    protection.protectAll = true;
  }
  return protection;
}

function pinDriveFileIsProtectedSource_(pinFile, protection) {
  if (!pinFile || !pinFile.fileId || !protection) return false;
  const fileId = String(pinFile.fileId);
  return protection.protectAll === true
    || protection.fileIds[fileId] === true
    || protection.uncertainFileIds[fileId] === true
    || protection.managedFileIds[fileId] !== true;
}

function requirePinPhotoProtection_(entries) {
  const protection = inspectDriveImportSourceProtection_(entries);
  if (protection.protectAll) {
    throw importItemError_('PIN_PHOTO_PROTECTION_UNAVAILABLE', 'photo protection read failed.', true);
  }
  return protection;
}

function preparePinDelete_(snapshots, ids) {
  try {
    const receipts = ensureImportReceiptSchemaForSave_();
    return {
      ok: true,
      protection: requirePinPhotoProtection_(snapshots),
      audio: preparePinDeleteAudioCleanup_(snapshots, ids, receipts)
    };
  } catch (error) {
    return pinDeletePrecheckFailure_(error);
  }
}

function pinDeletePrecheckFailure_(error) {
  if (isImportItemError_(error)) return importItemFailureFromError_(error);
  return importItemFailure_('PIN_DELETE_PRECHECK_FAILED', translate_('server.error.PIN_DELETE_PRECHECK_FAILED'), true);
}

function indexCurrentPinDeleteRows_(rows) {
  const byId = Object.create(null);
  for (var rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] || [];
    const pinId = String(row[MAP_ID_INDEX] == null ? '' : row[MAP_ID_INDEX]);
    if (!pinId) continue;
    if (byId[pinId]) {
      byId[pinId].duplicate = true;
      continue;
    }
    byId[pinId] = {
      pinId: pinId,
      fileId: String(row[MAP_PHOTO_INDEX] || ''),
      audioId: String(row[MAP_AUDIO_INDEX] || ''),
      rowNumber: rowIndex + 1
    };
  }
  return byId;
}

function groupContiguousPinDeleteRows_(entries) {
  const sorted = entries.slice().sort(function(a, b) {
    return a.rowNumber - b.rowNumber;
  });
  const runs = [];
  sorted.forEach(function(entry) {
    const current = runs[runs.length - 1];
    if (current && entry.rowNumber === current.startRow + current.entries.length) {
      current.entries.push(entry);
      return;
    }
    runs.push({ startRow: entry.rowNumber, entries: [entry] });
  });
  return runs.reverse();
}

function readPinDeleteReferences_(sheet, firstRow, count) {
  // Check photos (G) and pin IDs (I) even in legacy sheets without audio.
  const width = Math.min(sheet.getMaxColumns(), MAP_INFO_COLUMN_COUNT) - MAP_PHOTO_INDEX;
  return sheet.getRange(firstRow, MAP_PHOTO_INDEX + 1, count, width).getValues().map(function(row) {
    return {
      fileId: String(row[0] || ''),
      pinId: String(row[MAP_ID_INDEX - MAP_PHOTO_INDEX] || ''),
      audioId: String(row[MAP_AUDIO_INDEX - MAP_PHOTO_INDEX] || '')
    };
  });
}

// Recheck row identity after recording cleanup in case of concurrent direct sheet edits.
function pinDeleteRowsStillMatch_(sheet, entries) {
  checkedPinHeaders_(sheet, SHEET_NAME);
  const rows = readPinDeleteReferences_(sheet, entries[0].rowNumber, entries.length);
  return entries.every(function(entry, index) {
    const row = rows[index];
    return row && row.pinId === entry.pinId && row.fileId === entry.fileId && row.audioId === entry.audioId;
  });
}

// Reuse audio cleanup columns without changing imports. External keys cannot contain NUL.
function pinPhotoCleanupKey_(pinId, fileId, generation) {
  return sha256Hex_('\u0000delete-pin-photo:' + JSON.stringify([pinId, fileId, generation]));
}

function readPinPhotoCleanup_(pinIds) {
  const receiptSheet = ensureImportReceiptSchemaForSave_();
  const ids = new Set(pinIds);
  const pending = new Map();
  const completed = new Set();
  if (ids.size) {
    readFixedWidthDataRows_(receiptSheet, IMPORT_RECEIPT_COLUMN_COUNT).forEach(function(row, index) {
      if (row[18] !== 'delete-pin-photo' || !ids.has(String(row[19]))) return;
      const receipt = importReceiptFromRow_(row, index + 2);
      const pinId = String(receipt.targetPinId);
      const fileId = String(receipt.cleanupFileId);
      const key = pinPhotoCleanupKey_(pinId, fileId, receipt.itemId);
      if (receipt.idempotencyKey !== key || receipt.payloadHash !== sha256Hex_(key)
          || receipt.mediaKind !== 'photo' || receipt.jobId !== 'photo-cleanup'
          || String(receipt.pinId) !== pinId || !receipt.itemId || !isValidDrivePhotoImportId_(fileId)
          || receipt.fileId || receipt.sourceDriveFileId || receipt.imageUrl) {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'photo cleanup journal changed.', false);
      }
      if (receipt.state === IMPORT_RECEIPT_STATES.COMPLETED) {
        completed.add(pinId);
      } else if (receipt.state === IMPORT_RECEIPT_STATES.CLEANUP_PENDING && !pending.has(pinId)) {
        pending.set(pinId, receipt);
      } else {
        throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'invalid photo cleanup state.', false);
      }
    });
  }
  return { sheet: receiptSheet, pending: pending, completed: completed };
}

// Require an explicit blank for no photo, even when the row is gone and only cleanup remains.
function hasPinDeletePhotoSelection_(data, ids) {
  const expected = data.expectedFileIds;
  return Object.prototype.hasOwnProperty.call(data, 'expectedFileIds')
    && expected && typeof expected === 'object' && !Array.isArray(expected)
    && ids.every(function(id) {
      return Object.prototype.hasOwnProperty.call(expected, id) && typeof expected[id] === 'string';
    });
}

// Under lock, verify current references and original file protection before recording cleanup and deleting rows.
function reservePinPhotoCleanup_(journals, entries, initialProtection) {
  const photos = entries.filter(function(entry) { return entry.fileId; });
  const protection = requirePinPhotoProtection_(photos);
  const sheet = journals.sheet;
  // Keep the previous photo when the user confirms deletion of a newer one.
  const superseded = entries.map(function(entry) {
    const previous = journals.pending.get(entry.pinId);
    return previous && previous.cleanupFileId !== entry.fileId ? previous : null;
  }).filter(Boolean);
  if (superseded.length) {
    markPinCleanupCompleted_(sheet, superseded);
    SpreadsheetApp.flush();
    superseded.forEach(function(receipt) { journals.pending.delete(receipt.pinId); });
    journals.retainedPhotoCount = superseded.length;
  }
  const additions = [];
  photos.forEach(function(entry) {
    if (journals.pending.has(entry.pinId)
        || pinDriveFileIsProtectedSource_(entry, initialProtection)
        || pinDriveFileIsProtectedSource_(entry, protection)) return;
    const pinId = normalizeImportIdentifier_(entry.pinId, 'pinId', IMPORT_ITEM_ID_MAX_LENGTH);
    if (pinId !== entry.pinId) throw new Error('PIN_DELETE_CONFLICT');
    const generation = Utilities.getUuid();
    const key = pinPhotoCleanupKey_(pinId, entry.fileId, generation);
    const now = getImportNow_().toISOString();
    additions.push(importReceiptToRow_({
      idempotencyKey: key, jobId: 'photo-cleanup', itemId: generation, payloadHash: sha256Hex_(key),
      state: IMPORT_RECEIPT_STATES.CLEANUP_PENDING, pinId: pinId, createdAt: now, updatedAt: now,
      mediaKind: 'photo', operationMode: 'delete-pin-photo', targetPinId: pinId, cleanupFileId: entry.fileId
    }));
  });
  if (!additions.length) return;
  appendPinCleanupRows_(sheet, additions);
  const saved = readPinPhotoCleanup_(additions.map(function(row) { return row[19]; }));
  additions.forEach(function(row) {
    const receipt = saved.pending.get(row[19]);
    if (!receipt || receipt.idempotencyKey !== row[0]) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'missing photo cleanup journal.', false);
    }
    journals.pending.set(receipt.pinId, receipt);
  });
}

function appendPinCleanupRows_(sheet, additions) {
  const first = sheet.getLastRow() + 1;
  const max = sheet.getMaxRows();
  const extra = first + additions.length - 1 - max;
  if (extra > 0) sheet.insertRowsAfter(max, extra);
  sheet.getRange(first, 1, additions.length, IMPORT_RECEIPT_COLUMN_COUNT).setValues(additions);
  SpreadsheetApp.flush();
}

// A deletion has work even without media. Keep only a digest of the
// authorized selection, never a session or a client-supplied owner.
function pinDeleteSelectionHash_(context, data, ids, bulk) {
  const versions = bulk ? data.versions : [data];
  if (!Array.isArray(versions) || versions.length !== ids.length || (bulk && data.ids.length !== ids.length)
      || versions.some(v => typeof v?.id !== 'string' || typeof v.expectedUpdatedAt !== 'string')) return '';
  const { memberId, role, scope, groupId } = context.actor;
  return sha256Hex_(JSON.stringify([memberId, role, scope, groupId, bulk, ids,
    versions.map(v => [v.id, v.expectedUpdatedAt, data.expectedFileIds[v.id]])]));
}

function pinRelationKey_(id) {
  return sha256Hex_('\u0000delete-pin-relations:' + id);
}

function pinRelationHash_(id, digest, owner) {
  // Retiring an owner changes only its state. A missing record must have
  // been absent at reservation time too (a manager deleting an old pin).
  return sha256Hex_(JSON.stringify([id, digest,
    owner ? [owner.creatorId, owner.groupId, owner.requestHash] : null]));
}

function readPinRelationCleanup_(context, sheet, ids) {
  const owners = readPinOwners_(context.ss).byId;
  const selected = new Set(ids);
  const records = new Map();
  readFixedWidthDataRows_(sheet, IMPORT_RECEIPT_COLUMN_COUNT).forEach(function(row, index) {
    if (row[18] !== 'delete-pin-relations' || !selected.has(row[19])) return;
    const receipt = importReceiptFromRow_(row, index + 2);
    const id = receipt.targetPinId;
    const owner = owners.get(id);
    if (records.has(id) || receipt.pinId !== id || receipt.jobId !== 'pin-cleanup'
        || receipt.mediaKind !== 'pin' || receipt.idempotencyKey !== pinRelationKey_(id)
        || !/^[a-f0-9]{64}$/.test(receipt.itemId)
        || receipt.payloadHash !== pinRelationHash_(id, receipt.itemId, owner)
        || receipt.fileId || receipt.sourceDriveFileId || receipt.cleanupFileId
        || ![IMPORT_RECEIPT_STATES.CLEANUP_PENDING, IMPORT_RECEIPT_STATES.COMPLETED].includes(receipt.state)
        || (receipt.state === IMPORT_RECEIPT_STATES.COMPLETED && owner && owner.state !== 'deleted')) {
      throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'invalid pin cleanup journal.', false);
    }
    records.set(id, receipt);
  });
  return { records, owners };
}

function reservePinRelations_(context, sheet, ids, data, bulk) {
  if (context.mode === 'legacy' || !ids.length) return;
  const digest = pinDeleteSelectionHash_(context, data, ids, bulk);
  if (!digest) denyPinAccess_();
  const { records, owners } = readPinRelationCleanup_(context, sheet, ids);
  const additions = [];
  const now = getImportNow_().toISOString();
  for (const id of ids) {
    const previous = records.get(id);
    const owner = owners.get(id);
    if (previous?.state === IMPORT_RECEIPT_STATES.COMPLETED || owner?.state === 'deleted'
        || normalizeImportIdentifier_(id, 'pinId', IMPORT_ITEM_ID_MAX_LENGTH) !== id) denyPinAccess_();
    if (previous?.itemId === digest) continue;
    const receipt = {
      idempotencyKey: pinRelationKey_(id), jobId: 'pin-cleanup', itemId: digest,
      payloadHash: pinRelationHash_(id, digest, owner), state: IMPORT_RECEIPT_STATES.CLEANUP_PENDING,
      pinId: id, createdAt: now, updatedAt: now, mediaKind: 'pin',
      operationMode: 'delete-pin-relations', targetPinId: id
    };
    // A failed row deletion can be retried after a fresh selection.
    if (previous) writeImportReceipt_(sheet, { ...receipt, rowNumber: previous.rowNumber });
    else additions.push(importReceiptToRow_(receipt));
  }
  if (additions.length) appendPinCleanupRows_(sheet, additions);
  else SpreadsheetApp.flush();
  const saved = readPinRelationCleanup_(context, sheet, ids).records;
  if (ids.some(id => saved.get(id)?.itemId !== digest || saved.get(id).state !== IMPORT_RECEIPT_STATES.CLEANUP_PENDING)) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'missing pin cleanup journal.', false);
  }
}

function finishPinRelations_(context, sheet, ids) {
  if (!ids.length) return;
  if (context.mode === 'legacy') {
    deletePinRelationsAndCaches_(ids);
    SpreadsheetApp.flush();
    return;
  }
  const { records, owners } = readPinRelationCleanup_(context, sheet, ids);
  const pending = ids.filter(id => records.get(id)?.state === IMPORT_RECEIPT_STATES.CLEANUP_PENDING);
  // Existing media journals may predate the relation journal. Do not
  // infer permission to retire a live owner from a media file alone.
  if (ids.some(id => !records.has(id) && owners.has(id) && owners.get(id).state !== 'deleted')) {
    throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'missing owner evidence.', false);
  }
  const live = new Set(readMapSnapshot_(openMapInfoSheet_()).slice(1).map(row => String(row[MAP_ID_INDEX] || '').trim()));
  if (ids.some(id => live.has(id))) throw new Error('PIN_DELETE_CONFLICT');
  retirePinOwners_(context, pending);
  SpreadsheetApp.flush();
  const retired = readPinOwners_(context.ss).byId;
  if (pending.some(id => owners.has(id) && retired.get(id)?.state !== 'deleted')) throw new Error('PIN_DELETE_CONFLICT');
  deletePinRelationsAndCaches_(ids.filter(id => records.get(id)?.state !== IMPORT_RECEIPT_STATES.COMPLETED));
  if (!pending.length) return;
  markPinCleanupCompleted_(sheet, pending.map(id => records.get(id)));
  SpreadsheetApp.flush();
  const completed = readPinRelationCleanup_(context, sheet, pending).records;
  if (pending.some(id => completed.get(id)?.state !== IMPORT_RECEIPT_STATES.COMPLETED)) throw new Error('PIN_DELETE_CONFLICT');
}

function markPinCleanupCompleted_(sheet, receipts) {
  groupContiguousPinDeleteRows_(receipts).forEach(function(run) {
    sheet.getRange(run.startRow, 5, run.entries.length, 1).setValues(
      run.entries.map(function() { return [IMPORT_RECEIPT_STATES.COMPLETED]; })
    );
  });
}

function completePinPhotoCleanup_(receipts) {
  if (!receipts.length) return;
  withImportReceiptLock_(function() {
    const ids = receipts.map(function(receipt) { return receipt.pinId; });
    const current = readPinPhotoCleanup_(ids);
    // Resolve the row again and update only the state of the matching generation.
    const matches = [];
    receipts.forEach(function(receipt) {
      const found = current.pending.get(receipt.pinId);
      if (found && found.idempotencyKey === receipt.idempotencyKey) {
        matches.push(found);
      } else if (found || !current.completed.has(receipt.pinId)) {
        throw new Error('PIN_DELETE_CONFLICT');
      }
    });
    markPinCleanupCompleted_(current.sheet, matches);
  });
}

// Recheck later if the ID reappears or the read fails.
function pinDeleteFileStillReferenced_(receipt) {
  const fileId = receipt.cleanupFileId;
  const sheet = getRequiredSheet_(SHEET_NAME);
  const headers = checkedPinHeaders_(sheet, SHEET_NAME);
  const rows = readPinDeleteReferences_(sheet, 1, sheet.getLastRow());
  if (!rows.length || rows[0].fileId !== headers[MAP_PHOTO_INDEX] || rows[0].pinId !== headers[MAP_ID_INDEX]
      || rows[0].audioId !== (headers[MAP_AUDIO_INDEX] || '')) {
    throw new Error('PIN_DELETE_CONFLICT');
  }
  let referenced = false;
  for (var i = 1; i < rows.length; i += 1) {
    const row = rows[i];
    if (row.pinId.trim() === receipt.pinId || /^#/.test(row.fileId) || /^#/.test(row.audioId)) {
      throw new Error('PIN_DELETE_CONFLICT');
    }
    if (row.fileId.trim() === fileId || row.audioId.trim() === fileId) referenced = true;
  }
  return referenced;
}

// Outside the lock, recheck protection for each file as references can change during Drive operations.
function cleanupDeletedPinPhoto_(receiptSheet, receipt) {
  const fileId = receipt.cleanupFileId;
  const protection = inspectDriveImportSourceProtection_([{ fileId: fileId }]);
  if (protection.protectAll) return false;
  if (protection.fileIds[fileId]) return true;
  if (protection.uncertainFileIds[fileId] || !protection.managedFileIds[fileId]) return false;
  // Respect protection from other deletions and wait for a fresh read if the row moved.
  const row = receiptSheet.getRange(receipt.rowNumber, 1, 1, IMPORT_RECEIPT_COLUMN_COUNT).getValues()[0];
  if (row[0] !== receipt.idempotencyKey || row[3] !== receipt.payloadHash
      || row[18] !== 'delete-pin-photo' || row[19] !== receipt.pinId || row[20] !== fileId) return false;
  if (row[4] === IMPORT_RECEIPT_STATES.COMPLETED) return true;
  if (row[4] !== IMPORT_RECEIPT_STATES.CLEANUP_PENDING) return false;
  if (pinDeleteFileStillReferenced_(receipt)) return true;
  const file = DriveApp.getFileById(fileId);
  if (!file.isTrashed()) {
    if (pinOperation_?.locked) {
      const root = DriveApp.getFolderById(getMediaDriveRootId_());
      const photos = mediaDriveInspectFolder_(root, MEDIA_DRIVE_NAMES.photos);
      if (!photos || !mediaDriveIsExactDirectChild_(file, photos.getId())) return false;
    }
    pinOperation_?.recheck();
    file.setTrashed(true);
  }
  return true;
}

function drainPinPhotoCleanup_(journals, deletedIds) {
  const receipts = deletedIds.map(function(id) { return journals.pending.get(id); }).filter(Boolean);
  if (!receipts.length) return [];
  const results = new Map();
  const done = receipts.filter(function(receipt) {
    const fileId = receipt.cleanupFileId;
    if (!results.has(fileId)) {
      try {
        results.set(fileId, cleanupDeletedPinPhoto_(journals.sheet, receipt));
      } catch (_error) {
        logPinDeleteStage_(receipt.pinId, 'photo_cleanup_failed');
        results.set(fileId, false);
      }
    }
    return results.get(fileId);
  });
  try {
    completePinPhotoCleanup_(done);
  } catch (_error) {
    // If recording completion failed, check trash again before resuming.
    return receipts.map(function(receipt) { return receipt.pinId; });
  }
  return receipts.filter(function(receipt) { return !results.get(receipt.cleanupFileId); })
    .map(function(receipt) { return receipt.pinId; });
}

function finishPinDelete_(result, mutationError, audio, photos, cleanupIds) {
  // Do not change rows or cleanup records before verifying history and protection.
  if (mutationError && (!photos || mutationError.code === 'PIN_PHOTO_PROTECTION_UNAVAILABLE')) {
    return pinDeletePrecheckFailure_(mutationError);
  }
  if (!mutationError && (!result || !result.ok)) return result;
  // Member recovery must recheck the deletion evidence before touching media.
  if (mutationError && pinOperation_?.locked) throw mutationError;
  // A related write might fail after deletion. Recheck each audio record against the remaining pins.
  const audioDrain = drainPreparedPinDeleteAudioCleanup_(audio, mutationError ? null : cleanupIds);
  if (mutationError) throw mutationError;
  const pendingIds = new Set(drainPinPhotoCleanup_(photos, cleanupIds));
  if (photos.retainedPhotoCount) result.retainedPhotoCount = photos.retainedPhotoCount;
  (audioDrain.pendingIds || []).forEach(function(id) { pendingIds.add(id); });
  if (audio && audio.entries.some(function(entry) { return entry.hadJournal; })) {
    result.cleanupRequired = audioDrain.cleanupRequired;
  }
  if (pendingIds.size) {
    result.cleanupRequired = true;
    result.cleanupPendingIds = cleanupIds.filter(function(id) { return pendingIds.has(id); });
  }
  return result;
}

// Use a separate cleanup entry point so older servers can never interpret a retry as deletion.
function resumePinCleanup(data) {
  const context = requireActionContext_('map.manage', data);
  return withPinOperation_(context, data, 'map.manage', resumePinCleanupRequest_);
}

function resumePinCleanupRequest_(data) {
  const ids = normalizePinDeleteRequestIds_(data.ids);
  if (data.allPending === true ? data.ids !== undefined : !ids.length) {
    return serverFailure_('PIN_CLEANUP_TARGET_INVALID');
  }
  return resumePinCleanup_(data.allPending === true ? null : ids, data);
}

function withPinDeleteLock_(callback) {
  return pinOperation_?.locked ? callback() : withSpreadsheetMutationLock_(callback);
}

function resumePinCleanup_(requestedIds, data) {
  if (pinOperation_?.locked && requestedIds && (!requestedIds.length
      || data.ids.some(id => typeof id !== 'string' || !id || id.trim() !== id))) {
    return serverFailure_('PIN_CLEANUP_TARGET_INVALID');
  }
  let photos;
  let audio;
  let cleanupIds = [];
  let result;
  try {
    result = withPinDeleteLock_(function() {
      const context = requireActionContext_('map.manage', data);
      const receiptSheet = ensureImportReceiptSchemaForSave_();
      const selected = requestedIds && new Set(requestedIds);
      const pending = new Set();
      const unknown = new Set(context.mode === 'members' ? requestedIds : []);
      readFixedWidthDataRows_(receiptSheet, IMPORT_RECEIPT_COLUMN_COUNT).forEach(function(row) {
        if (row[18] !== 'delete-pin-photo' && row[18] !== 'delete-pin-audio'
            && !(context.mode === 'members' && row[18] === 'delete-pin-relations')) return;
        const id = String(row[19] || '');
        if (selected && !selected.has(id)) return;
        unknown.delete(id);
        if (row[4] === IMPORT_RECEIPT_STATES.COMPLETED) return;
        if (!id || id !== id.trim() || String(row[7]) !== id) {
          throw importItemError_('IMPORT_RECEIPT_CORRUPTED', 'invalid cleanup target.', false);
        }
        pending.add(id);
      });
      const rows = readMapSnapshot_(openMapInfoSheet_());
      const liveIds = new Set(rows.slice(1).map(function(row) { return String(row[MAP_ID_INDEX] || '').trim(); }));
      cleanupIds = Array.from(pending).filter(function(id) { return !liveIds.has(id); });
      if (cleanupIds.length) {
        // Resume an interrupted audio reservation only if its pin row is gone.
        photos = readPinPhotoCleanup_(cleanupIds);
        audio = preparePinDeleteAudioCleanup_([], cleanupIds, receiptSheet);
        finishPinRelations_(context, receiptSheet, cleanupIds);
      }
      const failedIds = (requestedIds || Array.from(pending)).filter(id => liveIds.has(id) || unknown.has(id));
      return {
        ok: true, deletedCount: 0, cleanupRequired: false,
        failedIds: failedIds,
        skippedCount: context.mode === 'members' ? failedIds.length : pending.size - cleanupIds.length
      };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    return importItemFailureFromError_(error);
  }
  if (!result.ok) return result;
  if (cleanupIds.length) finishPinDelete_(result, null, audio, photos, cleanupIds);
  result.pendingCount = (result.cleanupPendingIds || []).length;
  result.completedCount = cleanupIds.length - result.pendingCount;
  return result;
}

function deletePin(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', deletePinRequest_);
}

function deletePinRequest_(data) {
  if (!data || !data.id) return { ok: false, error: 'missing id' };
  if (pinOperation_?.locked && (data.cleanupOnly !== undefined || data.allPending !== undefined)) {
    return serverFailure_('PIN_CLEANUP_TARGET_INVALID');
  }

  if (!hasPinDeletePhotoSelection_(data, [data.id])) return serverFailure_('PIN_DELETE_CONFLICT');
  const sheet = openMapInfoSheet_();
  const rows = readMapSnapshot_(sheet);
  const snapshots = buildPinDeleteSnapshots_(rows, [data.id]);
  const snapshot = snapshots[0];
  const pinId = String(data.id);
  const prepared = preparePinDelete_(snapshots, [pinId]);
  if (!prepared.ok) return prepared;
  const audio = prepared.audio;

  let result;
  let mutationError = null;
  let photos;
  try {
    result = withPinDeleteLock_(function() {
      checkedPinHeaders_(sheet, SHEET_NAME);
      const context = requireActionContext_('pin.create', data);
      const currentRows = readMapSnapshot_(sheet);
      const conflict = checkDeleteSelection_(context, data, [pinId], currentRows, false);
      if (conflict) return conflict;
      const current = indexCurrentPinDeleteRows_(currentRows)[pinId];
      photos = readPinPhotoCleanup_([pinId]);
      if (current && (!snapshot || current.duplicate || current.fileId !== snapshot.fileId
          || data.expectedFileIds[current.pinId] !== current.fileId)) {
        logPinDeleteStage_(pinId, snapshot ? 'file_id_conflict' : 'appeared_after_snapshot');
        return serverFailure_('PIN_DELETE_PHOTO_CONFLICT');
      }
      if (current) {
        reservePinRelations_(context, photos.sheet, [pinId], data, false);
        reservePinPhotoCleanup_(photos, [current], prepared.protection);
        const journal = current.audioId && claimPinDeleteAudioCleanup_(audio, pinId, current.audioId);
        if (journal) SpreadsheetApp.flush();
        if (!pinDeleteRowsStillMatch_(sheet, [current])) {
          return serverFailure_('PIN_DELETE_CONFLICT');
        }
        sheet.deleteRow(current.rowNumber);
        SpreadsheetApp.flush();
        if (findMapInfoRowByPinId_(sheet, pinId)) {
          return serverFailure_('PIN_DELETE_CONFLICT');
        }
        if (journal) stagePinDeleteAudioCleanup_(audio, journal);
      }
      finishPinRelations_(context, photos.sheet, [pinId]);
      if (!snapshot && !photos.pending.has(pinId) && !photos.completed.has(pinId)
          && !(audio && audio.entries.some(function(entry) { return entry.hadJournal; }))) {
        return { ok: false, error: 'id not found' };
      }
      return { ok: true };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    mutationError = error;
  }
  return finishPinDelete_(result, mutationError, audio, photos, [pinId]);
}

function bulkDeletePins(data) {
  const context = requireActionContext_('pin.create', data);
  return withPinOperation_(context, data, 'pin.create', bulkDeletePinsRequest_);
}

function bulkDeletePinsRequest_(data) {
  if (!data || !Array.isArray(data.ids) || data.ids.length === 0) {
    return { ok: false, error: 'ids must be a non-empty array' };
  }

  const requestedPinIds = normalizePinDeleteRequestIds_(data.ids);
  if (pinOperation_?.locked && (data.allPending !== undefined
      || (data.cleanupOnly !== undefined && typeof data.cleanupOnly !== 'boolean'))) {
    return serverFailure_('PIN_CLEANUP_TARGET_INVALID');
  }
  if (data.cleanupOnly === true) {
    requireAction_('map.manage', data);
    return resumePinCleanup_(requestedPinIds, data);
  }
  if (!hasPinDeletePhotoSelection_(data, requestedPinIds)) return serverFailure_('PIN_DELETE_CONFLICT');
  const sheet = openMapInfoSheet_();
  const rows = readMapSnapshot_(sheet);
  const snapshots = buildPinDeleteSnapshots_(rows, data.ids);
  const prepared = preparePinDelete_(snapshots, requestedPinIds);
  if (!prepared.ok) return prepared;
  const audio = prepared.audio;

  const failedIdSet = Object.create(null);
  let result;
  let mutationError = null;
  let photos;
  let cleanupIds = [];
  try {
    result = withPinDeleteLock_(function() {
      checkedPinHeaders_(sheet, SHEET_NAME);
      const context = requireActionContext_('pin.create', data);
      const currentRows = readMapSnapshot_(sheet);
      const conflict = checkDeleteSelection_(context, data, requestedPinIds, currentRows, true);
      if (conflict) return conflict;
      const currentById = indexCurrentPinDeleteRows_(currentRows);
      photos = readPinPhotoCleanup_(requestedPinIds);
      const currentEntries = [];
      snapshots.forEach(function(snapshot) {
        const current = currentById[snapshot.pinId];
        if (!current) return;
        if (current.duplicate || current.fileId !== snapshot.fileId
            || data.expectedFileIds[current.pinId] !== current.fileId) {
          failedIdSet[snapshot.pinId] = true;
          logPinDeleteStage_(snapshot.pinId, 'file_id_conflict');
          return;
        }
        currentEntries.push(current);
      });
      reservePinRelations_(context, photos.sheet, requestedPinIds, data, true);
      reservePinPhotoCleanup_(photos, currentEntries, prepared.protection);
      currentEntries.forEach(function(entry) {
        if (entry.audioId) entry.audioJournal = claimPinDeleteAudioCleanup_(audio, entry.pinId, entry.audioId);
      });
      if (currentEntries.some(function(entry) { return entry.audioJournal; })) SpreadsheetApp.flush();
      groupContiguousPinDeleteRows_(currentEntries).forEach(function(run) {
        try {
          if (!pinDeleteRowsStillMatch_(sheet, run.entries)) {
            run.entries.forEach(function(entry) { failedIdSet[entry.pinId] = true; });
            return;
          }
          sheet.deleteRows(run.startRow, run.entries.length);
        } catch (_error) {
          run.entries.forEach(function(entry) {
            logPinDeleteStage_(entry.pinId, 'spreadsheet_delete_failed');
          });
        }
      });

      // Some deletions may have succeeded. Keep related rows for all remaining pins.
      SpreadsheetApp.flush();
      const remaining = currentEntries.length
        ? indexCurrentPinDeleteRows_(readMapSnapshot_(sheet)) : currentById;
      const deleted = currentEntries.filter(function(entry) {
        if (failedIdSet[entry.pinId] || remaining[entry.pinId]) return false;
        if (entry.audioJournal) stagePinDeleteAudioCleanup_(audio, entry.audioJournal);
        return true;
      });
      cleanupIds = requestedPinIds.filter(function(id) { return !failedIdSet[id] && !remaining[id]; });
      finishPinRelations_(context, photos.sheet, cleanupIds);
      const failedIds = snapshots.map(function(snapshot) { return snapshot.pinId; })
        .filter(function(id) { return failedIdSet[id] || remaining[id]; });
      const snapshotIds = new Set(snapshots.map(function(snapshot) { return snapshot.pinId; }));
      requestedPinIds.forEach(function(id) {
        if (!snapshotIds.has(id) && remaining[id]) failedIds.push(id);
      });
      return { ok: true, deletedCount: deleted.length, failedIds: failedIds };
    });
  } catch (error) {
    if (error.message === 'EDIT_ACCESS_DENIED') throw error;
    mutationError = error;
  }
  return finishPinDelete_(result, mutationError, audio, photos, cleanupIds);
}

function getAppSettings(payload) {
  const startedAt = startupTimingNow_();
  try {
    const context = payload && payload.__editToken !== undefined ? requireEditSession_(payload) : null;
    const permissions = accessPermissions_(context);
    if (!context) openDataSpreadsheet_();
    const config = permissions.canChangeSettings ? context.config : {};
    const rootFolderId = extractDriveFolderId_(config.IMAGE_DRIVE_URL || '');
    const response = {
      ok: true,
      permissions,
      rootFolderId: rootFolderId || '',
      rootFolderUrl: rootFolderId ? getDriveFolderUrl_(rootFolderId) : '',
      renameFileWithTitle: PinData.toBooleanSetting(config.RENAME_FILE_WITH_TITLE)
    };
    logStartupGasStage_('getAppSettings', 'total', 'success', startedAt);
    return response;
  } catch (caught) {
    logStartupGasStage_('getAppSettings', 'total', 'failure', startedAt);
    throw caught;
  }
}

function updateAppSettings(data) {
  assertEditToken_(data);
  return withSpreadsheetMutationLock_(function() {
    const { ss } = requireActionContext_('settings', data);
    try {
      const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
      if (!sheet) throw new Error();
      setConfigValue_('RENAME_FILE_WITH_TITLE', data.renameFileWithTitle ? 'true' : 'false', sheet);
    } catch (_error) {
      throw new Error('SETTINGS_UPDATE_FAILED');
    }
    return getAppSettings(data);
  });
}

// ============================================================
// Drive helpers
// ============================================================

function buildFileNameForSave_(title, originalName, shouldSync) {
  return PinData.buildFileNameForSave(title, originalName, shouldSync);
}

function renameDriveFileForTitle_(fileId, title) {
  const file = DriveApp.getFileById(fileId);
  file.setName(buildFileNameForSave_(title, file.getName(), true));
}

function getParentFolderUrlByFileId_(fileId) {
  const parents = DriveApp.getFileById(fileId).getParents();
  if (!parents.hasNext()) return '';
  return getDriveFolderUrl_(parents.next().getId());
}

function enrichPinWithDriveMeta_(pin) {
  const enriched = {};
  Object.keys(pin).forEach(function(key) {
    enriched[key] = pin[key];
  });
  enriched.folderUrl = '';
  return enriched;
}

if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    PinData: PinData,
    listDrivePhotoImportFolder: listDrivePhotoImportFolder,
    readDrivePhotoImportFile: readDrivePhotoImportFile,
    saveMapData: saveMapData,
    saveImportPhotoItem: saveImportPhotoItem,
    updatePinDetails: updatePinDetails,
    movePin: movePin,
    unplacePin: unplacePin,
    bulkUpdatePinMetadata: bulkUpdatePinMetadata,
    bulkUpdatePinStatus: bulkUpdatePinStatus,
    deletePin: deletePin,
    bulkDeletePins: bulkDeletePins,
    createShareLink: createShareLink,
    listShareLinks: listShareLinks,
    setShareLinkEnabled: setShareLinkEnabled,
    deleteShareLink: deleteShareLink,
    getSharedViewData: getSharedViewData,
    getSharedRoadRouteCache: getSharedRoadRouteCache,
    getRouteGroups: getRouteGroups,
    saveRouteGroup: saveRouteGroup,
    deleteRouteGroup: deleteRouteGroup,
    setRoutePins: setRoutePins,
    updateRoutesOrder: updateRoutesOrder,
    getRouteCache: getRouteCache,
    putRouteCache: putRouteCache,
    invalidateRouteCacheForPin: invalidateRouteCacheForPin,
    invalidateRouteCacheForRoute: invalidateRouteCacheForRoute,
    setupSheet: setupSheet
  };
}

var MEDIA_DRIVE_NAMES = Object.freeze({
  photos: 'photos',
  audio: 'audio',
  original: 'original',
  guide: 'Place files directly here.txt'
});
const MEDIA_GUIDE_NAMES_ = [MEDIA_DRIVE_NAMES.guide, 'ここに直接ファイルを入れてください.txt'];
var DRIVE_AUDIO_MAX_BYTES = 15 * 1024 * 1024;
var MANAGED_AUDIO_MIN_BYTES = 1024;
var MANAGED_AUDIO_MAX_BYTES = 4 * 1024 * 1024;

var DRIVE_MEDIA_ERROR_MESSAGES = Object.freeze({
  DRIVE_MEDIA_ACCESS_DENIED: 'server.error.DRIVE_MEDIA_ACCESS_DENIED',
  DRIVE_MEDIA_ROOT_MISSING: 'server.error.DRIVE_MEDIA_ROOT_MISSING',
  DRIVE_MEDIA_KIND_INVALID: 'server.error.DRIVE_MEDIA_KIND_INVALID',
  DRIVE_MEDIA_STRUCTURE_AMBIGUOUS: 'server.error.DRIVE_MEDIA_STRUCTURE_AMBIGUOUS',
  DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT: 'server.error.DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT',
  DRIVE_MEDIA_STRUCTURE_PARENT_INVALID: 'server.error.DRIVE_MEDIA_STRUCTURE_PARENT_INVALID',
  DRIVE_MEDIA_STRUCTURE_FAILED: 'server.error.DRIVE_MEDIA_STRUCTURE_FAILED',
  DRIVE_MEDIA_INBOX_READ_FAILED: 'server.error.DRIVE_MEDIA_INBOX_READ_FAILED',
  DRIVE_MEDIA_INBOX_TOO_LARGE: 'server.error.DRIVE_MEDIA_INBOX_TOO_LARGE',
  DRIVE_AUDIO_FILE_ID_INVALID: 'server.error.DRIVE_AUDIO_FILE_ID_INVALID',
  DRIVE_AUDIO_FILE_NOT_FOUND: 'server.error.DRIVE_AUDIO_FILE_NOT_FOUND',
  DRIVE_AUDIO_FILE_OUTSIDE_INBOX: 'server.error.DRIVE_AUDIO_FILE_OUTSIDE_INBOX',
  DRIVE_AUDIO_FILE_TYPE_UNSUPPORTED: 'server.error.DRIVE_AUDIO_FILE_TYPE_UNSUPPORTED',
  DRIVE_AUDIO_FILE_EMPTY: 'server.error.DRIVE_AUDIO_FILE_EMPTY',
  DRIVE_AUDIO_FILE_TOO_LARGE: 'server.error.DRIVE_AUDIO_FILE_TOO_LARGE',
  DRIVE_AUDIO_FILE_READ_FAILED: 'server.error.DRIVE_AUDIO_FILE_READ_FAILED'
});

function mediaDriveHasOwn_(value, key) {
  return !!value && Object.prototype.hasOwnProperty.call(value, key);
}

function mediaDriveError_(code) {
  var error = new Error(code);
  error.code = code;
  return error;
}

function mediaDriveFailure_(code) {
  var safeCode = mediaDriveHasOwn_(DRIVE_MEDIA_ERROR_MESSAGES, code)
    ? code : 'DRIVE_MEDIA_STRUCTURE_FAILED';
  return {
    ok: false,
    errorCode: safeCode,
    error: translate_(DRIVE_MEDIA_ERROR_MESSAGES[safeCode])
  };
}

function mediaDriveFailureFromError_(error, fallbackCode) {
  var code = fallbackCode;
  try {
    if (error && mediaDriveHasOwn_(error, 'code')
        && mediaDriveHasOwn_(DRIVE_MEDIA_ERROR_MESSAGES, error.code)) {
      code = error.code;
    }
  } catch (_error) {
    code = fallbackCode;
  }
  return mediaDriveFailure_(code);
}

function assertMediaDriveEditToken_(payload) {
  try {
    assertEditToken_(payload);
  } catch (_error) {
    throw mediaDriveError_('DRIVE_MEDIA_ACCESS_DENIED');
  }
}

function getMediaDriveRootId_() {
  var rootFolderId = getRootFolderId_();
  if (!isValidDrivePhotoImportId_(rootFolderId)) {
    throw mediaDriveError_('DRIVE_MEDIA_ROOT_MISSING');
  }
  return String(rootFolderId);
}

function mediaDriveDirectParentIds_(item) {
  var ids = [];
  var parents = item.getParents();
  while (parents.hasNext()) ids.push(String(parents.next().getId()));
  return ids;
}

function mediaDriveIsExactDirectChild_(item, parentId) {
  var ids = mediaDriveDirectParentIds_(item);
  return ids.length === 1 && ids[0] === String(parentId);
}

function mediaDriveIsActive_(item) {
  return !!item && typeof item.isTrashed === 'function' && !item.isTrashed();
}

function mediaDriveInspectFolder_(parent, name) {
  var parentId = String(parent.getId());
  var fileMatches = [];
  var files = parent.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    if (!mediaDriveIsActive_(file) || String(file.getName()) !== name) continue;
    if (!mediaDriveIsExactDirectChild_(file, parentId)) {
      throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
    }
    fileMatches.push(file);
  }
  if (fileMatches.length) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT');

  var matches = [];
  var folders = parent.getFolders();
  while (folders.hasNext()) {
    var folder = folders.next();
    if (!mediaDriveIsActive_(folder) || String(folder.getName()) !== name) continue;
    if (!mediaDriveIsExactDirectChild_(folder, parentId)) {
      throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
    }
    matches.push(folder);
    if (matches.length > 1) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_AMBIGUOUS');
  }
  return matches.length === 1 ? matches[0] : null;
}

function mediaDriveCreateFolder_(parent, name) {
  var parentId = String(parent.getId());
  var created = parent.createFolder(name);
  if (!mediaDriveIsActive_(created)
      || String(created.getName()) !== name
      || !isValidDrivePhotoImportId_(String(created.getId()))
      || !mediaDriveIsExactDirectChild_(created, parentId)) {
    throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
  }
  return created;
}

function mediaDriveInspectGuide_(rootFolder) {
  var rootId = String(rootFolder.getId());
  var folderMatches = [];
  var folders = rootFolder.getFolders();
  while (folders.hasNext()) {
    var folder = folders.next();
    if (mediaDriveIsActive_(folder) && MEDIA_GUIDE_NAMES_.includes(String(folder.getName()))) {
      folderMatches.push(folder);
    }
  }
  if (folderMatches.length) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT');

  var matches = [];
  for (const name of MEDIA_GUIDE_NAMES_) {
    var files = rootFolder.getFilesByName(name);
    while (files.hasNext()) {
      var file = files.next();
      if (!mediaDriveIsActive_(file)) continue;
      if (!mediaDriveIsExactDirectChild_(file, rootId)) {
        throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
      }
      matches.push(file);
      if (matches.length > 1) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_AMBIGUOUS');
    }
  }
  return matches.length === 1 ? matches[0] : null;
}

function mediaDriveCreateGuide_(rootFolder) {
  var rootId = String(rootFolder.getId());
  var blob = Utilities.newBlob([], 'text/plain', MEDIA_DRIVE_NAMES.guide);
  var created = rootFolder.createFile(blob);
  if (!mediaDriveIsActive_(created)
      || String(created.getName()) !== MEDIA_DRIVE_NAMES.guide
      || !mediaDriveIsExactDirectChild_(created, rootId)) {
    throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
  }
  return created;
}

function mediaDriveInspectStructure_(rootFolder) {
  var photosFolder = mediaDriveInspectFolder_(rootFolder, MEDIA_DRIVE_NAMES.photos);
  var audioFolder = mediaDriveInspectFolder_(rootFolder, MEDIA_DRIVE_NAMES.audio);
  var originalFolder = mediaDriveInspectFolder_(rootFolder, MEDIA_DRIVE_NAMES.original);
  var guideFile = mediaDriveInspectGuide_(rootFolder);
  var originalPhotosFolder = null;
  var originalAudioFolder = null;
  if (originalFolder) {
    originalPhotosFolder = mediaDriveInspectFolder_(originalFolder, MEDIA_DRIVE_NAMES.photos);
    originalAudioFolder = mediaDriveInspectFolder_(originalFolder, MEDIA_DRIVE_NAMES.audio);
  }
  return {
    photosFolder: photosFolder,
    audioFolder: audioFolder,
    originalFolder: originalFolder,
    originalPhotosFolder: originalPhotosFolder,
    originalAudioFolder: originalAudioFolder,
    guideFile: guideFile
  };
}

function mediaDriveCreateMissingStructure_(rootFolder, inspected) {
  var photosFolder = inspected.photosFolder
    || mediaDriveCreateFolder_(rootFolder, MEDIA_DRIVE_NAMES.photos);
  var audioFolder = inspected.audioFolder
    || mediaDriveCreateFolder_(rootFolder, MEDIA_DRIVE_NAMES.audio);
  var originalFolder = inspected.originalFolder
    || mediaDriveCreateFolder_(rootFolder, MEDIA_DRIVE_NAMES.original);
  var originalPhotosFolder = inspected.originalPhotosFolder
    || mediaDriveCreateFolder_(originalFolder, MEDIA_DRIVE_NAMES.photos);
  var originalAudioFolder = inspected.originalAudioFolder
    || mediaDriveCreateFolder_(originalFolder, MEDIA_DRIVE_NAMES.audio);
  var guideFile = inspected.guideFile || mediaDriveCreateGuide_(rootFolder);
  return {
    photosFolder: photosFolder,
    audioFolder: audioFolder,
    originalFolder: originalFolder,
    originalPhotosFolder: originalPhotosFolder,
    originalAudioFolder: originalAudioFolder,
    guideFile: guideFile
  };
}

function mediaDriveStructureIds_(rootId, inspected) {
  if (!inspected.photosFolder || !inspected.audioFolder || !inspected.originalFolder
      || !inspected.originalPhotosFolder || !inspected.originalAudioFolder
      || !inspected.guideFile) {
    throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
  }
  return {
    root: rootId,
    photos: String(inspected.photosFolder.getId()),
    audio: String(inspected.audioFolder.getId()),
    original: String(inspected.originalFolder.getId()),
    originalPhotos: String(inspected.originalPhotosFolder.getId()),
    originalAudio: String(inspected.originalAudioFolder.getId())
  };
}

function withMediaDriveStructureLock_(callback) {
  var lock = LockService.getScriptLock();
  var acquired = false;
  try {
    acquired = lock.tryLock(SPREADSHEET_MUTATION_LOCK_TIMEOUT_MS);
    if (!acquired) throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_FAILED');
    return callback();
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function mediaDriveAddOwner_(owners, fileId, pinId) {
  var normalizedFileId = String(fileId || '');
  var normalizedPinId = String(pinId || '');
  if (!isValidDrivePhotoImportId_(normalizedFileId) || !normalizedPinId) return;
  if (!mediaDriveHasOwn_(owners, normalizedFileId)) owners[normalizedFileId] = Object.create(null);
  owners[normalizedFileId][normalizedPinId] = true;
}

function getMediaDriveAssociations_() {
  var result = {
    managedPhotoIds: new Set(),
    managedAudioIds: new Set(),
    completedSourceIds: new Set(),
    photoOwners: Object.create(null)
  };
  try {
    var spreadsheet = openDataSpreadsheet_();
    var mapRows = readMapSnapshot_(openMapInfoSheet_(spreadsheet));
    mapRows.slice(1).forEach(function(row) {
      var pinId = String(row[MAP_ID_INDEX] || '');
      var photoId = String(row[MAP_PHOTO_INDEX] || '');
      var audioId = String(row[MAP_AUDIO_INDEX] || '');
      if (isValidDrivePhotoImportId_(photoId)) {
        result.managedPhotoIds.add(photoId);
        mediaDriveAddOwner_(result.photoOwners, photoId, pinId);
      }
      if (isValidDrivePhotoImportId_(audioId)) result.managedAudioIds.add(audioId);
    });

    var receiptSheet = spreadsheet.getSheetByName(IMPORT_RECEIPTS_SHEET_NAME);
    if (receiptSheet) {
      var receiptRows = receiptSheet.getDataRange().getValues();
      if (receiptRows.length) {
        var receiptHeaders = receiptRows[0].map(String);
        var stateColumn = receiptHeaders.indexOf('state');
        var pinIdColumn = receiptHeaders.indexOf('pinId');
        var fileIdColumn = receiptHeaders.indexOf('fileId');
        var sourceIdColumn = receiptHeaders.indexOf('sourceDriveFileId');
        var kindColumn = receiptHeaders.indexOf('mediaKind');
        receiptRows.slice(1).forEach(function(row) {
          if (stateColumn < 0 || String(row[stateColumn] || '') !== 'completed') return;
          var kind = kindColumn >= 0 ? String(row[kindColumn] || '') : '';
          var fileId = fileIdColumn >= 0 ? String(row[fileIdColumn] || '') : '';
          var sourceId = sourceIdColumn >= 0 ? String(row[sourceIdColumn] || '') : '';
          var pinId = pinIdColumn >= 0 ? String(row[pinIdColumn] || '') : '';
          if (isValidDrivePhotoImportId_(sourceId)) result.completedSourceIds.add(sourceId);
          if (kind === 'audio') {
            if (isValidDrivePhotoImportId_(fileId)) result.managedAudioIds.add(fileId);
          } else if (isValidDrivePhotoImportId_(fileId)) {
            result.managedPhotoIds.add(fileId);
            mediaDriveAddOwner_(result.photoOwners, fileId, pinId);
          }
        });
      }
    }
    return result;
  } catch (_error) {
    throw mediaDriveError_('DRIVE_MEDIA_INBOX_READ_FAILED');
  }
}

function migrateLegacyManagedPhotos_(rootFolder, photosFolder, associations) {
  var rootId = String(rootFolder.getId());
  var files = rootFolder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    if (!mediaDriveIsActive_(file)) continue;
    var fileId = String(file.getId());
    var owners = associations.photoOwners[fileId];
    if (!owners || Object.keys(owners).length !== 1) continue;
    if (!mediaDriveIsExactDirectChild_(file, rootId)) continue;
    var classification = classifyDrivePhotoImportFile_({
      name: String(file.getName()),
      type: String(file.getMimeType())
    });
    if (!classification.supported || classification.kind !== 'jpeg') continue;
    file.moveTo(photosFolder);
    if (!mediaDriveIsExactDirectChild_(file, String(photosFolder.getId()))) {
      throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_PARENT_INVALID');
    }
  }
}

function ensureMediaDriveStructure_(payload) {
  var rootId = getMediaDriveRootId_();
  try {
    if (pinOperation_?.locked) {
      pinOperation_.recheck();
      const root = DriveApp.getFolderById(rootId);
      if (!mediaDriveIsActive_(root) || String(root.getId()) !== rootId) throw mediaDriveError_('DRIVE_MEDIA_ROOT_MISSING');
      return mediaDriveStructureIds_(rootId, mediaDriveInspectStructure_(root));
    }
    return withMediaDriveStructureLock_(function() {
      if (payload) assertMediaDriveEditToken_(payload);
      pinOperation_?.recheck();
      var rootFolder = DriveApp.getFolderById(rootId);
      if (!mediaDriveIsActive_(rootFolder) || String(rootFolder.getId()) !== rootId) {
        throw mediaDriveError_('DRIVE_MEDIA_ROOT_MISSING');
      }
      var inspected = mediaDriveInspectStructure_(rootFolder);
      var associations = getMediaDriveAssociations_();
      mediaDriveCreateMissingStructure_(rootFolder, inspected);
      var verified = mediaDriveInspectStructure_(rootFolder);
      var structure = mediaDriveStructureIds_(rootId, verified);
      migrateLegacyManagedPhotos_(rootFolder, verified.photosFolder, associations);
      return structure;
    });
  } catch (error) {
    if (error && mediaDriveHasOwn_(DRIVE_MEDIA_ERROR_MESSAGES, error.code)) throw error;
    throw mediaDriveError_('DRIVE_MEDIA_STRUCTURE_FAILED');
  }
}

function ensureMediaDriveStructure(payload) {
  try {
    assertMediaDriveEditToken_(payload);
    ensureMediaDriveStructure_(payload);
    return { ok: true };
  } catch (error) {
    return mediaDriveFailureFromError_(error, 'DRIVE_MEDIA_STRUCTURE_FAILED');
  }
}

function classifyDriveAudioImportFile_(value) {
  var name = value && typeof value.name === 'string' ? value.name : '';
  var type = value && typeof value.type === 'string' ? value.type.trim().toLowerCase() : '';
  var extension = drivePhotoImportExtensionOf_(name);
  var expected = {
    m4a: { kind: 'm4a', mimeType: 'audio/mp4' },
    mp3: { kind: 'mp3', mimeType: 'audio/mpeg' },
    wav: { kind: 'wav', mimeType: 'audio/wav' }
  }[extension];
  if (!expected || type !== expected.mimeType) {
    return { supported: false, kind: '', normalizedMimeType: '' };
  }
  return { supported: true, kind: expected.kind, normalizedMimeType: expected.mimeType };
}

function classifyDriveMediaImportFile_(mediaKind, value) {
  return mediaKind === 'audio'
    ? classifyDriveAudioImportFile_(value)
    : classifyDrivePhotoImportFile_(value);
}

function resolveDriveMediaKind_(payload) {
  if (!payload || typeof payload !== 'object' || Array.isArray(payload)
      || !mediaDriveHasOwn_(payload, 'mediaKind')
      || (payload.mediaKind !== 'photo' && payload.mediaKind !== 'audio')) {
    throw mediaDriveError_('DRIVE_MEDIA_KIND_INVALID');
  }
  return payload.mediaKind;
}

function listDriveMediaInbox(payload) {
  try {
    assertMediaDriveEditToken_(payload);
    var mediaKind = resolveDriveMediaKind_(payload);
    var structure = requireActionContext_('settings', payload).mode === 'legacy'
      ? ensureMediaDriveStructure_(payload) : { root: getMediaDriveRootId_() };
    var rootFolder = DriveApp.getFolderById(structure.root);
    var associations = getMediaDriveAssociations_();
    var excludedManagedIds = mediaKind === 'audio'
      ? associations.managedAudioIds : associations.managedPhotoIds;
    var items = [];
    var scannedEntries = 0;
    var files = rootFolder.getFiles();
    while (files.hasNext()) {
      var file = files.next();
      if (MEDIA_GUIDE_NAMES_.includes(String(file.getName()))) continue;
      scannedEntries += 1;
      if (scannedEntries > DRIVE_PHOTO_IMPORT_MAX_FOLDER_ENTRIES) {
        throw mediaDriveError_('DRIVE_MEDIA_INBOX_TOO_LARGE');
      }
      if (!mediaDriveIsActive_(file) || !mediaDriveIsExactDirectChild_(file, structure.root)) continue;
      var id = String(file.getId());
      var name = String(file.getName());
      var mimeType = String(file.getMimeType());
      var sizeBytes = Number(file.getSize());
      if (excludedManagedIds.has(id) || associations.completedSourceIds.has(id)
          || mimeType === DRIVE_PHOTO_IMPORT_SHORTCUT_MIME) continue;
      var classification = classifyDriveMediaImportFile_(mediaKind, { name: name, type: mimeType });
      var modifiedAt = drivePhotoImportModifiedAt_(file);
      if (!isValidDrivePhotoImportId_(id)
          || !isValidDrivePhotoImportFileName_(name)
          || !classification.supported
          || !Number.isSafeInteger(sizeBytes)
          || sizeBytes <= 0
          || sizeBytes > DRIVE_AUDIO_MAX_BYTES
          || !modifiedAt) continue;
      items.push({
        id: id,
        name: name,
        mimeType: classification.normalizedMimeType,
        sizeBytes: sizeBytes,
        modifiedAt: modifiedAt,
        kind: classification.kind
      });
    }
    drivePhotoImportSort_(items);
    return { ok: true, items: items };
  } catch (error) {
    return mediaDriveFailureFromError_(error, 'DRIVE_MEDIA_INBOX_READ_FAILED');
  }
}

function driveMediaReadCodes_(mediaKind) {
  return mediaKind === 'audio' ? {
    invalid: 'DRIVE_AUDIO_FILE_ID_INVALID',
    missing: 'DRIVE_AUDIO_FILE_NOT_FOUND',
    outside: 'DRIVE_AUDIO_FILE_OUTSIDE_INBOX',
    unsupported: 'DRIVE_AUDIO_FILE_TYPE_UNSUPPORTED',
    empty: 'DRIVE_AUDIO_FILE_EMPTY',
    large: 'DRIVE_AUDIO_FILE_TOO_LARGE',
    failed: 'DRIVE_AUDIO_FILE_READ_FAILED'
  } : {
    invalid: 'DRIVE_IMPORT_FILE_ID_INVALID',
    missing: 'DRIVE_IMPORT_FILE_NOT_FOUND',
    outside: 'DRIVE_IMPORT_FILE_OUTSIDE_ROOT',
    unsupported: 'DRIVE_IMPORT_FILE_TYPE_UNSUPPORTED',
    empty: 'DRIVE_IMPORT_FILE_READ_FAILED',
    large: 'DRIVE_IMPORT_FILE_TOO_LARGE',
    failed: 'DRIVE_IMPORT_FILE_READ_FAILED'
  };
}

function readDriveMediaImportFile_(payload, mediaKind) {
  var codes = driveMediaReadCodes_(mediaKind);
  try {
    try {
      assertEditToken_(payload);
    } catch (_error) {
      if (mediaKind === 'audio') throw mediaDriveError_('DRIVE_MEDIA_ACCESS_DENIED');
      throw drivePhotoImportError_('DRIVE_IMPORT_ACCESS_DENIED');
    }
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)
        || !mediaDriveHasOwn_(payload, 'fileId')
        || !isValidDrivePhotoImportId_(payload.fileId)) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.invalid) : drivePhotoImportError_(codes.invalid);
    }
    var structure = requireActionContext_('settings', payload).mode === 'legacy'
      ? ensureMediaDriveStructure_(payload) : { root: getMediaDriveRootId_() };
    var associations = getMediaDriveAssociations_();
    var managedIds = mediaKind === 'audio'
      ? associations.managedAudioIds : associations.managedPhotoIds;
    if (managedIds.has(String(payload.fileId))
        || associations.completedSourceIds.has(String(payload.fileId))) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.outside) : drivePhotoImportError_(codes.outside);
    }
    var file;
    try {
      file = DriveApp.getFileById(payload.fileId);
    } catch (_error) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.missing) : drivePhotoImportError_(codes.missing);
    }
    if (!mediaDriveIsActive_(file)) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.missing) : drivePhotoImportError_(codes.missing);
    }
    var id = String(file.getId());
    var name = String(file.getName());
    var mimeType = String(file.getMimeType());
    var classification = classifyDriveMediaImportFile_(mediaKind, { name: name, type: mimeType });
    if (!classification.supported || mimeType === DRIVE_PHOTO_IMPORT_SHORTCUT_MIME) {
      throw mediaKind === 'audio'
        ? mediaDriveError_(codes.unsupported) : drivePhotoImportError_(codes.unsupported);
    }
    if (!mediaDriveIsExactDirectChild_(file, structure.root)) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.outside) : drivePhotoImportError_(codes.outside);
    }
    var modifiedAt = drivePhotoImportModifiedAt_(file);
    if (id !== payload.fileId || !isValidDrivePhotoImportFileName_(name) || !modifiedAt) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.failed) : drivePhotoImportError_(codes.failed);
    }
    var bytes;
    try {
      bytes = file.getBlob().getBytes();
    } catch (_error) {
      throw mediaKind === 'audio' ? mediaDriveError_(codes.failed) : drivePhotoImportError_(codes.failed);
    }
    var sizeBytes = bytes && Number.isSafeInteger(bytes.length) ? bytes.length : -1;
    if (sizeBytes <= 0) {
      bytes = null;
      throw mediaKind === 'audio' ? mediaDriveError_(codes.empty) : drivePhotoImportError_(codes.empty);
    }
    if (sizeBytes > DRIVE_AUDIO_MAX_BYTES) {
      bytes = null;
      throw mediaKind === 'audio' ? mediaDriveError_(codes.large) : drivePhotoImportError_(codes.large);
    }
    var base64;
    try {
      base64 = Utilities.base64Encode(bytes);
    } catch (_error) {
      bytes = null;
      throw mediaKind === 'audio' ? mediaDriveError_(codes.failed) : drivePhotoImportError_(codes.failed);
    }
    bytes = null;
    return {
      ok: true,
      file: {
        id: id,
        name: name,
        mimeType: classification.normalizedMimeType,
        sizeBytes: sizeBytes,
        modifiedAt: modifiedAt,
        kind: classification.kind,
        base64: base64
      }
    };
  } catch (error) {
    return mediaKind === 'audio'
      ? mediaDriveFailureFromError_(error, codes.failed)
      : drivePhotoImportFailureFromError_(error, codes.failed);
  }
}

function readDriveAudioImportFile(payload) {
  return readDriveMediaImportFile_(payload, 'audio');
}

function audioStorageImportError_(code, message, retryable) {
  if (typeof importItemError_ === 'function') {
    return importItemError_(code, message, retryable === true);
  }
  var error = new Error(String(message || code || 'Audio storage failed.'));
  error.code = String(code || 'AUDIO_STORAGE_FAILED');
  error.retryable = retryable === true;
  return error;
}

function audioStorageStructureForRead_() {
  var rootId = getMediaDriveRootId_();
  try {
    var rootFolder = DriveApp.getFolderById(rootId);
    if (!mediaDriveIsActive_(rootFolder) || String(rootFolder.getId()) !== rootId) {
      throw new Error('media root is unavailable');
    }
    var audioFolder = mediaDriveInspectFolder_(rootFolder, MEDIA_DRIVE_NAMES.audio);
    if (!audioFolder) throw new Error('managed audio folder is unavailable');
    return { root: rootId, audio: String(audioFolder.getId()) };
  } catch (_error) {
    throw audioStorageImportError_(
      'PIN_AUDIO_NOT_FOUND',
      'pin audio is unavailable.',
      false
    );
  }
}

function audioStorageStructureForImport_() {
  if (getRequiredSheet_(SHEET_NAME).getLastColumn() < MAP_INFO_COLUMN_COUNT) {
    throw audioStorageImportError_('INVALID_IMPORT_PAYLOAD', 'Run setup before importing audio.', false);
  }
  try {
    return ensureMediaDriveStructure_();
  } catch (error) {
    var code = error && typeof error.code === 'string'
      ? String(error.code) : 'DRIVE_MEDIA_STRUCTURE_FAILED';
    throw audioStorageImportError_(code, 'media Drive structure is unavailable.', true);
  }
}

function audioStorageFileIsDirectManaged_(file, structure) {
  return !!file
    && mediaDriveIsActive_(file)
    && String(file.getMimeType()) === 'audio/mpeg'
    && mediaDriveIsExactDirectChild_(file, String(structure && structure.audio || ''));
}

function validateAudioDriveSourceForImport_(sourceDriveFileId, structure) {
  var sourceId = String(sourceDriveFileId || '');
  if (!isValidDrivePhotoImportId_(sourceId)) {
    throw audioStorageImportError_('IMPORT_AUDIO_SOURCE_INVALID', 'audio source is invalid.', false);
  }
  try {
    var associations = getMediaDriveAssociations_();
    if (associations.managedAudioIds.has(sourceId)
        || associations.completedSourceIds.has(sourceId)) {
      throw audioStorageImportError_(
        'DRIVE_SOURCE_ALREADY_LINKED',
        'audio source is already linked.',
        false
      );
    }
    var file = DriveApp.getFileById(sourceId);
    var name = String(file.getName());
    var mimeType = String(file.getMimeType());
    var sizeBytes = Number(file.getSize());
    var classification = classifyDriveAudioImportFile_({ name: name, type: mimeType });
    if (!mediaDriveIsActive_(file)
        || String(file.getId()) !== sourceId
        || !mediaDriveIsExactDirectChild_(file, String(structure && structure.root || ''))
        || !isValidDrivePhotoImportFileName_(name)
        || !classification.supported
        || !Number.isSafeInteger(sizeBytes)
        || sizeBytes <= 0
        || sizeBytes > DRIVE_AUDIO_MAX_BYTES) {
      throw audioStorageImportError_('IMPORT_AUDIO_SOURCE_INVALID', 'audio source is invalid.', false);
    }
    return { file: file, fileId: sourceId };
  } catch (error) {
    if (error && typeof error.code === 'string') throw error;
    throw audioStorageImportError_(
      'IMPORT_AUDIO_SOURCE_CHECK_FAILED',
      'audio source could not be verified.',
      true
    );
  }
}

function resolveManagedAudioFile_(receipt, normalized, structure) {
  var audioFolderId = String(structure && structure.audio || '');
  var audioFolder;
  try {
    audioFolder = DriveApp.getFolderById(audioFolderId);
    var file = null;
    var created = false;
    if (String(receipt.fileId || '')) {
      file = DriveApp.getFileById(String(receipt.fileId));
      if (!audioStorageFileIsDirectManaged_(file, structure)) {
        throw audioStorageImportError_(
          'IMPORT_AUDIO_FILE_INVALID',
          'managed audio file is invalid.',
          false
        );
      }
    } else {
      var matches = [];
      var iterator = audioFolder.getFilesByName(String(receipt.tempFileName || ''));
      while (iterator.hasNext() && matches.length < 2) matches.push(iterator.next());
      if (matches.length > 1) {
        throw audioStorageImportError_(
          'IMPORT_RECEIPT_CORRUPTED',
          'multiple managed audio files exist.',
          false
        );
      }
      if (matches.length === 1) {
        file = matches[0];
      } else {
        pinOperation_?.recheck();
        file = audioFolder.createFile(Utilities.newBlob(
          normalized.audioBytes,
          'audio/mpeg',
          String(receipt.tempFileName || '')
        ));
        created = true;
      }
    }
    if (!audioStorageFileIsDirectManaged_(file, structure)
        || String(file.getId()) === String(normalized.sourceDriveFileId || '')) {
      throw audioStorageImportError_(
        'IMPORT_AUDIO_FILE_INVALID',
        'managed audio file could not be verified.',
        false
      );
    }
    return {
      file: file,
      fileId: String(file.getId()),
      created: created,
      parentFolderId: audioFolderId
    };
  } catch (error) {
    if (error && typeof error.code === 'string') throw error;
    throw audioStorageImportError_(
      'IMPORT_AUDIO_FILE_SAVE_FAILED',
      'managed audio file could not be saved.',
      true
    );
  }
}

function archiveAudioDriveSourceIfPending_(sourceDriveFileId, structure) {
  var sourceId = String(sourceDriveFileId || '');
  if (!sourceId) return { moved: false };
  try {
    var file = DriveApp.getFileById(sourceId);
    if (!file || file.isTrashed() || String(file.getId()) !== sourceId) {
      return { moved: false };
    }
    if (mediaDriveIsExactDirectChild_(file, String(structure.originalAudio || ''))) {
      return { moved: false };
    }
    if (!mediaDriveIsExactDirectChild_(file, String(structure.root || ''))) {
      throw audioStorageImportError_(
        'IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED',
        'audio source archive location is invalid.',
        true
      );
    }
    validateAudioDriveSourceForImport_(sourceId, structure);
    pinOperation_?.recheck();
    file.moveTo(DriveApp.getFolderById(String(structure.originalAudio || '')));
    if (!mediaDriveIsExactDirectChild_(file, String(structure.originalAudio || ''))) {
      throw new Error('audio source archive could not be verified');
    }
    return { moved: true };
  } catch (error) {
    if (error && error.code === 'IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED') throw error;
    throw audioStorageImportError_(
      'IMPORT_AUDIO_SOURCE_ARCHIVE_FAILED',
      'audio source could not be archived.',
      true
    );
  }
}

function managedAudioHasLiveReference_(fileId) {
  var targetId = String(fileId || '');
  var sheet = openMapInfoSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  return sheet.getRange(2, MAP_PHOTO_INDEX + 1, lastRow - 1, MAP_AUDIO_INDEX - MAP_PHOTO_INDEX + 1)
    .getValues().some(function(row) {
      return String(row[0] || '').trim() === targetId
        || String(row[MAP_AUDIO_INDEX - MAP_PHOTO_INDEX] || '').trim() === targetId;
    });
}

function trashManagedAudioFileIfOwned_(fileId, structure) {
  var targetId = String(fileId || '');
  if (!targetId || managedAudioHasLiveReference_(targetId)) return false;
  try {
    var file = DriveApp.getFileById(targetId);
    if (file.isTrashed()) return true;
    if (!audioStorageFileIsDirectManaged_(file, structure)) return false;
    pinOperation_?.recheck();
    file.setTrashed(true);
    return true;
  } catch (error) {
    throw audioStorageImportError_(
      'IMPORT_AUDIO_CLEANUP_FAILED',
      'managed audio cleanup failed.',
      true
    );
  }
}

function isPinPhotoReadMimeType_(mimeType) {
  return mimeType === 'image/jpeg'
    || mimeType === 'image/png'
    || mimeType === 'image/gif'
    || mimeType === 'image/webp';
}

function readPinPhotoFileBlob_(file, photos) {
  if (photos && !mediaDriveIsExactDirectChild_(file, photos.getId())) throw new Error('unmanaged photo');
  var mimeType = String(file.getMimeType() || '').toLowerCase();
  var sizeBytes = Number(file.getSize());
  if (file.isTrashed()
      || !isPinPhotoReadMimeType_(mimeType)
      || !Number.isSafeInteger(sizeBytes)
      || sizeBytes < 1
      || sizeBytes > DRIVE_PHOTO_IMPORT_MAX_FILE_BYTES) {
    throw new Error('pin photo validation failed');
  }
  return file.getBlob();
}

function readPinPhotoBlobByPinId_(pinId, managedOnly) {
  var normalizedPinId = String(pinId || '');
  if (!normalizedPinId) {
    throw importItemError_('PIN_PHOTO_NOT_FOUND', 'pin photo is unavailable.', false);
  }
  var target = findMapInfoRowByPinId_(openMapInfoSheet_(), normalizedPinId);
  var fileId = target ? String(target.row[6] || '') : '';
  if (!fileId || String(target.row[MAP_ID_INDEX]) !== normalizedPinId) {
    throw importItemError_('PIN_PHOTO_NOT_FOUND', 'pin photo is unavailable.', false);
  }
  try {
    var file = DriveApp.getFileById(fileId);
    if (!managedOnly) return readPinPhotoFileBlob_(file);
    const root = DriveApp.getFolderById(getMediaDriveRootId_());
    const photos = mediaDriveInspectFolder_(root, MEDIA_DRIVE_NAMES.photos);
    if (!photos) throw new Error('unmanaged photo');
    return readPinPhotoFileBlob_(file, photos);
  } catch (_error) {
    throw importItemError_('PIN_PHOTO_NOT_FOUND', 'pin photo is unavailable.', false);
  }
}

function readPinAudioBlobByPinId_(pinId) {
  var normalizedPinId = String(pinId || '');
  if (!normalizedPinId) {
    throw audioStorageImportError_('PIN_AUDIO_NOT_FOUND', 'pin audio is unavailable.', false);
  }
  var structure = audioStorageStructureForRead_();
  var target = findMapInfoRowByPinId_(openMapInfoSheet_(), normalizedPinId);
  // A concurrent row deletion may shift another pin into the matched position.
  var audioId = target ? String(target.row[MAP_AUDIO_INDEX] || '') : '';
  if (!audioId || String(target.row[MAP_ID_INDEX]) !== normalizedPinId) {
    throw audioStorageImportError_('PIN_AUDIO_NOT_FOUND', 'pin audio is unavailable.', false);
  }
  try {
    var file = DriveApp.getFileById(audioId);
    if (!audioStorageFileIsDirectManaged_(file, structure)) {
      throw new Error('managed audio ownership check failed');
    }
    var sizeBytes = Number(file.getSize());
    if (!Number.isSafeInteger(sizeBytes)
        || sizeBytes < MANAGED_AUDIO_MIN_BYTES
        || sizeBytes > MANAGED_AUDIO_MAX_BYTES) {
      throw new Error('managed audio size check failed');
    }
    return file.getBlob();
  } catch (_error) {
    throw audioStorageImportError_('PIN_AUDIO_NOT_FOUND', 'pin audio is unavailable.', false);
  }
}
