// @dtp boot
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
// @dtp settings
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
