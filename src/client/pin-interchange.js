    const ImportInterchangeValidationCore = (function() {
      function text(value) {
        return value == null ? '' : String(value);
      }

      function fallbackHttpUrl(source) {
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
          if (ipv6ForValidation.indexOf(':') === -1 || !/^[0-9a-f:]+$/i.test(ipv6ForValidation)) return false;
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

      function isValidHttpUrl(value) {
        const source = text(value);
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
        return fallbackHttpUrl(source);
      }

      function isValidEventAt(value) {
        const source = text(value).trim();
        if (!source) return true;
        const match = source.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?$/);
        if (!match) return false;
        const year = Number(match[1]);
        const month = Number(match[2]);
        const day = Number(match[3]);
        const hour = Number(match[4]);
        const minute = Number(match[5]);
        const second = Number(match[6] || '0');
        if (year < 1 || month < 1 || month > 12 || hour > 23 || minute > 59 || second > 59) return false;
        const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
        const days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        return day >= 1 && day <= days[month - 1];
      }

      return { isValidHttpUrl: isValidHttpUrl, isValidEventAt: isValidEventAt };
    })();

    const CsvPinInterchangeCore = (function(importJobCore, colors, icons, validationCore) {
      const SCHEMA_VERSION = '1';
      const HEADERS = [
        'schemaVersion', 'sourceId', 'title', 'description', 'lat', 'lng',
        'color', 'icon', 'status', 'tags', 'eventAt', 'links'
      ];
      const REQUIRED_HEADERS = ['schemaversion', 'title'];
      const DANGEROUS_TEXT_RE = /^[=+\-@\t\r]/;
      const SIX_DIGIT_HEX_RE = /^#[0-9a-fA-F]{6}$/;

      function text(value) {
        return value == null ? '' : String(value);
      }

      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function parseCsv(input) {
        let source = text(input);
        if (source.charAt(0) === '\uFEFF') source = source.slice(1);
        if (!source) throw errorWithCode('CSV_EMPTY', DtpI18n.t('import.csv.empty'));
        if (source.indexOf('\0') !== -1) {
          throw errorWithCode('CSV_NUL_CHARACTER', DtpI18n.t('import.csv.characters'));
        }

        const rows = [];
        let row = [];
        let field = '';
        let inQuotes = false;
        let afterQuote = false;
        let justEndedRow = false;

        function endField() {
          row.push(field);
          field = '';
          afterQuote = false;
        }

        function endRow() {
          endField();
          rows.push(row);
          row = [];
          justEndedRow = true;
        }

        for (let index = 0; index < source.length; index += 1) {
          const character = source.charAt(index);
          if (inQuotes) {
            if (character === '"') {
              if (source.charAt(index + 1) === '"') {
                field += '"';
                index += 1;
              } else {
                inQuotes = false;
                afterQuote = true;
              }
            } else {
              field += character;
            }
            justEndedRow = false;
            continue;
          }

          if (afterQuote) {
            if (character === ',') {
              endField();
              justEndedRow = false;
              continue;
            }
            if (character === '\r' || character === '\n') {
              if (character === '\r' && source.charAt(index + 1) === '\n') index += 1;
              endRow();
              continue;
            }
            throw errorWithCode(
              'CSV_INVALID_CHARACTER_AFTER_QUOTE',
              DtpI18n.t('import.csv.afterQuote')
            );
          }

          if (character === '"') {
            if (field !== '') {
              throw errorWithCode('CSV_UNEXPECTED_QUOTE', DtpI18n.t('import.csv.quote'));
            }
            inQuotes = true;
            justEndedRow = false;
          } else if (character === ',') {
            endField();
            justEndedRow = false;
          } else if (character === '\r' || character === '\n') {
            if (character === '\r' && source.charAt(index + 1) === '\n') index += 1;
            endRow();
          } else {
            field += character;
            justEndedRow = false;
          }
        }

        if (inQuotes) throw errorWithCode('CSV_UNCLOSED_QUOTE', DtpI18n.t('import.csv.openQuote'));
        if (!justEndedRow) {
          endField();
          rows.push(row);
        }
        if (!rows.length) throw errorWithCode('CSV_HEADER_MISSING', DtpI18n.t('import.csv.header'));
        return rows;
      }

      function stringifyCsv(rows) {
        if (!Array.isArray(rows)) {
          throw errorWithCode('CSV_ROWS_INVALID', DtpI18n.t('import.csv.rows'));
        }
        const lines = rows.map(function(row) {
          if (!Array.isArray(row)) {
            throw errorWithCode('CSV_ROW_INVALID', DtpI18n.t('import.csv.rowArray'));
          }
          return row.map(function(value) {
            const cell = text(value);
            return /[",\r\n]/.test(cell) ? '"' + cell.replace(/"/g, '""') + '"' : cell;
          }).join(',');
        });
        return '\uFEFF' + lines.join('\r\n');
      }

      function protectFormulaText(value) {
        const valueText = text(value);
        return DANGEROUS_TEXT_RE.test(valueText) ? "'" + valueText : valueText;
      }

      function restoreFormulaText(value) {
        const valueText = text(value);
        return valueText.charAt(0) === "'" && DANGEROUS_TEXT_RE.test(valueText.slice(1))
          ? valueText.slice(1) : valueText;
      }

      function exportColor(value) {
        const source = text(value).trim();
        if (!SIX_DIGIT_HEX_RE.test(source)) return source;
        const normalized = source.toLowerCase();
        const match = colors.find(function(color) {
          return text(color.hex).toLowerCase() === normalized;
        });
        return match && text(match.csvName).trim() ? text(match.csvName).trim() : normalized;
      }

      function serializePins(pins) {
        const rows = [HEADERS.slice()];
        (Array.isArray(pins) ? pins : []).forEach(function(pin) {
          const source = pin || {};
          rows.push([
            SCHEMA_VERSION,
            protectFormulaText(source.id),
            protectFormulaText(source.title),
            protectFormulaText(source.description),
            source.lat == null ? '' : source.lat,
            source.lng == null ? '' : source.lng,
            exportColor(source.color),
            text(source.icon),
            protectFormulaText(importJobCore.statusId(source.status)),
            JSON.stringify(Array.isArray(source.tags) ? source.tags.slice() : []),
            text(source.eventAt),
            JSON.stringify(Array.isArray(source.links) ? source.links.slice() : [])
          ]);
        });
        return stringifyCsv(rows);
      }

      function serializeReference() {
        const rows = [[
          DtpI18n.t('import.csv.colorCode'), DtpI18n.t('import.csv.colorId'), DtpI18n.t('import.csv.colorName'),
          '', DtpI18n.t('import.csv.iconId'), DtpI18n.t('import.csv.iconName')
        ]];
        colors.forEach(function(color, index) {
          const icon = icons[index] || {};
          rows.push([
            text(color.hex).toLowerCase(),
            text(color.csvName),
            text(color.label),
            '',
            text(icon.id),
            text(icon.label)
          ]);
        });
        return stringifyCsv(rows);
      }

      function isBlankRow(row) {
        return row.every(function(value) { return value === ''; });
      }

      function headerInfo(headerRow) {
        if (!headerRow || isBlankRow(headerRow)) {
          throw errorWithCode('CSV_HEADER_MISSING', DtpI18n.t('import.csv.header'));
        }
        const indexes = Object.create(null);
        const seen = Object.create(null);
        const unknown = [];
        const known = HEADERS.reduce(function(map, header) {
          map[header.toLowerCase()] = header;
          return map;
        }, Object.create(null));

        headerRow.forEach(function(rawHeader, index) {
          const trimmed = text(rawHeader).trim();
          const normalized = trimmed.toLowerCase();
          if (!normalized) return;
          if (seen[normalized]) {
            throw errorWithCode('CSV_DUPLICATE_HEADER', DtpI18n.t('import.csv.duplicate', { columns: trimmed }));
          }
          seen[normalized] = true;
          if (known[normalized]) indexes[normalized] = index;
          else unknown.push(trimmed);
        });
        const missing = REQUIRED_HEADERS.filter(function(header) {
          return indexes[header] == null;
        });
        if (missing.length) {
          throw errorWithCode(
            'CSV_REQUIRED_HEADER_MISSING',
            DtpI18n.t('import.csv.missing', { columns: missing.join(', ') })
          );
        }
        return { indexes: indexes, unknown: unknown };
      }

      function rowError(code, messageId) {
        const error = errorWithCode(code, DtpI18n.t(messageId));
        error.messageId = messageId;
        return error;
      }

      function uniqueStrings(values, stripHash) {
        const seen = Object.create(null);
        const output = [];
        values.forEach(function(value) {
          if (typeof value !== 'string') {
            throw rowError('CSV_ROW_LIST_INVALID', 'import.field.list');
          }
          let normalized = value.trim();
          if (stripHash) normalized = normalized.replace(/^#/, '').trim();
          if (!normalized) return;
          const key = normalized.toLowerCase();
          if (seen[key]) return;
          seen[key] = true;
          output.push(normalized);
        });
        return output;
      }

      function parseTags(value) {
        const source = text(value).trim();
        if (!source) return [];
        let values;
        if (source.charAt(0) === '[') {
          try {
            values = JSON.parse(source);
          } catch (_error) {
            throw rowError('CSV_ROW_TAGS_INVALID', 'import.field.tags');
          }
          if (!Array.isArray(values)) {
            throw rowError('CSV_ROW_TAGS_INVALID', 'import.field.tags');
          }
        } else if (source.indexOf('|') !== -1) {
          values = source.split('|');
        } else if (source.indexOf(',') !== -1) {
          values = source.split(',');
        } else {
          values = source.split(/\s+/);
        }
        let result;
        try {
          result = uniqueStrings(values, true);
        } catch (_error) {
          throw rowError('CSV_ROW_TAGS_INVALID', 'import.field.tags');
        }
        if (result.length > 5) {
          throw rowError('CSV_ROW_TAGS_INVALID', 'import.field.tagLimit');
        }
        return result;
      }

      function isHttpUrl(value) {
        return validationCore.isValidHttpUrl(value);
      }

      function parseLinks(value) {
        const source = text(value).trim();
        if (!source) return [];
        let values;
        if (source.charAt(0) === '[') {
          try {
            values = JSON.parse(source);
          } catch (_error) {
            throw rowError('CSV_ROW_LINKS_INVALID', 'import.field.links');
          }
          if (!Array.isArray(values)) {
            throw rowError('CSV_ROW_LINKS_INVALID', 'import.field.links');
          }
        } else {
          values = source.split(/[\r\n|]+/);
        }
        let result;
        try {
          result = uniqueStrings(values, false);
        } catch (_error) {
          throw rowError('CSV_ROW_LINKS_INVALID', 'import.field.links');
        }
        if (result.some(function(link) { return !isHttpUrl(link); })) {
          throw rowError('CSV_ROW_LINKS_INVALID', 'import.field.links');
        }
        return result;
      }

      function parseEventAt(value) {
        const source = text(value).trim();
        if (!source) return '';
        if (!validationCore.isValidEventAt(source)) {
          throw rowError('CSV_ROW_EVENT_AT_INVALID', 'import.field.event');
        }
        return source;
      }

      function parseCoordinates(latValue, lngValue) {
        const latText = text(latValue).trim();
        const lngText = text(lngValue).trim();
        if (!latText && !lngText) return { lat: null, lng: null };
        if (!latText || !lngText) {
          throw rowError('CSV_ROW_COORDINATES_INVALID', 'import.field.location');
        }
        const lat = Number(latText);
        const lng = Number(lngText);
        if (!Number.isFinite(lat) || !Number.isFinite(lng)
          || lat < -90 || lat > 90 || lng < -180 || lng > 180) {
          throw rowError('CSV_ROW_COORDINATES_INVALID', 'import.field.location');
        }
        return { lat: lat, lng: lng };
      }

      function cell(row, indexes, name) {
        const index = indexes[name.toLowerCase()];
        return index == null || index >= row.length ? '' : row[index];
      }

      function canonicalColor(value) {
        const source = text(value).trim();
        if (!source) return text(colors[0] && colors[0].hex).toLowerCase();
        if (SIX_DIGIT_HEX_RE.test(source)) return source.toLowerCase();
        let normalized = source.toLowerCase();
        if (normalized === 'grey') normalized = 'gray';
        const match = colors.find(function(color) {
          return text(color.csvName).toLowerCase() === normalized
            || text(color.label).toLowerCase() === normalized;
        });
        if (!match) throw rowError('CSV_ROW_COLOR_INVALID', 'import.field.color');
        return text(match.hex).toLowerCase();
      }

      function canonicalIcon(value) {
        const source = text(value).trim();
        if (!source) return text(icons[0] && icons[0].id);
        const normalized = source.toLowerCase();
        const match = icons.find(function(icon) {
          return text(icon.id).toLowerCase() === normalized
            || text(icon.label).toLowerCase() === normalized;
        });
        if (!match) {
          throw rowError('CSV_ROW_ICON_INVALID', 'import.field.icon');
        }
        return text(match.id);
      }

      function canonicalStatus(value) {
        try {
          return importJobCore.registrationStatus(text(value).trim());
        } catch (_error) {
          throw rowError('CSV_ROW_STATUS_INVALID', 'import.field.status');
        }
      }

      function safeRowValues(row, indexes, rowNumber) {
        const sourceId = restoreFormulaText(text(cell(row, indexes, 'sourceId')).trim());
        const title = restoreFormulaText(text(cell(row, indexes, 'title')).trim());
        return {
          id: '',
          sourceType: 'csv',
          sourceRef: sourceId,
          title: title,
          description: restoreFormulaText(cell(row, indexes, 'description')),
          lat: null,
          lng: null,
          capturedAt: '',
          color: text(colors[0] && colors[0].hex),
          icon: text(icons[0] && icons[0].id),
          status: '',
          tags: [],
          links: [],
          metadataStatus: 'not-applicable',
          conversionStatus: 'not-applicable',
          uploadStatus: 'queued',
          error: null,
          errorCode: null,
          retryable: null,
          attempts: 0,
          runtime: { sourceNumber: rowNumber }
        };
      }

      function validateRow(row, indexes, rowNumber) {
        const item = safeRowValues(row, indexes, rowNumber);
        if (text(cell(row, indexes, 'schemaVersion')).trim() !== SCHEMA_VERSION) {
          throw rowError('CSV_ROW_SCHEMA_VERSION_INVALID', 'import.field.schema');
        }
        if (!item.title) throw rowError('CSV_ROW_TITLE_REQUIRED', 'import.field.title');
        if (item.title.length > importJobCore.TITLE_MAX_LENGTH) {
          throw rowError('CSV_ROW_TITLE_TOO_LONG', 'import.field.titleLimit');
        }
        if (item.description.length > 400) {
          throw rowError('CSV_ROW_DESCRIPTION_TOO_LONG', 'import.field.descriptionLimit');
        }
        const coordinates = parseCoordinates(
          cell(row, indexes, 'lat'),
          cell(row, indexes, 'lng')
        );
        item.lat = coordinates.lat;
        item.lng = coordinates.lng;
        item.color = canonicalColor(cell(row, indexes, 'color'));
        item.icon = canonicalIcon(cell(row, indexes, 'icon'));
        item.status = canonicalStatus(cell(row, indexes, 'status'));
        item.tags = parseTags(cell(row, indexes, 'tags'));
        item.capturedAt = parseEventAt(cell(row, indexes, 'eventAt'));
        item.links = parseLinks(cell(row, indexes, 'links'));
        return item;
      }

      function generatedId(generator, used, fallbackPrefix, index) {
        let candidate = '';
        try {
          candidate = text(generator && generator()).trim();
        } catch (_error) {
          candidate = '';
        }
        if (!candidate) candidate = fallbackPrefix + '-' + text(Date.now()) + '-' + text(index + 1);
        let unique = candidate;
        let suffix = 2;
        while (used[unique]) {
          unique = candidate + '-' + suffix;
          suffix += 1;
        }
        used[unique] = true;
        return unique;
      }

      function defaultIdGenerator() {
        if (typeof crypto !== 'undefined' && crypto && typeof crypto.randomUUID === 'function') {
          return crypto.randomUUID();
        }
        return '';
      }

      function buildImportJob(input, options) {
        const rows = parseCsv(input);
        const headers = headerInfo(rows[0]);
        const dataRows = rows.slice(1).map(function(row, index) {
          return { row: row, rowNumber: index + 2 };
        }).filter(function(entry) { return !isBlankRow(entry.row); });
        if (!dataRows.length) {
          return {
            sourceType: 'csv',
            items: [],
            warnings: headers.unknown.length
              ? [DtpI18n.t('import.csv.ignored', { columns: headers.unknown.join(', ') })] : [],
            empty: true
          };
        }
        if (dataRows.length > importJobCore.MAX_ITEMS) {
          throw errorWithCode(
            'IMPORT_ITEM_LIMIT_EXCEEDED',
            DtpI18n.t('import.csv.max', { max: importJobCore.MAX_ITEMS })
          );
        }

        const config = options || {};
        const generator = typeof config.generateId === 'function'
          ? config.generateId : defaultIdGenerator;
        const usedIds = Object.create(null);
        const items = dataRows.map(function(entry, index) {
          let item = safeRowValues(entry.row, headers.indexes, entry.rowNumber);
          try {
            item = validateRow(entry.row, headers.indexes, entry.rowNumber);
          } catch (error) {
            item.uploadStatus = 'failed';
            item.errorCode = error && /^CSV_ROW_/.test(text(error.code))
              ? text(error.code) : 'CSV_ROW_INVALID';
            item.runtime.errorId = error && error.messageId || 'import.field.input';
            item.error = importJobCore.errorLabel(item);
            item.retryable = false;
          }
          item.id = generatedId(generator, usedIds, 'csv-item', index);
          return item;
        });
        const jobId = text(config.jobId).trim()
          || generatedId(generator, Object.create(null), 'csv-job', 0);
        const job = importJobCore.createJob({
          id: jobId,
          sourceType: 'csv',
          items: items,
          createdAt: config.createdAt == null ? new Date().toISOString() : config.createdAt
        });
        job.warnings = headers.unknown.length
          ? [DtpI18n.t('import.csv.ignored', { columns: headers.unknown.join(', ') })] : [];
        return job;
      }

      return {
        HEADERS: HEADERS.slice(),
        parseCsv: parseCsv,
        stringifyCsv: stringifyCsv,
        serializePins: serializePins,
        serializeReference: serializeReference,
        buildImportJob: buildImportJob
      };
    })(ImportJobCore, PIN_COLORS, PIN_ICONS, ImportInterchangeValidationCore);

    const GeoJsonPinInterchangeCore = (function(importJobCore, colors, icons, validationCore) {
      const SCHEMA_VERSION = 1;
      const ACCEPTED_CRS_NAMES = [
        'CRS84',
        'URN:OGC:DEF:CRS:OGC:1.3:CRS84',
        'EPSG:4326',
        'URN:OGC:DEF:CRS:EPSG::4326'
      ];

      function text(value) {
        return value == null ? '' : String(value);
      }

      function hasOwn(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function isObject(value) {
        return !!value && typeof value === 'object' && !Array.isArray(value);
      }

      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function parseCrsName(crs) {
        if (crs == null) return '';
        if (typeof crs === 'string') return crs.trim();
        if (!isObject(crs)) return '';
        if (hasOwn(crs, 'type')
            && (typeof crs.type !== 'string' || crs.type.trim().toLowerCase() !== 'name')) return '';
        if (hasOwn(crs, 'properties') && !isObject(crs.properties)) return '';
        if (hasOwn(crs, 'name') && typeof crs.name !== 'string') return '';
        const properties = hasOwn(crs, 'properties') ? crs.properties : null;
        if (properties && hasOwn(properties, 'name') && typeof properties.name !== 'string') return '';
        const directName = hasOwn(crs, 'name') ? crs.name.trim() : '';
        const nestedName = properties && hasOwn(properties, 'name') ? properties.name.trim() : '';
        if (directName && nestedName && directName.toUpperCase() !== nestedName.toUpperCase()) return '';
        return directName || nestedName;
      }

      function containsNulCharacter(root) {
        const pending = [root];
        while (pending.length) {
          const value = pending.pop();
          if (typeof value === 'string') {
            if (value.indexOf('\0') !== -1) return true;
            continue;
          }
          if (!value || typeof value !== 'object') continue;
          Object.keys(value).forEach(function(key) {
            if (key.indexOf('\0') !== -1) pending.push('\0');
            pending.push(value[key]);
          });
        }
        return false;
      }

      function validateCollection(collection, allowEmpty) {
        if (!isObject(collection)) {
          throw errorWithCode('GEOJSON_TOP_LEVEL_INVALID', DtpI18n.t('import.geo.object'));
        }
        if (!hasOwn(collection, 'type') || collection.type !== 'FeatureCollection') {
          throw errorWithCode(
            'GEOJSON_FEATURE_COLLECTION_REQUIRED',
            DtpI18n.t('import.geo.collection')
          );
        }
        const schemaVersion = hasOwn(collection, 'dropThePinSchemaVersion')
          ? collection.dropThePinSchemaVersion : undefined;
        if (schemaVersion !== undefined && schemaVersion !== null && schemaVersion !== ''
            && schemaVersion !== 1 && schemaVersion !== '1') {
          throw errorWithCode(
            'GEOJSON_SCHEMA_VERSION_UNSUPPORTED',
            DtpI18n.t('import.geo.schema')
          );
        }
        if (hasOwn(collection, 'crs') && collection.crs != null) {
          const crsName = parseCrsName(collection.crs).toUpperCase();
          if (!crsName || ACCEPTED_CRS_NAMES.indexOf(crsName) === -1) {
            throw errorWithCode('GEOJSON_UNSUPPORTED_CRS', DtpI18n.t('import.geo.crs'));
          }
        }
        if (!hasOwn(collection, 'features') || !Array.isArray(collection.features)) {
          throw errorWithCode('GEOJSON_FEATURES_INVALID', DtpI18n.t('import.geo.array'));
        }
        if (collection.features.length === 0 && !allowEmpty) {
          throw errorWithCode('GEOJSON_FEATURES_REQUIRED', DtpI18n.t('import.geo.required'));
        }
        if (collection.features.length > importJobCore.MAX_ITEMS) {
          throw errorWithCode(
            'IMPORT_ITEM_LIMIT_EXCEEDED',
            DtpI18n.t('import.geojson.max', { max: importJobCore.MAX_ITEMS })
          );
        }
        return collection;
      }

      function parseCollection(input, allowEmpty) {
        let source = text(input);
        if (source.charAt(0) === '\uFEFF') source = source.slice(1);
        if (!source.trim()) throw errorWithCode('GEOJSON_EMPTY', DtpI18n.t('import.geo.empty'));
        if (source.indexOf('\0') !== -1) {
          throw errorWithCode('GEOJSON_NUL_CHARACTER', DtpI18n.t('import.geo.characters'));
        }
        let parsed;
        try {
          parsed = JSON.parse(source);
        } catch (_error) {
          throw errorWithCode('GEOJSON_INVALID_JSON', DtpI18n.t('import.geo.syntax'));
        }
        if (containsNulCharacter(parsed)) {
          throw errorWithCode('GEOJSON_NUL_CHARACTER', DtpI18n.t('import.geo.characters'));
        }
        return validateCollection(parsed, allowEmpty);
      }

      function parse(input) {
        return parseCollection(input, false);
      }

      function featureError(code, messageId) {
        const error = errorWithCode(code, DtpI18n.t(messageId));
        error.messageId = messageId;
        return error;
      }

      function uniqueStrings(values, stripHash, code, message) {
        if (!Array.isArray(values)) throw featureError(code, message);
        const seen = Object.create(null);
        const result = [];
        values.forEach(function(value) {
          if (typeof value !== 'string') throw featureError(code, message);
          let normalized = value.trim();
          if (stripHash) normalized = normalized.replace(/^#/, '').trim();
          if (!normalized) return;
          const key = normalized.toLowerCase();
          if (seen[key]) return;
          seen[key] = true;
          result.push(normalized);
        });
        return result;
      }

      function parseTags(value, specified) {
        if (!specified || value === '') return [];
        if (value == null) {
          throw featureError('GEOJSON_FEATURE_TAGS_INVALID', 'import.field.tags');
        }
        let values = value;
        if (typeof value === 'string') {
          const source = value.trim();
          if (!source) return [];
          if (source.indexOf('|') !== -1) values = source.split('|');
          else if (source.indexOf(',') !== -1) values = source.split(',');
          else values = source.split(/\s+/);
        }
        const result = uniqueStrings(
          values,
          true,
          'GEOJSON_FEATURE_TAGS_INVALID',
          'import.field.tags'
        );
        if (result.length > 5) {
          throw featureError('GEOJSON_FEATURE_TAGS_INVALID', 'import.field.tagLimit');
        }
        return result;
      }

      function parseLinks(value, specified) {
        if (!specified || value === '') return [];
        if (value == null) {
          throw featureError('GEOJSON_FEATURE_LINKS_INVALID', 'import.field.links');
        }
        let values = value;
        if (typeof value === 'string') values = value.split(/[\r\n|]+/);
        const result = uniqueStrings(
          values,
          false,
          'GEOJSON_FEATURE_LINKS_INVALID',
          'import.field.links'
        );
        if (result.some(function(link) { return !validationCore.isValidHttpUrl(link); })) {
          throw featureError('GEOJSON_FEATURE_LINKS_INVALID', 'import.field.links');
        }
        return result;
      }

      function canonicalColor(value, specified) {
        if (!specified) return text(colors[0] && colors[0].hex);
        if (typeof value !== 'string') {
          throw featureError('GEOJSON_FEATURE_COLOR_INVALID', 'import.field.color');
        }
        const source = value.trim();
        const match = colors.find(function(color) {
          return text(color.hex).toLowerCase() === source.toLowerCase();
        });
        if (!match) throw featureError('GEOJSON_FEATURE_COLOR_INVALID', 'import.field.color');
        return text(match.hex);
      }

      function canonicalIcon(value, specified) {
        if (!specified) return text(icons[0] && icons[0].id);
        if (typeof value !== 'string') {
          throw featureError('GEOJSON_FEATURE_ICON_INVALID', 'import.field.icon');
        }
        const source = value.trim();
        if (!icons.some(function(icon) { return text(icon.id) === source; })) {
          throw featureError('GEOJSON_FEATURE_ICON_INVALID', 'import.field.icon');
        }
        return source;
      }

      function canonicalStatus(value, specified) {
        if (!specified) return '';
        if (typeof value !== 'string') {
          throw featureError('GEOJSON_FEATURE_STATUS_INVALID', 'import.field.status');
        }
        try {
          return importJobCore.registrationStatus(value.trim());
        } catch (_error) {
          throw featureError('GEOJSON_FEATURE_STATUS_INVALID', 'import.field.status');
        }
      }

      function parseEventAt(value, specified) {
        if (!specified || value === '') return '';
        if (typeof value !== 'string') {
          throw featureError('GEOJSON_FEATURE_EVENT_AT_INVALID', 'import.field.event');
        }
        const source = value.trim();
        if (!validationCore.isValidEventAt(source)) {
          throw featureError('GEOJSON_FEATURE_EVENT_AT_INVALID', 'import.field.event');
        }
        return source;
      }

      function displaySourceId(feature, properties) {
        let value;
        if (properties && hasOwn(properties, 'sourceId')) value = properties.sourceId;
        else if (feature && hasOwn(feature, 'id')) value = feature.id;
        if (typeof value !== 'string' && typeof value !== 'number') return '';
        return text(value).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, 120);
      }

      function createItemBase(index, sourceId) {
        return {
          id: '',
          sourceType: 'geojson',
          sourceRef: sourceId,
          title: '',
          description: '',
          lat: null,
          lng: null,
          capturedAt: '',
          color: text(colors[0] && colors[0].hex),
          icon: text(icons[0] && icons[0].id),
          status: '',
          tags: [],
          links: [],
          metadataStatus: 'not-applicable',
          conversionStatus: 'not-applicable',
          uploadStatus: 'queued',
          error: null,
          errorCode: null,
          retryable: null,
          attempts: 0,
          runtime: { sourceNumber: index + 1 }
        };
      }

      function parseGeometry(feature, item) {
        if (!hasOwn(feature, 'geometry')) {
          throw featureError('GEOJSON_FEATURE_INVALID', 'import.geo.geometry');
        }
        const geometry = feature.geometry;
        if (geometry === null) return;
        if (!isObject(geometry)) {
          throw featureError('GEOJSON_FEATURE_COORDINATES_INVALID', 'import.geo.coordinates');
        }
        if (geometry.type !== 'Point') {
          throw featureError(
            'GEOJSON_FEATURE_GEOMETRY_UNSUPPORTED',
            'import.geo.point'
          );
        }
        const coordinates = geometry.coordinates;
        if (!Array.isArray(coordinates) || coordinates.length < 2) {
          throw featureError('GEOJSON_FEATURE_COORDINATES_INVALID', 'import.geo.coordinates');
        }
        if (coordinates.some(function(value) {
          return typeof value !== 'number' || !Number.isFinite(value);
        })) {
          throw featureError('GEOJSON_FEATURE_COORDINATES_INVALID', 'import.geo.coordinates');
        }
        const lng = coordinates[0];
        const lat = coordinates[1];
        if (lng < -180 || lng > 180 || lat < -90 || lat > 90) {
          throw featureError('GEOJSON_FEATURE_COORDINATES_INVALID', 'import.geo.coordinates');
        }
        item.lat = lat;
        item.lng = lng;
      }

      function validateFeature(feature, index) {
        if (!isObject(feature)) {
          throw featureError('GEOJSON_FEATURE_INVALID', 'import.geo.featureFormat');
        }
        if (!hasOwn(feature, 'type') || feature.type !== 'Feature') {
          throw featureError('GEOJSON_FEATURE_TYPE_INVALID', 'import.geo.type');
        }
        if (!hasOwn(feature, 'properties')) {
          throw featureError('GEOJSON_FEATURE_INVALID', 'import.geo.properties');
        }
        if (feature.properties !== null && !isObject(feature.properties)) {
          throw featureError('GEOJSON_FEATURE_PROPERTIES_INVALID', 'import.geo.values');
        }
        const properties = feature.properties || {};
        const item = createItemBase(index, displaySourceId(feature, properties));
        parseGeometry(feature, item);

        const rawTitle = hasOwn(properties, 'title')
          ? properties.title : (hasOwn(properties, 'name') ? properties.name : '');
        if (typeof rawTitle !== 'string') {
          throw featureError('GEOJSON_FEATURE_TITLE_REQUIRED', 'import.field.title');
        }
        item.title = rawTitle.trim();
        if (!item.title) {
          throw featureError('GEOJSON_FEATURE_TITLE_REQUIRED', 'import.field.title');
        }
        if (item.title.length > importJobCore.TITLE_MAX_LENGTH) {
          throw featureError('GEOJSON_FEATURE_TITLE_TOO_LONG', 'import.field.titleLimit');
        }

        if (hasOwn(properties, 'description') && typeof properties.description !== 'string') {
          throw featureError('GEOJSON_FEATURE_DESCRIPTION_TOO_LONG', 'import.field.descriptionLimit');
        }
        item.description = hasOwn(properties, 'description') ? properties.description : '';
        if (item.description.length > 400) {
          throw featureError('GEOJSON_FEATURE_DESCRIPTION_TOO_LONG', 'import.field.descriptionLimit');
        }
        item.color = canonicalColor(properties.color, hasOwn(properties, 'color'));
        item.icon = canonicalIcon(properties.icon, hasOwn(properties, 'icon'));
        item.status = canonicalStatus(properties.status, hasOwn(properties, 'status'));
        item.tags = parseTags(properties.tags, hasOwn(properties, 'tags'));
        item.capturedAt = parseEventAt(properties.eventAt, hasOwn(properties, 'eventAt'));
        item.links = parseLinks(properties.links, hasOwn(properties, 'links'));
        return item;
      }

      function safeFeatureErrorItem(feature, index, error) {
        const properties = isObject(feature) && isObject(feature.properties) ? feature.properties : null;
        const item = createItemBase(index, displaySourceId(isObject(feature) ? feature : null, properties));
        const code = error && /^GEOJSON_FEATURE_/.test(text(error.code))
          ? text(error.code) : 'GEOJSON_FEATURE_INVALID';
        item.uploadStatus = 'failed';
        item.errorCode = code;
        item.runtime.errorId = error && error.messageId || 'import.field.input';
        item.error = importJobCore.errorLabel(item);
        item.retryable = false;
        return item;
      }

      function generatedId(generator, used, fallbackPrefix, index) {
        let candidate = '';
        try {
          candidate = text(generator && generator()).trim();
        } catch (_error) {
          candidate = '';
        }
        if (!candidate) candidate = fallbackPrefix + '-' + text(Date.now()) + '-' + text(index + 1);
        let unique = candidate;
        let suffix = 2;
        while (used[unique]) {
          unique = candidate + '-' + suffix;
          suffix += 1;
        }
        used[unique] = true;
        return unique;
      }

      function defaultIdGenerator() {
        if (typeof crypto !== 'undefined' && crypto && typeof crypto.randomUUID === 'function') {
          return crypto.randomUUID();
        }
        return '';
      }

      function buildImportJob(input, options) {
        const collection = parseCollection(input, true);
        if (!collection.features.length) {
          return {
            sourceType: 'geojson',
            items: [],
            warnings: [],
            empty: true
          };
        }
        const config = options || {};
        const generator = typeof config.generateId === 'function'
          ? config.generateId : defaultIdGenerator;
        const usedIds = Object.create(null);
        const items = collection.features.map(function(feature, index) {
          let item;
          try {
            item = validateFeature(feature, index);
          } catch (error) {
            item = safeFeatureErrorItem(feature, index, error);
          }
          item.id = generatedId(generator, usedIds, 'geojson-item', index);
          return item;
        });
        const jobId = text(config.jobId).trim()
          || generatedId(generator, Object.create(null), 'geojson-job', 0);
        return importJobCore.createJob({
          id: jobId,
          sourceType: 'geojson',
          items: items,
          createdAt: config.createdAt == null ? new Date().toISOString() : config.createdAt
        });
      }

      function serializeGeometry(pin) {
        const latMissing = pin.lat == null;
        const lngMissing = pin.lng == null;
        if (latMissing && lngMissing) return null;
        if (latMissing !== lngMissing || typeof pin.lat !== 'number' || typeof pin.lng !== 'number'
            || !Number.isFinite(pin.lat) || !Number.isFinite(pin.lng)
            || pin.lat < -90 || pin.lat > 90 || pin.lng < -180 || pin.lng > 180) {
          throw errorWithCode('GEOJSON_PIN_COORDINATES_INVALID', DtpI18n.t('import.geo.exportCoordinates'));
        }
        return { type: 'Point', coordinates: [pin.lng, pin.lat] };
      }

      function serializePins(pins) {
        const features = (Array.isArray(pins) ? pins : []).map(function(pin) {
          const source = pin || {};
          const sourceId = text(source.id);
          return {
            type: 'Feature',
            id: sourceId,
            geometry: serializeGeometry(source),
            properties: {
              sourceId: sourceId,
              title: text(source.title),
              description: text(source.description),
              color: text(source.color) || text(colors[0] && colors[0].hex),
              icon: text(source.icon) || text(icons[0] && icons[0].id),
              status: importJobCore.statusId(source.status),
              tags: Array.isArray(source.tags) ? source.tags.map(text) : [],
              eventAt: text(source.eventAt),
              links: Array.isArray(source.links) ? source.links.map(text) : []
            }
          };
        });
        return JSON.stringify({
          type: 'FeatureCollection',
          dropThePinSchemaVersion: SCHEMA_VERSION,
          features: features
        }, null, 2);
      }

      return {
        SCHEMA_VERSION: SCHEMA_VERSION,
        parse: parse,
        serializePins: serializePins,
        buildImportJob: buildImportJob
      };
    })(ImportJobCore, PIN_COLORS, PIN_ICONS, ImportInterchangeValidationCore);
