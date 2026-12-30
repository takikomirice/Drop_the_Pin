    const PinOrderCore = (function() {
      const STORAGE_KEYS = Object.freeze({
        placed: 'dropThePin.pinOrder.placed.v1',
        unplaced: 'dropThePin.pinOrder.unplaced.v1'
      });

      function normalizeIds(value) {
        if (!Array.isArray(value)) return [];
        const seen = new Set();
        return value.map(function(id) { return String(id || '').trim(); }).filter(function(id) {
          if (!id || seen.has(id)) return false;
          seen.add(id);
          return true;
        });
      }

      function bucketForPin(pin) {
        return pin && pin.lat != null && pin.lng != null ? 'placed' : 'unplaced';
      }

      function reconcile(pins, orders) {
        const sourcePins = Array.isArray(pins) ? pins : [];
        const currentIds = { placed: [], unplaced: [] };
        const currentSets = { placed: new Set(), unplaced: new Set() };
        sourcePins.forEach(function(pin) {
          const id = String(pin && pin.id || '').trim();
          if (!id) return;
          const bucket = bucketForPin(pin);
          if (currentSets[bucket].has(id)) return;
          currentSets[bucket].add(id);
          currentIds[bucket].push(id);
        });
        const result = { placed: [], unplaced: [] };
        ['placed', 'unplaced'].forEach(function(bucket) {
          const added = new Set();
          normalizeIds(orders && orders[bucket]).forEach(function(id) {
            if (!currentSets[bucket].has(id) || added.has(id)) return;
            added.add(id);
            result[bucket].push(id);
          });
          currentIds[bucket].forEach(function(id) {
            if (added.has(id)) return;
            added.add(id);
            result[bucket].push(id);
          });
        });
        return result;
      }

      function orderBucket(pins, bucket, orders) {
        const sourcePins = Array.isArray(pins) ? pins.filter(function(pin) {
          return bucketForPin(pin) === bucket;
        }) : [];
        const byId = new Map();
        sourcePins.forEach(function(pin) {
          const id = String(pin && pin.id || '').trim();
          if (id && !byId.has(id)) byId.set(id, pin);
        });
        const ordered = [];
        normalizeIds(orders && orders[bucket]).forEach(function(id) {
          if (!byId.has(id)) return;
          ordered.push(byId.get(id));
          byId.delete(id);
        });
        sourcePins.forEach(function(pin) {
          const id = String(pin && pin.id || '').trim();
          if (!byId.has(id)) return;
          ordered.push(pin);
          byId.delete(id);
        });
        return ordered;
      }

      function move(orders, bucket, pinId, targetIndex) {
        const next = {
          placed: normalizeIds(orders && orders.placed),
          unplaced: normalizeIds(orders && orders.unplaced)
        };
        if (bucket !== 'placed' && bucket !== 'unplaced') return next;
        const id = String(pinId || '').trim();
        const fromIndex = next[bucket].indexOf(id);
        if (!id || fromIndex === -1) return next;
        next[bucket].splice(fromIndex, 1);
        const numericIndex = Number(targetIndex);
        const index = Number.isFinite(numericIndex)
          ? Math.max(0, Math.min(next[bucket].length, Math.trunc(numericIndex)))
          : next[bucket].length;
        next[bucket].splice(index, 0, id);
        return next;
      }

      function load(storage) {
        const result = { placed: [], unplaced: [] };
        try {
          if (!storage || typeof storage.getItem !== 'function') return result;
          result.placed = normalizeIds(JSON.parse(storage.getItem(STORAGE_KEYS.placed) || '[]'));
          result.unplaced = normalizeIds(JSON.parse(storage.getItem(STORAGE_KEYS.unplaced) || '[]'));
        } catch (_error) {
          return { placed: [], unplaced: [] };
        }
        return result;
      }

      function save(storage, orders) {
        try {
          if (!storage || typeof storage.setItem !== 'function') return false;
          storage.setItem(STORAGE_KEYS.placed, JSON.stringify(normalizeIds(orders && orders.placed)));
          storage.setItem(STORAGE_KEYS.unplaced, JSON.stringify(normalizeIds(orders && orders.unplaced)));
          return true;
        } catch (_error) {
          return false;
        }
      }

      function getBlockReason(filters, sortKey) {
        const source = filters || {};
        const filtered = String(source.query || '').trim()
          || String(source.status || 'all') !== 'all'
          || (Array.isArray(source.tags) && source.tags.length > 0)
          || (Array.isArray(source.colors) && source.colors.length > 0)
          || (Array.isArray(source.icons) && source.icons.length > 0);
        if (filtered) return DtpI18n.t('edit.clearSearchAndFiltersBeforeReordering');
        if (sortKey !== 'manual') return DtpI18n.t('edit.chooseManualOrderToReorderPins');
        return '';
      }

      return {
        STORAGE_KEYS: STORAGE_KEYS,
        bucketForPin: bucketForPin,
        reconcile: reconcile,
        orderBucket: orderBucket,
        move: move,
        load: load,
        save: save,
        getBlockReason: getBlockReason
      };
    })();

    function pinStatusLabel(status) {
      return PIN_STATUSES.includes(status) ? DtpI18n.t('view.status.' + status) : String(status || '');
    }

    const InputPresetApplyCore = (function(safeColorPattern, iconIds, statuses) {
      const TAG_MODES = ['keep', 'set', 'clear'];
      const VALUE_MODES = ['keep', 'set'];
      const STATUS_MODES = ['keep', 'set', 'clear'];

      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function assertMode(mode, allowed, field) {
        if (allowed.indexOf(mode) !== -1) return;
        throw errorWithCode('INVALID_INPUT_PRESET_MODE', 'Unknown ' + field + ' mode: ' + String(mode));
      }

      function validatedTags(value, field) {
        if (!Array.isArray(value) || value.length > 5) {
          throw errorWithCode('INVALID_INPUT_PRESET_TAGS', field + ' tags must be an array of at most 5 items.');
        }
        return value.map(function(tag) {
          if (typeof tag !== 'string' || !tag.trim()) {
            throw errorWithCode('INVALID_INPUT_PRESET_TAGS', field + ' tags must contain non-empty strings.');
          }
          return tag;
        });
      }

      function assertColor(value, allowEmpty, field) {
        if (allowEmpty && value === '') return;
        if (typeof value === 'string' && safeColorPattern.test(value)) return;
        throw errorWithCode('INVALID_INPUT_PRESET_COLOR', field + ' color must be a safe 6 digit hex value.');
      }

      function assertIcon(value, allowEmpty, field) {
        if (allowEmpty && value === '') return;
        if (typeof value === 'string' && iconIds.indexOf(value) !== -1) return;
        throw errorWithCode('INVALID_INPUT_PRESET_ICON', field + ' icon is not supported.');
      }

      function assertStatus(value, allowEmpty, field) {
        if (allowEmpty && value === '') return;
        if (typeof value === 'string' && statuses.indexOf(value) !== -1) return;
        throw errorWithCode('INVALID_INPUT_PRESET_STATUS', field + ' status is not supported.');
      }

      function apply(currentValues, preset) {
        if (!currentValues || typeof currentValues !== 'object' || Array.isArray(currentValues)) {
          throw errorWithCode('INVALID_INPUT_PRESET_CURRENT_VALUES', 'Current values must be an object.');
        }
        if (!preset || typeof preset !== 'object' || Array.isArray(preset) || preset.enabled !== true) {
          throw errorWithCode('DISABLED_INPUT_PRESET', 'Only enabled input presets can be applied.');
        }

        const currentTags = validatedTags(currentValues.tags, 'Current');
        assertColor(currentValues.color, true, 'Current');
        assertIcon(currentValues.icon, true, 'Current');
        assertStatus(currentValues.status, true, 'Current');
        assertMode(preset.tagsMode, TAG_MODES, 'tags');
        assertMode(preset.colorMode, VALUE_MODES, 'color');
        assertMode(preset.iconMode, VALUE_MODES, 'icon');
        assertMode(preset.statusMode, STATUS_MODES, 'status');

        let nextTags = currentTags.slice();
        let nextColor = currentValues.color;
        let nextIcon = currentValues.icon;
        let nextStatus = currentValues.status;
        if (preset.tagsMode === 'set') nextTags = validatedTags(preset.tags, 'Preset').slice();
        if (preset.tagsMode === 'clear') nextTags = [];
        if (preset.colorMode === 'set') {
          assertColor(preset.color, false, 'Preset');
          nextColor = preset.color;
        }
        if (preset.iconMode === 'set') {
          assertIcon(preset.icon, false, 'Preset');
          nextIcon = preset.icon;
        }
        if (preset.statusMode === 'set') {
          assertStatus(preset.status, false, 'Preset');
          nextStatus = preset.status;
        }
        if (preset.statusMode === 'clear') nextStatus = '';

        return Object.assign({}, currentValues, {
          tags: nextTags,
          color: nextColor,
          icon: nextIcon,
          status: nextStatus
        });
      }

      return { apply: apply };
    })(
      SAFE_COLOR_RE,
      PIN_ICONS.map(function(icon) { return icon.id; }),
      PIN_STATUSES.slice()
    );
