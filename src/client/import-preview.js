    const ImportQueueRunner = (function() {
      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function cloneProcessItem(item) {
        return Object.assign({}, item, {
          tags: Array.isArray(item.tags) ? item.tags.slice() : [],
          links: Array.isArray(item.links) ? item.links.slice() : [],
          runtime: Object.assign({}, item.runtime || {})
        });
      }

      function create(options) {
        const config = options || {};
        if (typeof config.processItem !== 'function') {
          throw errorWithCode(
            'IMPORT_QUEUE_PROCESSOR_REQUIRED',
            'Import queue runner requires a processItem function.'
          );
        }
        const concurrency = config.concurrency == null ? 1 : config.concurrency;
        if (concurrency !== 1 && concurrency !== 2) {
          throw errorWithCode(
            'INVALID_IMPORT_QUEUE_CONCURRENCY',
            'Import queue concurrency must be 1 or 2.'
          );
        }
        if (config.onStateChange != null && typeof config.onStateChange !== 'function') {
          throw errorWithCode(
            'INVALID_IMPORT_QUEUE_CALLBACK',
            'Import queue onStateChange must be a function.'
          );
        }
        if (config.now != null && typeof config.now !== 'function') {
          throw errorWithCode('INVALID_IMPORT_QUEUE_CLOCK', 'Import queue now must be a function.');
        }

        const processItem = config.processItem;
        const onStateChange = config.onStateChange || null;
        const now = config.now || function() { return new Date().toISOString(); };
        let currentJob = null;
        let running = false;

        function notify(type, itemId) {
          if (!onStateChange) return;
          const event = { type: type };
          if (itemId != null) event.itemId = itemId;
          try {
            onStateChange(currentJob, event);
          } catch (_error) {
            // State observers must not interrupt queue execution.
          }
        }

        function getCurrentItem(itemId) {
          return currentJob.items.find(function(item) {
            return item.id === itemId;
          }) || null;
        }

        async function runWorker() {
          while (currentJob && currentJob.status === 'running' && !currentJob.cancelRequested) {
            const nextItem = ImportJobCore.getNextItem(currentJob);
            if (!nextItem) return;
            const itemId = nextItem.id;
            currentJob = ImportJobCore.markItemProcessing(currentJob, itemId);
            const processingItem = getCurrentItem(itemId);
            const context = {
              jobId: currentJob.id,
              itemId: itemId,
              attempt: processingItem.attempts
            };
            notify('item-started', itemId);

            let failed = false;
            let failure = null;
            try {
              await processItem(cloneProcessItem(processingItem), context);
            } catch (error) {
              failed = true;
              failure = error;
            }

            if (failed) {
              currentJob = ImportJobCore.markItemFailed(currentJob, itemId, failure, now());
              notify('item-failed', itemId);
            } else {
              currentJob = ImportJobCore.markItemSucceeded(currentJob, itemId, now());
              notify('item-succeeded', itemId);
            }
          }
        }

        async function execute(job) {
          currentJob = ImportJobCore.startJob(job, now());
          notify('job-started');
          const workers = [];
          for (let index = 0; index < concurrency; index += 1) {
            workers.push(runWorker());
          }
          await Promise.all(workers);
          notify('job-settled');
          return currentJob;
        }

        function start(job) {
          if (running) {
            return Promise.reject(errorWithCode(
              'IMPORT_QUEUE_ALREADY_RUNNING',
              'Import queue runner is already running.'
            ));
          }
          if (!job || job.status !== 'ready') {
            return Promise.reject(errorWithCode(
              'INVALID_IMPORT_QUEUE_JOB',
              'Import queue runner can start only a ready ImportJob.'
            ));
          }
          running = true;
          return execute(job).finally(function() {
            running = false;
          });
        }

        function cancel() {
          if (!running || !currentJob || currentJob.status !== 'running') return currentJob;
          currentJob = ImportJobCore.requestCancel(currentJob, now());
          notify('cancel-requested');
          return currentJob;
        }

        function isRunning() {
          return running;
        }

        return {
          start: start,
          cancel: cancel,
          isRunning: isRunning
        };
      }

      return {
        create: create
      };
    })();

    function restorePickerSelectionFocus(container, selector, button, shouldRestoreFocus) {
      if (!shouldRestoreFocus || button.isConnected) return;
      const selectedButton = container.querySelector(selector + '[aria-pressed="true"]');
      if (selectedButton) selectedButton.focus();
    }

    function normalizedPickerColor(value) {
      const normalized = String(value || '').trim().toLowerCase();
      const option = PIN_COLORS.find(function(color) {
        return String(color.hex).toLowerCase() === normalized;
      });
      return option ? option.hex : PIN_COLORS[0].hex;
    }

    function normalizedPickerIcon(value) {
      const normalized = String(value || '').trim().toLowerCase();
      return PIN_ICONS.some(function(icon) { return icon.id === normalized; })
        ? normalized
        : PIN_ICONS[0].id;
    }

    function createPickerSvgElement(tagName, attributes) {
      const node = typeof document.createElementNS === 'function'
        ? document.createElementNS('http://www.w3.org/2000/svg', tagName)
        : document.createElement(tagName);
      Object.keys(attributes || {}).forEach(function(name) {
        node.setAttribute(name, attributes[name]);
      });
      return node;
    }

    function appendPickerIcon(button, iconId) {
      const svg = createPickerSvgElement('svg', {
        viewBox: '0 0 30 24',
        'aria-hidden': 'true'
      });
      const common = {
        fill: 'none', stroke: 'currentColor', 'stroke-width': '1.8',
        'stroke-linecap': 'round', 'stroke-linejoin': 'round'
      };
      const descriptors = {
        default: [
          ['circle', { cx: '15', cy: '12', r: '5', fill: 'none', stroke: 'currentColor', 'stroke-width': '1.8' }],
          ['circle', { cx: '15', cy: '12', r: '1.5', fill: 'currentColor' }]
        ],
        photo: [
          ['path', { d: 'M8 9h3l1.3-2h5.4L19 9h3v9H8V9Z', fill: 'none', stroke: 'currentColor', 'stroke-width': '1.8', 'stroke-linejoin': 'round' }],
          ['circle', { cx: '15', cy: '13.5', r: '3', fill: 'none', stroke: 'currentColor', 'stroke-width': '1.8' }]
        ],
        food: [['path', Object.assign({ d: 'M9.5 5.5V19M7 5.5v5c0 1.4 1.1 2.5 2.5 2.5s2.5-1.1 2.5-2.5v-5M19 5.5c-2.1 1.7-3.2 4-3.2 7.1H19V19' }, common)]],
        hotel: [['path', Object.assign({ d: 'M7 7v12M23 11v8M7 12h16v5H7M9 9h5v3H9V9Z' }, common)]],
        nature: [['path', Object.assign({ d: 'M21 6.5c-7.2.1-11.2 3.8-10.4 10.4C17 17.7 20.9 13.7 21 6.5ZM10.8 18c2-3.1 4.5-5.7 7.7-7.8' }, common)]],
        shop: [['path', Object.assign({ d: 'M9 10h12l-1 9H10l-1-9ZM12 10V8.5a3 3 0 0 1 6 0V10' }, common)]],
        transit: [
          ['path', Object.assign({ d: 'M9 7.5c0-1.1 2.7-2 6-2s6 .9 6 2V16c0 1.1-.9 2-2 2h-8a2 2 0 0 1-2-2V7.5ZM9 12h12M12 18l-2 2M18 18l2 2' }, common)],
          ['circle', { cx: '12', cy: '15', r: '1', fill: 'currentColor' }],
          ['circle', { cx: '18', cy: '15', r: '1', fill: 'currentColor' }]
        ],
        warning: [
          ['path', { d: 'M15 5.5 23 19H7L15 5.5Z', fill: 'none', stroke: 'currentColor', 'stroke-width': '1.8', 'stroke-linejoin': 'round' }],
          ['path', { d: 'M15 10v4.3', stroke: 'currentColor', 'stroke-width': '1.8', 'stroke-linecap': 'round' }],
          ['circle', { cx: '15', cy: '17', r: '1', fill: 'currentColor' }]
        ]
      };
      (descriptors[normalizedPickerIcon(iconId)] || descriptors.default).forEach(function(descriptor) {
        svg.appendChild(createPickerSvgElement(descriptor[0], descriptor[1]));
      });
      button.appendChild(svg);
    }

    function renderColorPaletteButtons(container, selectedColor, onChange, options) {
      const settings = options || {};
      const selected = normalizedPickerColor(selectedColor);
      const hasExplicitDisabled = Object.prototype.hasOwnProperty.call(settings, 'disabled');
      const disabled = hasExplicitDisabled
        ? settings.disabled === true
        : container.classList.contains('is-disabled');
      container.value = selected;
      container.classList.toggle('is-disabled', disabled);
      container.replaceChildren();
      PIN_COLORS.forEach(function(color) {
        const button = document.createElement('button');
        const isSelected = String(color.hex).toLowerCase() === String(selected).toLowerCase();
        button.type = 'button';
        button.className = 'color-swatch' + (isSelected ? ' selected' : '');
        button.style.backgroundColor = color.hex;
        const labelId = 'import.palette.' + String(color.csvName || '').replace('-', '_');
        if (color.csvName) {
          button.dataset.i18nTitle = labelId;
          button.dataset.i18nAriaLabel = labelId;
        }
        button.title = color.csvName ? DtpI18n.t(labelId) : color.label;
        button.dataset.pinColor = color.hex;
        button.setAttribute('aria-label', button.title);
        button.setAttribute('aria-pressed', String(isSelected));
        button.disabled = disabled;
        button.addEventListener('click', function() {
          if (button.disabled || typeof onChange !== 'function') return;
          const shouldRestoreFocus = document.activeElement === button;
          onChange(color.hex);
          restorePickerSelectionFocus(container, '.color-swatch', button, shouldRestoreFocus);
        });
        container.appendChild(button);
      });
    }

    function renderIconPickerButtons(container, selectedIcon, onChange, options) {
      const settings = options || {};
      const selected = normalizedPickerIcon(selectedIcon);
      const hasExplicitDisabled = Object.prototype.hasOwnProperty.call(settings, 'disabled');
      const disabled = hasExplicitDisabled
        ? settings.disabled === true
        : container.classList.contains('is-disabled');
      container.value = selected;
      container.classList.toggle('is-disabled', disabled);
      container.replaceChildren();
      PIN_ICONS.forEach(function(icon) {
        const button = document.createElement('button');
        const isSelected = icon.id === selected;
        button.type = 'button';
        button.className = 'icon-choice' + (isSelected ? ' selected' : '');
        const labelId = 'import.palette.' + icon.id;
        button.dataset.i18nTitle = labelId;
        button.dataset.i18nAriaLabel = labelId;
        button.title = DtpI18n.t(labelId);
        button.dataset.pinIcon = icon.id;
        button.setAttribute('aria-label', button.title);
        button.setAttribute('aria-pressed', String(isSelected));
        button.disabled = disabled;
        appendPickerIcon(button, icon.id);
        button.addEventListener('click', function() {
          if (button.disabled || typeof onChange !== 'function') return;
          const shouldRestoreFocus = document.activeElement === button;
          onChange(icon.id);
          restorePickerSelectionFocus(container, '.icon-choice', button, shouldRestoreFocus);
        });
        container.appendChild(button);
      });
    }

    const ImportPreviewUI = (function() {
      const FIELD_IDS = [
        'import-preview-edit-title', 'import-preview-edit-description',
        'import-preview-edit-lat', 'import-preview-edit-lng', 'import-preview-edit-captured-at',
        'import-preview-edit-links', 'import-preview-edit-tags', 'import-preview-edit-color', 'import-preview-edit-icon',
        'import-preview-edit-status',
        'import-preview-edit-metadata-status', 'import-preview-edit-conversion-status'
      ];
      const STATUS_LABELS = {
        queued: 'import.preview.review',
        processing: 'import.preview.saving',
        succeeded: 'import.preview.saved',
        failed: 'import.preview.failed'
      };
      let currentJob = null;
      let selectedItemId = null;
      let primaryAction = null;
      let cancelAction = null;
      let resumeAction = null;
      let retryAction = null;
      let draftChangeAction = null;
      let closeAction = null;
      let closePolicy = 'standard';
      let completionKind = 'photo';
      let resourceUrlApi = typeof URL !== 'undefined' ? URL : null;
      let operationPending = false;
      let presetLoadAction = null;
      let presetListAction = null;
      let presetOptions = [];
      let presetLoading = false;
      let presetApplying = false;
      let presetError = '';
      let presetLoadFailed = false;
      let presetRequestToken = 0;
      let trackMatchController = null;
      let activeFilter = 'all';
      let previewVariant = 'generic';
      let previewReadOnlyFields = false;
      let previewLabels = null;
      let eventsBound = false;

      function element(id) {
        return document.getElementById(id);
      }

      function text(value) {
        return value == null ? '' : String(value);
      }

      function renderImportPreviewMetadataOptions() {
        const statusOptions = [''].concat(PIN_STATUSES).map(function(status) {
          const option = document.createElement('option');
          option.value = status;
          option.dataset.i18n = 'view.status.' + (status || 'unset');
          option.textContent = DtpI18n.t(option.dataset.i18n);
          return option;
        });
        element('import-preview-edit-status').replaceChildren.apply(
          element('import-preview-edit-status'),
          statusOptions
        );
      }

      function selectedItem() {
        if (!currentJob || !selectedItemId) return null;
        return currentJob.items.find(function(item) {
          return item.id === selectedItemId;
        }) || null;
      }

      function isEditable() {
        const hasEditAccess = typeof canEdit !== 'function' || canEdit();
        return hasEditAccess && !previewReadOnlyFields && !!currentJob && currentJob.status === 'idle';
      }

      function isPresetViewActive(token) {
        return token === presetRequestToken
          && !!currentJob
          && element('import-preview-overlay').classList.contains('open');
      }

      function selectedPreset() {
        const presetId = text(element('import-preview-preset-select').value);
        return presetOptions.find(function(preset) {
          return preset.enabled === true && preset.presetId === presetId;
        }) || null;
      }

      function renderPresetControls() {
        const select = element('import-preview-preset-select');
        const selectedId = text(select.value);
        const enabledPresets = presetOptions.filter(function(preset) { return preset.enabled === true; });
        const options = enabledPresets.map(function(preset) {
          const option = document.createElement('option');
          option.value = text(preset.presetId);
          option.textContent = text(preset.name);
          option.title = text(preset.name);
          option.setAttribute('aria-label', text(preset.name));
          return option;
        });
        select.replaceChildren.apply(select, options);
        const selectionExists = enabledPresets.some(function(preset) { return preset.presetId === selectedId; });
        select.value = selectionExists ? selectedId : (enabledPresets[0] ? text(enabledPresets[0].presetId) : '');

        const available = enabledPresets.length > 0;
        const actionable = isEditable() && !operationPending && !presetLoading && !presetApplying && available;
        select.disabled = !actionable;
        element('import-preview-preset-apply-selected').disabled = !actionable || !selectedItem();
        element('import-preview-preset-apply-all').disabled = !actionable || !currentJob || currentJob.items.length === 0;
        const retry = element('import-preview-preset-retry');
        retry.style.display = presetLoadFailed && isEditable() ? '' : 'none';
        retry.disabled = !presetLoadFailed || presetLoading || presetApplying || !isEditable();
        const status = presetLoading ? DtpI18n.t('import.preview.loadingPresets')
          : (!presetError && !available ? DtpI18n.t('import.preview.noPresets') : '');
        element('import-preview-preset-status').textContent = status;
        element('import-preview-preset-error').textContent = presetError ? DtpI18n.t(presetError) : '';
        element('import-preview-preset-error').style.display = presetError ? 'block' : 'none';
      }

      function loadPresetOptions(forceReload) {
        const requestToken = ++presetRequestToken;
        presetOptions = [];
        presetError = '';
        presetLoadFailed = false;
        if (typeof presetLoadAction !== 'function' || typeof presetListAction !== 'function') {
          presetLoading = false;
          renderPresetControls();
          return Promise.resolve([]);
        }
        presetLoading = true;
        renderPresetControls();
        return Promise.resolve().then(function() {
          return presetLoadAction(!!forceReload);
        }).then(function() {
          if (!isPresetViewActive(requestToken)) return [];
          const loaded = presetListAction();
          presetOptions = (Array.isArray(loaded) ? loaded : []).filter(function(preset) {
            return preset && preset.enabled === true;
          }).slice().sort(function(left, right) {
            return Number(left.orderIndex) - Number(right.orderIndex);
          });
          return presetOptions;
        }).catch(function(_error) {
          if (isPresetViewActive(requestToken)) {
            presetOptions = [];
            presetError = 'import.preview.presetFailure';
            presetLoadFailed = true;
          }
          return [];
        }).finally(function() {
          if (!isPresetViewActive(requestToken)) return;
          presetLoading = false;
          renderPresetControls();
        });
      }

      function presetPatch(applied) {
        return {
          tags: applied.tags.slice(),
          color: applied.color,
          icon: applied.icon,
          status: applied.status
        };
      }

      function startPresetApplication(applyToAll) {
        if (presetApplying || presetLoading || operationPending || !isEditable()) return;
        const preset = selectedPreset();
        const item = selectedItem();
        if (!preset || (!applyToAll && !item)) return;
        const requestToken = presetRequestToken;
        const selectedId = item ? item.id : null;
        presetApplying = true;
        presetError = '';
        presetLoadFailed = false;
        renderPresetControls();
        Promise.resolve().then(function() {
          if (!isPresetViewActive(requestToken) || !isEditable()) return;
          if (applyToAll) {
            const updates = currentJob.items.map(function(currentItem) {
              return {
                itemId: currentItem.id,
                patch: presetPatch(InputPresetApplyCore.apply(currentItem, preset))
              };
            });
            currentJob = ImportJobCore.updateDraftItems(currentJob, updates);
          } else {
            const currentItem = currentJob.items.find(function(candidate) { return candidate.id === selectedId; });
            if (!currentItem) return;
            const applied = InputPresetApplyCore.apply(currentItem, preset);
            currentJob = ImportJobCore.updateDraftItem(currentJob, selectedId, presetPatch(applied));
          }
          notifyDraftChange();
        }).catch(function(_error) {
          if (isPresetViewActive(requestToken)) {
            presetError = 'import.preview.presetApply';
            presetLoadFailed = false;
          }
        }).finally(function() {
          if (!isPresetViewActive(requestToken)) return;
          presetApplying = false;
          render();
        });
      }

      function isCloseLocked() {
        return operationPending || (!!currentJob && (
          currentJob.status === 'running'
          || currentJob.items.some(function(item) { return item.uploadStatus === 'processing'; })
        ));
      }

      function canStart() {
        if (!currentJob || operationPending || typeof primaryAction !== 'function') return false;
        if (currentJob.status === 'ready') return true;
        if (currentJob.status !== 'idle') return false;
        let hasQueuedItem = false;
        const hasOnlyReadyItems = currentJob.items.every(function(item) {
          if (item.uploadStatus === 'queued') hasQueuedItem = true;
          return item.uploadStatus === 'queued' || item.uploadStatus === 'succeeded';
        });
        return hasQueuedItem && hasOnlyReadyItems;
      }

      function jobStatusText() {
        if (!currentJob || currentJob.status === 'idle') return DtpI18n.t('import.preview.preparing');
        if (currentJob.status === 'ready') return DtpI18n.t('import.preview.ready');
        if (currentJob.status === 'running') return DtpI18n.t('import.preview.running');
        if (currentJob.status === 'cancelled') {
          return currentJob.counts.processing > 0 ? DtpI18n.t('import.preview.cancelling') : DtpI18n.t('import.preview.cancelled');
        }
        if (currentJob.status === 'completed') {
          return currentJob.counts.failed > 0 ? DtpI18n.t('import.preview.partial') : DtpI18n.t('import.preview.complete');
        }
        return text(currentJob.status);
      }

      function statusLabel(status) {
        return STATUS_LABELS[status] ? DtpI18n.t(STATUS_LABELS[status]) : text(status);
      }

      function failureGuidance(item) {
        if (!item || item.uploadStatus !== 'failed' || item.retryable !== false) return '';
        if (/^(?:CSV_ROW_|GEOJSON_FEATURE_)/.test(text(item.errorCode))) return DtpI18n.t('import.preview.remove');
        const inputErrorCodes = [
          'INVALID_IMPORT_PAYLOAD', 'INVALID_IDEMPOTENCY_KEY',
          'IDEMPOTENCY_PAYLOAD_CONFLICT', 'IMPORT_UPLOAD_FILE_REQUIRED',
          'INVALID_IMPORT_PROCESS_CONTEXT'
        ];
        return inputErrorCodes.indexOf(text(item.errorCode)) !== -1
          ? DtpI18n.t('import.preview.edit')
          : DtpI18n.t('import.preview.contact');
      }

      function itemFailureText(item) {
        if (item && item.uploadStatus === 'failed' && item.retryable !== false
            && item.errorCode === 'IMPORT_ITEM_SAVE_FAILED') {
          return DtpI18n.t('import.preview.unknown');
        }
        return [text(ImportJobCore.errorLabel(item)), failureGuidance(item)].filter(Boolean).join('\n');
      }

      function previewVariantForJob(job) {
        const sourceType = text(job && job.sourceType);
        if (sourceType === 'multi-photo' || sourceType === 'photo') return 'photo';
        if (sourceType === 'csv') return 'csv';
        if (sourceType === 'geojson') return 'geojson';
        return 'generic';
      }

      function assertPreviewVariantIsNotMixed(job) {
        const expectedByJobType = {
          'multi-photo': 'photo', csv: 'csv', geojson: 'geojson'
        };
        const expected = expectedByJobType[text(job && job.sourceType)];
        if (!expected) return;
        const mixed = job.items.some(function(item) {
          const itemType = text(item && item.sourceType);
          return itemType && itemType !== expected;
        });
        if (mixed) throw new Error('ImportPreviewUI does not accept mixed source variants.');
      }

      function itemMatchesFilter(item) {
        if (activeFilter === 'all') return true;
        if (activeFilter === 'needs-review') return item.uploadStatus === 'queued';
        return item.uploadStatus === activeFilter;
      }

      function visibleItems() {
        return currentJob ? currentJob.items.filter(itemMatchesFilter) : [];
      }

      function retryableFailureCount() {
        if (!currentJob) return 0;
        return currentJob.items.filter(function(item) {
          return item.uploadStatus === 'failed' && item.retryable !== false;
        }).length;
      }

      function appendText(parent, tagName, className, value) {
        const child = document.createElement(tagName);
        child.className = className;
        child.textContent = text(value);
        parent.appendChild(child);
        return child;
      }

      function trackMatchStatusLabel(status) {
        const labels = {
          'matched-exact': DtpI18n.t('import.match.exact'),
          'matched-interpolated': DtpI18n.t('import.match.interpolated'),
          'matched-endpoint': DtpI18n.t('import.match.endpoint'),
          'skipped-existing-gps': DtpI18n.t('import.match.gps'),
          'photo-time-missing': DtpI18n.t('import.match.missing'),
          'photo-time-invalid': DtpI18n.t('import.match.invalid'),
          'track-time-unavailable': DtpI18n.t('import.match.untimed'),
          'outside-track-range': DtpI18n.t('import.match.outside'),
          'gap-too-large': DtpI18n.t('import.match.gap'),
          ambiguous: DtpI18n.t('import.match.multiple'),
          'photo-input-invalid': DtpI18n.t('import.match.check')
        };
        return labels[status] || DtpI18n.t('import.match.check');
      }

      function trackMatchWarningText(warning) {
        const templates = {
          TRACK_MATCH_POINTS_WITHOUT_TIME: 'import.match.noTime',
          TRACK_MATCH_LARGE_GAPS: 'import.match.largeGap',
          TRACK_MATCH_DUPLICATE_TIMESTAMPS: 'import.match.duplicate',
          TRACK_MATCH_NON_MONOTONIC_EDGES: 'import.match.reversed',
          TRACK_MATCH_OVERLAPPING_SEGMENTS: 'import.match.overlap'
        };
        const template = templates[warning && warning.code];
        const count = warning && Number.isInteger(warning.count) && warning.count >= 0
          ? warning.count : 0;
        return template ? DtpI18n.t(template, { count: count }) : '';
      }

      function trackMatchDateText(value) {
        if (!value) return DtpI18n.t('import.match.unknownTime');
        const date = new Date(value);
        if (!Number.isFinite(date.getTime())) return DtpI18n.t('import.match.unknownTime');
        return date.toLocaleString(DtpI18n.language, {
          year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23'
        });
      }

      function trackMatchOptionLabel(track) {
        return DtpI18n.t('import.match.option', {
          name: text(track.name), start: trackMatchDateText(track.startTime), end: trackMatchDateText(track.endTime),
          points: DtpI18n.t('import.match.points', { count: Number(track.pointCount || 0).toLocaleString(DtpI18n.language) })
        });
      }

      function selectedTrackMatchModel() {
        if (!trackMatchController || !currentJob || currentJob.sourceType !== 'multi-photo') return null;
        try {
          return trackMatchController.getViewModel(currentJob);
        } catch (_error) {
          return null;
        }
      }

      function renderTrackMatchCounts(model) {
        const container = element('multi-photo-track-counts');
        container.replaceChildren();
        const counts = model && model.result && model.result.counts;
        if (!counts) return;
        [
          [DtpI18n.t('import.match.count.total'), counts.total], [DtpI18n.t('import.match.count.matched'), counts.matched], [DtpI18n.t('import.match.count.exact'), counts.exact],
          [DtpI18n.t('import.match.count.interpolated'), counts.interpolated], [DtpI18n.t('import.match.count.endpoint'), counts.endpoint], [DtpI18n.t('import.match.count.gps'), counts.skippedExistingGps],
          [DtpI18n.t('import.match.missing'), counts.missingTime], [DtpI18n.t('import.match.count.invalid'), counts.invalidTime],
          [DtpI18n.t('import.match.count.outside'), counts.outsideRange], [DtpI18n.t('import.match.count.gap'), counts.gapTooLarge],
          [DtpI18n.t('import.match.count.ambiguous'), counts.ambiguous], [DtpI18n.t('import.match.count.bad'), counts.invalidInput]
        ].forEach(function(entry) {
          appendText(container, 'span', '', entry[0] + ' ' + text(entry[1] || 0));
        });
      }

      function renderTrackMatchWarnings(model) {
        const container = element('multi-photo-track-warnings');
        container.replaceChildren();
        const warnings = model && model.result && Array.isArray(model.result.warnings)
          ? model.result.warnings : [];
        warnings.forEach(function(warning) {
          const message = trackMatchWarningText(warning);
          if (message) appendText(container, 'div', '', message);
        });
        if (model && model.candidateWarningCode === 'TRACK_MATCH_REVISION_CONFLICT') {
          appendText(
            container,
            'div',
            '',
            DtpI18n.t('import.match.excluded')
          );
        }
      }

      function renderTrackMatchResults(model) {
        const container = element('multi-photo-track-results');
        container.replaceChildren();
        const results = model && model.result && Array.isArray(model.result.results)
          ? model.result.results : [];
        const byItemId = Object.create(null);
        results.forEach(function(result) { byItemId[result.itemId] = result; });
        (currentJob ? currentJob.items : []).forEach(function(item) {
          const result = byItemId[item.id];
          if (!result) return;
          const row = document.createElement('div');
          row.className = 'multi-photo-track-result';
          const matched = ['matched-exact', 'matched-interpolated', 'matched-endpoint']
            .indexOf(text(result.status)) !== -1;
          if (matched) {
            const checkbox = document.createElement('input');
            checkbox.type = 'checkbox';
            checkbox.dataset.trackMatchItemId = item.id;
            checkbox.checked = model.selectedItemIds.indexOf(item.id) !== -1;
            checkbox.disabled = !!model.stale || !!model.running || currentJob.status !== 'idle';
            checkbox.setAttribute('aria-label', DtpI18n.t('import.match.apply', { name: item.title || ImportJobCore.sourceLabel(item) || DtpI18n.t('import.match.untitled') }));
            row.appendChild(checkbox);
          }
          const copy = document.createElement('div');
          copy.className = 'multi-photo-track-result-copy';
          appendText(copy, 'span', 'multi-photo-track-result-title', item.title || ImportJobCore.sourceLabel(item) || DtpI18n.t('import.match.untitled'));
          let status = trackMatchStatusLabel(result.status);
          if (model.appliedItemIds.indexOf(item.id) !== -1) status = DtpI18n.t('import.match.appliedStatus', { status: status });
          appendText(copy, 'span', 'multi-photo-track-result-status', status);
          row.appendChild(copy);
          container.appendChild(row);
        });
      }

      function trackMatchStatusText(model) {
        if (!model.tracks.length) return DtpI18n.t('import.match.empty');
        if (model.running) return DtpI18n.t('import.match.busy');
        if (model.stale) return DtpI18n.t('import.match.stale');
        if (model.noticeCode === 'applied') return DtpI18n.t('import.match.success');
        if (model.result) return DtpI18n.t('import.match.choose');
        if (!model.canRun) return DtpI18n.t('import.match.settings');
        return DtpI18n.t('import.match.instructions');
      }

      function renderTrackMatch(keepInputs) {
        const panel = element('multi-photo-track-match-panel');
        const model = selectedTrackMatchModel();
        if (!model || model.enabled !== true) {
          panel.style.display = 'none';
          element('multi-photo-track-counts').replaceChildren();
          element('multi-photo-track-warnings').replaceChildren();
          element('multi-photo-track-results').replaceChildren();
          return;
        }
        panel.style.display = '';
        const select = element('multi-photo-track-select');
        const options = model.tracks.map(function(track) {
          const option = document.createElement('option');
          option.value = text(track.trackId);
          option.textContent = trackMatchOptionLabel(track);
          return option;
        });
        if (!options.length) {
          const option = document.createElement('option');
          option.value = '';
          option.textContent = DtpI18n.t('import.match.noRoutes');
          options.push(option);
        }
        select.replaceChildren.apply(select, options);
        select.value = text(model.trackId);
        select.disabled = model.running || !model.tracks.length || currentJob.status !== 'idle';
        if (!keepInputs) {
          setFieldValue('multi-photo-track-utc-offset', model.utcOffsetText);
          setFieldValue('multi-photo-track-clock-correction', model.clockCorrectionSeconds);
          setFieldValue('multi-photo-track-max-gap', model.maxInterpolationGapSeconds);
          setFieldValue('multi-photo-track-endpoint-tolerance', model.endpointToleranceSeconds);
        }
        [
          'multi-photo-track-utc-offset', 'multi-photo-track-clock-correction',
          'multi-photo-track-max-gap', 'multi-photo-track-endpoint-tolerance'
        ].forEach(function(id) {
          element(id).disabled = model.running || currentJob.status !== 'idle';
        });
        const statusText = trackMatchStatusText(model);
        element('multi-photo-track-status').textContent = statusText;
        element('multi-photo-track-error').textContent = text(model.errorMessage);
        element('multi-photo-track-error').style.display = model.errorMessage ? 'block' : 'none';
        const runButton = element('multi-photo-track-run');
        runButton.disabled = !model.canRun;
        runButton.title = model.canRun ? '' : statusText;
        const clearButton = element('multi-photo-track-clear');
        clearButton.disabled = !model.result || model.running;
        const applyButton = element('multi-photo-track-apply');
        applyButton.textContent = model.selectedItemIds.length
          ? DtpI18n.t('import.match.applySelected', { count: model.selectedItemIds.length })
          : DtpI18n.t('import.preview.apply');
        applyButton.disabled = !model.canApply;
        applyButton.title = model.canApply ? '' : statusText;
        renderTrackMatchCounts(model);
        renderTrackMatchWarnings(model);
        renderTrackMatchResults(model);
      }

      function coordinateText(item) {
        if (item.lat === null || item.lng === null) return DtpI18n.t('import.preview.unplaced');
        return text(item.lat) + ', ' + text(item.lng);
      }

      function renderCounts() {
        const counts = currentJob ? currentJob.counts : null;
        element('import-preview-count-total').textContent = text(counts ? counts.total : 0);
        element('import-preview-count-waiting').textContent = text(counts ? counts.waiting : 0);
        element('import-preview-count-processing').textContent = text(counts ? counts.processing : 0);
        element('import-preview-count-succeeded').textContent = text(counts ? counts.succeeded : 0);
        element('import-preview-count-failed').textContent = text(counts ? counts.failed : 0);
        [
          ['import-preview-filter-all', 'all'],
          ['import-preview-filter-needs-review', 'needs-review'],
          ['import-preview-filter-processing', 'processing'],
          ['import-preview-filter-succeeded', 'succeeded'],
          ['import-preview-filter-failed', 'failed']
        ].forEach(function(entry) {
          element(entry[0]).setAttribute('aria-pressed', activeFilter === entry[1] ? 'true' : 'false');
        });
      }

      function renderItems() {
        const list = element('import-preview-list');
        const focusedId = document.activeElement?.dataset?.importItemId;
        list.replaceChildren();
        const items = visibleItems();
        element('import-preview-empty').style.display = items.length ? 'none' : 'block';
        items.forEach(function(item) {
          const button = document.createElement('button');
          button.type = 'button';
          button.dataset.importItemId = item.id;
          button.className = 'import-preview-item status-' + item.uploadStatus;
          if (item.id === selectedItemId) button.classList.add('is-selected');
          button.setAttribute('aria-pressed', item.id === selectedItemId ? 'true' : 'false');
          appendText(button, 'div', 'import-preview-item-title', item.title || ImportJobCore.sourceLabel(item) || DtpI18n.t('import.match.untitled'));
          appendText(button, 'div', 'import-preview-item-meta', coordinateText(item));
          appendText(button, 'div', 'import-preview-item-status', statusLabel(item.uploadStatus));
          if (item.uploadStatus === 'failed' && item.error) {
            appendText(button, 'div', 'import-preview-item-error', itemFailureText(item));
          }
          list.appendChild(button);
          if (focusedId === item.id) button.focus({ preventScroll: true });
        });
      }

      function safePreviewUrl(item) {
        const value = text(item && item.runtime && item.runtime.previewUrl).trim();
        if (/^blob:[^\s]+$/i.test(value)) return value;
        if (/^data:image\/(?:png|jpeg|gif|webp);base64,[a-z0-9+/=\s]+$/i.test(value)) return value;
        return '';
      }

      function setFieldValue(id, value) {
        element(id).value = value == null ? '' : text(value);
      }

      function clearImportPreviewPhoto() {
        const imageTrigger = element('import-preview-image-trigger');
        const image = element('import-preview-image');
        if (typeof closePhotoViewerForTrigger === 'function') {
          closePhotoViewerForTrigger(imageTrigger, { restoreFocus: false });
        }
        if (typeof updatePhotoViewerTrigger === 'function') {
          updatePhotoViewerTrigger(imageTrigger, image, {
            sourceUrl: '', title: DtpI18n.t('import.preview.item'), alt: DtpI18n.t('import.preview.image')
          });
        } else {
          image.removeAttribute('src');
          image.style.display = 'none';
          imageTrigger.hidden = true;
          imageTrigger.disabled = true;
        }
      }

      function renderEditor() {
        const item = selectedItem();
        const editable = isEditable() && !!item && item.uploadStatus === 'queued';
        FIELD_IDS.forEach(function(id) {
          element(id).disabled = !editable;
        });
        element('import-preview-delete').disabled = !isEditable() || !item;
        element('import-preview-editor').classList.toggle('is-disabled', !editable);

        const imageTrigger = element('import-preview-image-trigger');
        const image = element('import-preview-image');
        const previewUrl = safePreviewUrl(item);
        const photoTitle = text(item && (item.title || ImportJobCore.sourceLabel(item))).trim() || DtpI18n.t('import.preview.item');
        if (typeof updatePhotoViewerTrigger === 'function') {
          updatePhotoViewerTrigger(imageTrigger, image, {
            sourceUrl: previewUrl,
            title: photoTitle,
            alt: DtpI18n.t('import.preview.alt', { name: photoTitle })
          });
        } else if (previewUrl) {
          image.setAttribute('src', previewUrl);
          image.style.display = 'block';
          imageTrigger.hidden = false;
          imageTrigger.disabled = false;
        } else {
          image.removeAttribute('src');
          image.style.display = 'none';
          imageTrigger.hidden = true;
          imageTrigger.disabled = true;
        }

        element('import-preview-item-status').textContent = item ? statusLabel(item.uploadStatus) : '';
        const error = item && item.uploadStatus === 'failed' ? itemFailureText(item) : '';
        element('import-preview-item-error').textContent = error;
        element('import-preview-item-error').style.display = error ? 'block' : 'none';
        element('import-preview-location-summary').textContent = item ? coordinateText(item) : DtpI18n.t('import.preview.unplaced');

        setFieldValue('import-preview-edit-title', item && item.title);
        setFieldValue('import-preview-edit-description', item && item.description);
        setFieldValue('import-preview-edit-lat', item && item.lat);
        setFieldValue('import-preview-edit-lng', item && item.lng);
        setFieldValue('import-preview-edit-captured-at', item && item.capturedAt);
        setFieldValue('import-preview-edit-links', item ? item.links.join('\n') : '');
        setFieldValue('import-preview-edit-tags', item ? item.tags.map(function(tag) { return '#' + tag; }).join(' ') : '');
        renderColorPaletteButtons(
          element('import-preview-edit-color'),
          item && item.color,
          function(value) { applySelectedField('color', value); },
          { disabled: !editable }
        );
        renderIconPickerButtons(
          element('import-preview-edit-icon'),
          item && item.icon,
          function(value) { applySelectedField('icon', value); },
          { disabled: !editable }
        );
        setFieldValue('import-preview-edit-status', item && item.status);
        setFieldValue('import-preview-edit-metadata-status', item && item.metadataStatus);
        setFieldValue('import-preview-edit-conversion-status', item && item.conversionStatus);
      }

      function renderJobStatus() {
        element('import-preview-job-status').textContent = jobStatusText();
        const waitingForCancellation = !!currentJob
          && currentJob.status === 'cancelled'
          && currentJob.counts.processing > 0;
        const note = waitingForCancellation ? DtpI18n.t('import.preview.waiting') : '';
        element('import-preview-operation-note').textContent = note;
        element('import-preview-operation-note').style.display = note ? 'block' : 'none';
        let completion = '';
        if (closePolicy === 'discard-only' && currentJob) {
          if (currentJob.status === 'completed' && currentJob.counts.failed === 0) {
            completion = DtpI18n.t(completionKind === 'pin' ? 'import.preview.pins' : 'import.preview.photos',
              { count: currentJob.counts.succeeded });
          } else if (currentJob.status === 'completed' && currentJob.counts.failed > 0) {
            completion = DtpI18n.t('import.preview.result', { succeeded: currentJob.counts.succeeded, failed: currentJob.counts.failed });
            const retryable = retryableFailureCount();
            if (retryable > 0) completion += '\n' + DtpI18n.t('import.preview.retry');
            if (retryable < currentJob.counts.failed) completion += '\n' + DtpI18n.t('import.preview.noRetry');
          } else if (currentJob.status === 'cancelled' && currentJob.counts.processing === 0) {
            completion = DtpI18n.t('import.preview.cancelledNote');
            if (currentJob.counts.waiting > 0) completion += '\n' + DtpI18n.t('import.preview.resume');
            else if (retryableFailureCount() > 0) completion += '\n' + DtpI18n.t('import.preview.retry');
          }
        }
        element('import-preview-completion-message').textContent = completion;
      }

      function setActionState(id, visible, enabled) {
        const button = element(id);
        button.style.display = visible ? '' : 'none';
        button.disabled = !enabled;
      }

      function renderActions() {
        const status = currentJob ? currentJob.status : '';
        const processing = currentJob ? currentJob.counts.processing : 0;
        const canResume = status === 'cancelled'
          && processing === 0
          && currentJob.counts.waiting > 0
          && !operationPending
          && typeof resumeAction === 'function';
        const canRetry = (status === 'completed'
            || (status === 'cancelled' && processing === 0 && currentJob.counts.waiting === 0))
          && retryableFailureCount() > 0
          && !operationPending
          && typeof retryAction === 'function';
        setActionState(
          'import-preview-primary',
          status === 'idle' || status === 'ready',
          canStart()
        );
        element('import-preview-primary').textContent = text(previewLabels && previewLabels.primaryLabel) || DtpI18n.t('import.preview.start');
        setActionState(
          'import-preview-cancel',
          status === 'running',
          status === 'running' && typeof cancelAction === 'function'
        );
        setActionState(
          'import-preview-resume',
          status === 'cancelled' && processing === 0 && currentJob.counts.waiting > 0,
          canResume
        );
        setActionState(
          'import-preview-retry',
          (status === 'completed' || status === 'cancelled') && currentJob.counts.failed > 0,
          canRetry
        );
        const locked = isCloseLocked();
        const closeButton = element('import-preview-close');
        const discardButton = element('import-preview-discard');
        const discardOnly = closePolicy === 'discard-only';
        closeButton.style.display = discardOnly ? 'none' : '';
        closeButton.disabled = locked;
        discardButton.style.display = '';
        discardButton.textContent = discardOnly
          ? (status === 'completed' && currentJob.counts.failed === 0 ? DtpI18n.t('import.preview.close') : DtpI18n.t('import.preview.discard'))
          : DtpI18n.t('import.preview.discardClose');
        discardButton.disabled = locked;
      }

      function render() {
        renderCounts();
        renderItems();
        renderEditor();
        renderJobStatus();
        renderPresetControls();
        renderTrackMatch();
        renderActions();
      }

      function patchValue(field, rawValue) {
        if (field === 'lat' || field === 'lng') {
          if (rawValue === '') return null;
          return Number(rawValue);
        }
        if (field === 'tags') {
          return text(rawValue).split(/[\s,]+/).map(function(tag) {
            return tag.replace(/^#/, '');
          }).filter(Boolean);
        }
        if (field === 'links') {
          return text(rawValue).split(/\r?\n/).map(function(link) {
            return link.trim();
          }).filter(Boolean);
        }
        return text(rawValue);
      }

      function applySelectedField(field, rawValue) {
        const item = selectedItem();
        if (!field || !isEditable() || !item || item.uploadStatus !== 'queued') return;
        const patch = {};
        patch[field] = patchValue(field, rawValue);
        const previousJob = currentJob;
        try {
          currentJob = ImportJobCore.updateDraftItem(currentJob, selectedItemId, patch);
        } catch (_error) {
          renderEditor();
          return;
        }
        if (trackMatchController && typeof trackMatchController.onDraftChange === 'function') {
          try {
            trackMatchController.onDraftChange(previousJob, currentJob, {
              itemId: selectedItemId, field: field
            });
          } catch (_error) {
            // Track matching is an optional Preview extension.
          }
        }
        notifyDraftChange();
        render();
      }

      function handleListClick(event) {
        const target = event.target && event.target.closest
          ? event.target.closest('[data-import-item-id]')
          : null;
        if (!target || !currentJob) return;
        if (typeof clearDialogValidation === 'function') clearDialogValidation('import-preview-editor');
        selectedItemId = target.dataset.importItemId;
        renderItems();
        renderEditor();
      }

      function handleFilterChange(filter) {
        if (['all', 'needs-review', 'processing', 'succeeded', 'failed'].indexOf(filter) === -1) return;
        activeFilter = filter;
        const items = visibleItems();
        if (!items.some(function(item) { return item.id === selectedItemId; })) {
          selectedItemId = items.length ? items[0].id : null;
        }
        renderCounts();
        renderItems();
        renderEditor();
      }

      function handleEditorChange(event) {
        const target = event.target;
        const field = target && target.dataset ? target.dataset.importField : '';
        applySelectedField(field, target && target.value);
      }

      function handleDelete() {
        if (!isEditable() || !selectedItem()) return;
        clearImportPreviewPhoto();
        const previousJob = currentJob;
        const removedItemId = selectedItemId;
        const removedIndex = currentJob.items.findIndex(function(item) {
          return item.id === selectedItemId;
        });
        currentJob = ImportJobCore.removeDraftItem(currentJob, selectedItemId, resourceUrlApi);
        const nextIndex = Math.min(removedIndex, currentJob.items.length - 1);
        selectedItemId = nextIndex >= 0 ? currentJob.items[nextIndex].id : null;
        if (trackMatchController && typeof trackMatchController.onDraftChange === 'function') {
          try {
            trackMatchController.onDraftChange(previousJob, currentJob, {
              itemId: removedItemId, field: 'remove'
            });
          } catch (_error) {
            // Track matching is an optional Preview extension.
          }
        }
        notifyDraftChange();
        render();
      }

      function handleTrackMatchOptionChange(event) {
        if (!trackMatchController || !currentJob) return;
        const fields = {
          'multi-photo-track-utc-offset': 'utcOffsetText',
          'multi-photo-track-clock-correction': 'clockCorrectionSeconds',
          'multi-photo-track-max-gap': 'maxInterpolationGapSeconds',
          'multi-photo-track-endpoint-tolerance': 'endpointToleranceSeconds'
        };
        const key = fields[event && event.target && event.target.id];
        if (!key) return;
        try {
          trackMatchController.setOption(key, event.target.value, currentJob);
        } catch (_error) {
          // The controller exposes only a sanitized error code through its view model.
        }
        renderTrackMatch();
      }

      function handleTrackMatchRun() {
        if (!trackMatchController || element('multi-photo-track-run').disabled) return;
        try {
          trackMatchController.run(currentJob);
        } catch (_error) {
          // The controller exposes only a sanitized error code through its view model.
        }
        renderTrackMatch();
      }

      function handleTrackMatchApply() {
        if (!trackMatchController || element('multi-photo-track-apply').disabled) return;
        try {
          currentJob = trackMatchController.apply(currentJob);
          notifyDraftChange();
          render();
          element('multi-photo-track-status').focus();
        } catch (_error) {
          renderTrackMatch();
        }
      }

      function handleTrackMatchSelection(event) {
        const target = event && event.target;
        const itemId = target && target.dataset ? target.dataset.trackMatchItemId : '';
        if (!trackMatchController || !itemId || target.type !== 'checkbox') return;
        try {
          trackMatchController.setSelected(itemId, target.checked, currentJob);
        } catch (_error) {
          // Selection errors are represented by the next safe view model.
        }
        renderTrackMatch();
      }

      function notifyDraftChange() {
        if (typeof draftChangeAction !== 'function') return;
        try {
          draftChangeAction(currentJob);
        } catch (_error) {
          // Draft observers must not interrupt preview editing.
        }
      }

      function invokeAction(buttonId, action) {
        if (element(buttonId).disabled || typeof action !== 'function') return;
        try {
          const result = action(currentJob);
          if (result && typeof result.catch === 'function') result.catch(function() {});
        } catch (_error) {
          // Controllers display operation errors; UI events must not leak exceptions.
        }
      }

      function renderLabels(config) {
        element('import-preview-title').textContent = text(config.title) || DtpI18n.t('import.preview.title');
        element('import-preview-source').textContent = text(config.sourceLabel);
        element('import-preview-time-field-label').textContent = text(config.timeFieldLabel) || DtpI18n.t('import.preview.captured');
      }

      // Only refresh localized text. The editor may contain uncommitted changes.
      function refreshLanguage() {
        if (!currentJob || !previewLabels) return;
        renderLabels(previewLabels);
        const item = selectedItem();
        element('import-preview-item-status').textContent = item ? statusLabel(item.uploadStatus) : '';
        element('import-preview-item-error').textContent = item && item.uploadStatus === 'failed' ? itemFailureText(item) : '';
        element('import-preview-location-summary').textContent = item ? coordinateText(item) : DtpI18n.t('import.preview.unplaced');
        const name = item && (item.title || ImportJobCore.sourceLabel(item)) || DtpI18n.t('import.preview.item');
        element('import-preview-image').alt = DtpI18n.t('import.preview.alt', { name: name });
        const focused = document.activeElement && document.activeElement.dataset;
        renderItems();
        renderJobStatus();
        renderActions();
        renderPresetControls();
        renderTrackMatch(true);
        if (focused?.trackMatchItemId) {
          const target = Array.from(element('import-preview-sheet').querySelectorAll('[data-track-match-item-id]'))
            .find(node => node.dataset.trackMatchItemId === focused.trackMatchItemId);
          if (target) target.focus({ preventScroll: true });
        }
      }

      function bindEvents() {
        if (eventsBound) return;
        if (document.addEventListener) document.addEventListener('dtp:languagechange', refreshLanguage);
        element('import-preview-list').addEventListener('click', handleListClick);
        element('import-preview-editor').addEventListener('change', handleEditorChange);
        element('import-preview-delete').addEventListener('click', handleDelete);
        [
          ['import-preview-filter-all', 'all'],
          ['import-preview-filter-needs-review', 'needs-review'],
          ['import-preview-filter-processing', 'processing'],
          ['import-preview-filter-succeeded', 'succeeded'],
          ['import-preview-filter-failed', 'failed']
        ].forEach(function(entry) {
          element(entry[0]).addEventListener('click', function() { handleFilterChange(entry[1]); });
        });
        element('import-preview-preset-apply-selected').addEventListener('click', function() {
          startPresetApplication(false);
        });
        element('import-preview-preset-apply-all').addEventListener('click', function() {
          startPresetApplication(true);
        });
        element('import-preview-preset-retry').addEventListener('click', function() {
          if (!element('import-preview-preset-retry').disabled) loadPresetOptions(true);
        });
        element('multi-photo-track-select').addEventListener('change', function(event) {
          if (!trackMatchController || !currentJob) return;
          try { trackMatchController.setTrack(event.target.value, currentJob); } catch (_error) {}
          renderTrackMatch();
        });
        [
          'multi-photo-track-utc-offset', 'multi-photo-track-clock-correction',
          'multi-photo-track-max-gap', 'multi-photo-track-endpoint-tolerance'
        ].forEach(function(id) {
          element(id).addEventListener('change', handleTrackMatchOptionChange);
        });
        element('multi-photo-track-run').addEventListener('click', handleTrackMatchRun);
        element('multi-photo-track-results').addEventListener('change', handleTrackMatchSelection);
        element('multi-photo-track-apply').addEventListener('click', handleTrackMatchApply);
        element('multi-photo-track-clear').addEventListener('click', function() {
          if (!trackMatchController || element('multi-photo-track-clear').disabled) return;
          try { trackMatchController.clearResult(); } catch (_error) {}
          renderTrackMatch();
        });
        element('import-preview-primary').addEventListener('click', function() {
          invokeAction('import-preview-primary', primaryAction);
        });
        element('import-preview-cancel').addEventListener('click', function() {
          invokeAction('import-preview-cancel', cancelAction);
        });
        element('import-preview-resume').addEventListener('click', function() {
          invokeAction('import-preview-resume', resumeAction);
        });
        element('import-preview-retry').addEventListener('click', function() {
          invokeAction('import-preview-retry', retryAction);
        });
        element('import-preview-close').addEventListener('click', function() { close(); });
        element('import-preview-discard').addEventListener('click', function() { close({ discard: true }); });
        eventsBound = true;
      }

      function setJob(job) {
        if (!job || !Array.isArray(job.items)) {
          throw new Error('ImportPreviewUI requires an ImportJob.');
        }
        assertPreviewVariantIsNotMixed(job);
        currentJob = job;
        previewVariant = previewVariantForJob(job);
        element('import-preview-sheet').setAttribute('data-import-variant', previewVariant);
        const filtered = visibleItems();
        const selectionExists = selectedItemId && filtered.some(function(item) {
          return item.id === selectedItemId;
        });
        if (!selectionExists) selectedItemId = filtered.length ? filtered[0].id : null;
        render();
        return currentJob;
      }

      function clearRetainedState() {
        currentJob = null;
        selectedItemId = null;
        primaryAction = null;
        cancelAction = null;
        resumeAction = null;
        retryAction = null;
        draftChangeAction = null;
        closeAction = null;
        closePolicy = 'standard';
        completionKind = 'photo';
        resourceUrlApi = typeof URL !== 'undefined' ? URL : null;
        presetLoadAction = null;
        presetListAction = null;
        presetOptions = [];
        presetLoading = false;
        presetApplying = false;
        presetError = '';
        presetLoadFailed = false;
        operationPending = false;
        trackMatchController = null;
        activeFilter = 'all';
        previewVariant = 'generic';
        previewReadOnlyFields = false;
        previewLabels = null;
        element('import-preview-sheet').setAttribute('data-import-variant', previewVariant);
        element('import-preview-sheet').setAttribute('data-import-read-only', 'false');
      }

      function open(options) {
        const config = options || {};
        try {
          if (typeof clearDialogValidation === 'function') clearDialogValidation('import-preview-editor');
          bindEvents();
          renderImportPreviewMetadataOptions();
          primaryAction = typeof config.onPrimaryAction === 'function' ? config.onPrimaryAction : null;
          cancelAction = typeof config.onCancelAction === 'function' ? config.onCancelAction : null;
          resumeAction = typeof config.onResumeAction === 'function' ? config.onResumeAction : null;
          retryAction = typeof config.onRetryAction === 'function' ? config.onRetryAction : null;
          draftChangeAction = typeof config.onDraftChange === 'function' ? config.onDraftChange : null;
          closeAction = typeof config.onClose === 'function' ? config.onClose : null;
          trackMatchController = config.job && config.job.sourceType === 'multi-photo'
            && config.trackMatch && typeof config.trackMatch.getViewModel === 'function'
            ? config.trackMatch : null;
          previewReadOnlyFields = config.readOnlyFields === true;
          element('import-preview-sheet').setAttribute(
            'data-import-read-only',
            previewReadOnlyFields ? 'true' : 'false'
          );
          closePolicy = config.closePolicy === 'discard-only' ? 'discard-only' : 'standard';
          completionKind = config.completionKind === 'pin' ? 'pin' : 'photo';
          resourceUrlApi = config.resourceUrlApi
            && typeof config.resourceUrlApi.revokeObjectURL === 'function'
            ? config.resourceUrlApi
            : (typeof URL !== 'undefined' ? URL : null);
          presetLoadAction = typeof config.loadInputPresets === 'function'
            ? config.loadInputPresets
            : (typeof ensureInputPresetsLoaded === 'function' ? function(forceReload) {
              return forceReload ? reloadInputPresets() : ensureInputPresetsLoaded();
            } : null);
          presetListAction = typeof config.getInputPresets === 'function'
            ? config.getInputPresets
            : (typeof getEnabledInputPresets === 'function' ? getEnabledInputPresets : null);
          presetOptions = [];
          presetLoading = false;
          presetApplying = false;
          presetError = '';
          presetLoadFailed = false;
          operationPending = false;
          activeFilter = 'all';
          previewLabels = config;
          renderLabels(config);
          clearOperationError();
          setJob(config.job);
          if (typeof openOverlay === 'function') openOverlay('import-preview-overlay');
          else element('import-preview-overlay').classList.add('open');
          const content = element('import-preview-sheet').querySelector?.('.dialog-scroll-content');
          if (content) content.scrollTop = 0;
          loadPresetOptions(false);
          return currentJob;
        } catch (error) {
          const failedTrackMatchController = trackMatchController;
          presetRequestToken += 1;
          try { clearImportPreviewPhoto(); } catch (_photoCleanupError) {}
          try {
            if (typeof closeOverlay === 'function') closeOverlay('import-preview-overlay');
            else element('import-preview-overlay').classList.remove('open');
          } catch (_closeError) {}
          clearRetainedState();
          if (failedTrackMatchController && typeof failedTrackMatchController.cleanup === 'function') {
            try { failedTrackMatchController.cleanup(); } catch (_trackMatchCleanupError) {}
          }
          throw error;
        }
      }

      function close(options) {
        if (!currentJob) return true;
        if (isCloseLocked()) return false;
        clearImportPreviewPhoto();
        if (typeof clearDialogValidation === 'function') clearDialogValidation('import-preview-editor');
        const discard = closePolicy === 'discard-only' || !!(options && options.discard);
        const closingJob = currentJob;
        const callback = closeAction;
        const closingTrackMatchController = trackMatchController;
        presetRequestToken += 1;
        if (discard) ImportJobCore.releaseJobResources(closingJob, resourceUrlApi);
        try {
          if (typeof closeOverlay === 'function') closeOverlay('import-preview-overlay');
          else element('import-preview-overlay').classList.remove('open');
        } catch (_overlayError) {}
        clearRetainedState();
        if (closingTrackMatchController && typeof closingTrackMatchController.cleanup === 'function') {
          try { closingTrackMatchController.cleanup(); } catch (_trackMatchCleanupError) {}
        }
        try {
          element('import-preview-time-field-label').textContent = DtpI18n.t('import.preview.captured');
          clearOperationError();
          render();
        } catch (_renderError) {
          // Ownership is already released; DOM cleanup failures must not strand the workflow.
        }
        if (callback) {
          try {
            const callbackResult = callback({ job: closingJob, discarded: discard });
            if (callbackResult && typeof callbackResult.catch === 'function') {
              callbackResult.catch(function() {});
            }
          } catch (_error) {
            // Preview ownership is already released; consumer failures stay isolated.
          }
        }
        return true;
      }

      function getJob() {
        return currentJob;
      }

      function setOperationPending(next) {
        operationPending = !!next;
        renderPresetControls();
        renderActions();
      }

      function setOperationError(message) {
        const value = text(message);
        element('import-preview-operation-error').textContent = value;
        element('import-preview-operation-error').style.display = value ? 'block' : 'none';
      }

      function clearOperationError() {
        setOperationError('');
      }

      function importPreviewValidationResolved(code) {
        const value = function(id) { return text(element(id).value); };
        if (code === 'IMPORT_DRAFT_TITLE_REQUIRED' || code === 'IMPORT_DRAFT_TITLE_TOO_LONG') {
          const title = value('import-preview-edit-title').trim();
          return !!title && title.length <= ImportJobCore.TITLE_MAX_LENGTH;
        }
        if (code === 'IMPORT_DRAFT_DESCRIPTION_TOO_LONG') {
          return value('import-preview-edit-description').length <= 400;
        }
        if (code === 'IMPORT_DRAFT_COORDINATES_INVALID') {
          const latText = value('import-preview-edit-lat').trim();
          const lngText = value('import-preview-edit-lng').trim();
          if (!latText && !lngText) return true;
          if (!latText || !lngText) return false;
          const lat = Number(latText);
          const lng = Number(lngText);
          return Number.isFinite(lat) && Number.isFinite(lng)
            && lat >= -90 && lat <= 90 && lng >= -180 && lng <= 180;
        }
        if (code === 'IMPORT_DRAFT_TAGS_INVALID') {
          const seen = new Set();
          value('import-preview-edit-tags').split(/[\s,]+/).forEach(function(tag) {
            const normalized = tag.replace(/^#/, '').trim().toLowerCase();
            if (normalized) seen.add(normalized);
          });
          return seen.size <= 5;
        }
        if (code === 'IMPORT_DRAFT_LINKS_INVALID') {
          return value('import-preview-edit-links').split(/\r?\n/).every(function(link) {
            const normalized = link.trim();
            return !normalized || ImportInterchangeValidationCore.isValidHttpUrl(normalized);
          });
        }
        if (code === 'IMPORT_DRAFT_COLOR_INVALID') {
          return PIN_COLORS.some(function(color) { return color.hex.toLowerCase() === value('import-preview-edit-color').toLowerCase(); });
        }
        if (code === 'IMPORT_DRAFT_ICON_INVALID') {
          return PIN_ICONS.some(function(icon) { return icon.id === value('import-preview-edit-icon'); });
        }
        if (code === 'IMPORT_DRAFT_STATUS_INVALID') {
          const status = value('import-preview-edit-status');
          return !status || PIN_STATUSES.indexOf(status) !== -1;
        }
        if (code === 'IMPORT_DRAFT_EVENT_AT_INVALID') {
          return ImportInterchangeValidationCore.isValidEventAt(value('import-preview-edit-captured-at'));
        }
        return false;
      }

      function showImportPreviewValidationError(error) {
        const code = text(error && error.code);
        if (code.indexOf('IMPORT_DRAFT_') !== 0) return false;
        if (typeof showDialogValidation !== 'function') return false;
        const itemId = text(error && error.itemId);
        if (itemId && currentJob && currentJob.items.some(function(item) { return item.id === itemId; })) {
          activeFilter = 'all';
          selectedItemId = itemId;
          render();
        }
        const fieldsByCode = {
          IMPORT_DRAFT_TITLE_REQUIRED: ['import-preview-edit-title'],
          IMPORT_DRAFT_TITLE_TOO_LONG: ['import-preview-edit-title'],
          IMPORT_DRAFT_DESCRIPTION_TOO_LONG: ['import-preview-edit-description'],
          IMPORT_DRAFT_COORDINATES_INVALID: ['import-preview-edit-lat', 'import-preview-edit-lng'],
          IMPORT_DRAFT_TAGS_INVALID: ['import-preview-edit-tags'],
          IMPORT_DRAFT_LINKS_INVALID: ['import-preview-edit-links'],
          IMPORT_DRAFT_COLOR_INVALID: ['import-preview-edit-color'],
          IMPORT_DRAFT_ICON_INVALID: ['import-preview-edit-icon'],
          IMPORT_DRAFT_STATUS_INVALID: ['import-preview-edit-status'],
          IMPORT_DRAFT_EVENT_AT_INVALID: ['import-preview-edit-captured-at']
        };
        const fieldIds = fieldsByCode[code] || [];
        const message = text(error && error.message) || DtpI18n.t('import.preview.invalid');
        const watchFields = code === 'IMPORT_DRAFT_COORDINATES_INVALID'
          ? fieldIds.map(element)
          : [];
        const errors = fieldIds.map(function(id) {
          return {
            field: element(id),
            message: message,
            validate: function() { return importPreviewValidationResolved(code); },
            watchFields: watchFields
          };
        });
        showDialogValidation({
          container: 'import-preview-editor',
          errors: errors,
          formMessage: errors.length ? '' : message
        });
        return true;
      }

      function clearImportPreviewValidation() {
        return typeof clearDialogValidation === 'function'
          ? clearDialogValidation('import-preview-editor')
          : false;
      }

      return {
        open: open,
        setJob: setJob,
        close: close,
        getJob: getJob,
        setOperationPending: setOperationPending,
        setOperationError: setOperationError,
        clearOperationError: clearOperationError,
        showValidationError: showImportPreviewValidationError,
        clearValidation: clearImportPreviewValidation
      };
    })();

    const ImportFlowController = (function() {
      function errorWithCode(code, message) {
        const error = new Error(message);
        error.code = code;
        return error;
      }

      function safeErrorMessage(error) {
        if (error == null) return DtpI18n.t('import.preview.operationFailed');
        try {
          if (error.message != null) return String(error.message);
        } catch (_messageError) {
          // Fall back to stringifying the error itself.
        }
        try {
          return String(error);
        } catch (_stringError) {
          return DtpI18n.t('import.preview.operationFailed');
        }
      }

      function create(options) {
        const config = options || {};
        if (config.onJobChange != null && typeof config.onJobChange !== 'function') {
          throw errorWithCode('INVALID_IMPORT_FLOW_CALLBACK', 'onJobChange must be a function.');
        }
        if (config.onSettled != null && typeof config.onSettled !== 'function') {
          throw errorWithCode('INVALID_IMPORT_FLOW_CALLBACK', 'onSettled must be a function.');
        }
        if (config.validateJob != null && typeof config.validateJob !== 'function') {
          throw errorWithCode('INVALID_IMPORT_FLOW_VALIDATOR', 'validateJob must be a function.');
        }

        const onJobChange = config.onJobChange || null;
        const onSettled = config.onSettled || null;
        const validateJob = config.validateJob || null;
        let currentJob = null;
        let activePromise = null;
        let operationInProgress = false;
        let previewOpen = false;
        let previewCloseAction = null;

        function invokeSafely(callback, args) {
          if (typeof callback !== 'function') return;
          try {
            const result = callback.apply(null, args);
            if (result && typeof result.catch === 'function') {
              result.catch(function() {});
            }
          } catch (_error) {
            // Consumer callbacks must not break the workflow or UI.
          }
        }

        function setOperationError(error) {
          if (!previewOpen) return;
          if (ImportPreviewUI.showValidationError(error)) return;
          ImportPreviewUI.setOperationError(safeErrorMessage(error));
        }

        function clearOperationError() {
          if (previewOpen) ImportPreviewUI.clearOperationError();
        }

        function applyJob(job, event) {
          currentJob = job;
          if (previewOpen) ImportPreviewUI.setJob(job);
          invokeSafely(onJobChange, [job, event]);
        }

        const runner = ImportQueueRunner.create({
          concurrency: config.concurrency,
          processItem: config.processItem,
          now: config.now,
          onStateChange: function(job, event) {
            applyJob(job, event);
          }
        });

        function operationRunningError() {
          return errorWithCode(
            'IMPORT_FLOW_OPERATION_RUNNING',
            DtpI18n.t('import.preview.wait')
          );
        }

        function rejectOperation(error) {
          setOperationError(error);
          return Promise.reject(error);
        }

        function reserveOperation() {
          operationInProgress = true;
          if (previewOpen) ImportPreviewUI.setOperationPending(true);
        }

        function releaseOperation() {
          operationInProgress = false;
          if (previewOpen) ImportPreviewUI.setOperationPending(false);
        }

        function adoptPreviewJob(job) {
          if (job == null) return;
          if (!currentJob || !Array.isArray(job.items) || job.id !== currentJob.id) {
            throw errorWithCode(
              'IMPORT_FLOW_JOB_MISMATCH',
              DtpI18n.t('import.preview.mismatch')
            );
          }
          currentJob = job;
        }

        function runReadyJob(job) {
          let trackedPromise;
          const runnerPromise = runner.start(job);
          trackedPromise = runnerPromise.then(function(finalJob) {
            invokeSafely(onSettled, [finalJob]);
            return finalJob;
          }, function(error) {
            setOperationError(error);
            throw error;
          }).finally(function() {
            if (activePromise !== trackedPromise) return;
            activePromise = null;
            releaseOperation();
          });
          activePromise = trackedPromise;
          return trackedPromise;
        }

        function start(previewJob) {
          clearOperationError();
          if (operationInProgress || runner.isRunning()) {
            return rejectOperation(operationRunningError());
          }
          reserveOperation();
          let ready;
          try {
            adoptPreviewJob(previewJob);
            if (!currentJob) {
              throw errorWithCode('IMPORT_FLOW_JOB_REQUIRED', DtpI18n.t('import.preview.empty'));
            }
            ready = currentJob;
            if (validateJob) validateJob(ready);
            ImportPreviewUI.clearValidation();
            if (ready.status === 'idle') {
              ready = ImportJobCore.readyJob(ready);
              applyJob(ready, { type: 'job-ready' });
            } else if (ready.status !== 'ready') {
              throw errorWithCode(
                'INVALID_IMPORT_FLOW_START',
                DtpI18n.t('import.preview.state')
              );
            }
          } catch (error) {
            releaseOperation();
            return rejectOperation(error);
          }
          return runReadyJob(ready);
        }

        function cancel() {
          clearOperationError();
          if (!runner.isRunning()) return currentJob;
          try {
            const cancelled = runner.cancel();
            if (cancelled && cancelled !== currentJob) {
              applyJob(cancelled, { type: 'cancel-requested' });
            }
            return cancelled || currentJob;
          } catch (error) {
            setOperationError(error);
            throw error;
          }
        }

        function resume() {
          clearOperationError();
          if (operationInProgress || runner.isRunning()) {
            return rejectOperation(operationRunningError());
          }
          if (!currentJob) {
            return rejectOperation(errorWithCode('IMPORT_FLOW_JOB_REQUIRED', DtpI18n.t('import.preview.empty')));
          }
          reserveOperation();
          let ready;
          try {
            ready = ImportJobCore.resumeCancelledJob(currentJob);
            if (validateJob) validateJob(ready);
            ImportPreviewUI.clearValidation();
            applyJob(ready, { type: 'job-ready', reason: 'resume' });
          } catch (error) {
            releaseOperation();
            return rejectOperation(error);
          }
          return runReadyJob(ready);
        }

        function retryFailed() {
          clearOperationError();
          if (operationInProgress || runner.isRunning()) {
            return rejectOperation(operationRunningError());
          }
          if (!currentJob) {
            return rejectOperation(errorWithCode('IMPORT_FLOW_JOB_REQUIRED', DtpI18n.t('import.preview.empty')));
          }
          if (currentJob.status === 'completed' && currentJob.counts.failed === 0) {
            return Promise.resolve(currentJob);
          }
          reserveOperation();
          let ready;
          try {
            ready = ImportJobCore.retryFailedItems(currentJob);
            if (ready === currentJob) {
              releaseOperation();
              return Promise.resolve(currentJob);
            }
            if (validateJob) validateJob(ready);
            ImportPreviewUI.clearValidation();
            applyJob(ready, { type: 'job-ready', reason: 'retry-failed' });
          } catch (error) {
            releaseOperation();
            return rejectOperation(error);
          }
          return runReadyJob(ready);
        }

        function handlePreviewClose(info) {
          previewOpen = false;
          const callback = previewCloseAction;
          previewCloseAction = null;
          if (info && info.discarded) currentJob = null;
          invokeSafely(callback, [info]);
        }

        function open(options) {
          const openOptions = options || {};
          if (operationInProgress || runner.isRunning()) {
            throw errorWithCode('IMPORT_FLOW_RUNNING', DtpI18n.t('import.preview.busy'));
          }
          if (!openOptions.job || !Array.isArray(openOptions.job.items)) {
            throw errorWithCode('IMPORT_FLOW_JOB_REQUIRED', DtpI18n.t('import.preview.empty'));
          }
          currentJob = openOptions.job;
          previewCloseAction = typeof openOptions.onClose === 'function' ? openOptions.onClose : null;
          previewOpen = true;
          try {
            ImportPreviewUI.open({
              job: currentJob,
              get title() { return openOptions.title; },
              get sourceLabel() { return openOptions.sourceLabel; },
              resourceUrlApi: openOptions.resourceUrlApi,
              loadInputPresets: openOptions.loadInputPresets,
              getInputPresets: openOptions.getInputPresets,
              closePolicy: openOptions.closePolicy,
              get timeFieldLabel() { return openOptions.timeFieldLabel; },
              completionKind: openOptions.completionKind,
              trackMatch: openOptions.trackMatch,
              readOnlyFields: openOptions.readOnlyFields,
              get primaryLabel() { return openOptions.primaryLabel; },
              onPrimaryAction: start,
              onCancelAction: cancel,
              onResumeAction: resume,
              onRetryAction: retryFailed,
              onDraftChange: function(job) {
                currentJob = job;
                invokeSafely(onJobChange, [job, { type: 'draft-changed' }]);
              },
              onClose: handlePreviewClose
            });
            return currentJob;
          } catch (error) {
            currentJob = null;
            previewCloseAction = null;
            previewOpen = false;
            throw error;
          }
        }

        function getJob() {
          return currentJob;
        }

        function isRunning() {
          return operationInProgress || runner.isRunning();
        }

        return {
          open: open,
          start: start,
          cancel: cancel,
          resume: resume,
          retryFailed: retryFailed,
          getJob: getJob,
          isRunning: isRunning
        };
      }

      return {
        create: create
      };
    })();

    function resetInterchangePreviewOwnership(interchangeState, renderBusy) {
      interchangeState.requestToken = Number(interchangeState.requestToken || 0) + 1;
      interchangeState.job = null;
      interchangeState.controller = null;
      interchangeState.registering = false;
      interchangeState.loading = false;
      try { renderBusy(false); } catch (_error) {}
    }

    function openCsvImportPreview(job) {
      if (!job || !Array.isArray(job.items)
          || isMultiPhotoImportBusyState() || isGeoJsonImportBusy()
          || (typeof isTrackImportBusy === 'function' && isTrackImportBusy())) {
        throw new Error(DtpI18n.t('import.preview.otherBusy'));
      }
      try {
        const processor = ImportPinItemProcessor.create({
          callGAS: withGAS,
          withEditToken: withEditToken,
          onSaved: upsertImportedPin
        });
        const controller = ImportFlowController.create({
          processItem: processor.processItem,
          concurrency: 2,
          validateJob: ImportPinDraftValidator.validateJob,
          onJobChange: function(nextJob) {
            state.csvInterchange.job = nextJob;
            state.csvInterchange.registering = nextJob.status === 'running'
              || !!(nextJob.counts && nextJob.counts.processing > 0);
            renderCsvInterchangeBusy(false);
          },
          onSettled: function(finalJob) {
            state.csvInterchange.job = finalJob;
            state.csvInterchange.registering = false;
            renderCsvInterchangeBusy(false);
          }
        });
        state.csvInterchange.controller = controller;
        closeOverlay('data-overlay', { preserveCsvInterchange: true, restoreFocus: false });
        return controller.open({
          job: job,
          get title() { return DtpI18n.t('import.preview.csv'); },
          get sourceLabel() { return DtpI18n.t('import.preview.csvCount', { count: job.items.length }); },
          closePolicy: 'discard-only',
          get timeFieldLabel() { return DtpI18n.t('import.preview.event'); },
          completionKind: 'pin',
          loadInputPresets: function(forceReload) {
            return forceReload ? reloadInputPresets() : ensureInputPresetsLoaded();
          },
          getInputPresets: getEnabledInputPresets,
          onClose: function() {
            resetInterchangePreviewOwnership(state.csvInterchange, renderCsvInterchangeBusy);
          }
        });
      } catch (error) {
        resetInterchangePreviewOwnership(state.csvInterchange, renderCsvInterchangeBusy);
        throw error;
      }
    }

    function openGeoJsonImportPreview(job) {
      if (!job || !Array.isArray(job.items)
          || isCsvImportBusy() || isMultiPhotoImportBusyState()
          || (typeof isTrackImportBusy === 'function' && isTrackImportBusy())) {
        throw new Error(DtpI18n.t('import.preview.otherBusy'));
      }
      try {
        const processor = ImportPinItemProcessor.create({
          callGAS: withGAS,
          withEditToken: withEditToken,
          onSaved: upsertImportedPin
        });
        const controller = ImportFlowController.create({
          processItem: processor.processItem,
          concurrency: 2,
          validateJob: ImportPinDraftValidator.validateJob,
          onJobChange: function(nextJob) {
            state.geoJsonInterchange.job = nextJob;
            state.geoJsonInterchange.registering = nextJob.status === 'running'
              || !!(nextJob.counts && nextJob.counts.processing > 0);
            renderGeoJsonInterchangeBusy(false);
          },
          onSettled: function(finalJob) {
            state.geoJsonInterchange.job = finalJob;
            state.geoJsonInterchange.registering = false;
            renderGeoJsonInterchangeBusy(false);
          }
        });
        state.geoJsonInterchange.controller = controller;
        closeOverlay('data-overlay', { preserveGeoJsonInterchange: true, restoreFocus: false });
        return controller.open({
          job: job,
          get title() { return DtpI18n.t('import.preview.geo'); },
          get sourceLabel() { return DtpI18n.t('import.preview.geojsonCount', { count: job.items.length }); },
          closePolicy: 'discard-only',
          get timeFieldLabel() { return DtpI18n.t('import.preview.event'); },
          completionKind: 'pin',
          loadInputPresets: function(forceReload) {
            return forceReload ? reloadInputPresets() : ensureInputPresetsLoaded();
          },
          getInputPresets: getEnabledInputPresets,
          onClose: function() {
            resetInterchangePreviewOwnership(state.geoJsonInterchange, renderGeoJsonInterchangeBusy);
          }
        });
      } catch (error) {
        resetInterchangePreviewOwnership(state.geoJsonInterchange, renderGeoJsonInterchangeBusy);
        throw error;
      }
    }
