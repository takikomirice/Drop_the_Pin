// @dtp confirmation
    function haversineDistance(lat1, lng1, lat2, lng2) {
      const R = 6371000;
      const toRad = function(deg) { return deg * Math.PI / 180; };
      const dLat = toRad(lat2 - lat1);
      const dLng = toRad(lng2 - lng1);
      const a = Math.sin(dLat / 2) * Math.sin(dLat / 2)
        + Math.cos(toRad(lat1)) * Math.cos(toRad(lat2))
        * Math.sin(dLng / 2) * Math.sin(dLng / 2);
      return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
    }

    function findNearbyDuplicates(title, lat, lng, excludeId) {
      if (lat == null || lng == null) return [];
      const normalizedTitle = String(title || '').trim().toLowerCase();
      if (!normalizedTitle) return [];
      return state.pins.filter(function(pin) {
        if (excludeId && pin.id === excludeId) return false;
        if (pin.lat == null || pin.lng == null) return false;
        if (String(pin.title || '').trim().toLowerCase() !== normalizedTitle) return false;
        return haversineDistance(lat, lng, pin.lat, pin.lng) <= 50;
      });
    }

    function closeDuplicateWarning() {
      closeOverlay('dup-warning-overlay');
      document.getElementById('dup-save-anyway').onclick = null;
      document.getElementById('dup-cancel-btn').onclick = null;
      return true;
    }

    function openDupWarning(dupItems, onSaveAnyway) {
      const summary = document.getElementById('dup-summary');
      DtpI18n.bind(summary, () => { summary.textContent = DtpI18n.t('edit.nearbyCount', { count: dupItems.length }); });
      const list = document.getElementById('dup-warning-list');
      list.innerHTML = '';
      dupItems.forEach(function(item) {
        const pin = item.pin;
        const dist = item.dist;
        const card = document.createElement('div');
        card.className = 'section-card';
        card.style.marginBottom = '8px';
        const hasCoords = pin.lat != null && pin.lng != null;
        card.innerHTML = '<div style="font-size:13px;font-weight:800;">' + escHtml(pin.title) + '</div>'
          + '<div class="muted" style="margin-top:3px;" data-i18n="edit.approxDistance" data-distance="' + Math.round(dist) + '"></div>'
          + (hasCoords ? '<button class="ghost-btn dup-goto-btn" type="button" style="margin-top:6px;font-size:12px;" data-i18n="edit.viewOnMap"></button>' : '');
        DtpI18n.apply(card);
        if (hasCoords) {
          card.querySelector('.dup-goto-btn').addEventListener('click', function() {
            closeDuplicateWarning();
            map.flyTo([pin.lat, pin.lng], Math.max(map.getZoom(), 16));
          });
        }
        list.appendChild(card);
      });
      document.getElementById('dup-save-anyway').onclick = function confirmDuplicate() {
        if (document.getElementById('dup-save-anyway').onclick !== confirmDuplicate) return;
        closeDuplicateWarning();
        if (!canEdit()) return;
        try { onSaveAnyway(); } catch(e) { console.error(e); }
      };
      document.getElementById('dup-cancel-btn').onclick = closeDuplicateWarning;
      document.getElementById('dup-cancel-btn').setAttribute('data-overlay-initial-focus', '');
      openOverlay('dup-warning-overlay');
    }

    function checkDupsThenRun(title, lat, lng, excludeId, onProceed) {
      if (lat == null || lng == null) { try { onProceed(); } catch(e) { console.error(e); } return; }
      const dups = findNearbyDuplicates(title, lat, lng, excludeId);
      if (!dups.length) { try { onProceed(); } catch(e) { console.error(e); } return; }
      const dupItems = dups.map(function(pin) {
        return { pin: pin, dist: haversineDistance(lat, lng, pin.lat, pin.lng) };
      });
      openDupWarning(dupItems, onProceed);
    }
// @dtp bulk
    async function savePinPosition(pin, coords, placement) {
      if (!pin || !canEdit(pin)) throw new Error(DtpI18n.t('edit.pinNotFoundReloadThePage'));
      const expectedUpdatedAt = pin.updatedAt || '';
      state.positionSavesPending++;
      let result;
      try {
        result = coords
          ? await withGAS('movePin', withEditToken({ id: pin.id, lat: coords.lat, lng: coords.lng, expectedUpdatedAt }))
          : await withGAS('unplacePin', withEditToken({ id: pin.id, expectedUpdatedAt }));
      } finally {
        state.positionSavesPending--;
      }
      if ((placement && state.placement !== placement) || getPinById(pin.id) !== pin
          || (pin.updatedAt || '') !== expectedUpdatedAt) return false;
      if (!result || !result.ok) {
        throw Object.assign(new Error(DtpI18n.t('edit.couldNotSaveLocation')), { errorCode: result?.errorCode });
      }
      const changedTab = (pin.lat != null && pin.lng != null) !== !!coords;
      if (changedTab && state.selectedPinIds?.delete(pin.id)) updateBulkBar();
      pin.lat = coords ? coords.lat : null;
      pin.lng = coords ? coords.lng : null;
      pin.updatedAt = result.updatedAt || expectedUpdatedAt;
      return true;
    }

    async function confirmBulkUnplace() {
      const bulk = state.bulkMetadata;
      if (!bulk.ids.every(id => canEdit(getPinById(id))) || !canEdit() || bulk.saving || state.bulkUnplaceSaving || bulk.ids.length < 2) return;
      updateBulkMetadataControls();
      if (document.getElementById('bulk-unplace-btn').disabled) return;
      bulk.saving = true;
      updateBulkMetadataControls();
      try {
        const confirmed = await requestAppConfirmation({
          returnFocus: () => document.getElementById('bulk-unplace-btn'),
          get title() { return DtpI18n.t('edit.unplacePins'); },
          get message() { return DtpI18n.t('edit.clearPositions', { count: bulk.placedCount }); },
          get confirmLabel() { return DtpI18n.t('edit.unplace'); }
        });
        if (!confirmed || !canEdit()) return;
        if (!bulkSelectionIsCurrent(bulk)) {
          showHint(DtpI18n.t('edit.reselectPins'));
          return;
        }
        await bulkUnplaceSelectedPins();
        bulk.saving = false;
        if (state.bulkMetadata === bulk) closeBulkMetadataOverlay();
      } finally {
        bulk.saving = false;
        if (state.bulkMetadata === bulk) updateBulkMetadataControls();
      }
    }

    async function bulkUnplaceSelectedPins() {
      if (!canEdit() || !Array.from(state.selectedPinIds).every(id => canEdit(getPinById(id)))) return;
      if (state.bulkUnplaceSaving) return;
      const targets = Array.from(state.selectedPinIds).map(getPinById)
        .filter(pin => pin && pin.lat != null && pin.lng != null);
      if (!targets.length) return;
      const pins = targets.map(pin => ({ id: pin.id, expectedUpdatedAt: pin.updatedAt || '' }));

      state.bulkUnplaceSaving = true;
      updateBulkBar();
      let succeeded = 0;
      try {
        const result = await withGAS('bulkUnplacePins', withEditToken({ pins }));
        if (result && result.ok && Array.isArray(result.updated) && Array.isArray(result.failedIds)) {
          const versions = new Map(result.updated.map(entry => [entry.id, entry.updatedAt]));
          const failed = new Set(result.failedIds);
          pins.forEach(({ id, expectedUpdatedAt }, index) => {
            const pin = targets[index];
            const updatedAt = versions.get(id);
            if (failed.has(id) || typeof updatedAt !== 'string' || !updatedAt
                || getPinById(id) !== pin || (pin.updatedAt || '') !== expectedUpdatedAt) return;
            pin.lat = pin.lng = null;
            pin.updatedAt = updatedAt;
            state.selectedPinIds.delete(id);
            succeeded++;
          });
        }
      } catch (_error) {
        // Keep the selection and versions on an uncertain response. Never resend automatically.
      } finally {
        state.bulkUnplaceSaving = false;
        if (succeeded === pins.length) state.pinDockTab = 'unplaced';
        renderSidePanel(renderPins());
        updateBulkBar();
      }
      if (succeeded < pins.length) {
        showAppNotification({
          get title() { return DtpI18n.t('edit.someChangesFailed'); },
          get message() { return DtpI18n.t('edit.failedUpdates', { total: pins.length, count: pins.length - succeeded }); }
        });
      } else {
        showHint(DtpI18n.t('edit.unplacedCount', { count: succeeded }));
      }
    }
// @dtp duplicate
    function duplicateTitleForMessage(pin) {
      const title = String(pin && pin.title || '').trim();
      return title || DtpI18n.t('edit.untitledCopy');
    }

    function addDuplicatedPinToState(pin) {
      const duplicated = clonePin(pin || {});
      state.pins.push(duplicated);
      setActivePinId(duplicated.id);
      renderSidePanel(renderPins());
      renderColorFilterUI();
      renderIconFilterUI();
      renderTagFilterUI();
      return duplicated;
    }

    function handleDuplicateError(error, sourcePinId) {
      const message = error && error.message ? error.message : String(error || '');
      if (message === 'pin_not_found' || message.includes('pin_not_found')) {
        if (state.copiedPinSourceId === sourcePinId) state.copiedPinSourceId = null;
        showHint(DtpI18n.t('edit.sourcePinNotFound'));
        return;
      }
      showAppNotification({
        get title() { return DtpI18n.t('edit.couldNotDuplicatePin'); },
        get message() { return DtpI18n.t('edit.couldNotDuplicatePinDetails'); }
      });
    }

    async function duplicatePinFromSource(sourcePinId, mode, coords, messageKind) {
      if (state.duplicateSaving) return null;
      if (!canEdit()) {
        showHint(DtpI18n.t('edit.duplicatePinsInEditModeOnly'));
        return null;
      }
      const source = getPinById(sourcePinId);
      if (!source || !canEdit(source, 'canDuplicate')) {
        if (state.copiedPinSourceId === sourcePinId) state.copiedPinSourceId = null;
        showHint(DtpI18n.t('edit.sourcePinNotFound'));
        return null;
      }
      const payload = { sourcePinId: source.id, mode: mode };
      if (state.memberMode) {
        payload.expectedUpdatedAt = source.updatedAt || '';
        payload.requestId = crypto.randomUUID();
      }
      if (coords) {
        payload.lat = coords.lat;
        payload.lng = coords.lng;
      }
      state.duplicateSaving = true;
      try {
        const result = await withGAS('duplicatePin', withEditToken(payload));
        if (!result || !result.ok) throw new Error(result && result.error ? result.error : DtpI18n.t('edit.duplicationFailed'));
        const duplicated = addDuplicatedPinToState(result.pin);
        const title = duplicateTitleForMessage(duplicated);
        if (messageKind === 'same') {
          showHint(DtpI18n.t('edit.duplicateHereNotice', { title }));
        } else if (messageKind === 'point') {
          showHint(DtpI18n.t('edit.duplicateMap', { title }));
        } else if (messageKind === 'paste-point') {
          showHint(DtpI18n.t('edit.pasteMap', { title }));
        } else if (messageKind === 'paste-unplaced') {
          showHint(DtpI18n.t('edit.pasteUnplaced', { title }));
        } else {
          showHint(DtpI18n.t('edit.createUnplaced', { title }));
        }
        return duplicated;
      } catch (error) {
        if (state.memberMode && !state.accessExpired) expireEditAccess('unknown');
        handleDuplicateError(error, source.id);
        return null;
      } finally {
        state.duplicateSaving = false;
      }
    }

    function clearDuplicatePlacement() {
      const hadPlacement = !!state.duplicatePlacement;
      state.duplicatePlacement = null;
      document.getElementById('duplicate-placement-bar').classList.remove('open');
      hideHint();
      refreshPinAddButtonState();
      if (hadPlacement) renderPins();
    }

    function beginDuplicatePlacement(sourcePinId, from) {
      if (state.duplicateSaving || (state.placement && state.placement.saving)) return;
      if (!canEdit()) {
        showHint(DtpI18n.t('edit.duplicatePinsInEditModeOnly'));
        return;
      }
      const pin = getPinById(sourcePinId);
      if (!pin || !canEdit(pin, 'canDuplicate')) {
        if (state.copiedPinSourceId === sourcePinId) state.copiedPinSourceId = null;
        showHint(DtpI18n.t('edit.sourcePinNotFound'));
        return;
      }
      clearPlacement();
      state.duplicatePlacement = { sourcePinId: pin.id, from: from || 'menu' };
      document.getElementById('duplicate-placement-bar').classList.add('open');
      showHint(from === 'paste' ? DtpI18n.t('edit.pasteLocation') : DtpI18n.t('edit.duplicateLocation'));
      refreshPinAddButtonState();
      renderPins();
    }
// @dtp menu
    document.getElementById('pin-menu-place').addEventListener('click', () => {
      if (!canEdit()) return;
      const pin = getPinById(state.contextPinId);
      if (!pin) return;
      closePinMenu();
      beginPlacement({ mode: 'existing', pinId: pin.id });
    });
    document.getElementById('pin-menu-unplace').addEventListener('click', async () => {
      if (!canEdit()) return;
      const pin = getPinById(state.contextPinId);
      if (!pin) return;
      closePinMenu();
      try {
        if (!await savePinPosition(pin, null)) return;
        renderSidePanel(renderPins());
      } catch (error) {
        showAppNotification({
          get title() { return DtpI18n.t('edit.couldNotChangePin'); },
          get message() { return pinSaveGuidance(error, true); }
        });
      }
    });
// @dtp marker
    function confirmSinglePinDeletion(pin) {
      if (!pin || !canEdit(pin, 'canDelete') || state.deleteMutationPending) return;
      state.contextPinId = pin.id;
      const subject = document.getElementById('delete-subject');
      DtpI18n.bind(subject, () => {
        subject.textContent = DtpI18n.t('edit.pinSubject', { title: pin.title || DtpI18n.t('view.untitledPin') });
      });
      const message = document.getElementById('delete-message');
      const title = document.querySelector('#delete-overlay .sheet-title');
      DtpI18n.bind(message, () => { message.textContent = pinDeleteAttachmentMessage(getPinById(state.contextPinId)); });
      DtpI18n.bind(title, () => { title.textContent = DtpI18n.t('edit.deletePin'); });
      openOverlay('delete-overlay');
    }

    function bindMarkerInteractions(marker, pin) {
      let prevLat = pin.lat;
      let prevLng = pin.lng;
      let longPressElement = null;

      if (pin.title) {
        marker.bindTooltip(escHtml(pin.title), { permanent: false, direction: 'top', className: 'pin-tooltip', offset: [0, -34] });
      }

      marker.on('click', () => {
        if (state.initializing || Date.now() < state.suppressClickUntil) return;
        if (state.routeMapAdd) {
          handleRouteMapAddPinClick(pin.id);
          return;
        }
        setActivePinId(pin.id);
        focusPin(pin);
        highlightLinkedCard(pin.id);
      });
      marker.on('mouseover', () => {
        highlightLinkedCard(pin.id, false);
      });
      marker.on('mouseout', () => {
        clearLinkedCardHighlight();
      });
      marker.on('contextmenu', event => {
        if (!canEdit() || state.routeMapAdd) return;
        if (event.originalEvent) event.originalEvent.preventDefault();
        openPinMenu(pin);
      });
      marker.on('dragstart', () => {
        mapExperience.closePin();
        clearLinkedCardHighlight();
        clearLinkedMarkerHighlight();
        if (!canEdit(pin) || state.duplicatePlacement || state.routeMapAdd) return;
        prevLat = pin.lat;
        prevLng = pin.lng;
        if (canEdit(pin, 'canDelete')) showDeleteZone();
      });
      marker.on('dragend', async () => {
        clearLinkedCardHighlight();
        clearLinkedMarkerHighlight();
        if (!canEdit(pin) || state.duplicatePlacement || state.routeMapAdd) return;

        const panelEl = document.getElementById('side-panel');
        const deleteZoneEl = document.getElementById('dnd-delete-zone');
        const panelRect = panelEl.getBoundingClientRect();
        const deleteRect = deleteZoneEl.getBoundingClientRect();
        const overDelete = isOverRect(state.pointerX, state.pointerY, deleteRect);
        const overPanel = isOverRect(state.pointerX, state.pointerY, panelRect);
        hideDeleteZone();

        if (overDelete) {
          // Confirm deletion from the marker.
          marker.setLatLng([prevLat, prevLng]);
          confirmSinglePinDeletion(pin);
        } else if (overPanel) {
          // Unplace a marker dropped on the panel.
          marker.setLatLng([prevLat, prevLng]);
          try {
            if (!await savePinPosition(pin, null)) return;
            renderSidePanel(renderPins());
          } catch (error) {
            showAppNotification({
              get title() { return DtpI18n.t('edit.couldNotChangePin'); },
              get message() { return pinSaveGuidance(error, true); }
            });
          }
        } else {
          // Move an existing pin.
          const nextLatLng = marker.getLatLng();
          const previousVersion = pin.updatedAt;
          try {
            if (!await savePinPosition(pin, nextLatLng)) return;
            marker.setLatLng([pin.lat, pin.lng]);
            renderRouteGroupLayers();
            renderSidePanel();
          } catch (error) {
            if (getPinById(pin.id) !== pin || pin.updatedAt !== previousVersion) return;
            marker.setLatLng([prevLat, prevLng]);
            showAppNotification({
              get title() { return DtpI18n.t('edit.couldNotMovePin'); },
              get message() { return pinSaveGuidance(error, true); }
            });
          }
        }
      });
      marker.on('add', () => {
        const el = marker.getElement();
        if (!el) return;
        if (el.dataset) el.dataset.pinId = pin.id;
        DtpI18n.bind(el, () => { el.setAttribute('aria-label', DtpI18n.t('view.markerLabel', { title: pin.title || DtpI18n.t('view.untitledPin') })); }, 'aria-label');
        if (longPressElement === el) return;
        longPressElement = el;
        attachLongPress(el, () => {
          if (!canEdit() || state.routeMapAdd) return;
          openPinMenu(pin);
        });
      });
    }
// @dtp placement
    function openLocationChoice(message, onPlaceNow, onSaveLater) {
      const description = document.getElementById('location-choice-message');
      DtpI18n.bind(description, () => { description.textContent = typeof message === 'function' ? message() : message; });
      openOverlay('location-choice-overlay');
      document.getElementById('location-place-now').onclick = () => { cancelLocationChoice(); if (canEdit()) onPlaceNow(); };
      document.getElementById('location-save-later').onclick = () => { cancelLocationChoice(); if (canEdit()) onSaveLater(); };
      document.getElementById('location-choice-cancel').onclick = cancelLocationChoice;
    }

    function cancelLocationChoice() {
      closeOverlay('location-choice-overlay');
      document.getElementById('location-place-now').onclick = null;
      document.getElementById('location-save-later').onclick = null;
      document.getElementById('location-choice-cancel').onclick = null;
      return true;
    }

    function clearPlacement() {
      if (state.placement && state.placement.marker) state.placement.marker.remove();
      state.placement = null;
      hideHint();
      document.getElementById('placement-bar').classList.remove('open');
      refreshPinAddButtonState();
    }

    function cancelPlacement() {
      if (!state.placement || state.placement.saving) return false;
      const { mode, pinId } = state.placement;
      clearPlacement();
      if (mode === 'new') {
        openOverlay('upload-overlay');
        loadUploadInputPresets(false);
      } else if (pinId) {
        // Restore focus to the same pin after a list refresh.
        const menu = getCardElementByPinId(CSS.escape(pinId))?.querySelector('.pin-row-menu-btn');
        if (!restoreSurfaceFocus(menu) && !restoreSurfaceFocus(getMarkerElementByPinId(pinId))) {
          restoreSurfaceFocus(document.getElementById('map'));
        }
      }
      return true;
    }

    function beginPlacement(options) {
      if (!canEdit() || state.placement || state.upload.saving || state.pinEditSaving
          || state.deleteMutationPending || state.duplicateSaving || state.positionSavesPending
          || state.bulkMetadata.saving || state.bulkUnplaceSaving) return;
      clearDuplicatePlacement();
      clearPlacement();
      const pin = options.mode === 'existing' ? getPinById(options.pinId) : null;
      if (options.mode === 'existing' && !canEdit(pin)) return;
      const color = pin ? pin.color : options.draft.color;
      const icon = pin ? pin.icon : options.draft.icon;
      const placed = pin && pin.lat != null && pin.lng != null;
      const start = placed ? [pin.lat, pin.lng] : map.getCenter();
      if (placed) map.panTo(start, { animate: false });
      const marker = L.marker(start, { icon: createPinIcon(color, true, false, icon), draggable: true, zIndexOffset: 1000 }).addTo(map);
      const element = marker.getElement();
      if (element) DtpI18n.bind(element, () => {
        element.setAttribute('aria-label', DtpI18n.t('edit.placementMarker', {
          title: (pin || options.draft).title || DtpI18n.t('view.untitledPin')
        }));
      }, 'aria-label');
      state.placement = { mode: options.mode, pinId: options.pinId || null, draft: options.draft || null, marker: marker, saving: false };
      if (options.mode === 'new') closeOverlay('upload-overlay');
      showHint(() => DtpI18n.t('edit.dragToMoveWithPlaceFocused'));
      document.getElementById('placement-bar').classList.add('open');
      document.getElementById('placement-confirm').focus();
      refreshPinAddButtonState();
    }

    document.getElementById('placement-confirm').addEventListener('keydown', event => {
      const step = { ArrowUp: [0,-1], ArrowDown: [0,1], ArrowLeft: [-1,0], ArrowRight: [1,0] }[event.key];
      if (!step || event.altKey || event.ctrlKey || event.metaKey || !canEdit() || !state.placement || state.placement.saving) return;
      event.preventDefault();
      const marker = state.placement.marker;
      const point = map.project(marker.getLatLng()).add(L.point(step).multiplyBy(event.shiftKey ? 1 : 10));
      const next = map.unproject(point).wrap();
      marker.setLatLng(next);
      map.panInside(next, { paddingTopLeft: [48,170], paddingBottomRight: [48,150], animate: false });
    });

    document.getElementById('placement-cancel').addEventListener('click', cancelPlacement);
    document.getElementById('duplicate-placement-cancel').addEventListener('click', clearDuplicatePlacement);

    function createSinglePhotoSaveIdentity() {
      let token = '';
      try {
        if (window.crypto && typeof window.crypto.randomUUID === 'function') {
          token = window.crypto.randomUUID();
        }
      } catch (_error) {
        token = '';
      }
      if (!token) {
        token = Date.now().toString(36) + '-' + Math.random().toString(36).slice(2);
      }
      const jobId = 'single-photo-' + token;
      const itemId = 'item-1';
      return { jobId: jobId, itemId: itemId, idempotencyKey: jobId + ':' + itemId };
    }

    function ensureSinglePhotoSaveIdentity() {
      if (!state.upload.photoSaveIdentity) {
        state.upload.photoSaveIdentity = createSinglePhotoSaveIdentity();
      }
      return state.upload.photoSaveIdentity;
    }

    function createSinglePhotoSavePayload(draft, coords, base64) {
      const identity = ensureSinglePhotoSaveIdentity();
      const registrationStatus = Object.prototype.hasOwnProperty.call(draft, 'status')
        ? String(draft.status == null ? '' : draft.status)
        : 'pending';
      return withEditToken({
        jobId: identity.jobId,
        itemId: identity.itemId,
        idempotencyKey: identity.idempotencyKey,
        base64: base64,
        filename: draft.filename,
        title: draft.title,
        description: draft.description,
        eventAt: draft.eventAt,
        lat: coords && coords.lat != null ? coords.lat : null,
        lng: coords && coords.lng != null ? coords.lng : null,
        color: draft.color,
        icon: draft.icon,
        links: Array.isArray(draft.links) ? draft.links.slice() : [],
        targetFolderId: state.memberMode ? '' : currentFolderIdOrRoot(),
        status: registrationStatus,
        tags: Array.isArray(draft.tags) ? draft.tags.slice() : []
      });
    }

    function getAudioImportDraftFromForm() {
      const pendingDraft = audioPinImportWorkflow.getDraft();
      if (!pendingDraft) throw new Error(DtpI18n.t('edit.startTheAudioImportAgain'));
      if (state.audioImport.operation
          && state.audioImport.operation.operationMode !== 'create-pin') {
        return pendingDraft;
      }
      const formDraft = getUploadDraft();
      Object.assign(pendingDraft, formDraft, { file: null, filename: '', audioImport: true });
      return pendingDraft;
    }

    // Editors can attach only to an existing, authorized pin. Keep the first
    // commit visible even if the following media request never answers.
    async function saveStudentPinMedia(method, payload) {
      const upload = state.upload;
      if (upload.mediaSaveStopped) throw upload.mediaSaveStopped;
      if (!canEdit() || payload.sourceDriveFileId || payload.sourceKind === 'drive') throw Error();
      const source = payload.pin || payload;
      upload.pinRequestId ||= crypto.randomUUID();
      let created;
      try {
        const result = await withGAS('saveMapData', withEditToken({
          requestId: upload.pinRequestId, base64: null, filename: '',
          title: source.title, description: source.description || '', eventAt: source.eventAt || source.eventTime || '',
          lat: source.lat ?? null, lng: source.lng ?? null, color: source.color, icon: source.icon,
          links: source.links || [], tags: source.tags || [], status: source.status || ''
        }));
        created = result?.ok && result.pin;
        if (!created?.id || !created.updatedAt) throw Error();
        upsertImportedPin(created);
        if (state.upload !== upload || !canEdit(created) || created.fileId || created.hasAudio) throw Error();
        const attachment = { ...payload, operationMode: 'attach-existing-pin', targetPinId: created.id,
          expectedUpdatedAt: created.updatedAt };
        delete attachment.pin;
        delete attachment.targetFolderId;
        const saved = await savePinAttachment(method, attachment);
        if (!saved?.ok || saved.pin?.id !== created.id) throw Error();
        return saved;
      } catch (error) {
        upload.mediaSaveStopped = Object.assign(new Error(), {
          errorCode: created?.id ? 'PIN_MEDIA_PARTIAL' : error?.errorCode || 'CREATE_UNCONFIRMED'
        });
        if (!state.accessExpired) expireEditAccess(created?.id ? 'partial' : 'unknown');
        throw upload.mediaSaveStopped;
      }
    }

    async function saveAudioImportedPin(draft, coords, placement) {
      if (!state.audioImport.previewing) throw new Error(DtpI18n.t('edit.startTheAudioImportAgain'));
      const upload = state.upload;
      const button = document.getElementById('upload-submit');
      state.upload.saving = true;
      state.upload.saveError = '';
      button.disabled = true;
      refreshUploadFormState();
      try {
        if (state.audioImport.operation
            && state.audioImport.operation.operationMode === 'create-pin') {
          audioPinImportWorkflow.setLocationChoice(coords
            ? { kind: 'map', lat: coords.lat, lng: coords.lng }
            : { kind: 'unplaced' });
        }
        const response = await audioPinImportWorkflow.save(draft);
        if (state.upload !== upload || (placement && state.placement !== placement)) return;
        if (state.audioImport.shell) {
          state.audioImport.shell.complete();
          state.audioImport.shell.release();
        }
        state.uploadDraft = null;
        closeOverlay('upload-overlay');
        clearUploadPhotoState({ afterSave: true });
        clearAudioImportState();
        const targetPinId = state.pinAudioAttach.targetPinId;
        clearPinAudioAttachTarget();
        renderSidePanel(renderPins());
        renderColorFilterUI();
        renderIconFilterUI();
        renderTagFilterUI();
        if (targetPinId) returnToAttachmentPin(targetPinId, true);
        return response;
      } catch (error) {
        if (state.upload !== upload || (placement && state.placement !== placement)) return;
        state.upload.saveError = pinSaveGuidance(error);
        throw error;
      } finally {
        if (state.upload === upload) {
          state.upload.saving = false;
          button.disabled = false;
          refreshUploadFormState();
        }
      }
    }

    async function saveNewPin(draft, coords, placement) {
      if (state.accessExpired) throw Object.assign(new Error(), { errorCode: 'EDIT_ACCESS_DENIED' });
      if (state.upload && state.upload.savePromise) return state.upload.savePromise;
      if (draft && draft.audioImport === true) return saveAudioImportedPin(draft, coords, placement);
      if (typeof isProductionImportBusy === 'function' && isProductionImportBusy()) {
        throw new Error(DtpI18n.t('edit.finishImportBeforeAdd'));
      }
      const upload = state.upload;
      const isStale = () => state.upload !== upload || (placement && state.placement !== placement);
      const button = document.getElementById('upload-submit');
      const operation = (async function() {
        if (state.upload) {
          state.upload.saving = true;
          state.upload.saveError = '';
        }
        button.disabled = true;
        if (typeof refreshUploadFormState === 'function') refreshUploadFormState();
        try {
          const registrationStatus = Object.prototype.hasOwnProperty.call(draft, 'status')
            ? String(draft.status == null ? '' : draft.status)
            : 'pending';
          if (draft.file) {
            let payload = state.upload.submittedPhotoPayload;
            if (!payload) {
              const base64 = await resizeWithOrientation(draft.file, 1920);
              if (isStale()) return;
              payload = createSinglePhotoSavePayload(draft, coords, base64);
              state.upload.submittedPhotoPayload = payload;
            } else if (typeof requestAppConfirmation === 'function') {
              // Reuse the previous key and payload to check an uncertain import receipt.
              const next = createSinglePhotoSavePayload(draft, coords, null);
              if (JSON.stringify(next) !== JSON.stringify({ ...payload, base64: null })) {
                const proceed = await requestAppConfirmation({
                  get title() { return DtpI18n.t('edit.checkPreviousPhotoSave'); },
                  get message() { return DtpI18n.t('edit.previousDetailsWarning'); },
                  get confirmLabel() { return DtpI18n.t('edit.continueWithPreviousDetails'); }, get cancelLabel() { return DtpI18n.t('view.back'); }
                });
                if (!proceed || isStale()) return false;
              }
            }
            const result = state.memberMode && !canManageMap()
              ? await saveStudentPinMedia('saveImportPhotoItem', payload)
              : await withGAS('saveImportPhotoItem', payload);
            if (isStale()) return;
            if (!result || !result.ok) {
              // Validation failed before acceptance. Allow a corrected retry.
              if (result && result.ok === false && (!result.errorCode || result.errorCode === 'INVALID_IMPORT_PAYLOAD')) {
                state.upload.submittedPhotoPayload = null;
              }
              throw Object.assign(new Error(result && result.error || DtpI18n.t('edit.saveFailed')), { errorCode: result && result.errorCode });
            }
            if (!result.pin || !String(result.pin.id || '').trim()) {
              throw new Error(DtpI18n.t('edit.saveFailed'));
            }
            upsertImportedPin(result.pin);
          } else {
            if (state.upload && !state.upload.pinRequestId && window.crypto && window.crypto.randomUUID) {
              state.upload.pinRequestId = window.crypto.randomUUID();
            }
            if (state.memberMode && !upload.pinRequestId) throw Error();
            const pinData = {
              title: draft.title,
              description: draft.description,
              eventAt: draft.eventAt,
              lat: coords && coords.lat != null ? coords.lat : null,
              lng: coords && coords.lng != null ? coords.lng : null,
              color: draft.color,
              icon: draft.icon,
              links: draft.links,
              status: registrationStatus,
              tags: draft.tags || []
            };
            const result = await withGAS('saveMapData', withEditToken({
              ...pinData,
              requestId: state.upload && state.upload.pinRequestId || null,
              base64: null,
              filename: draft.filename,
              targetFolderId: state.memberMode ? '' : currentFolderIdOrRoot()
            })).catch(error => {
              if (state.memberMode && !state.accessExpired && error?.errorCode !== 'SPREADSHEET_MUTATION_BUSY') {
                expireEditAccess('unknown');
              }
              throw error;
            });
            if (isStale()) return;
            if (!result || !result.ok || !result.id) {
              const errorCode = result?.errorCode || 'CREATE_UNCONFIRMED';
              if (state.memberMode && ['PIN_SAVE_UNCERTAIN', 'CREATE_UNCONFIRMED',
                  'IMPORT_RECEIPT_SHEET_MISSING', 'IMPORT_RECEIPT_CORRUPTED'].includes(errorCode)) {
                expireEditAccess('unknown');
              }
              throw Object.assign(new Error(DtpI18n.t('edit.saveFailed')), { errorCode });
            }
            if (result.pin) {
              upsertImportedPin({ ...result.pin, permissions: result.pin.permissions || result.permissions });
              if (state.permissions && !result.pin.permissions && !result.permissions) await loadMapData();
              if (result.deduplicated) showAppNotification({ get title() { return DtpI18n.t('edit.previousSaveConfirmed'); }, get message() { return DtpI18n.t('edit.previousSaveDisplayed'); } });
            } else if (state.permissions && !result.permissions) {
              // Legacy create responses may omit the editing projection.
              await loadMapData();
            } else {
              state.pins.push(clonePin({
                ...pinData,
                id: result.id,
                permissions: result.permissions || result.pin?.permissions,
                imageUrl: result.imageUrl || '',
                fileId: result.fileId || '',
                timestamp: new Date().toISOString(),
                updatedAt: '',
                folderUrl: result.folderUrl || ''
              }));
              cachePinFolderUrl_(result.id, result.folderUrl || '');
            }
          }
          state.uploadDraft = null;
          clearUploadPhotoState({ afterSave: true });
          closeOverlay('upload-overlay');
          if (!draft.file) {
            renderSidePanel(renderPins());
            renderColorFilterUI();
            renderIconFilterUI();
            renderTagFilterUI();
          }
        } finally {
          if (state.upload === upload) {
            if (upload) upload.saving = false;
            button.disabled = false;
            if (typeof refreshUploadFormState === 'function') refreshUploadFormState();
          }
        }
      })();
      if (!upload) return operation;
      const trackedOperation = operation.finally(function() {
        if (upload.savePromise === trackedOperation) upload.savePromise = null;
      });
      upload.savePromise = trackedOperation;
      return trackedOperation;
    }

    function setPlacementSaving(placement, saving) {
      placement.saving = saving;
      const confirm = document.getElementById('placement-confirm');
      confirm.disabled = saving;
      DtpI18n.bind(confirm, () => { confirm.textContent = saving ? DtpI18n.t('edit.savingPin') : DtpI18n.t('edit.place'); });
      document.getElementById('placement-cancel').disabled = saving;
      const dragging = placement.marker.dragging;
      if (dragging && typeof dragging.disable === 'function') {
        if (saving) dragging.disable();
        else dragging.enable();
      }
    }

    document.getElementById('placement-confirm').addEventListener('click', () => {
      if (!canEdit() || !state.placement || state.placement.saving) return;
      const placement = state.placement;
      const { lat, lng } = placement.marker.getLatLng();

      const doPlacement = async function() {
        if (!canEdit() || state.placement !== placement || placement.saving) return;
        setPlacementSaving(placement, true);
        try {
          if (placement.mode === 'existing') {
            if (!await savePinPosition(getPinById(placement.pinId), { lat, lng }, placement)) return;
          } else if (await saveNewPin(placement.draft, { lat, lng }, placement) === false) {
            return;
          }
        } finally {
          if (state.placement === placement) setPlacementSaving(placement, false);
        }
        if (state.placement !== placement) return;
        clearPlacement();
        renderSidePanel(renderPins());
      };

      const title = placement.mode === 'existing'
        ? (getPinById(placement.pinId) || {}).title || ''
        : (placement.draft || {}).title || '';
      const excludeId = placement.mode === 'existing' ? placement.pinId : null;

      checkDupsThenRun(title, lat, lng, excludeId, function() {
        doPlacement().catch(function(err) {
          if (state.placement !== placement) return;
          if (placement.mode === 'new') {
            state.upload.saveError = pinSaveGuidance(err);
            refreshUploadFormState();
          }
          showAppNotification({
            get title() { return DtpI18n.t('edit.couldNotSaveLocation'); },
            get message() { return pinSaveGuidance(err, placement.mode === 'existing'); }
          });
        });
      });
    });
// @dtp submit
    function getUploadDraft() {
      const title = document.getElementById('upload-title').value.trim();
      if (!title) throw new Error(DtpI18n.t('edit.titleIsRequired'));
      if (state.upload.converting) throw new Error(DtpI18n.t('edit.waitForHeicConversionToFinish'));
      if (state.upload.conversionError) throw new Error(DtpI18n.t('edit.heicSaveBlocked'));
      if (state.upload.originalFile && !state.upload.uploadFile) throw new Error(DtpI18n.t('edit.photoIsNotReady'));
      const tags = normalizeTags(document.getElementById('upload-tags').value);
      return {
        file: state.upload.uploadFile,
        filename: state.upload.uploadFile ? state.upload.uploadFile.name : '',
        title: title,
        description: document.getElementById('upload-desc').value.trim(),
        eventAt: document.getElementById('upload-event-at').value,
        color: state.upload.color,
        icon: state.upload.icon,
        links: collectLinks('upload-links'),
        status: document.getElementById('upload-status').value,
        tags: tags
      };
    }

    async function handleUploadSubmit() {
      if (!canEdit() || state.upload.saving || state.uploadDraft?.confirming) return;
      if (state.audioImport && state.audioImport.previewing) {
        const operationMode = state.audioImport.operation
          ? String(state.audioImport.operation.operationMode || '') : '';
        if (operationMode && operationMode !== 'create-pin') {
          try {
            state.upload.saveError = '';
            refreshUploadFormState();
            const existingPinDraft = getAudioImportDraftFromForm();
            await saveAudioImportedPin(existingPinDraft, null);
          } catch (error) {
            state.upload.saveError = pinSaveGuidance(error);
            refreshUploadFormState();
          }
          return;
        }
        if (typeof validatePinDialogForm === 'function' && !validatePinDialogForm('upload')) {
          state.upload.saveError = '';
          refreshUploadFormState();
          return;
        }
        try {
          const audioDraft = getAudioImportDraftFromForm();
          openLocationChoice(
            () => DtpI18n.t('edit.audioNoGps'),
            function() { beginPlacement({ mode: 'new', draft: audioDraft }); },
            function() {
              saveNewPin(audioDraft, null).catch(function(error) {
                state.upload.saveError = pinSaveGuidance(error);
                refreshUploadFormState();
              });
            }
          );
        } catch (error) {
          state.upload.saveError = DtpI18n.t('edit.checkTheAudioPinDetails');
          refreshUploadFormState();
        }
        return;
      }
      if (isProductionImportBusy()) {
        state.upload.saveError = DtpI18n.t('edit.waitForTheImportToFinish');
        refreshUploadFormState();
        return;
      }
      if (typeof validatePinDialogForm === 'function' && !validatePinDialogForm('upload')) {
        state.upload.saveError = '';
        refreshUploadFormState();
        return;
      }
      try {
        state.upload.saveError = '';
        refreshUploadFormState();
        const draft = getUploadDraft();
        if (state.upload.positionMode === 'unplaced') {
          await saveNewPin(draft, null);
          return;
        }
        if (state.upload.positionMode === 'map') {
          beginPlacement({ mode: 'new', draft: draft });
          return;
        }
        if (!hasUsableUploadGps()) throw new Error(DtpI18n.t('edit.reselectPhotoLocation'));
        const lat = state.upload.lat;
        const lng = state.upload.lng;
        checkDupsThenRun(draft.title, lat, lng, null, function() {
          saveNewPin(draft, { lat: lat, lng: lng }).catch(showAsyncError_);
        });
      } catch (error) {
        showAsyncError_(error);
      }
    }

    function showAsyncError_(error) {
      state.upload.saveError = pinSaveGuidance(error);
      refreshUploadFormState();
      showAppNotification({
        get title() { return DtpI18n.t('edit.saveFailed'); },
        get message() { return pinSaveGuidance(error); }
      });
    }

    document.getElementById('upload-submit').addEventListener('click', handleUploadSubmit);
// @dtp drop
    function setupDndDropTargets() {
      const unplacedEl = document.getElementById('side-unplaced');
      const placedEl = document.getElementById('side-placed');
      const unplacedTab = document.getElementById('pin-tab-unplaced');
      const placedTab = document.getElementById('pin-tab-placed');

      function bindPinStateDropTargets(targets, acceptsPin, handleDrop) {
        targets.forEach(function(target) {
          target.addEventListener('dragover', function(e) {
            if (!canEdit() || state.placement || state.duplicatePlacement) return;
            const pin = getPinById(state.draggedPinId);
            if (!pin || !acceptsPin(pin)) return;
            e.preventDefault();
            target.classList.add('dragover');
          });
          target.addEventListener('dragleave', function(e) {
            if (!target.contains(e.relatedTarget)) target.classList.remove('dragover');
          });
          target.addEventListener('drop', async function(e) {
            if (!canEdit() || state.placement || state.duplicatePlacement) return;
            const id = state.draggedPinId;
            const pin = getPinById(id);
            if (!pin || !acceptsPin(pin)) return;
            e.preventDefault();
            e.stopPropagation();
            target.classList.remove('dragover');
            state.draggedPinId = null;
            state.draggedPinBucket = null;
            await handleDrop(pin);
          });
        });
      }

      // Drop a placed pin on the unplaced list or tab.
      bindPinStateDropTargets([unplacedEl, unplacedTab], function(pin) {
        return pin.lat != null && pin.lng != null;
      }, async function(pin) {
        try {
          if (!await savePinPosition(pin, null)) return;
          setPinDockTab('unplaced');
          renderSidePanel(renderPins());
        } catch (error) {
          showAppNotification({
            get title() { return DtpI18n.t('edit.couldNotChangePin'); },
            get message() { return pinSaveGuidance(error, true); }
          });
        }
      });

      // Place at the map center when dropped on the placed list or tab.
      bindPinStateDropTargets([placedEl, placedTab], function(pin) {
        return pin.lat == null || pin.lng == null;
      }, async function(pin) {
        const center = map.getCenter();
        try {
          if (!await savePinPosition(pin, center)) return;
          setPinDockTab('placed');
          renderSidePanel(renderPins());
        } catch (error) {
          showAppNotification({
            get title() { return DtpI18n.t('edit.couldNotPlacePin'); },
            get message() { return pinSaveGuidance(error, true); }
          });
        }
      });

      // Drop a list item on the delete zone.
      const deleteZoneEl = document.getElementById('dnd-delete-zone');
      deleteZoneEl.addEventListener('dragover', function(e) {
        if (!canEdit() || state.placement || state.duplicatePlacement) return;
        if (!state.draggedPinId) return;
        e.preventDefault();
        deleteZoneEl.classList.add('dragover');
      });
      deleteZoneEl.addEventListener('dragleave', function(e) {
        if (!deleteZoneEl.contains(e.relatedTarget)) deleteZoneEl.classList.remove('dragover');
      });
      deleteZoneEl.addEventListener('drop', function(e) {
        e.preventDefault();
        deleteZoneEl.classList.remove('dragover');
        if (!canEdit() || state.placement || state.duplicatePlacement) return;
        const id = state.draggedPinId;
        state.draggedPinId = null;
        if (id) confirmSinglePinDeletion(getPinById(id));
      });
    }

    function setupMapDropTarget() {
      const mapEl = document.getElementById('map');
      mapEl.addEventListener('dragover', function(e) {
        if (!canEdit() || state.placement || state.duplicatePlacement) return;
        if (!state.draggedPinId) return;
        const pin = getPinById(state.draggedPinId);
        if (!pin || pin.lat != null) return; // Accept only unplaced pins.
        e.preventDefault();
        e.dataTransfer.dropEffect = 'move';
        mapEl.classList.add('dragover');
      });
      mapEl.addEventListener('dragleave', function(e) {
        if (!mapEl.contains(e.relatedTarget)) mapEl.classList.remove('dragover');
      });
      mapEl.addEventListener('drop', async function(e) {
        e.preventDefault();
        mapEl.classList.remove('dragover');
        if (!canEdit() || state.placement || state.duplicatePlacement) return;
        const id = state.draggedPinId;
        state.draggedPinId = null;
        if (!id) return;
        const pin = getPinById(id);
        if (!pin || pin.lat != null) return;
        const rect = map.getContainer().getBoundingClientRect();
        const x = e.clientX - rect.left;
        const y = e.clientY - rect.top;
        const latlng = map.containerPointToLatLng(L.point(x, y));
        try {
          if (!await savePinPosition(pin, latlng)) return;
          renderSidePanel(renderPins());
        } catch (error) {
          showAppNotification({
            get title() { return DtpI18n.t('edit.couldNotPlacePin'); },
            get message() { return pinSaveGuidance(error, true); }
          });
        }
      });
    }
