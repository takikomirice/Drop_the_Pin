// @dtp open
    function pinFormValues(kind) {
      const upload = kind === 'upload';
      const values = ['title', 'desc', 'event-at', 'status', 'tags'].map(id =>
        document.getElementById(kind + '-' + id).value);
      const links = Array.from(document.querySelectorAll('#' + kind + '-links input'), input => input.value);
      return JSON.stringify([values, links, upload ? state.upload.color : state.editColor,
        upload ? state.upload.icon : state.editIcon]);
    }

    // Expiry is terminal for this page. Leave the original fields selectable for copying.
    function lockPinDraft(kind) {
      const overlay = document.getElementById(kind + '-overlay');
      for (const field of overlay.querySelectorAll('input, textarea, select, button')) {
        if (field.id === kind + '-cancel' || field.id === 'edit-fold' || field.closest('.glass-form-options')) continue;
        if (field.matches('textarea, input[type=text], input[type=url], input[type=datetime-local]')) {
          field.readOnly = true;
        } else {
          field.disabled = true;
        }
      }
    }

    function resumePinForm() {
      const form = state.suspendedPinForm;
      if (!form || form.draft.confirming) return;
      if (state[form.kind + 'Draft'] !== form.draft) {
        state.suspendedPinForm = null;
        return;
      }
      if (state.accessExpired) {
        if (state.narrowView || state.previewMode || state.shareMode || activeAppDialog) return;
        state.suspendedPinForm = null;
        lockPinDraft(form.kind);
        openOverlay(form.kind + '-overlay');
        return;
      }
      if (!canEdit()) return;
      state.suspendedPinForm = null;
      state.editingPinId = form.editingPinId;
      if (form.selection) {
        state.selectedPinIds = form.selection;
        map.setView(form.center, form.zoom, { animate: false });
        renderSidePanel();
      }
      if (form.kind === 'edit') showEditMedia(getPinById(form.editingPinId));
      openOverlay(form.kind + '-overlay');
      if (form.kind === 'upload' && !form.draft.existingAudio) loadUploadInputPresets(false);
    }

    function confirmPinDiscard(kind, draft, cancel) {
      if (draft.confirming) return true;
      if (!draft.existingAudio && draft.values === pinFormValues(kind) && !(kind === 'upload' && state.upload.originalFile)) return false;
      draft.confirming = true;
      requestAppConfirmation({
        get title() { return DtpI18n.t(draft.existingAudio ? 'edit.discardAudio' : 'edit.discardYourInput'); },
        get message() {
          const title = document.getElementById(kind + '-title').value.trim() || DtpI18n.t('view.untitledPin');
          if (draft.existingAudio) return DtpI18n.t('edit.pinSubject', { title }) + '\n' + DtpI18n.t('edit.audioDiscardNote');
          return DtpI18n.t('edit.pinSubject', { title }) + '\n' + DtpI18n.t('edit.unsavedInputCannotBeRestored')
            + '\n' + DtpI18n.t('edit.discardNote');
        },
        get confirmLabel() { return DtpI18n.t('edit.discard'); }, get cancelLabel() { return DtpI18n.t('edit.backToEditing'); }, danger: true
      }).then(confirmed => {
        draft.confirming = false;
        if (confirmed && state[kind + 'Draft'] === draft && (!draft.existingAudio || canEdit() || state.accessExpired)) {
          state[kind + 'Draft'] = null;
          cancel();
        }
        if (state.suspendedPinForm?.draft === draft) resumePinForm();
      });
      return true;
    }

    async function comparePinDraft(draft, session) {
      const current = () => canEdit() && state.editingPinId === draft.id && state.pinEditSession === session;
      if (!current()) return () => DtpI18n.t('edit.compareUnavailable');
      const pins = await withGASNoArg('getMapData');
      const latest = Array.isArray(pins) && pins.find(pin => pin.id === draft.id);
      if (!current() || !latest) return () => DtpI18n.t('edit.compareUnavailable');
      const fields = [
        ['title', 'view.title'], ['description', 'view.description'], ['eventAt', 'view.eventTime'],
        ['status', 'view.status'], ['tags', 'view.tags'], ['links', 'edit.referenceUrl'],
        ['color', 'edit.pinColor'], ['icon', 'view.icon']
      ];
      const value = (item, key) => Array.isArray(item[key]) ? item[key].join(', ') : String(item[key] || '');
      const summary = item => fields.filter(([key]) => key === 'title' || (key in draft && value(latest, key) !== value(draft, key)))
        .map(([key, label]) => DtpI18n.t(label) + ' · ' + (value(item, key) || '—')).join('\n');
      // A read is not a save receipt. Keep the draft and its original revision intact.
      return () => DtpI18n.t('edit.compareLatest') + '\n' + summary(latest)
        + '\n\n' + DtpI18n.t('edit.compareDraft') + '\n' + summary(draft);
    }

    function pinSaveGuidance(error, positionOnly) {
      const code = error && (error.errorCode || error.code);
      if (['IMPORT_RECEIPT_SHEET_MISSING', 'IMPORT_RECEIPT_CORRUPTED'].includes(code)) return DtpI18n.t('import.history.help');
      if (code === 'PIN_MEDIA_PARTIAL') return DtpI18n.t('edit.members.partial');
      if (code === 'EDIT_ACCESS_DENIED') return DtpI18n.t('edit.reopenEditor');
      if (code === 'SPREADSHEET_MUTATION_BUSY') return DtpI18n.t('edit.updateBusy');
      if (code === 'PIN_UPDATE_CONFLICT') return DtpI18n.t('edit.concurrentUpdate');
      if (code === 'PIN_SAVE_UNCERTAIN') return DtpI18n.t('edit.previousSaveUncertain');
      if (code === 'RELOAD_REQUIRED') return DtpI18n.t('edit.verifySaveAfterReload');
      if (code === 'UPDATE_UNCONFIRMED') return DtpI18n.t('edit.unconfirmedUpdate');
      if (code === 'CREATE_UNCONFIRMED') return DtpI18n.t('edit.unconfirmedCreation');
      if (positionOnly) return DtpI18n.t('edit.positionSaveRetry');
      return DtpI18n.t('edit.draftSaveRetry');
    }

    document.getElementById('upload-preview-mode').addEventListener('click', () => setPreviewMode(true));
    document.getElementById('edit-preview').addEventListener('click', () => setPreviewMode(true));
    let editMediaCleanup = null;
    function releaseEditMedia() {
      if (editMediaCleanup) editMediaCleanup();
      editMediaCleanup = null;
    }

    function showEditMedia(pin) {
      releaseEditMedia();
      if (!pin || !canEdit(pin)) return;
      mapExperience.closePin();
      const photo = document.getElementById('edit-photo');
      const image = photo.querySelector('img');
      const add = document.getElementById('edit-add-photo');
      const audio = document.getElementById('edit-audio');
      const change = document.getElementById('edit-change-audio');
      const note = document.getElementById('edit-media-note');
      note.hidden = true;
      const hasPhoto = !!(pin.fileId || pin.imageUrl);
      add.hidden = hasPhoto;
      photo.hidden = !hasPhoto;
      const status = document.createElement('span');
      if (hasPhoto) {
        photo.append(status);
        function photoState(key) {
          const ready = key === 'common.map.zoomPhoto';
          photo.disabled = key === 'common.map.loadingPhoto';
          photo.dataset.i18nAriaLabel = key;
          status.hidden = ready;
          status.dataset.i18n = key;
          DtpI18n.apply(photo);
          image.hidden = !ready;
          if (!ready) image.removeAttribute('src');
        }
        image.onload = () => photoState('common.map.zoomPhoto');
        image.onerror = () => photoState('common.map.retryPhoto');
        pinPhotoLoader.open(pin.id, pin.title, pin, view => {
          if (view.status === 'ready') {
            image.alt = pin.title || DtpI18n.t('common.map.untitled');
            image.src = view.objectUrl;
          } else if (view.status !== 'hidden') {
            photoState(view.status === 'loading' ? 'common.map.loadingPhoto' : 'common.map.retryPhoto');
          }
        });
        photo.onclick = () => image.hasAttribute('src')
          ? openPhotoViewer(image.src, pin.title, photo) : pinPhotoLoader.retry();
      }
      audio.hidden = !pin.hasAudio;
      const dispose = pin.hasAudio && mountPinPopupAudio(pin, audio);
      change.dataset.i18n = pin.hasAudio ? 'edit.replaceAudio' : 'edit.addAudio';
      change.textContent = DtpI18n.t(change.dataset.i18n);
      // Media registration commits independently, with its own revision check.
      function register(open) {
        if (!canEdit(pin) || state.pinEditSaving || !state.editDraft) return;
        if (state.editDraft.values !== pinFormValues('edit')) {
          note.hidden = false;
          return;
        }
        if (open()) {
          state.editPanelPinId = null;
          cancelPinEditor();
        }
      }
      const marker = state.markers[pin.id]?.getElement?.();
      marker?.classList.add('dtp-current-marker');
      add.onclick = () => register(() => openPinPhotoSource(pin));
      change.onclick = () => register(() => openPinAudioSource(pin,
        pin.hasAudio ? 'replace-existing-audio' : 'attach-existing-pin',
        { pinId: pin.id, expectedUpdatedAt: state.pinEditExpectedUpdatedAt }));
      editMediaCleanup = () => {
        marker?.classList.remove('dtp-current-marker');
        if (dispose) dispose();
        audio.replaceChildren();
        if (hasPhoto) {
          closePhotoViewerForTrigger(photo, { restoreFocus: false });
          image.onload = image.onerror = null;
          status.remove();
          pinPhotoLoader.close();
          image.removeAttribute('src');
        }
        add.onclick = change.onclick = photo.onclick = null;
      };
    }

    function openPinEditor(pin) {
      if (!canEdit(pin)) return;
      if (!pin) return;
      if (state.pinEditSaving || (state.placement && state.placement.saving)) {
        showHint(DtpI18n.t('edit.savingPinPleaseWait'));
        return;
      }
      state.pinEditSession += 1;
      if (typeof clearDialogValidation === 'function') clearDialogValidation('edit-overlay');
      setActivePinId(pin.id);
      state.editingPinId = pin.id;
      state.editPanelPinId = mapExperience.selectedId?.() === pin.id ? pin.id : null;
      const route = getRouteGroupsForLayerRender().find(group => getRouteDisplayVisible(group)
        && group.showNumbers !== false && getRoutePinIdsForDisplay(group).includes(pin.id));
      const name = document.getElementById('edit-route-name');
      const number = document.getElementById('edit-number');
      name.textContent = route?.name || '';
      name.hidden = !name.textContent;
      const visible = getVisiblePinEntries().map(entry => entry.pin).filter(item => canEdit(item));
      const ordered = route ? getRoutePinIdsForDisplay(route).map(id => visible.find(p=>p.id===id)).filter(Boolean) : visible;
      const i = ordered.findIndex(item => item.id === pin.id);
      const meta = document.getElementById('edit-route-meta');
      DtpI18n.bind(meta, () => {
        const distance = route && getResolvedRoutePath(getRouteId(route)) && getRouteDistanceInfo(route,getFilteredPinIdSet()).distanceLabel;
        meta.textContent = DtpI18n.t('pins.count',{count:ordered.length}) + (distance ? '   ·   ' + distance : '');
      });
      function navigate(action) {
        if (!canEdit(pin) || state.pinEditSaving || state.editingPinId !== pin.id) return;
        if (state.editDraft && confirmPinDiscard('edit',state.editDraft,()=>navigate(action))) return;
        state.editPanelPinId = null;
        if (cancelPinEditor()) action();
      }
      for (const [id,next] of [['edit-previous',ordered[i-1]],['edit-next',ordered[i+1]]]) {
        const button = document.getElementById(id);
        button.disabled = i < 0 || !next;
        button.onclick = () => navigate(()=>openPinEditor(next));
      }
      for (const routes of [false,true]) {
        document.getElementById(routes ? 'edit-routes' : 'edit-pins').onclick = () => navigate(()=>{
          isPanelVisible = true;
          renderPanelToggle();
          setRouteDockExpanded(routes);
          if (routes && route && canManageMap()) openRouteEditOverlay(getRouteId(route));
          else document.getElementById(routes ? 'route-list' : 'side-placed').focus();
        });
      }
      number.textContent = getRouteNumberDisplayForPin(pin.id)?.number || '';
      number.hidden = !number.textContent;
      state.pinEditExpectedUpdatedAt = pin.updatedAt || '';
      document.getElementById('edit-title').value = pin.title || '';
      document.getElementById('edit-desc').value = pin.description || '';
      document.getElementById('edit-event-at').value = pin.eventAt || '';
      const status = document.getElementById('edit-status');
      status.querySelector('option:disabled')?.remove();
      const current = ImportJobCore.statusId(pin.status);
      if (current && !PIN_STATUSES.includes(current)) {
        // Keep the original text visible only for this pin, outside the allowed choices.
        const legacy = new Option(current, current);
        legacy.disabled = true;
        status.add(legacy);
      }
      status.value = current;
      document.getElementById('edit-tags').value = (pin.tags || []).map(function(t) { return '#' + t; }).join(' ');
      ensureUrlInputs('edit-links', pin.links || []);
      setEditColor(pin.color || PIN_COLORS[0].hex);
      setEditIcon(pin.icon || PIN_ICONS[0].id);
      state.editDraft = { values: pinFormValues('edit') };
      renderPinEditorDrive_(pin);
      refreshRenameNotes();
      document.getElementById('edit-details').open = false;
      showEditMedia(pin);
      openOverlay('edit-overlay');
      loadPinDriveMetaForCurrentViews_(pin);
    }

    document.getElementById('pin-menu-close').addEventListener('click', closePinMenu);
    document.getElementById('pin-menu-edit').addEventListener('click', () => {
      if (!canEdit()) return;
      const pin = getPinById(state.contextPinId);
      if (!pin) return;
      closePinMenu({ restoreFocus: false });
      openPinEditor(pin);
    });
// @dtp save
    function cancelPinEditor() {
      if (state.pinEditSaving) return false;
      if (state.editDraft && confirmPinDiscard('edit', state.editDraft, cancelPinEditor)) return false;
      state.editDraft = null;
      state.pinEditSession += 1;
      state.editingPinId = null;
      closeOverlay('edit-overlay');
      if (state.editPanelPinId && state.markers[state.editPanelPinId]) focusPin(getPinById(state.editPanelPinId));
      state.editPanelPinId = null;
      return true;
    }

    document.getElementById('edit-cancel').addEventListener('click', cancelPinEditor);
    document.getElementById('edit-save').addEventListener('click', async () => {
      if (!canEdit() || state.pinEditSaving) return;
      const pin = getPinById(state.editingPinId);
      if (!canEdit(pin)) return;
      const editSession = state.pinEditSession;
      if (typeof validatePinDialogForm === 'function' && !validatePinDialogForm('edit')) return;
      try {
        const title = document.getElementById('edit-title').value.trim();
        if (!title) throw new Error(DtpI18n.t('edit.titleIsRequired'));
        const tags = normalizeTags(document.getElementById('edit-tags').value);
        const payload = {
          id: pin.id,
          expectedUpdatedAt: state.pinEditExpectedUpdatedAt,
          title: title,
          description: document.getElementById('edit-desc').value.trim(),
          eventAt: document.getElementById('edit-event-at').value,
          color: state.editColor,
          icon: state.editIcon,
          links: collectLinks('edit-links'),
          tags: tags
        };
        const status = document.getElementById('edit-status').value;
        if (status === '' || PIN_STATUSES.includes(status)) payload.status = status;

        const doSave = async function() {
          if (!canEdit(pin) || state.pinEditSaving || state.editingPinId !== pin.id
              || state.pinEditSession !== editSession) return;
          const overlay = document.getElementById('edit-overlay');
          const controls = Array.from(overlay.querySelectorAll('input, textarea, select, button'))
            .map(function(element) { return { element: element, disabled: element.disabled }; });
          const label = document.querySelector('#edit-save .action-label');
          state.pinEditSaving = true;
          controls.forEach(function(control) { control.element.disabled = true; });
          overlay.setAttribute('aria-busy', 'true');
          DtpI18n.bind(label, () => { label.textContent = DtpI18n.t('edit.savingPin'); });
          try {
            const result = await withGAS('updatePinDetails', withEditToken(payload));
            if (result?.accessExpired) expireEditAccess();
            if (!result || !result.ok) throw Object.assign(new Error(DtpI18n.t('edit.updateFailed')), { errorCode: result?.errorCode || 'UPDATE_UNCONFIRMED' });
            if (state.editingPinId !== pin.id || state.pinEditSession !== editSession) return;
            pin.title = payload.title;
            pin.description = payload.description;
            pin.eventAt = payload.eventAt;
            pin.updatedAt = result.updatedAt || pin.updatedAt || '';
            pin.color = payload.color;
            pin.icon = payload.icon;
            pin.links = payload.links;
            if ('status' in payload) pin.status = payload.status;
            pin.tags = payload.tags;
            state.editDraft = null;
            state.editingPinId = null;
            closeOverlay('edit-overlay');
            renderSidePanel(renderPins());
            if (state.editPanelPinId && state.markers[pin.id]) focusPin(pin);
            state.editPanelPinId = null;
            renderColorFilterUI();
            renderIconFilterUI();
            renderTagFilterUI();
            if (result.photoNameSyncIncomplete) {
              showAppNotification({
                get title() { return DtpI18n.t('edit.pinSaved'); },
                get message() { return DtpI18n.t('edit.photoNameSyncIncomplete'); }
              });
            }
          } finally {
            state.pinEditSaving = false;
            controls.forEach(function(control) { control.element.disabled = control.disabled; });
            if (state.accessExpired) lockPinDraft('edit');
            overlay.removeAttribute('aria-busy');
            DtpI18n.bind(label, () => { label.textContent = DtpI18n.t('edit.save'); });
          }
        };

        checkDupsThenRun(title, pin.lat, pin.lng, pin.id, function() {
          doSave().catch(function(err) {
            if (state.editingPinId !== pin.id || state.pinEditSession !== editSession) return;
            showAppNotification({
              get title() { return DtpI18n.t('edit.couldNotUpdatePin'); },
              get message() { return pinSaveGuidance(err); },
              returnFocus: () => document.getElementById('edit-title'),
              compare: !err?.errorCode || ['PIN_UPDATE_CONFLICT', 'UPDATE_UNCONFIRMED'].includes(err.errorCode)
                ? () => comparePinDraft(payload, editSession) : null
            });
          });
        });
      } catch (error) {
        showAppNotification({
          get title() { return DtpI18n.t('edit.couldNotUpdatePin'); },
          get message() { return pinSaveGuidance(error); }
        });
      }
    });
// @dtp validation
    function validatePinDialogForm(kind) {
      const prefix = kind === 'edit' ? 'edit' : 'upload';
      const titleField = document.getElementById(prefix + '-title');
      const tagsField = document.getElementById(prefix + '-tags');
      const linksContainer = document.getElementById(prefix + '-links');
      const errors = [];
      if (!titleField.value.trim()) {
        errors.push({
          field: titleField,
          message: DtpI18n.t('edit.titleIsRequired'),
          validate: function() { return !!titleField.value.trim(); }
        });
      }
      try {
        normalizeTags(tagsField.value);
      } catch (error) {
        errors.push({
          field: tagsField,
          message: error && error.message ? error.message : DtpI18n.t('edit.useUpTo5Tags'),
          validate: function() {
            try { normalizeTags(tagsField.value); return true; } catch (_error) { return false; }
          }
        });
      }
      Array.prototype.forEach.call(linksContainer.querySelectorAll('input'), function(input) {
        const value = input.value.trim();
        if (!value || URL_RE.test(value)) return;
        errors.push({
          field: input,
          message: DtpI18n.t('edit.urlSchemeRequired'),
          validate: function() { return !input.value.trim() || URL_RE.test(input.value.trim()); }
        });
      });
      if (kind === 'edit' && errors.some(error => error.field.closest('details'))) {
        document.getElementById('edit-details').open = true;
      }
      return showDialogValidation({ container: prefix + '-overlay', errors: errors });
    }
