    function setDeleteMutationPending(pending) {
      state.deleteMutationPending = pending;
      document.getElementById('delete-confirm').disabled = pending;
      document.getElementById('delete-cancel').disabled = pending;
      document.getElementById('pin-menu-delete').disabled = pending;
      setActionButtonLabel('delete-confirm', () => pending ? DtpI18n.t('edit.deleting') : DtpI18n.t('edit.delete'));
      document.getElementById('resume-pin-cleanup').disabled = pending;
      updateBulkBar();
      // A narrow viewport must not leave a hidden dialog blocking the map.
      if (!pending && state.narrowView) {
        if (document.getElementById('delete-overlay').classList.contains('open')) cancelDeleteConfirmation();
        if (document.getElementById('settings-overlay').classList.contains('open')) closeSettingsModal();
      }
    }

    async function resumeDeletedPinCleanup(scope) {
      const progress = () => DtpI18n.t('edit.cleaningUpPhotosAndAudio');
      setActionButtonLabel('resume-pin-cleanup', () => DtpI18n.t('edit.cleaningUp'));
      const hintToken = showHint(progress);
      try {
        const result = await withGAS('resumePinCleanup', withEditToken(scope));
        if (!result?.ok) throw result;
        if ([result.completedCount, result.pendingCount, result.skippedCount]
            .every(count => Number.isInteger(count) && count >= 0)) {
          const { completedCount, pendingCount, skippedCount } = result;
          showAppNotification({
            get title() {
              return pendingCount || skippedCount ? DtpI18n.t('edit.cleanupPending')
                : completedCount ? DtpI18n.t('edit.cleanupComplete') : DtpI18n.t('edit.noPinsNeedCleanup');
            },
            get message() {
              return DtpI18n.t('edit.cleanupCount', { done: completedCount, pending: pendingCount, skipped: skippedCount })
                + (pendingCount ? DtpI18n.t('edit.checkYourPhotoAndAudioFolders') : '')
                + (skippedCount ? DtpI18n.t('edit.aPinWithTheSameId') : '');
            }
          });
          return;
        }
      } catch (error) {
        // Never fall back to ordinary deletion on an old server or a lost response.
        if (pinDeleteFailureMessage(error, null)) {
          showAppNotification({
            get title() { return DtpI18n.t('edit.cleanupStopped'); },
            get message() { return pinDeleteFailureMessage(error, null); }
          });
          return;
        }
      } finally {
        setActionButtonLabel('resume-pin-cleanup', () => DtpI18n.t('edit.resumeCleanup'));
        if (hintToken && document.getElementById('hint-bar').hintToken === hintToken) hideHint();
      }
      showAppNotification({
        get title() { return DtpI18n.t('edit.couldNotConfirmCleanup'); },
        get message() { return DtpI18n.t('edit.noNeedToDeletePinsAgain'); }
      });
    }

    if (hasEditToken) {
      document.getElementById('settings-save').parentElement.insertAdjacentHTML('beforebegin',
        '<div class="section-card settings-card"><div><div class="settings-card-title" data-i18n="edit.deletedPinCleanup"></div>'
        + '<div class="muted" data-i18n="edit.cleanupSettingsHelp"></div></div>'
        + '<button id="resume-pin-cleanup" class="ghost-btn" type="button" data-i18n="edit.resumeCleanup"></button></div>');
      const resumeButton = document.getElementById('resume-pin-cleanup');
      DtpI18n.apply(resumeButton.closest?.('.settings-card') || resumeButton);
      resumeButton.addEventListener('click', async () => {
        if (!canManageMap() || state.deleteMutationPending || resumeButton.disabled) return;
        resumeButton.disabled = true;
        try {
          const confirmed = await requestAppConfirmation({
            get title() { return DtpI18n.t('edit.resumeCleanupOfDeletedPins'); },
            get message() { return DtpI18n.t('edit.cleanupWarning'); },
            get confirmLabel() { return DtpI18n.t('edit.resume'); }, get cancelLabel() { return DtpI18n.t('view.cancel'); }
          });
          if (!confirmed || !canManageMap() || state.deleteMutationPending) return;
          setDeleteMutationPending(true);
          try {
            await resumeDeletedPinCleanup({ allPending: true });
          } finally {
            setDeleteMutationPending(false);
          }
        } finally {
          resumeButton.disabled = state.deleteMutationPending;
        }
      });
    }

    async function offerPinCleanupRetry(result, deletedIds, pins) {
      if (result.retainedPhotoCount) {
        showAppNotification({
          get title() { return DtpI18n.t('edit.previousPhotosKept'); },
          get message() { return DtpI18n.t('edit.retainedPhotos', { count: result.retainedPhotoCount }); }
        });
      }
      if (!result.cleanupRequired) return;
      const pending = new Set(Array.isArray(result.cleanupPendingIds) ? result.cleanupPendingIds : []);
      const ids = deletedIds.filter(id => pending.has(id));
      if (!ids.length || !canManageMap()) {
        showAppNotification({ get title() { return DtpI18n.t('edit.cleanupPending'); }, get message() { return DtpI18n.t('edit.photoOrAudioCleanupIsIncomplete'); } });
        return;
      }
      const retry = await requestAppConfirmation({
        get title() { return DtpI18n.t('edit.cleanupPendingForDeletedPins'); },
        get message() {
          return pins.filter(pin => ids.includes(pin.id)).map(pin => pin.title || DtpI18n.t('view.untitledPin')).join(' · ')
            + '\n' + DtpI18n.t('edit.remainingCleanup', { count: ids.length });
        },
        get confirmLabel() { return DtpI18n.t('common.retry'); },
        get cancelLabel() { return DtpI18n.t('view.close'); }
      });
      if (!retry || !canManageMap()) return;
      await resumeDeletedPinCleanup({ ids });
    }

    function pinDeleteFailureMessage(error, fallback = DtpI18n.t('edit.cleanupRecovery')) {
      const code = error?.errorCode || error?.code;
      if (code === 'PIN_DELETE_CONFLICT' || code === 'PIN_DELETE_PHOTO_CONFLICT') return DtpI18n.t('edit.concurrentUpdate');
      if (code === 'SPREADSHEET_MUTATION_BUSY') return DtpI18n.t('edit.updateBusy');
      if (code === 'EDIT_ACCESS_DENIED') return DtpI18n.t('edit.reopenEditor');
      if (['IMPORT_RECEIPT_SHEET_MISSING', 'IMPORT_RECEIPT_CORRUPTED'].includes(code)) {
        return DtpI18n.t('import.history.help');
      }
      return fallback;
    }

    function cancelDeleteConfirmation() {
      if (state.deleteMutationPending) return false;
      state.bulkDeletePending = false;
      closeOverlay('delete-overlay');
      state.contextPinId = null;
      return true;
    }

    document.getElementById('delete-cancel').addEventListener('click', cancelDeleteConfirmation);
    document.getElementById('delete-confirm').addEventListener('click', async () => {
      if (state.deleteMutationPending) return;
      if (!canEdit()) return cancelDeleteConfirmation();
      if (state.bulkDeletePending) {
        const ids = Array.from(state.selectedPinIds);
        if (!ids.every(id => canEdit(getPinById(id), 'canDelete'))) return cancelDeleteConfirmation();
        state.bulkDeletePending = false;
        setDeleteMutationPending(true);
        try {
          const pins = state.pins.filter(pin => state.selectedPinIds.has(pin.id));
          const expectedFileIds = Object.fromEntries(pins.map(pin => [pin.id, pin.fileId || '']));
          const versions = ids.map(id => ({ id, expectedUpdatedAt: getPinById(id).updatedAt || '' }));
          const result = await withGAS('bulkDeletePins', withEditToken({ ids, versions, expectedFileIds }));
          if (!result || !result.ok) throw result;
          const failedSet = new Set(result.failedIds || []);
          ids.forEach(function(id) {
            if (failedSet.has(id)) return;
            pinAudioPlayer.invalidate(id);
            if (state.shownPinId === id) closePinDetail({ restoreFocus: false });
            if (state.markers[id]) {
              mapExperience.pins.removeLayer(state.markers[id]);
              delete state.markers[id];
            }
          });
          const idsSet = new Set(ids);
          state.pins = state.pins.filter(function(p) { return failedSet.has(p.id) || !idsSet.has(p.id); });
          if (idsSet.has(state.activePinId) && !failedSet.has(state.activePinId)) setActivePinId(null);
          if (idsSet.has(state.copiedPinSourceId) && !failedSet.has(state.copiedPinSourceId)) state.copiedPinSourceId = null;
          if (state.duplicatePlacement && idsSet.has(state.duplicatePlacement.sourcePinId) && !failedSet.has(state.duplicatePlacement.sourcePinId)) clearDuplicatePlacement();
          closeOverlay('delete-overlay');
          clearSelection();
          renderColorFilterUI();
          renderIconFilterUI();
          renderTagFilterUI();
          renderSidePanel();
          if (result.failedIds && result.failedIds.length > 0) {
            showAppNotification({
              get title() { return DtpI18n.t('edit.someDeletionsFailed'); },
              get message() {
                return DtpI18n.t('edit.failedDeletes', { total: ids.length, count: failedSet.size }) + '\n'
                  + pins.filter(pin => failedSet.has(pin.id)).map(pin => pin.title || DtpI18n.t('view.untitledPin')).join(' · ');
              }
            });
          }
          await offerPinCleanupRetry(result, ids.filter(id => !failedSet.has(id)), pins);
        } catch (error) {
          state.bulkDeletePending = false;
          closeOverlay('delete-overlay');
          showAppNotification({
            get title() { return DtpI18n.t('edit.bulkDeletionFailed'); },
            get message() { return pinDeleteFailureMessage(error); }
          });
        } finally {
          setDeleteMutationPending(false);
        }
        return;
      }
      // Single pin deletion.
      const pin = getPinById(state.contextPinId);
      if (!pin || !canEdit(pin, 'canDelete')) return;
      setDeleteMutationPending(true);
      try {
        const result = await withGAS('deletePin', withEditToken({
          id: pin.id, expectedUpdatedAt: pin.updatedAt || '', expectedFileIds: { [pin.id]: pin.fileId || '' }
        }));
        if (!result || !result.ok) throw result;
        pinAudioPlayer.invalidate(pin.id);
        if (state.markers[pin.id]) {
          mapExperience.pins.removeLayer(state.markers[pin.id]);
          delete state.markers[pin.id];
        }
        state.pins = state.pins.filter(item => item.id !== pin.id);
        if (state.activePinId === pin.id) setActivePinId(null);
        if (state.copiedPinSourceId === pin.id) state.copiedPinSourceId = null;
        if (state.duplicatePlacement && state.duplicatePlacement.sourcePinId === pin.id) clearDuplicatePlacement();
        closeOverlay('delete-overlay');
        if (state.shownPinId === pin.id) closePinDetail({ restoreFocus: false });
        renderSidePanel();
        renderColorFilterUI();
        renderIconFilterUI();
        renderTagFilterUI();
        state.contextPinId = null;
        await offerPinCleanupRetry(result, [pin.id], [pin]);
      } catch (error) {
        showAppNotification({
          get title() { return DtpI18n.t('edit.couldNotDeletePin'); },
          get message() { return pinDeleteFailureMessage(error); }
        });
      } finally {
        setDeleteMutationPending(false);
      }
    });
