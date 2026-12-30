// @dtp settings
    async function loadAppSettings() {
      state.permissions = null;
      state.settingsLoadState = 'loading';
      return startupDiagnostics.measurePromise('settings-load', async function() {
        const result = hasEditToken
          ? await withGAS('getAppSettings', withEditToken({}))
          : await withGASNoArg('getAppSettings');
        if (result?.ok !== true) throw new Error(DtpI18n.t('view.couldNotLoadSettings'));
        if (state.accessExpired) throw new Error('EDIT_ACCESS_DENIED');
        state.permissions = hasEditToken ? result.permissions : null;
        // Only legacy sessions have storage settings but no member management.
        state.memberMode = state.permissions?.canCreatePin === true
          && (state.permissions.canManageMembers === true || state.permissions.canChangeSettings !== true);
        state.appSettings = {
          rootFolderId: result.rootFolderId || '',
          rootFolderUrl: result.rootFolderUrl || '#',
          renameFileWithTitle: !!result.renameFileWithTitle
        };
        updateRootDriveLinks();
        state.settingsLoadState = 'ready';
        refreshRenameNotes();
      }).catch(function() {
        state.permissions = null;
        state.settingsLoadState = 'failed';
        console.error('SETTINGS_LOAD_FAILED');
      });
    }
// @dtp data
    async function loadMapData(pinsOnly = false) {
      try {
        const results = await Promise.allSettled([
          startupDiagnostics.measurePromise('pins-load', function() {
            return hasEditToken ? withGAS('getMapData', withEditToken({})) : withGASNoArg('getMapData');
          }),
          pinsOnly ? null : loadRouteGroups()
        ]);
        if (results[1].status === 'rejected') {
          console.error('ROUTES_LOAD_FAILED');
          state.routeLoadFailed = true;
          document.getElementById('route-load-error').hidden = false;
        }
        if (results[0].status === 'rejected') throw results[0].reason;
        const result = results[0].value;
        if (!Array.isArray(result)) throw new Error('PINS_LOAD_FAILED');
        state.pins = result.map(clonePin);
        startupDiagnostics.measureSync('pins-render', function() {
          renderSidePanel(renderPins());
          renderColorFilterUI();
          renderIconFilterUI();
          renderTagFilterUI();
        });
      } finally {
        refreshPinAddButtonState();
      }
    }

    async function retryStartupPins() {
      if (state.initializing || state.accessExpired || state.viewLoadError !== 'pins') return;
      if (hasPendingMutationWork() || state.placement || state.duplicatePlacement) {
        showTransientHint(DtpI18n.t('edit.finishImportingOrSavingAndTry'));
        return;
      }
      state.initializing = true;
      map.getPane('mapPane').inert = true;
      refreshPinAddButtonState();
      renderMobileSheetState();
      try {
        const [pins] = await Promise.allSettled([
          loadMapData(true),
          state.settingsLoadState === 'failed' ? loadAppSettings() : null
        ]);
        if (pins.status === 'rejected') throw pins.reason;
        state.viewLoadError = '';
        // The URL filter was applied to an empty list during the failed startup.
        const scope = state.shareMode && parseShareParams();
        if (scope) enterShareMode(scope);
      } catch (_error) {
        showAppNotification({
          get title() { return DtpI18n.t('view.failedToLoadPins'); },
          get message() { return DtpI18n.t('view.pinLoadRetry'); }
        });
      } finally {
        state.initializing = false;
        map.getPane('mapPane').inert = false;
        startupPinRows = null;
        refreshPinAddButtonState();
        renderAccessMode();
        renderSidePanel(renderPins());
        renderMobileSheetState();
        if (!getTopModalSheetOverlayRecord()) focusPinListAction();
      }
    }

    let mediaDriveBootstrapRequest = 0;

    function setMediaDriveBootstrapBanner(messageId) {
      const banner = document.getElementById('settings-media-drive-banner');
      if (!banner) return;
      DtpI18n.bind(banner, () => { banner.textContent = messageId ? DtpI18n.t(messageId) : ''; });
      banner.hidden = !messageId;
    }

    function mediaDriveBootstrapErrorId(code) {
      switch (code) {
        case 'EDIT_ACCESS_DENIED':
        case 'DRIVE_MEDIA_ACCESS_DENIED': return 'edit.reopenEditor';
        case 'DRIVE_MEDIA_ROOT_MISSING': return 'import.drive.storageMissing';
        case 'DRIVE_MEDIA_STRUCTURE_AMBIGUOUS': return 'import.drive.storageDuplicates';
        case 'DRIVE_MEDIA_STRUCTURE_NAME_CONFLICT': return 'import.drive.storageConflict';
        case 'DRIVE_MEDIA_STRUCTURE_PARENT_INVALID': return 'import.drive.storageParent';
        case 'DRIVE_MEDIA_STRUCTURE_FAILED': return 'import.drive.storageCreate';
        default: return 'edit.couldNotPrepareDriveMediaStorage';
      }
    }

    async function bootstrapMediaDriveStructure() {
      if (!canChangeSettings()) return false;
      const request = ++mediaDriveBootstrapRequest;
      let result;
      try {
        result = await withGAS('ensureMediaDriveStructure', withEditToken({}));
      } catch (error) {
        console.error('MEDIA_DRIVE_BOOTSTRAP_FAILED');
        result = { errorCode: error?.errorCode };
      }
      if (request !== mediaDriveBootstrapRequest || !canChangeSettings()) return false;
      const ready = result?.ok === true && !result.error && !result.errorCode;
      setMediaDriveBootstrapBanner(ready ? '' : mediaDriveBootstrapErrorId(result?.errorCode));
      return ready;
    }

    async function loadRouteGroups() {
      return startupDiagnostics.measurePromise('routes-load', async function() {
        const result = await withGASNoArg('getRouteGroups');
        if (result && result.ok === false) {
          throw new Error(result.error || DtpI18n.t('view.couldNotLoadRouteGroups'));
        }
        const groups = Array.isArray(result)
          ? result
          : (result && Array.isArray(result.groups)
            ? result.groups
            : (result && Array.isArray(result.routeGroups) ? result.routeGroups : []));
        state.routeGroups = groups.map(cloneRouteGroup).filter(function(group) {
          return group.id;
        });
        state.routeLoadFailed = false;
        document.getElementById('route-load-error').hidden = true;
        return state.routeGroups;
      });
    }

    document.getElementById('route-load-retry').addEventListener('click', async function() {
      const button = document.getElementById('route-load-retry');
      if (button.disabled) return;
      button.disabled = true;
      try {
        await loadRouteGroups();
        renderSidePanel(renderPins());
      } catch (_error) {
        state.routeLoadFailed = true;
        document.getElementById('route-load-error').hidden = false;
      } finally {
        button.disabled = false;
      }
    });

    async function loadTracks() {
      return startupDiagnostics.measurePromise('tracks-load', async function() {
        const result = await withGASNoArg('getTracks');
        if (!result || result.ok === false) {
          throw new Error(result && result.error ? result.error : DtpI18n.t('view.couldNotLoadTracks'));
        }
        const tracks = Array.isArray(result.tracks) ? result.tracks : [];
        let warningCount = Array.isArray(result.warnings) ? result.warnings.length : 0;
        state.tracks = tracks.map(function(track) {
          try {
            return normalizeTrackForState(track);
          } catch (_error) {
            console.warn('TRACK_NORMALIZATION_FAILED');
            warningCount += 1;
            return null;
          }
        }).filter(Boolean);
        (Array.isArray(result.warnings) ? result.warnings : []).forEach(function(warning) {
          const code = warning && typeof warning.code === 'string' ? warning.code : 'TRACK_WARNING';
          const safeCode = code === 'TRACK_METADATA_CORRUPTED' || code === 'TRACK_SEGMENTS_CORRUPTED'
            ? code : 'TRACK_WARNING';
          console.warn(safeCode);
        });
        renderTrackLayers();
        renderTrackPanel();
        setTrackLoadMessage(warningCount ? DtpI18n.t('view.gpxWarnings', { count: warningCount }) : '');
        return state.tracks;
      }).catch(function(error) {
        setTrackLoadMessage(DtpI18n.t('view.gpxLoadFailed'));
        throw error;
      });
    }

    function setTrackLoadMessage(message) {
      document.getElementById('track-load-message').textContent = message;
      document.getElementById('track-load-error').hidden = !message;
    }

    document.getElementById('track-load-retry').addEventListener('click', async function() {
      const button = document.getElementById('track-load-retry');
      if (button.disabled) return;
      button.disabled = true;
      try {
        await loadTracks();
      } catch (_error) {
        console.error('TRACKS_LOAD_FAILED');
      } finally {
        button.disabled = false;
      }
    });
// @dtp initialize
    async function initializeApp() {
      state.initializing = true;
      state.permissions = null;
      renderMemberAccess();
      refreshPinAddButtonState();
      // Map layout owns markerPane.inert for route playback and journeys.
      // Gate its parent so a layout observer cannot reactivate the markers.
      map.getPane('mapPane').inert = true;
      updateReadonlyBanner();
      window.addEventListener('pagehide', destroyRouteSortables);
      window.addEventListener('pagehide', destroyPinOrderSortables);
      window.addEventListener('beforeunload', function(event) {
        if (!hasPendingMutationWork()) return;
        event.preventDefault();
        event.returnValue = '';
        return '';
      });
      renderMobileSheetState();
      if (hasEditToken && window.__DTP_SETUP__) {
        try {
          await loadAppSettings();
          if (state.accessExpired) return;
          if (state.settingsLoadState !== 'ready') {
            showAppNotification({ get message() { return DtpI18n.t('view.couldNotLoadSettings'); } });
            return;
          }
          openMapSetup();
        } catch (_error) {
          expireEditAccess();
        }
        return;
      }
      // Settings, pins/routes and tracks have no read dependency on each other.
      // Keep editing gated until every initial request has settled.
      const settingsRequest = loadAppSettings();
      const pinsRequest = loadMapData().catch(function() {
        console.error('PINS_LOAD_FAILED');
        state.viewLoadError = 'pins';
        showAppNotification({
          get title() { return DtpI18n.t('view.failedToLoadPins'); },
          get message() { return DtpI18n.t('view.pinLoadRetry'); }
        });
      });
      const tracksRequest = loadTracks().catch(function() {
        console.error('TRACKS_LOAD_FAILED');
      });
      await Promise.all([settingsRequest, pinsRequest, tracksRequest]);

      // Initialize shared mode.
      const shareParams = parseShareParams();
      if (shareParams) {
        enterShareMode(shareParams);
      }

      setupDndDropTargets();
      setupMapDropTarget();
      state.initializing = false;
      bootstrapMediaDriveStructure();
      refreshPinAddButtonState();
      renderAccessMode();
      renderTrackImportBusy();
      map.getPane('mapPane').inert = false;
      if (!startupPinRows || state.viewLoadError) {
        renderSidePanel(renderPins());
      } else {
        if (canEdit() && !state.duplicatePlacement && !state.routeMapAdd) {
          state.pins.forEach(function(pin) {
            const marker = state.markers[pin.id];
            if (!marker || !canEdit(pin)) return;
            // Clustered pins become interactive when visible.
            marker.options.draggable = true;
            if (marker.getElement()) marker.dragging.enable();
          });
        }
        if (startupPinRows.narrowView !== state.narrowView) {
          renderSidePanel();
        } else {
          startupPinRows.enable.forEach(function(enable) { enable(); });
          startupPinRows = null;
          renderPinReorderState();
          attachPinOrderSortable(document.getElementById('side-placed'), 'placed');
          attachPinOrderSortable(document.getElementById('side-unplaced'), 'unplaced');
          renderRoutePanel();
        }
      }
      renderMobileSheetState();
    }

    setupDialogScrollRegions();
    setupDialogViewportTracking();
    initializeApp();
