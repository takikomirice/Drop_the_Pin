// @dtp popup
    function renderPinStatus(element, status) {
      if (PIN_STATUSES.includes(status)) element.dataset.i18n = 'view.status.' + status;
      else delete element.dataset.i18n;
      element.textContent = pinStatusLabel(status);
    }

    const mapExperience = DtpMapExperience.attach(map, {
      select: focusPin,
      playback: group => !isRouteBusy(getRouteId(group)) && getResolvedRoutePath(getRouteId(group)),
      start: path => playMapRoute(map, mapExperience, canPlayPinAudio ? pinAudioPlayer : null, { plan:path, stops:[] }, 'plan'),
      edit: openPinEditor,
      editLabel: 'edit.editPin',
      stops() {
        const render = {};
        return {
          groups: getRouteGroupsForLayerRender().filter(group => getRouteDisplayVisible(group)),
          markers: state.markers, entries: getVisiblePinEntries(), ids: getRoutePinIdsForDisplay,
          number: id => getRouteNumberDisplayForPin(id, render)?.number,
          distance(group) {
            const status = getRouteRoadStatus(getRouteId(group));
            const filter = getFilteredPinIdSet();
            if (group.routeMode === 'road' && (status?.status !== 'ok' ||
                status.key !== buildRoadRouteCacheKey(group, filter, ROAD_ROUTE_PROVIDER))) return '';
            return getRouteDistanceInfo(group, filter).distanceLabel;
          }
        };
      },
      beforeOpen: function() { closePinDetail({ restoreFocus: false }); },
      openDetails: function(pin) {
        const current = getPinById(pin.id);
        if (current) openPinDetail(current);
        else mapExperience.closePin();
      },
      openPhoto: openPhotoViewer,
      closePhoto: function(trigger) { closePhotoViewerForTrigger(trigger, { restoreFocus: false }); },
      timeText: getPinDisplayTime,
      canEdit: canEdit,
      renderPinStatus: renderPinStatus,
      mountPopupAudio: canPlayPinAudio ? mountPinPopupAudio : null,
      photoLoader: hasEditToken ? function() { return pinPhotoLoader; } : null
    });
// @dtp viewer
    function sharedPhotoAllowed(view, pinId, url) {
      const id = Number.isFinite(pinId) ? String(pinId) : pinId;
      return !!(view.token && view.status === 'ready' && typeof id === 'string' && id && url &&
        view.pins.some(pin => (pin.id === id || (Number.isFinite(pin.id) && String(pin.id) === id))
          && pin.imageUrl === url));
    }

    // Both pages own their dialog stack, source URLs and load/error announcements.
    // Only the transform and the controls belong to this viewer.
    function installPhotoViewerControls(prefix, viewer, reopen, fitLabel) {
      const id = prefix + 'photo-viewer-';
      const overlay = document.getElementById(id + 'overlay');
      const image = document.getElementById(id + 'image');
      const stage = image.parentElement;
      const sheet = stage.parentElement;
      const controls = document.createElement('div');
      controls.className = 'photo-viewer-controls';
      controls.style.cssText = 'display:flex;align-items:center;justify-self:center;gap:4px;padding:4px;border-radius:28px;background:var(--bg);color:var(--text);box-shadow:var(--glass-shadow)';
      sheet.style.gridTemplateRows = 'auto auto minmax(0,1fr) auto';
      sheet.append(controls);
      stage.style.touchAction = 'none';
      stage.tabIndex = -1;
      image.style.pointerEvents = 'none';

      function button(name, label, symbol, action) {
        const node = document.createElement('button');
        node.type = 'button';
        node.className = 'ghost-btn';
        node.id = id + name;
        node.style.cssText = 'min-width:44px;min-height:44px;border-radius:24px;padding:6px 10px';
        if (symbol) {
          node.textContent = symbol;
          node.dataset.i18nAriaLabel = label;
          node.dataset.i18nTitle = label;
        } else node.dataset.i18n = label;
        node.onclick = action;
        controls.append(node);
        return node;
      }
      const minus = button('out', 'common.map.zoomOut', '−', () => zoom(1 / 1.5));
      const scale = document.createElement('output');
      scale.id = id + 'scale';
      scale.style.cssText = 'min-width:5ch;text-align:center;font-variant-numeric:tabular-nums';
      controls.append(scale);
      const plus = button('in', 'common.map.zoomIn', '+', () => zoom(1.5));
      const fit = button('fit', fitLabel, '', reset);
      const retry = button('retry', 'common.map.retryPhoto', '', () => {
        const trigger = viewer.sourceTrigger;
        const url = viewer.sourceUrl;
        if (!trigger?.isConnected || !url || trigger.querySelector('img')?.getAttribute('src') !== url) return;
        if (prefix && !sharedPhotoAllowed(state, trigger.closest('[data-pin-id]')?.dataset.pinId, url)) return;
        document.getElementById(id + 'close').focus();
        reopen(url, document.getElementById(id + 'title').textContent, trigger);
      });
      DtpI18n.apply(controls);

      const pointers = new Map();
      let factor = 1, x = 0, y = 0;
      const clamp = (v, limit) => Math.max(-limit, Math.min(limit, v));
      function draw() {
        const w = stage.clientWidth, h = stage.clientHeight;
        const ratio = Math.min(w / image.naturalWidth, h / image.naturalHeight);
        x = clamp(x, Math.max(0, (image.naturalWidth * ratio * factor - w) / 2));
        y = clamp(y, Math.max(0, (image.naturalHeight * ratio * factor - h) / 2));
        image.style.transform = factor === 1 ? '' : 'translate(' + x + 'px,' + y + 'px) scale(' + factor + ')';
        stage.style.cursor = factor === 1 ? 'zoom-in' : 'grab';
        const percent = Math.round(factor * 100) + '%';
        if (scale.value !== percent) scale.value = percent;
        if ((factor === 1 && document.activeElement === minus) || (factor === 8 && document.activeElement === plus)) {
          stage.focus({ preventScroll: true });
        }
        minus.disabled = factor === 1;
        plus.disabled = factor === 8;
      }
      function zoom(change, cx = 0, cy = 0, dx = 0, dy = 0) {
        if (!image.naturalWidth || !image.complete) return;
        const next = Math.max(1, Math.min(8, factor * change));
        x = cx + (x - cx) * next / factor + dx;
        y = cy + (y - cy) * next / factor + dy;
        factor = next;
        draw();
      }
      function reset() {
        pointers.clear();
        factor = 1;
        x = y = 0;
        image.style.transform = '';
        if (image.naturalWidth) draw();
      }
      let displayedRequest;
      function refresh() {
        const active = !!viewer.sourceUrl && image.getAttribute('src') === viewer.sourceUrl;
        const ready = active && image.complete && !!image.naturalWidth;
        const failed = active && image.complete && !image.naturalWidth;
        if (!prefix) {
          const status = document.getElementById(id + 'status');
          if (!active || ready) delete status.dataset.i18n;
          else status.dataset.i18n = failed ? 'view.couldNotDisplayPhoto' : 'view.loadingPhoto';
        }
        controls.style.display = ready || failed ? 'flex' : 'none';
        for (const node of [minus, scale, plus, fit]) node.style.display = ready ? '' : 'none';
        retry.style.display = failed ? '' : 'none';
        stage.setAttribute('aria-busy', String(active && !image.complete));
        // A cached image can already be zoomed before its load event arrives.
        if (displayedRequest !== viewer.requestToken) {
          displayedRequest = viewer.requestToken;
          reset();
        } else if (ready) draw();
      }
      new MutationObserver(refresh).observe(image, { attributes: true, attributeFilter: ['src'] });
      image.addEventListener('load', refresh);
      image.addEventListener('error', refresh);
      new ResizeObserver(() => { if (image.naturalWidth) draw(); }).observe(stage);
      refresh();

      overlay.addEventListener('keydown', event => {
        if (event.altKey || event.ctrlKey || event.metaKey || !image.naturalWidth) return;
        switch (event.key) {
          case '=': case '+': zoom(1.5); break;
          case '-': zoom(1 / 1.5); break;
          case '0': reset(); break;
          case 'ArrowLeft': zoom(1, 0, 0, -48, 0); break;
          case 'ArrowRight': zoom(1, 0, 0, 48, 0); break;
          case 'ArrowUp': zoom(1, 0, 0, 0, -48); break;
          case 'ArrowDown': zoom(1, 0, 0, 0, 48); break;
          default: return;
        }
        event.preventDefault();
        event.stopPropagation();
      });
      function point(event) {
        const bounds = stage.getBoundingClientRect();
        return [event.clientX - bounds.left - bounds.width / 2, event.clientY - bounds.top - bounds.height / 2];
      }
      stage.addEventListener('wheel', event => {
        event.preventDefault();
        zoom(Math.exp(-event.deltaY * .002), ...point(event));
      }, { passive: false });
      stage.addEventListener('dblclick', event => factor === 1 ? zoom(2.5, ...point(event)) : reset());
      stage.addEventListener('pointerdown', event => {
        if (event.button !== 0 || pointers.size === 2) return;
        stage.focus({ preventScroll: true });
        pointers.set(event.pointerId, point(event));
        stage.setPointerCapture(event.pointerId);
      });
      stage.addEventListener('lostpointercapture', event => pointers.delete(event.pointerId));
      stage.addEventListener('pointermove', event => {
        const previous = pointers.get(event.pointerId);
        if (!previous) return;
        const [a, b] = previous;
        const [u, v] = point(event);
        pointers.set(event.pointerId, [u, v]);
        if (pointers.size === 1) return zoom(1, 0, 0, u - a, v - b);
        const [c, d] = pointers.get(Array.from(pointers.keys()).find(key => key !== event.pointerId));
        const distance = Math.hypot(a - c, b - d);
        if (distance) zoom(Math.hypot(u - c, v - d) / distance, (a + c) / 2, (b + d) / 2, (u - a) / 2, (v - b) / 2);
      });
    }

// @dtp loader
    function createPinPhotoLoader(options) {
      const config = options || {};
      const fetchPhoto = config.fetchPhoto;
      let renderState = config.renderState;
      const lifecycleTarget = config.lifecycleTarget
        || (typeof window !== 'undefined' ? window : null);
      if (typeof fetchPhoto !== 'function' || typeof renderState !== 'function') {
        throw new Error('Photo loader configuration is invalid.');
      }

      const maxResponseBytes = 15 * 1024 * 1024;
      let generation = 0;
      let currentPinId = '';
      let currentPhotoKey = '';
      let currentTitle = '';
      let currentStatus = 'hidden';
      let currentObjectUrl = '';
      let inFlight = null;
      let destroyed = false;

      function isSupportedMimeType(mimeType) {
        return mimeType === 'image/jpeg'
          || mimeType === 'image/png'
          || mimeType === 'image/gif'
          || mimeType === 'image/webp';
      }

      function responseToBlob(response) {
        const mimeType = response && typeof response.mimeType === 'string'
          ? response.mimeType.toLowerCase() : '';
        if (!response || response.ok !== true
            || !isSupportedMimeType(mimeType)
            || !Number.isSafeInteger(response.byteLength)
            || response.byteLength < 1
            || response.byteLength > maxResponseBytes
            || typeof response.base64 !== 'string'
            || !response.base64
            || response.base64.length % 4 !== 0
            || !/^[A-Za-z0-9+/]*={0,2}$/.test(response.base64)) {
          throw new Error('Photo response is invalid.');
        }
        let binary;
        try {
          binary = atob(response.base64);
        } catch (_error) {
          throw new Error('Photo response is invalid.');
        }
        if (binary.length !== response.byteLength) {
          throw new Error('Photo response is invalid.');
        }
        const bytes = new Uint8Array(binary.length);
        for (let index = 0; index < binary.length; index += 1) {
          bytes[index] = binary.charCodeAt(index) & 0xff;
        }
        return new Blob([bytes], { type: mimeType });
      }

      function render(status) {
        currentStatus = status;
        renderState({
          status: status,
          pinId: currentPinId,
          title: currentTitle,
          objectUrl: status === 'ready' ? currentObjectUrl : ''
        });
      }

      function revokeCurrent() {
        if (!currentObjectUrl) return false;
        const url = currentObjectUrl;
        currentObjectUrl = '';
        try { URL.revokeObjectURL(url); } catch (_error) {}
        return true;
      }

      function isCurrent(pinId, requestGeneration) {
        return !destroyed
          && currentPinId === pinId
          && generation === requestGeneration;
      }

      function beginFetch(pinId) {
        if (destroyed || !pinId) return Promise.resolve(false);
        const requestGeneration = generation;
        render('loading');
        let request;
        try {
          request = fetchPhoto(pinId);
        } catch (error) {
          request = Promise.reject(error);
        }

        let pending;
        pending = Promise.resolve(request).then(function(response) {
          if (!isCurrent(pinId, requestGeneration)) return false;
          const blob = responseToBlob(response);
          if (!isCurrent(pinId, requestGeneration)) return false;
          const objectUrl = URL.createObjectURL(blob);
          if (!isCurrent(pinId, requestGeneration)) {
            URL.revokeObjectURL(objectUrl);
            return false;
          }
          revokeCurrent();
          currentObjectUrl = objectUrl;
          render('ready');
          return true;
        }).catch(function() {
          if (!isCurrent(pinId, requestGeneration)) return false;
          revokeCurrent();
          render('error');
          return false;
        }).finally(function() {
          if (inFlight && inFlight.promise === pending) inFlight = null;
        });
        inFlight = {
          pinId: pinId,
          generation: requestGeneration,
          promise: pending
        };
        return pending;
      }

      function open(pinId, title, photo, popupRenderer) {
        const normalizedPinId = String(pinId || '').trim();
        if (destroyed || !normalizedPinId) return Promise.resolve(false);
        const normalizedTitle = String(title || '').trim() || DtpI18n.t('view.pin');
        // Snapshot both fields so replacing or mutating the pin cannot reuse old bytes.
        const photoKey = JSON.stringify([photo && photo.fileId || '', photo && photo.imageUrl || '']);
        renderState = popupRenderer || config.renderState;
        if (currentPinId === normalizedPinId && currentPhotoKey === photoKey) {
          currentTitle = normalizedTitle;
          if (currentStatus === 'loading'
              && inFlight
              && inFlight.pinId === normalizedPinId
              && inFlight.generation === generation) {
            render('loading');
            return inFlight.promise;
          }
          if (currentStatus === 'ready' && currentObjectUrl) {
            render('ready');
            return Promise.resolve(true);
          }
        }

        generation += 1;
        inFlight = null;
        revokeCurrent();
        currentPinId = normalizedPinId;
        currentPhotoKey = photoKey;
        currentTitle = normalizedTitle;
        return beginFetch(normalizedPinId);
      }

      function retry() {
        if (destroyed || !currentPinId) return Promise.resolve(false);
        generation += 1;
        inFlight = null;
        revokeCurrent();
        return beginFetch(currentPinId);
      }

      function close() {
        if (destroyed) return false;
        generation += 1;
        inFlight = null;
        revokeCurrent();
        currentPinId = '';
        currentPhotoKey = '';
        currentTitle = '';
        render('hidden');
        renderState = config.renderState;
        return true;
      }

      function invalidate(pinId) {
        const normalizedPinId = String(pinId || '').trim();
        if (destroyed || !normalizedPinId || normalizedPinId !== currentPinId) return false;
        return close();
      }

      function destroy() {
        if (destroyed) return false;
        close();
        destroyed = true;
        if (lifecycleTarget && typeof lifecycleTarget.removeEventListener === 'function') {
          lifecycleTarget.removeEventListener('pagehide', destroy);
        }
        return true;
      }

      if (lifecycleTarget && typeof lifecycleTarget.addEventListener === 'function') {
        lifecycleTarget.addEventListener('pagehide', destroy);
      }
      render('hidden');

      return Object.freeze({
        open: open,
        retry: retry,
        close: close,
        invalidate: invalidate,
        destroy: destroy
      });
    }
// @dtp controller
    function renderPinPhotoLoaderState(view) {
      const source = view || {};
      const status = typeof source.status === 'string' ? source.status : 'hidden';
      const title = String(source.title || '').trim() || DtpI18n.t('view.pin');
      const loading = status === 'loading';
      const ready = status === 'ready' && !!source.objectUrl;
      const failed = status === 'error';
      const stateElement = document.getElementById('pin-detail-photo-state');
      const statusElement = document.getElementById('pin-detail-photo-status');
      const retryButton = document.getElementById('pin-detail-photo-retry');
      const trigger = document.getElementById('pin-detail-image-trigger');
      const image = document.getElementById('pin-detail-image');

      stateElement.hidden = !loading && !failed;
      stateElement.setAttribute('aria-busy', loading ? 'true' : 'false');
      DtpI18n.bind(statusElement, () => { statusElement.textContent = loading
        ? DtpI18n.t('view.loadingPhotoDetail')
        : (failed ? DtpI18n.t('view.couldNotDisplayPhoto') : ''); });
      retryButton.hidden = !failed;
      retryButton.disabled = !failed;

      if (ready) {
        updatePhotoViewerTrigger(trigger, image, {
          sourceUrl: view.objectUrl,
          title: title,
          alt: DtpI18n.t('view.photoAlt', { title: title })
        });
      } else {
        closePhotoViewerForTrigger(trigger, { restoreFocus: false });
        updatePhotoViewerTrigger(trigger, image, {
          sourceUrl: '',
          title: title,
          alt: DtpI18n.t('view.photoAlt', { title: title })
        });
      }
    }

    function createPinPhotoLoaderController() {
      return createPinPhotoLoader({
        fetchPhoto: function(pinId) {
          return withGAS('getPinPhotoData',
            withEditToken({ pinId: String(pinId || '') }));
        },
        renderState: renderPinPhotoLoaderState,
        lifecycleTarget: window
      });
    }
// @dtp retry
    installPhotoViewerControls('', photoViewerState, openPhotoViewer, 'view.viewFullPhoto');
    const pinPhotoLoader = createPinPhotoLoaderController();
    document.getElementById('pin-detail-photo-retry').addEventListener('click', function() {
      pinPhotoLoader.retry();
    });
// @dtp detail
    function renderPinDetailAttachments(pin) {
      state.pinDetailSnapshot = pin && Object.freeze({
        pinId: String(pin.id || ''),
        expectedUpdatedAt: String(pin.updatedAt || '')
      });
      const photoAdd = document.getElementById('pin-detail-photo-add');
      const canAttachPhoto = pin && canEdit(pin) && !pin.fileId && !pin.imageUrl;
      photoAdd.style.display = canAttachPhoto ? '' : 'none';
      photoAdd.disabled = !canAttachPhoto;
      photoAdd.onclick = canAttachPhoto ? function() { openPinPhotoSource(pin); } : null;
      renderPinDetailAudioActions(pin, state.pinDetailSnapshot);
    }

    function openPinDetail(pin) {
      mapExperience.closePin({ keepPhoto: true });
      setActivePinId(pin.id);
      DtpI18n.bind(document.getElementById('pin-detail-title'), () => { document.getElementById('pin-detail-title').textContent = pin.title || DtpI18n.t('view.untitledPin'); });
      DtpI18n.bind(document.getElementById('pin-detail-desc'), () => { document.getElementById('pin-detail-desc').textContent = pin.description || DtpI18n.t('view.noDescription'); });
      renderPinTimeRows(pin);
      const statusEl = document.getElementById('pin-detail-status');
      if (canEdit(pin) && pin.status) {
        const badge = document.createElement('span');
        badge.className = 'status-badge';
        renderPinStatus(badge, pin.status);
        statusEl.replaceChildren(badge);
        statusEl.style.display = 'block';
      } else {
        statusEl.innerHTML = '';
        statusEl.style.display = 'none';
      }
      document.getElementById('pin-detail-tags').innerHTML = renderTagChips(pin.tags);
      const imageTrigger = document.getElementById('pin-detail-image-trigger');
      const image = document.getElementById('pin-detail-image');
      closePhotoViewerForTrigger(imageTrigger, { restoreFocus: false });
      const photoTitle = String(pin.title || '').trim() || DtpI18n.t('view.pin');
      const hasPhoto = !!(pin.fileId || pin.imageUrl);
      updatePhotoViewerTrigger(imageTrigger, image, {
        sourceUrl: '',
        title: photoTitle,
        alt: DtpI18n.t('view.photoAlt', { title: photoTitle })
      });
      renderPinDetailAttachments(pin);
      const links = document.getElementById('pin-detail-links');
      links.innerHTML = '';
      (pin.links || []).forEach(link => {
        const anchor = document.createElement('a');
        anchor.className = 'pin-link';
        anchor.href = link;
        anchor.target = '_blank';
        anchor.rel = 'noopener noreferrer';
        anchor.textContent = link;
        links.appendChild(anchor);
      });
      renderPinDetailDrive_(pin);
      const gotoBtn = document.getElementById('pin-detail-goto');
      if (pin.lat != null && pin.lng != null) {
        gotoBtn.style.display = '';
        gotoBtn.onclick = () => {
          closePinDetail();
          map.flyTo([pin.lat, pin.lng], Math.max(map.getZoom(), 15));
        };
      } else {
        gotoBtn.style.display = 'none';
        gotoBtn.onclick = null;
      }
      state.shownPinId = pin.id;
      renderPinRouteAddControl(pin);
      openOverlay('pin-detail-overlay');
      if (hasEditToken && hasPhoto) {
        pinPhotoLoader.open(pin.id, photoTitle, pin);
      } else {
        pinPhotoLoader.close();
      }
      if (pin.hasAudio && canPlayPinAudio) {
        pinAudioPlayer.open(pin.id);
      } else {
        pinAudioPlayer.close();
      }
      loadPinDriveMetaForCurrentViews_(pin);
    }

    function closePinDetail(options) {
      pinAudioPlayer.close();
      const trigger = document.getElementById('pin-detail-image-trigger');
      closePhotoViewerForTrigger(trigger, { restoreFocus: false });
      if (state.shownPinId) pinPhotoLoader.close();
      state.shownPinId = null;
      if (state.pinDetailSnapshot) renderPinDetailAttachments(null);
      closeOverlay('pin-detail-overlay', options);
      return true;
    }
