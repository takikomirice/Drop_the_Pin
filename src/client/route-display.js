// @dtp layers
    function haversineDistanceMeters(a, b) {
      const from = normalizeRoadLatLng(a);
      const to = normalizeRoadLatLng(b);
      if (!from || !to) return 0;
      const earthRadiusMeters = 6371008.8;
      const toRad = Math.PI / 180;
      const lat1 = from[0] * toRad;
      const lat2 = to[0] * toRad;
      const dLat = (to[0] - from[0]) * toRad;
      const dLng = (to[1] - from[1]) * toRad;
      const h = Math.sin(dLat / 2) * Math.sin(dLat / 2)
        + Math.cos(lat1) * Math.cos(lat2)
        * Math.sin(dLng / 2) * Math.sin(dLng / 2);
      return 2 * earthRadiusMeters * Math.atan2(Math.sqrt(h), Math.sqrt(Math.max(0, 1 - h)));
    }

    function sumLatLngDistanceMeters(latLngs) {
      const points = normalizeRoadLatLngs(latLngs);
      let total = 0;
      for (let index = 1; index < points.length; index += 1) {
        total += haversineDistanceMeters(points[index - 1], points[index]);
      }
      return total;
    }

    function formatRouteDistance(meters) {
      const value = Number(meters);
      if (!Number.isFinite(value) || value <= 0) return '0 m';
      if (value < 1000) return Math.max(1, Math.min(999, Math.round(value))) + ' m';
      if (value < 9950) return (Math.round(value / 100) / 10).toFixed(1) + ' km';
      return Math.round(value / 1000) + ' km';
    }

    function getRoutePointCountFromLatLngs(latLngs) {
      const points = normalizeRoadLatLngs(latLngs);
      if (points.length >= 2) {
        const first = points[0];
        const last = points[points.length - 1];
        if (first[0] === last[0] && first[1] === last[1]) return points.length - 1;
      }
      return points.length;
    }

    function normalizeRoutePinIds(pinIds) {
      const seen = new Set();
      const result = [];
      (Array.isArray(pinIds) ? pinIds : []).forEach(function(rawPinId) {
        const pinId = String(rawPinId || '').trim();
        if (!pinId || seen.has(pinId)) return;
        seen.add(pinId);
        result.push(pinId);
      });
      return result;
    }

    function getSharePreviewRouteTargetKeySet() {
      if (!state.shareManager.previewing) return null;
      return new Set(getShareRouteTargetsForState().map(function(target) {
        return getShareRouteTargetKey(target.type, target.id);
      }));
    }

    function isSharePreviewRouteTargetSelected(type, id) {
      const selectedTargetKeys = getSharePreviewRouteTargetKeySet();
      if (selectedTargetKeys === null) return true;
      return selectedTargetKeys.has(getShareRouteTargetKey(type, id));
    }

    function getShareRouteTargetTypeForKind(kind) {
      return kind === 'pin' ? 'pin-route'
        : (kind === 'gpx' ? 'gpx-route' : (kind === 'geojson' ? 'geojson-route' : ''));
    }

    function normalizeRouteEndpointSelection(group) {
      const source = group || {};
      const included = new Set(normalizeRoutePinIds(source.pinIds));
      const closed = source.closed === true;
      const startPinId = source.startPinId && included.has(String(source.startPinId))
        ? String(source.startPinId)
        : null;
      const endPinId = !closed && source.endPinId && included.has(String(source.endPinId))
        ? String(source.endPinId)
        : null;
      return {
        startPinId: startPinId,
        endPinId: closed ? null : endPinId
      };
    }

    function getRoutePinIdsForDisplay(group, filteredPinIdSet) {
      return normalizeRoutePinIds(group && group.pinIds).filter(function(pinId) {
        return !filteredPinIdSet || filteredPinIdSet.has(pinId);
      });
    }

    function getRouteLatLngsForDisplay(group, filteredPinIdSet) {
      const latLngs = getRoutePinIdsForDisplay(group, filteredPinIdSet).map(function(pinId) {
        const pin = getPinById(pinId);
        if (!pin || pin.lat == null || pin.lng == null) return null;
        return [pin.lat, pin.lng];
      }).filter(Boolean);
      if (group && group.closed && latLngs.length >= 2) {
        latLngs.push(latLngs[0]);
      }
      return latLngs;
    }

    function getRouteGroupsForLayerRender(entries) {
      const groups = Array.isArray(state.routeGroups) ? state.routeGroups.slice() : [];
      return groups.filter(function(group) {
        return isSharePreviewRouteTargetSelected('pin-route', getRouteId(group));
      });
    }

    function normalizeRoadLatLng(latLng) {
      const lat = Array.isArray(latLng) ? Number(latLng[0]) : Number(latLng && latLng.lat);
      const lng = Array.isArray(latLng) ? Number(latLng[1]) : Number(latLng && latLng.lng);
      if (!Number.isFinite(lat) || !Number.isFinite(lng)) return null;
      return [lat, lng];
    }

    function normalizeRoadLatLngs(latLngs) {
      return (Array.isArray(latLngs) ? latLngs : []).map(normalizeRoadLatLng).filter(Boolean);
    }

    function roundRoadCacheCoord(value) {
      const num = Number(value);
      if (!Number.isFinite(num)) return '';
      const rounded = Math.round(num * 100000) / 100000;
      return (Object.is(rounded, -0) ? 0 : rounded).toFixed(5);
    }

    function getRoadRouteCacheWaypointEntries(group, filteredPinIdSet) {
      return getRoutePinIdsForDisplay(group, filteredPinIdSet).map(function(pinId) {
        const pin = getPinById(pinId);
        if (!pin || pin.lat == null || pin.lng == null) return null;
        const latLng = normalizeRoadLatLng([pin.lat, pin.lng]);
        return latLng ? { pinId: pinId, latLng: latLng } : null;
      }).filter(Boolean);
    }

    function getRouteProfile(group) {
      return group.profile == null ? 'driving' : group.profile;
    }

    function isRoadShareView() {
      return state.shareMode || state.shareManager.previewing;
    }

    function buildRoadRouteCacheKey(group, filteredPinIdSet, provider, legacy) {
      const entries = getRoadRouteCacheWaypointEntries(group, filteredPinIdSet);
      const waypointKey = entries.map(function(entry) {
        const coords = legacy ? entry.latLng.map(roundRoadCacheCoord) : entry.latLng;
        return encodeURIComponent(entry.pinId) + ':' + coords.join(',');
      }).join('>');
      const parts = [String(provider || ROAD_ROUTE_PROVIDER)];
      if (!legacy) parts.push(encodeURIComponent(getRouteProfile(group)));
      parts.push(group.routeMode === 'road' ? 'road' : 'straight', String(group.closed === true), waypointKey);
      return parts.join('|');
    }

    // A candidate for explicit confirmation. Never substitute a filtered or provisional line.
    function getResolvedRoutePath(routeId) {
      const group = getRouteGroupById(routeId);
      if (!group || isRoadShareView()) return null;
      const profile = getRouteProfile(group);
      const ids = getRoutePinIdsForDisplay(group);
      const filtered = getFilteredPinIdSet();
      if (ids.length < 2 || ids.length !== getRoutePinIdsForDisplay(group, filtered).length) return null;
      let coords = normalizeCachedRoadCoords(getRouteLatLngsForDisplay(group));
      if (!coords || coords.length !== ids.length + (group.closed ? 1 : 0)) return null;
      const path = { kind: 'plan', sourceId: routeId, profile: profile };
      if (group.updatedAt) path.sourceRevision = group.updatedAt;
      if (group.routeMode === 'road') {
        const status = getRouteRoadStatus(routeId);
        if (profile !== 'driving' || !status || status.status !== 'ok' || !status.verified
            || status.key !== buildRoadRouteCacheKey(group, filtered, ROAD_ROUTE_PROVIDER)) return null;
        coords = normalizeCachedRoadCoords(status.coords);
        if (!coords) return null;
        if (Number.isFinite(status.estimatedSeconds)) path.estimatedSeconds = status.estimatedSeconds;
      } else if (group.routeMode !== 'straight') return null;
      path.segments = [coords.map(function(pair) { return { lat: pair[0], lng: pair[1] }; })];
      return path;
    }

    function shouldFallbackRoadRoute(latLngs, group) {
      if (isRoadShareView()) return 'shared_cache_only';
      if (getRouteProfile(group) !== 'driving') return 'profile_unavailable';
      const waypoints = normalizeCachedRoadCoords(latLngs);
      if (!waypoints) return 'invalid_coordinates';
      if (waypoints.length > ROAD_WAYPOINT_LIMIT) return 'limit_exceeded';
      return '';
    }

    function buildOsrmRouteUrl(latLngs) {
      const coordinates = normalizeRoadLatLngs(latLngs).map(function(latLng) {
        return latLng[1].toFixed(6) + ',' + latLng[0].toFixed(6);
      }).join(';');
      return OSRM_ROUTE_BASE_URL + coordinates + '?overview=full&geometries=geojson&steps=false';
    }

    function getRouteRoadFallbackMessage(reason) {
      if (reason === 'cache_miss') return DtpI18n.t('view.route.cacheMiss');
      if (reason === 'profile_unavailable') {
        const messageId = 'view.route.profileUnavailable';
        const message = DtpI18n.t(messageId);
        if (message !== messageId) return message;
      }
      return DtpI18n.t('view.route.fallback');
    }

    function getRouteDistanceInfo(group, filteredPinIdSet, options) {
      const opts = options || {};
      const routeId = getRouteId(group);
      const isRoad = group && group.routeMode === 'road';
      const routeLatLngs = normalizeRoadLatLngs(opts.routeLatLngs || getRouteLatLngsForDisplay(group, filteredPinIdSet));
      const pinIds = Array.isArray(opts.pinIds) ? opts.pinIds : getRoutePinIdsForDisplay(group, filteredPinIdSet);
      const status = isRoad ? getRouteRoadStatus(routeId) : null;
      const statusMatchesCurrentRoute = !isRoad || !status || !status.key
        || status.key === buildRoadRouteCacheKey(group, filteredPinIdSet, ROAD_ROUTE_PROVIDER);
      const statusCoords = statusMatchesCurrentRoute && status && status.status === 'ok'
        ? normalizeRoadLatLngs(status.coords)
        : [];
      const optionCoords = normalizeRoadLatLngs(opts.roadCoords);
      const roadCoords = isRoad && optionCoords.length >= 2 ? optionCoords : statusCoords;
      const fallback = opts.fallback === true
        || !!(isRoad && statusMatchesCurrentRoute && status && status.status === 'fallback');
      const distanceLatLngs = isRoad && roadCoords.length >= 2 ? roadCoords : routeLatLngs;
      const distanceMeters = sumLatLngDistanceMeters(distanceLatLngs);
      const note = fallback ? getRouteRoadFallbackMessage(status && status.reason) : '';
      const methodLabel = isRoad ? DtpI18n.t('view.route.road') : DtpI18n.t('view.route.straight');
      const optionPointCount = Number(opts.pointCount);
      return {
        distanceMeters: distanceMeters,
        distanceLabel: formatRouteDistance(distanceMeters),
        methodLabel: methodLabel,
        methodDisplayLabel: fallback ? DtpI18n.t('view.route.failed') : methodLabel,
        fallback: fallback,
        note: note,
        reason: opts.reason || (status && status.reason),
        pointCount: Number.isFinite(optionPointCount) ? optionPointCount : pinIds.length,
        routeId: routeId
      };
    }

    function buildRouteInfoPopup(group, distanceInfo) {
      const info = distanceInfo || getRouteDistanceInfo(group);
      const body = document.createElement('div');
      body.className = 'route-info-popup-body';

      function append(parent, tag, value, className) {
        const node = document.createElement(tag);
        if (className) node.className = className;
        node.textContent = value;
        parent.appendChild(node);
        return node;
      }

      function row(label, value) {
        const container = append(body, 'div', '', 'route-info-row');
        append(container, 'strong', DtpI18n.t(label));
        append(container, 'span', value);
      }

      append(body, 'div', group.name || DtpI18n.t('view.route.unnamed'), 'route-info-title');
      row('view.route.distance', info.distanceLabel);
      row('view.route.points', DtpI18n.t('view.route.pointCount', { count: info.pointCount }));
      row('view.route.method', DtpI18n.t(group.routeMode === 'road' ? 'view.route.road' : 'view.route.straight'));
      if (info.fallback) {
        row('view.route.status', DtpI18n.t('view.route.showing'));
        append(body, 'div', getRouteRoadFallbackMessage(info.reason), 'route-info-note');
      }
      return body;
    }

    function formatRouteMetaText(visiblePinCount, pinCount, distanceInfo) {
      const info = distanceInfo || {};
      return DtpI18n.t('view.route.meta', {
        distance: info.distanceLabel || '0 m', method: info.methodDisplayLabel || info.methodLabel || DtpI18n.t('view.route.straight'),
        visible: visiblePinCount, total: pinCount
      });
    }

    function attachRouteInfoHitPolyline(layerGroup, latLngs, group, distanceInfo) {
      const points = normalizeRoadLatLngs(latLngs);
      if (!layerGroup || points.length < 2) return;
      const hitLine = L.polyline(points, {
        color: '#000000',
        weight: 28,
        opacity: 0,
        lineCap: 'round',
        lineJoin: 'round',
        interactive: true,
        bubblingMouseEvents: false,
        className: 'route-hit-polyline'
      }).addTo(layerGroup);
      const content = () => buildRouteInfoPopup(group, distanceInfo);
      hitLine.bindPopup(content, {
        className: 'route-info-popup',
        closeButton: true,
        autoPan: true,
        autoPanPadding: L.point(16, 16),
        keepInView: true,
        minWidth: 150,
        maxWidth: 220
      });
      function refreshPopup() {
        const popup = hitLine.getPopup();
        if (!popup || !popup.isOpen()) return;
        const body = popup.getElement().querySelector('.route-info-popup-body');
        if (body) body.replaceWith(content());
      }
      hitLine.on('popupopen', () => document.addEventListener('dtp:languagechange', refreshPopup));
      hitLine.on('popupclose', () => document.removeEventListener('dtp:languagechange', refreshPopup));
      hitLine.on('click', function(event) {
        if (event && event.originalEvent) L.DomEvent.stopPropagation(event.originalEvent);
      });
    }

    function getRouteRoadStatus(routeId) {
      const id = String(routeId || '').trim();
      return id ? state.routeRoadStatus[id] || null : null;
    }

    function setRouteRoadStatus(routeId, nextStatus) {
      const id = String(routeId || '').trim();
      if (!id) return false;
      const previous = state.routeRoadStatus[id] || null;
      if (!nextStatus) {
        if (!previous) return false;
        delete state.routeRoadStatus[id];
        return true;
      }
      state.routeRoadStatus[id] = Object.assign({}, nextStatus);
      return !previous
        || previous.status !== nextStatus.status
        || previous.key !== nextStatus.key
        || previous.reason !== nextStatus.reason;
    }

    function cancelRoadRouteRequest(routeId) {
      const id = String(routeId || '').trim();
      if (!id || !state.roadRequestAbort[id]) return;
      const request = state.roadRequestAbort[id];
      request.cancelled = true;
      if (request.timeoutId) clearTimeout(request.timeoutId);
      if (request.controller) request.controller.abort();
      delete state.roadRequestAbort[id];
    }

    function clearRoadRouteState(routeId) {
      cancelRoadRouteRequest(routeId);
      setRouteRoadStatus(routeId, null);
    }

    function getRouteLineDashArray(group, options) {
      const opts = options || {};
      if (opts.fallback) return '5 8';
      if (opts.loading) return '2 8';
      const lineStyle = normalizeRouteLineStyle(group && group.lineStyle);
      if (lineStyle === 'dashed') return '10 8';
      if (lineStyle === 'dotted') return '2 8';
      return undefined;
    }

    function drawStraightRouteLine(layerGroup, latLngs, group, options) {
      const opts = options || {};
      const dashArray = getRouteLineDashArray(group, opts);
      L.polyline(latLngs, {
        color: safeColor(group.color),
        weight: 3,
        opacity: opts.fallback ? 0.5 : 0.78,
        dashArray: dashArray,
        lineCap: 'round',
        lineJoin: 'round',
        interactive: false
      }).addTo(layerGroup);
      attachRouteInfoHitPolyline(layerGroup, latLngs, group, getRouteDistanceInfo(group, opts.filteredPinIdSet, {
        routeLatLngs: latLngs,
        fallback: opts.fallback,
        reason: opts.reason,
        pointCount: opts.pointCount != null ? opts.pointCount : getRoutePointCountFromLatLngs(latLngs)
      }));
    }

    function drawRoadRouteLine(layerGroup, latLngs, group, options) {
      const opts = options || {};
      const dashArray = getRouteLineDashArray(group, opts);
      L.polyline(latLngs, {
        color: safeColor(group.color),
        weight: 4,
        opacity: 0.86,
        dashArray: dashArray,
        lineCap: 'round',
        lineJoin: 'round',
        interactive: false
      }).addTo(layerGroup);
      attachRouteInfoHitPolyline(layerGroup, latLngs, group, getRouteDistanceInfo(group, opts.filteredPinIdSet, {
        roadCoords: latLngs,
        routeLatLngs: opts.routeLatLngs,
        pointCount: opts.pointCount
      }));
    }

    function setRoadFallback(routeId, key, reason, layerGroup, latLngs, group) {
      cancelRoadRouteRequest(routeId);
      layerGroup.clearLayers();
      drawStraightRouteLine(layerGroup, latLngs, group, {
        fallback: true,
        reason: reason,
        pointCount: getRoutePointCountFromLatLngs(latLngs)
      });
      const changed = setRouteRoadStatus(routeId, {
        status: 'fallback',
        key: key,
        reason: reason || 'network_error'
      });
      if (changed) {
        console.log('route:road:fallback', { groupId: routeId, reason: reason || 'network_error' });
        renderRoutePanel();
      }
    }

    function getRoadRouteErrorReason(error, request) {
      if (request && request.timedOut) return 'timeout';
      if (error && error.routeReason) return error.routeReason;
      if (error && error.name === 'AbortError') return 'aborted';
      return 'network_error';
    }

    async function fetchRoadRouteGeometry(latLngs, signal) {
      const response = await fetch(buildOsrmRouteUrl(latLngs), { signal: signal, credentials: 'omit', referrerPolicy: 'no-referrer' });
      if (!response.ok) {
        const error = new Error('http_error');
        error.routeReason = 'http_error';
        throw error;
      }
      const data = await response.json();
      if (!data || data.code !== 'Ok') {
        const error = new Error('api_error');
        error.routeReason = 'api_error';
        throw error;
      }
      const route = Array.isArray(data.routes) && data.routes[0];
      const geometry = route && route.geometry;
      const positions = geometry && geometry.type === 'LineString' && geometry.coordinates;
      const coords = Array.isArray(positions) && normalizeCachedRoadCoords(positions.map(function(pair) {
        return Array.isArray(pair) ? [pair[1], pair[0]] : null;
      }));
      if (!coords) throw Object.assign(new Error('empty_geometry'), { routeReason: 'empty_geometry' });
      const result = { coords: coords, verified: true };
      if (Number.isFinite(route.duration) && route.duration >= 0) result.estimatedSeconds = route.duration;
      return result;
    }

    function normalizeCachedRoadCoords(coords) {
      if (!Array.isArray(coords) || coords.length < 2) return null;
      const result = [];
      for (const pair of coords) {
        if (!Array.isArray(pair) || !Number.isFinite(pair[0]) || Math.abs(pair[0]) > 90
            || !Number.isFinite(pair[1]) || Math.abs(pair[1]) > 180) return null;
        result.push([pair[0], pair[1]]);
      }
      return result;
    }

    async function getCachedRoadRoute(key, routeId, legacy) {
      const memory = state.routeCache[routeId + '\0' + key];
      const result = memory || await withGAS('getRouteCache', { cacheKey: key, routeId });
      if (!result || (!memory && !result.ok)) return null;
      const coords = normalizeCachedRoadCoords(result.coords);
      if (!coords || (result.provider != null && result.provider !== ROAD_ROUTE_PROVIDER)
          || (result.cacheKey != null && result.cacheKey !== key)
          || (result.routeId != null && result.routeId !== routeId)) return null;
      return {
        coords: coords, estimatedSeconds: memory && memory.estimatedSeconds,
        verified: !legacy && result.provider === ROAD_ROUTE_PROVIDER
          && result.cacheKey === key && result.routeId === routeId
      };
    }

    async function putCachedRoadRoute(key, routeId, entry) {
      const normalizedCoords = entry.coords;
      try {
        const response = await withGAS('putRouteCache', withEditToken({
          cacheKey: key,
          routeId: routeId,
          coords: normalizedCoords,
          provider: entry.provider
        }));
        return response?.ok === true && (response.routeId == null || response.routeId === routeId)
          && (response.cacheKey == null || response.cacheKey === key)
          && (response.provider == null || response.provider === entry.provider);
      } catch (error) {
        console.warn('route:cache:put_failed');
        return false;
      }
    }

    function isRoadRouteStillCurrent(routeId, key) {
      const group = getRouteGroupById(routeId);
      if (isRoadShareView() || !group || getRouteId(group) !== routeId || group.routeMode !== 'road'
          || !getRouteDisplayVisible(group) || group.showLine === false) return false;
      const currentLatLngs = getRouteLatLngsForDisplay(group, getFilteredPinIdSet());
      return currentLatLngs.length >= 2
        && buildRoadRouteCacheKey(group, getFilteredPinIdSet(), ROAD_ROUTE_PROVIDER) === key;
    }

    async function requestRoadRoute(routeId, key, latLngs, group, layerGroup, pointCount, refresh) {
      cancelRoadRouteRequest(routeId);
      const reason = shouldFallbackRoadRoute(latLngs, group);
      if (reason) {
        setRoadFallback(routeId, key, reason, layerGroup, latLngs, group);
        return;
      }
      if (!isRoadRouteStillCurrent(routeId, key)) return;
      const expected = getRouteLatLngsForDisplay(getRouteGroupById(routeId), getFilteredPinIdSet());
      if (JSON.stringify(expected) !== JSON.stringify(latLngs)) return;
      const cacheOnly = state.initializing || !canEditRouteControls();
      const controller = new AbortController();
      const request = {
        controller: controller,
        key: key,
        timeoutId: null,
        cancelled: false,
        timedOut: false
      };
      function startTimeout() {
        request.timeoutId = setTimeout(function() {
          request.timedOut = true;
          controller.abort();
        }, ROAD_TIMEOUT_MS);
      }
      state.roadRequestAbort[routeId] = request;
      setRouteRoadStatus(routeId, { status: 'loading', key: key, reason: '' });

      let redrawPanel = false;
      try {
        const legacyKey = buildRoadRouteCacheKey(group, getFilteredPinIdSet(), ROAD_ROUTE_PROVIDER, true);
        function current() {
          if (request.cancelled || state.roadRequestAbort[routeId] !== request
              || !isRoadRouteStillCurrent(routeId, key)) return false;
          if (request.timedOut) throw new Error('timeout');
          return true;
        }
        function canSend() {
          const target = getRouteGroupById(routeId);
          return !cacheOnly && canEditRouteControls() && getRouteProfile(target) === 'driving'
            && getRoutePinIdsForDisplay(target).length === expected.length - (target.closed ? 1 : 0);
        }
        if (!refresh) startTimeout();
        let cached = !refresh && await getCachedRoadRoute(key, routeId);
        if (!current()) return;
        if (!refresh && !cached && group.profile == null) {
          cached = await getCachedRoadRoute(legacyKey, routeId, true);
          if (!current()) return;
        }
        if (!cached) {
          // Never charge the user's decision time against either network request.
          clearTimeout(request.timeoutId);
          request.timeoutId = null;
          const approved = canSend() && await requestAppConfirmation({
            title: group.name || DtpI18n.t('view.route.unnamed'),
            get message() {
              return DtpI18n.t('edit.locationCount', { count: expected.length })
                + '\n' + DtpI18n.t('view.route.sendLocations');
            },
            get confirmLabel() { return DtpI18n.t('view.route.sendAndSearch'); }
          });
          if (!current()) return;
          if (approved !== true || !canSend()) {
            setRoadFallback(routeId, key, 'cache_miss', layerGroup, latLngs, group);
            return;
          }
          startTimeout();
        }
        const result = cached || await fetchRoadRouteGeometry(expected, controller.signal);
        if (!current()) return;
        const entry = Object.assign({ cacheKey: key, routeId, provider: ROAD_ROUTE_PROVIDER }, result);
        if (!cached) {
          clearTimeout(request.timeoutId);
          result.verified = canEditRouteControls() && await putCachedRoadRoute(key, routeId, entry);
          if (!current()) return;
        }
        const currentGroup = getRouteGroupById(routeId);
        layerGroup.clearLayers();
        drawRoadRouteLine(layerGroup, result.coords, currentGroup, {
          routeLatLngs: latLngs,
          pointCount: pointCount
        });
        setRouteRoadStatus(routeId, Object.assign({ status: 'ok', key: key, reason: '' }, result));
        if (result.verified) state.routeCache[routeId + '\0' + key] = entry;
        else delete state.routeCache[routeId + '\0' + key];
        redrawPanel = true;
      } catch (error) {
        if (request.cancelled || state.roadRequestAbort[routeId] !== request) return;
        const reason = getRoadRouteErrorReason(error, request);
        if (!isRoadRouteStillCurrent(routeId, key)) return;
        setRoadFallback(routeId, key, reason, layerGroup, latLngs, group);
      } finally {
        if (request.timeoutId) clearTimeout(request.timeoutId);
        if (state.roadRequestAbort[routeId] === request) {
          delete state.roadRequestAbort[routeId];
          // The panel uses the pending request to disable Recalculate.
          if (redrawPanel) renderRoutePanel();
        }
      }
    }

    function renderRoadRouteLayer(group, routeId, layerGroup, latLngs, filteredPinIdSet) {
      const waypoints = normalizeRoadLatLngs(latLngs);
      const pointCount = getRoutePointCountFromLatLngs(waypoints);
      const key = buildRoadRouteCacheKey(group, filteredPinIdSet, ROAD_ROUTE_PROVIDER);
      const fallbackReason = shouldFallbackRoadRoute(waypoints, group);
      if (fallbackReason) {
        setRoadFallback(routeId, key, fallbackReason, layerGroup, waypoints, group);
        return;
      }
      if (!window.AbortController || typeof fetch !== 'function') {
        setRoadFallback(routeId, key, 'unsupported', layerGroup, waypoints, group);
        return;
      }

      const status = getRouteRoadStatus(routeId);
      if (status && status.key === key && status.status === 'ok' && Array.isArray(status.coords)) {
        drawRoadRouteLine(layerGroup, status.coords, group, {
          filteredPinIdSet: filteredPinIdSet,
          routeLatLngs: waypoints,
          pointCount: pointCount
        });
        return;
      }
      if (status && status.key === key && status.status === 'fallback') {
        drawStraightRouteLine(layerGroup, waypoints, group, {
          filteredPinIdSet: filteredPinIdSet,
          fallback: true,
          pointCount: pointCount
        });
        return;
      }
      if (state.roadRequestAbort[routeId] && state.roadRequestAbort[routeId].key === key) {
        drawStraightRouteLine(layerGroup, waypoints, group, {
          filteredPinIdSet: filteredPinIdSet,
          loading: true,
          pointCount: pointCount
        });
        return;
      }

      drawStraightRouteLine(layerGroup, waypoints, group, {
        filteredPinIdSet: filteredPinIdSet,
        loading: true,
        pointCount: pointCount
      });
      requestRoadRoute(routeId, key, waypoints, group, layerGroup, pointCount, status && status.status === 'refresh');
    }

    function retryRoadRoute(routeId) {
      const group = getRouteGroupById(routeId);
      if (!group || group.routeMode !== 'road') return;
      if (!canEditRouteControls() || isRoadShareView()) return;
      clearRoadRouteState(routeId);
      setRouteRoadStatus(routeId, { status: 'refresh' });
      renderRouteGroupLayers();
      renderRoutePanel();
    }

    function getRouteLayerGroup(routeId) {
      const id = String(routeId || '').trim();
      if (!id) return null;
      if (!state.routeLayers[id]) {
        state.routeLayers[id] = L.featureGroup();
      }
      if (!map.hasLayer(state.routeLayers[id])) {
        state.routeLayers[id].addTo(map);
      }
      return state.routeLayers[id];
    }

    function removeStaleRouteLayers(activeRouteIds) {
      Object.keys(state.routeLayers).forEach(function(routeId) {
        if (activeRouteIds.has(routeId)) return;
        clearRoadRouteState(routeId);
        state.routeLayers[routeId].remove();
        delete state.routeLayers[routeId];
      });
    }

    function renderRouteGroupLayers(entries) {
      const activeRouteIds = new Set();
      const groups = getRouteGroupsForLayerRender(entries);
      const filteredPinIdSet = getFilteredPinIdSet();
      groups.forEach(function(group) {
        const routeId = getRouteId(group);
        if (!routeId) return;
        activeRouteIds.add(routeId);
        const layerGroup = getRouteLayerGroup(routeId);
        if (!layerGroup) return;
        layerGroup.clearLayers();
        if (!getRouteDisplayVisible(group) || group.showLine === false) {
          clearRoadRouteState(routeId);
          return;
        }

        const latLngs = getRouteLatLngsForDisplay(group, filteredPinIdSet);
        if (latLngs.length < 2) {
          clearRoadRouteState(routeId);
          return;
        }
        if (group.routeMode === 'road') {
          renderRoadRouteLayer(group, routeId, layerGroup, latLngs, filteredPinIdSet);
          return;
        }
        clearRoadRouteState(routeId);
        drawStraightRouteLine(layerGroup, latLngs, group, {
          filteredPinIdSet: filteredPinIdSet,
          pointCount: getRoutePointCountFromLatLngs(latLngs)
        });
      });
      removeStaleRouteLayers(activeRouteIds);
    }

    function getRouteNumberDisplayForPin(pinId, render) {
      const id = String(pinId || '').trim();
      if (!id) return null;
      // Share only within this render so the next pass sees new settings and order.
      if (render && render.routeNumbers) return render.routeNumbers.get(id) || null;
      const numbers = new Map();
      for (const group of getRouteGroupsForLayerRender()) {
        if (!group || !getRouteDisplayVisible(group) || group.showNumbers === false) continue;
        const color = safeColor(group.color);
        getRoutePinIdsForDisplay(group).forEach(function(routePinId, index) {
          if (!numbers.has(routePinId)) numbers.set(routePinId, { number: index + 1, color: color });
        });
      }
      if (render) render.routeNumbers = numbers;
      return numbers.get(id) || null;
    }

    function getRoutePinIdsForState(group) {
      return normalizeRoutePinIds(group && group.pinIds);
    }
// @dtp ordering
    function getRouteGroupIdsForState(groups) {
      return (Array.isArray(groups) ? groups : state.routeGroups).map(function(group) {
        return getRouteId(group);
      }).filter(Boolean);
    }

    function sameRouteGroupOrder(a, b) {
      const left = Array.isArray(a) ? a.map(function(id) { return String(id || '').trim(); }).filter(Boolean) : [];
      const right = Array.isArray(b) ? b.map(function(id) { return String(id || '').trim(); }).filter(Boolean) : [];
      if (left.length !== right.length) return false;
      for (let index = 0; index < left.length; index += 1) {
        if (left[index] !== right[index]) return false;
      }
      return true;
    }

    function setRouteGroupsOrder(orderedIds) {
      const currentIds = getRouteGroupIdsForState();
      const normalizedIds = (Array.isArray(orderedIds) ? orderedIds : []).map(function(routeId) {
        return String(routeId || '').trim();
      }).filter(Boolean);
      if (normalizedIds.length !== currentIds.length) return false;
      const currentSet = new Set(currentIds);
      const nextSet = new Set(normalizedIds);
      if (nextSet.size !== currentSet.size) return false;
      for (let index = 0; index < currentIds.length; index += 1) {
        if (!nextSet.has(currentIds[index])) return false;
      }

      const byId = {};
      state.routeGroups.forEach(function(group) {
        const routeId = getRouteId(group);
        if (routeId) byId[routeId] = group;
      });
      state.routeGroups = normalizedIds.map(function(routeId) {
        return byId[routeId];
      }).filter(Boolean);
      return state.routeGroups.length === currentIds.length;
    }

    function rollbackRouteGroupsOrder(previousGroups) {
      if (!Array.isArray(previousGroups)) return;
      state.routeGroups = previousGroups.slice();
    }

    function getRouteVisiblePinCount(group, filteredPinIdSet) {
      return getRoutePinIdsForState(group).filter(function(pinId) {
        return filteredPinIdSet && filteredPinIdSet.has(pinId);
      }).length;
    }

    function isRouteBusy(routeId) {
      return state.routeOrderSaving === true
        || state.routeSaving[routeId] === true
        || !!state.routePendingSave[routeId]
        || isRouteMapAddSessionLocked(routeId);
    }

    function isPinInRoute(group, pinId) {
      const id = String(pinId || '').trim();
      if (!id) return false;
      return getRoutePinIdsForState(group).indexOf(id) !== -1;
    }

    function getAvailableRouteGroupsForPin(pinId) {
      if (!canManageMap()) return [];
      const id = String(pinId || '').trim();
      if (!id) return [];
      return (Array.isArray(state.routeGroups) ? state.routeGroups : []).filter(function(group) {
        const routeId = getRouteId(group);
        return routeId && !isPinInRoute(group, id) && !isRouteBusy(routeId);
      });
    }

    function renderPinRouteAddControl(pin) {
      const container = document.getElementById('pin-detail-route-add');
      const select = document.getElementById('pin-detail-route-select');
      const addButton = document.getElementById('pin-detail-route-add-btn');
      const note = document.getElementById('pin-detail-route-note');
      if (!container || !select || !addButton || !note) return;

      select.innerHTML = '';
      if (!canManageMap() || !pin || !pin.id) {
        container.style.display = 'none';
        select.disabled = true;
        addButton.disabled = true;
        note.textContent = '';
        return;
      }

      const routeGroups = Array.isArray(state.routeGroups) ? state.routeGroups : [];
      const unassignedGroups = routeGroups.filter(function(group) {
        return getRouteId(group) && !isPinInRoute(group, pin.id);
      });
      const availableGroups = getAvailableRouteGroupsForPin(pin.id);
      container.style.display = '';
      availableGroups.forEach(function(group) {
        const option = document.createElement('option');
        option.value = getRouteId(group);
        option.textContent = group.name || DtpI18n.t('view.route.unnamed');
        select.appendChild(option);
      });

      select.disabled = availableGroups.length === 0;
      addButton.disabled = availableGroups.length === 0;
      if (!routeGroups.length) {
        note.textContent = DtpI18n.t('import.route.none');
      } else if (!unassignedGroups.length) {
        note.textContent = DtpI18n.t('import.route.all');
      } else if (availableGroups.length === 0) {
        note.textContent = DtpI18n.t('import.route.busy');
      } else {
        note.textContent = '';
      }
    }

    function refreshOpenPinDetailRouteUi() {
      const pin = getPinById(state.shownPinId);
      if (pin) renderPinRouteAddControl(pin);
    }

    function setRouteGroupPinIds(routeId, pinIds) {
      const index = getRouteGroupIndex(routeId);
      if (index === -1) return false;
      const next = Object.assign({}, state.routeGroups[index], {
        pinIds: normalizeRoutePinIds(pinIds)
      });
      Object.assign(next, normalizeRouteEndpointSelection(next));
      state.routeGroups[index] = cloneRouteGroupForState(next);
      return true;
    }

    function sameRoutePinOrder(a, b) {
      const left = normalizeRoutePinIds(a);
      const right = normalizeRoutePinIds(b);
      if (left.length !== right.length) return false;
      for (let index = 0; index < left.length; index += 1) {
        if (left[index] !== right[index]) return false;
      }
      return true;
    }

    function pushRoutePinUndo(routeId, pinIds) {
      const id = String(routeId || '').trim();
      if (!id) return;
      state.routeUndoStack.push({
        type: 'route-pins',
        routeId: id,
        pinIds: normalizeRoutePinIds(pinIds)
      });
      while (state.routeUndoStack.length > ROUTE_UNDO_STACK_LIMIT) {
        state.routeUndoStack.shift();
      }
    }

    function findRoutePinUndoIndex(routeId) {
      const id = String(routeId || '').trim();
      if (!id) return -1;
      for (let index = state.routeUndoStack.length - 1; index >= 0; index -= 1) {
        const entry = state.routeUndoStack[index];
        if (entry && entry.type === 'route-pins' && entry.routeId === id) return index;
      }
      return -1;
    }

    function canUndoRoutePinChange(routeId) {
      return findRoutePinUndoIndex(routeId) !== -1;
    }

    function canQueueRoutePinChange(routeId) {
      if (!canEditRouteControls() || state.routeOrderSaving || isRouteMapAddSessionLocked(routeId)) return false;
      const pending = state.routePendingSave[routeId];
      return !pending || pending.kind === 'pins';
    }

    function getChronologicalRoutePinIds(group) {
      const pinIds = getRoutePinIdsForState(group);
      const knownPins = [];
      const missingPinIds = [];
      pinIds.forEach(function(pinId) {
        const pin = getPinById(pinId);
        if (pin) {
          knownPins.push(pin);
        } else {
          missingPinIds.push(pinId);
        }
      });
      return knownPins.sort(comparePinsForDisplayOrder).map(function(pin) {
        return String(pin.id || '').trim();
      }).filter(Boolean).concat(missingPinIds);
    }

    function queueRoutePinsSave(routeId, pinIds, rollbackSnapshot) {
      const id = String(routeId || '').trim();
      if (!id) return;
      setRoutePendingSave(id, 'pins', {
        routeId: id,
        pinIds: normalizeRoutePinIds(pinIds)
      }, rollbackSnapshot, !state.routeSaving[id]);
      renderRoutePanel();
      refreshOpenPinDetailRouteUi();
    }

    async function saveRoutePinsQueued(routeId, payload, rollbackSnapshot) {
      state.routeSaving[routeId] = true;
      renderRoutePanel();
      refreshOpenPinDetailRouteUi();
      try {
        const pinIds = normalizeRoutePinIds(payload && payload.pinIds);
        const result = await withGAS('setRoutePins', withEditToken({ routeId: routeId, pinIds: pinIds }));
        if (!result || result.ok !== true) throw new Error('setRoutePins failed');
        if (!state.routePendingSave[routeId] && Array.isArray(result.pinIds)) {
          setRouteGroupPinIds(routeId, result.pinIds);
          renderSidePanel(renderPins());
          refreshOpenPinDetailRouteUi();
        }
      } catch (error) {
        if (state.routePendingSave[routeId] && state.routePendingSave[routeId].timer) {
          clearTimeout(state.routePendingSave[routeId].timer);
        }
        delete state.routePendingSave[routeId];
        rollbackRouteGroup(routeId, rollbackSnapshot);
        renderSidePanel(renderPins());
        refreshOpenPinDetailRouteUi();
        showAppNotification({
          returnFocus: () => routeReturnAction('route', routeId),
          get title() { return DtpI18n.t('import.route.members'); },
          get message() { return DtpI18n.t('import.route.memberFailure'); }
        });
      } finally {
        delete state.routeSaving[routeId];
        const nextPending = state.routePendingSave[routeId];
        renderRoutePanel();
        refreshOpenPinDetailRouteUi();
        if (nextPending) {
          flushPendingRouteSave(routeId);
        }
      }
    }

    function updateRoutePinsOptimistic(routeId, nextPinIds, options) {
      if (!canQueueRoutePinChange(routeId)) return;
      const index = getRouteGroupIndex(routeId);
      if (index === -1) return;
      const opts = options || {};
      const snapshot = cloneRouteGroupForState(state.routeGroups[index]);
      const pinIds = normalizeRoutePinIds(nextPinIds);
      const currentPinIds = getRoutePinIdsForState(state.routeGroups[index]);
      if (sameRoutePinOrder(pinIds, currentPinIds)) return;
      if (!opts.skipUndo) pushRoutePinUndo(routeId, currentPinIds);

      setRouteGroupPinIds(routeId, pinIds);
      renderSidePanel(renderPins());
      refreshOpenPinDetailRouteUi();
      queueRoutePinsSave(routeId, pinIds, snapshot);
    }

    function resetRoutePinsToChronological(routeId) {
      if (!canEditRouteControls()) return;
      const group = getRouteGroupById(routeId);
      if (!group) return;
      updateRoutePinsOptimistic(getRouteId(group), getChronologicalRoutePinIds(group));
    }

    function undoRoutePinChange(routeId) {
      if (!canEditRouteControls()) return;
      const undoIndex = findRoutePinUndoIndex(routeId);
      if (undoIndex === -1) return;
      const entry = state.routeUndoStack.splice(undoIndex, 1)[0];
      updateRoutePinsOptimistic(entry.routeId, entry.pinIds, { skipUndo: true });
    }

    async function saveRoutesOrder(orderedIds, previousGroups) {
      state.routeOrderSaving = true;
      renderRoutePanel();
      refreshOpenPinDetailRouteUi();
      try {
        const result = await withGAS('updateRoutesOrder', withEditToken({ orderedIds: orderedIds }));
        if (!result || result.ok !== true) throw new Error('updateRoutesOrder failed');
        const groups = result && Array.isArray(result.routeGroups) ? result.routeGroups : null;
        if (groups) {
          state.routeGroups = groups.map(cloneRouteGroup).filter(function(group) {
            return group.id;
          });
          renderSidePanel(renderPins());
          refreshOpenPinDetailRouteUi();
        }
      } catch (error) {
        rollbackRouteGroupsOrder(previousGroups);
        renderSidePanel(renderPins());
        refreshOpenPinDetailRouteUi();
        showAppNotification({
          returnFocus: () => routeReturnAction('route', orderedIds[0]),
          get title() { return DtpI18n.t('import.route.order'); },
          get message() { return DtpI18n.t('import.route.orderFailure'); }
        });
      } finally {
        state.routeOrderSaving = false;
        renderRoutePanel();
        refreshOpenPinDetailRouteUi();
      }
    }

    function updateRoutesOrderOptimistic(orderedIds) {
      if (!canManageMap() || state.routeOrderSaving) return;
      const currentIds = getRouteGroupIdsForState();
      const normalizedIds = (Array.isArray(orderedIds) ? orderedIds : []).map(function(routeId) {
        return String(routeId || '').trim();
      }).filter(Boolean);
      if (sameRouteGroupOrder(normalizedIds, currentIds)) return;
      const previousGroups = state.routeGroups.slice();
      if (!setRouteGroupsOrder(normalizedIds)) {
        renderRoutePanel();
        return;
      }
      renderSidePanel(renderPins());
      refreshOpenPinDetailRouteUi();
      saveRoutesOrder(normalizedIds, previousGroups);
    }
// @dtp item
    function listRouteBadgeHtml(pinId, render) {
      const routeNumberDisplay = getRouteNumberDisplayForPin(pinId, render);
      return routeNumberDisplay
        ? createRouteNumberBadge(routeNumberDisplay.number, 'list-route-number-badge', routeNumberDisplay.color)
        : '<span class="list-route-number-spacer" aria-hidden="true"></span>';
    }

    // Keep pin rows and their controls intact when only routes change.
    function renderRouteChange() {
      const render = renderPins();
      document.querySelectorAll('.pin-list-row .list-item[data-pin-id]').forEach(function(button) {
        const badge = button.querySelector('.list-route-number-badge, .list-route-number-spacer');
        const html = listRouteBadgeHtml(button.dataset.pinId, render);
        if (badge && badge.outerHTML !== html) badge.outerHTML = html;
      });
    }

    let pinRowTitleSequence = 0;
    function buildListItem(pin, options, render) {
      const row = document.createElement('div');
      const isSelected = state.selectedPinIds.has(pin.id);
      row.className = 'pin-list-row' + (isSelected ? ' is-selected' : '');
      row.dataset.pinId = pin.id;
      row.dataset.pinBucket = PinOrderCore.bucketForPin(pin);
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'list-item';
      button.dataset.pinId = pin.id;
      const tagsHtml = renderTagChips(pin.tags);
      const routeBadgeHtml = listRouteBadgeHtml(pin.id, render);
      const browseChevron = !canEdit(pin)
        ? '<span class="view-card-chevron" aria-hidden="true"><svg class="action-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m9 18 6-6-6-6"></path></svg></span>'
        : '';
      button.innerHTML = `
        ${routeBadgeHtml}
        ${renderListThumb(pin)}
        <div class="list-meta"><div class="list-title"></div><div class="list-subtitle">${escHtml(getPinDisplayTime(pin))}</div>${tagsHtml}</div>
        ${browseChevron}
      `;
      const rowTitle = button.querySelector('.list-title');
      rowTitle.textContent = pin.title || DtpI18n.t('view.route.untitled');
      button.addEventListener('click', function(e) {
        if (Date.now() < state.suppressClickUntil) {
          e.preventDefault();
          e.stopPropagation();
          return;
        }
        setActivePinId(pin.id);
        if (canEdit(pin)) {
          // Toggle selection on a checkbox click or a click without Shift.
          if (state.selectedPinIds.has(pin.id)) {
            state.selectedPinIds.delete(pin.id);
          } else {
            state.selectedPinIds.add(pin.id);
          }
          updateBulkBar();
          syncListItemSelection(button, pin.id);
          if (!options.enableEditorDoubleClick) renderSidePanel();
          return;
        }
        options.onClick(e);
      });
      button.addEventListener('contextmenu', event => {
        if (!canEdit(pin) || !options.onMenu) return;
        event.preventDefault();
        options.onMenu();
      });
      const enableLinkedMarkerHighlight = !!options.enableLinkedMarkerHighlight;
      const clearLinkedHighlightOnTouch = () => clearLinkedMarkerHighlight();
      if (enableLinkedMarkerHighlight) {
        button.addEventListener('mouseenter', () => highlightLinkedMarker(pin.id));
        button.addEventListener('mouseleave', clearLinkedMarkerHighlight);
        button.addEventListener('focus', () => highlightLinkedMarker(pin.id));
        button.addEventListener('blur', clearLinkedMarkerHighlight);
        button.addEventListener('touchend', clearLinkedHighlightOnTouch);
        button.addEventListener('touchcancel', clearLinkedHighlightOnTouch);
      }
      function enableRow() {
        button.disabled = false;
        if (canEdit(pin)) {
          const dragHandle = document.createElement('button');
          dragHandle.type = 'button';
          dragHandle.className = 'pin-drag-handle';
          dragHandle.innerHTML = '<svg class="action-icon action-icon-sort" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="M8 6h.01M16 6h.01M8 12h.01M16 12h.01M8 18h.01M16 18h.01"></path></svg>';
          dragHandle.setAttribute('aria-label', DtpI18n.t('import.route.reorder'));
          rowTitle.id = 'pin-row-title-' + ++pinRowTitleSequence;
          dragHandle.setAttribute('aria-describedby', rowTitle.id);
          dragHandle.title = DtpI18n.t('import.route.reorder');
          dragHandle.addEventListener('click', function(event) {
            event.preventDefault();
            event.stopPropagation();
          });
          if (button.parentNode) row.prepend(dragHandle);
          else row.appendChild(dragHandle);
          button.removeAttribute('aria-label');
          button.querySelector('.view-card-chevron')?.remove();
          button.setAttribute('aria-pressed', String(isSelected));
          button.insertAdjacentHTML('afterbegin', `<div class="pin-check" aria-hidden="true">${isSelected ? '✓' : ''}</div>`);
        } else {
          button.setAttribute('aria-label', DtpI18n.t('view.route.detail', { title: pin.title || DtpI18n.t('view.route.title') }));
        }
        if (canEdit(pin) && options.enableEditorDoubleClick) {
          button.addEventListener('dblclick', function(event) {
            if (!canEdit(pin)) return;
            event.preventDefault();
            event.stopPropagation();
            openPinEditor(pin);
          });
        }
        attachLongPress(button, () => {
          if (enableLinkedMarkerHighlight) {
            highlightLinkedMarker(pin.id);
          }
          if (!canEdit(pin) || !options.onMenu) return;
          options.onMenu();
        }, { suppressClick: canEdit(pin) || !enableLinkedMarkerHighlight });
        if (!button.parentNode) row.appendChild(button);
        if (canEdit(pin) && options.onMenu) {
          const menuButton = document.createElement('button');
          menuButton.type = 'button';
          menuButton.className = 'pin-row-menu-btn icon-btn';
          menuButton.setAttribute('aria-label', DtpI18n.t('import.route.menu'));
          menuButton.setAttribute('aria-describedby', rowTitle.id);
          menuButton.title = DtpI18n.t('import.route.menu');
          menuButton.setAttribute('aria-haspopup', 'menu');
          menuButton.setAttribute('aria-controls', 'pin-menu-overlay');
          menuButton.draggable = false;
          menuButton.appendChild(createActionIconElement(document, 'more-vertical'));
          menuButton.addEventListener('pointerdown', function(event) {
            event.stopPropagation();
          });
          menuButton.addEventListener('click', function(event) {
            event.preventDefault();
            event.stopPropagation();
            options.onMenu();
          });
          row.appendChild(menuButton);
        }
      }
      if (state.initializing) {
        button.disabled = true;
        button.setAttribute('aria-label', DtpI18n.t('view.route.detail', { title: pin.title || DtpI18n.t('view.route.title') }));
        row.appendChild(button);
        startupPinRows.enable.push(enableRow);
      } else {
        enableRow();
      }
      return row;
    }
// @dtp markers
    function renderPins() {
      clearLinkedCardHighlight();
      clearLinkedMarkerHighlight();
      mapExperience.clearPins();
      state.markers = {};
      const entries = getVisiblePinEntries();
      const render = { entries: entries };
      renderRouteGroupLayers(entries);
      const markers = [];
      entries.forEach(function(entry) {
        const pin = entry.pin;
        if (pin.lat == null || pin.lng == null) return;
        const routeNumberDisplay = getRouteNumberDisplayForPin(pin.id, render);
        const marker = L.marker([pin.lat, pin.lng], {
          icon: createPinIconForDisplay(pin, routeNumberDisplay),
          title: pin.title || DtpI18n.t('view.route.untitled'),
          alt: DtpI18n.t('view.route.marker', { title: pin.title || DtpI18n.t('view.route.untitled') }),
          draggable: canEdit(pin) && !state.duplicatePlacement && !state.routeMapAdd
        });
        bindMarkerInteractions(marker, pin);
        markers.push(marker);
        state.markers[pin.id] = marker;
      });
      mapExperience.pins.addLayers(markers);
      return render;
    }
// @dtp panel
    let startupPinRows = null;

    function renderSidePanel(render) {
      render = render || {};
      startupPinRows = state.initializing ? { narrowView: state.narrowView, enable: [] } : null;
      clearLinkedCardHighlight();
      clearLinkedMarkerHighlight();
      const unplacedContainer = document.getElementById('side-unplaced');
      const placedContainer = document.getElementById('side-placed');
      destroyPinOrderSortables();
      const entries = render.entries || getVisiblePinEntries();
      let unplaced = entries.filter(entry => entry.pin.lat == null || entry.pin.lng == null);
      let placed = entries.filter(entry => entry.pin.lat != null && entry.pin.lng != null);
      const filters = getActivePinFilterState();
      const pinOrders = reconcilePinOrders(getBasePins());

      if (!state.shareMode && state.listSort === 'manual') {
        const unplacedEntries = new Map(unplaced.map(function(entry) { return [String(entry.pin.id), entry]; }));
        const placedEntries = new Map(placed.map(function(entry) { return [String(entry.pin.id), entry]; }));
        unplaced = PinOrderCore.orderBucket(unplaced.map(function(entry) { return entry.pin; }), 'unplaced', pinOrders)
          .map(function(pin) { return unplacedEntries.get(String(pin.id)); }).filter(Boolean);
        placed = PinOrderCore.orderBucket(placed.map(function(entry) { return entry.pin; }), 'placed', pinOrders)
          .map(function(pin) { return placedEntries.get(String(pin.id)); }).filter(Boolean);
      }

      const isFiltered = filters.query
        || filters.status !== 'all'
        || filters.tags.length > 0
        || filters.colors.length > 0
        || filters.icons.length > 0;

      renderRoutePanel();

      document.getElementById('pin-count').textContent = String(entries.length);
      document.getElementById('side-unplaced-count').textContent = String(unplaced.length);
      document.getElementById('side-placed-count').textContent = String(placed.length);
      renderPinReorderState(filters);

      unplacedContainer.innerHTML = '';
      if (!unplaced.length) {
        const note = document.createElement('div');
        note.className = 'empty-note';
        note.textContent = isFiltered ? DtpI18n.t('view.route.filtered') : DtpI18n.t('view.route.unplaced');
        unplacedContainer.appendChild(note);
      } else {
        unplaced.forEach(entry => {
          const pin = entry.pin;
          unplacedContainer.appendChild(buildListItem(pin, { onClick: () => openPinDetail(pin), onMenu: () => openPinMenu(pin), enableLinkedMarkerHighlight: false, enableEditorDoubleClick: true }, render));
        });
      }

      placedContainer.innerHTML = '';
      if (!placed.length) {
        const note = document.createElement('div');
        note.className = 'empty-note';
        note.textContent = isFiltered ? DtpI18n.t('view.route.filtered') : DtpI18n.t('view.route.placed');
        placedContainer.appendChild(note);
      } else {
        placed.forEach(entry => {
          const pin = entry.pin;
          placedContainer.appendChild(buildListItem(pin, { onClick: () => focusPin(pin), onMenu: () => openPinMenu(pin), enableLinkedMarkerHighlight: true, enableEditorDoubleClick: true }, render));
        });
      }
      attachPinOrderSortable(placedContainer, 'placed');
      attachPinOrderSortable(unplacedContainer, 'unplaced');
      const mobilePinList = document.getElementById('mobile-pin-list');
      mobilePinList.innerHTML = '';
      if (state.narrowView) {
        if (!entries.length) {
          const note = document.createElement('div');
          note.className = 'empty-note';
          note.textContent = isFiltered ? DtpI18n.t('view.route.filtered') : DtpI18n.t('view.route.empty');
          mobilePinList.appendChild(note);
        } else {
          entries.forEach(function(entry) {
            const pin = entry.pin;
            mobilePinList.appendChild(buildListItem(pin, {
              onClick: function() { focusPin(pin); },
              onMenu: canEdit(pin) ? () => openPinMenu(pin) : null,
              enableLinkedMarkerHighlight: pin.lat != null && pin.lng != null,
              enableEditorDoubleClick: false
            }, render));
          });
        }
      }
      renderPinDockTabs();
      renderMobileSheetState();
    }
