const RoutePlayback = (() => {
  // These are presentation intervals, never journey statistics.
  const STOP_MS = 2500;
  const SEGMENT_END_MS = 1200;
  const MAX_INTERVAL_MS = 10 * 60 * 1000;

  function recordedTime(time) {
    if (typeof time !== 'string' || !time.endsWith('Z')) return NaN;
    try {
      return Date.parse(TrackGeometryCore.normalizeTime(time));
    } catch {
      return NaN;
    }
  }

  // Pass only stops belonging to this path in the same read of the journey.
  function buildTimeline(path, stops = []) {
    if (!['recorded', 'plan', 'imported'].includes(path?.kind) || !Array.isArray(path.segments)) return null;
    const segments = [];
    const vertices = [];
    let timed = path.kind === 'recorded';
    let previousTime;
    let distanceMeters = 0;
    let recordedMs = 0;
    let compressedMs = 0;
    for (const [segmentIndex, segment] of path.segments.entries()) {
      if (!Array.isArray(segment)) return null;
      const points = [];
      segments.push(points);
      let offset = 0;
      let stationaryMs = 0;
      for (const [pointIndex, point] of segment.entries()) {
        if (!Number.isFinite(point?.lat) || Math.abs(point.lat) > 90
            || !Number.isFinite(point.lng) || Math.abs(point.lng) > 180) return null;
        // Keep the Leaflet line and marker in the nearest world copy.
        if (pointIndex) {
          const deltaLng = point.lng - segment[pointIndex - 1].lng;
          if (deltaLng > 180) offset -= 360;
          if (deltaLng < -180) offset += 360;
        }
        const position = { lat: point.lat, lng: point.lng + offset };
        const meters = pointIndex ? TrackGeometryCore.haversineMeters(points[pointIndex - 1], position) : 0;
        distanceMeters += meters;
        points.push(position);
        const time = timed ? recordedTime(point.time) : NaN;
        if (!Number.isFinite(time) || time <= previousTime) timed = false;
        const delta = timed && pointIndex ? time - previousTime : 0;
        previousTime = time;
        recordedMs += delta;
        // A rest has one budget even if the logger keeps sampling it.
        if (meters > 0) stationaryMs = 0;
        const weight = Math.min(delta, MAX_INTERVAL_MS - stationaryMs);
        if (meters === 0) stationaryMs += weight;
        compressedMs += weight;
        vertices.push({ segmentIndex, pointIndex, position, meters, weight });
      }
    }
    if (!vertices.length) return null;
    timed = timed && recordedMs > 0;
    const total = timed ? compressedMs : distanceMeters;
    const motionMs = total ? Math.min(120000, Math.max(4000, timed ? total / 60 : total * 6)) : 0;

    const visits = new Map();
    for (const stop of stops) {
      if (!['manual', 'position', 'time'].includes(stop?.match)
          || typeof stop.pinId !== 'string' || !stop.pinId.trim()
          || !Number.isSafeInteger(stop.occurrence) || stop.occurrence < 1
          || !Number.isInteger(stop.segmentIndex) || !Number.isInteger(stop.pointIndex)
          || ['sourceType', 'sourceId', 'sourceRevision'].some(key => key in stop && stop[key] !== path[key])) continue;
      const position = segments[stop.segmentIndex]?.[stop.pointIndex];
      if (!position) continue;
      if (!visits.has(position)) visits.set(position, []);
      visits.get(position).push(stop);
    }

    const cues = [];
    let durationMs = 0;
    for (const vertex of vertices) {
      const { position, segmentIndex, pointIndex } = vertex;
      if (total) durationMs += motionMs * (timed ? vertex.weight : vertex.meters) / total;
      vertex.atMs = durationMs;
      const arrivals = visits.get(position);
      if (arrivals) {
        for (const { pinId, occurrence } of arrivals) {
          cues.push({ pinId, occurrence, segmentIndex, pointIndex, atMs: durationMs });
          durationMs += STOP_MS;
        }
      } else if (pointIndex === segments[segmentIndex].length - 1) {
        durationMs += SEGMENT_END_MS;
      }
      vertex.leaveMs = durationMs;
    }
    return {
      kind: path.kind, basis: timed ? 'time' : 'distance',
      recordedDurationMs: timed ? recordedMs : null, distanceMeters,
      motionMs, durationMs, segments, vertices, stops: cues
    };
  }

  function lastReached(items, elapsedMs) {
    let low = 0;
    let high = items.length;
    while (low < high) {
      const mid = (low + high) >>> 1;
      if (items[mid].atMs <= elapsedMs) low = mid + 1;
      else high = mid;
    }
    return low - 1;
  }

  function sampleTimeline(timeline, elapsedMs) {
    const { vertices, segments, durationMs, stops } = timeline;
    const ms = Math.min(durationMs, Math.max(0, Number(elapsedMs) || 0));
    const index = lastReached(vertices, ms);
    const vertex = vertices[index];
    const { segmentIndex, pointIndex, leaveMs } = vertex;
    const next = vertices[index + 1];
    let position = vertex.position;
    const moving = ms > leaveMs && next?.segmentIndex === segmentIndex;
    if (moving) {
      const part = (ms - leaveMs) / (next.atMs - leaveMs);
      position = {
        lat: position.lat + part * (next.position.lat - position.lat),
        lng: position.lng + part * (next.position.lng - position.lng)
      };
    }
    const stopIndex = lastReached(stops, ms);
    const currentStop = stops[stopIndex]?.segmentIndex === segmentIndex ? stops[stopIndex] : null;
    return {
      elapsedMs: ms, ended: ms >= durationMs, position, segmentIndex, pointIndex, moving,
      currentStop, previousStop: stops[stopIndex - (currentStop ? 1 : 0)] || null,
      nextStop: stops[stopIndex + 1] || null,
      // Keep ordinary sampling logarithmic. Materialize the prefix only on request.
      get passedSegments() {
        const active = segments[segmentIndex].slice(0, pointIndex + 1);
        if (moving) active.push(position);
        return [...segments.slice(0, segmentIndex).filter(s => s.length), active];
      }
    };
  }

  // Leaflet container pixels. Leave a quiet area around the visible center
  // so GPS jitter and small movements don't cause a pan on every frame.
  function follow(map, position, { left = 0, right = 0, top = 0, bottom = 0 } = {}) {
    const size = map.getSize();
    const pixel = map.latLngToContainerPoint(position);
    const width = size.x - left - right;
    const height = size.y - top - bottom;
    if (width <= 0 || height <= 0) return;
    const dx = Math.round(pixel.x - left - width / 2);
    const dy = Math.round(pixel.y - top - height / 2);
    if (Math.abs(dx) > width / 4 || Math.abs(dy) > height / 4) {
      map.panBy([dx, dy], { animate: false });
    }
  }

  function createController({
    map, getSelection, restoreSelection, showStop, render, clear,
    audio, clock = window, getInsets = () => ({})
  }) {
    let session = null;

    function leave() {
      if (!session) return;
      const { request, center, zoom, selection } = session;
      session = null;
      if (request != null) clock.cancelAnimationFrame(request);
      clock.removeEventListener('pagehide', leave);
      try {
        audio?.close();
      } finally {
        try {
          clear();
        } finally {
          // Avoid Leaflet's integer-pixel pan when the zoom is unchanged.
          map.setView(center, zoom, { animate: false, reset: true });
          restoreSelection(selection);
        }
      }
    }

    function advance(s) {
      const now = clock.performance.now();
      if (s.playing) s.elapsedMs += (now - s.last) * s.speed;
      s.last = now;
    }

    function draw(s, explicit = false, tick = false) {
      const frame = sampleTimeline(s.timeline, s.elapsedMs);
      s.elapsedMs = frame.elapsedMs;
      frame.speed = s.speed;
      frame.playing = s.playing && !frame.ended;
      frame.reducedMotion = s.motion.matches;
      const changed = s.frame?.currentStop !== frame.currentStop;
      const overview = frame.reducedMotion && !s.frame?.reducedMotion;
      const jump = explicit || changed || overview || s.frame?.segmentIndex !== frame.segmentIndex;
      if (!tick || jump || frame.ended || !frame.reducedMotion || frame.elapsedMs - s.frame.elapsedMs >= 1000) {
        s.frame = frame;
        try {
          if (changed) showStop(frame.currentStop);
          if (s !== session) return;
          if (overview) {
            const { left = 0, top = 0, right = 0, bottom = 0 } = getInsets();
            map.fitBounds(s.timeline.segments.flat(), {
              animate: false, maxZoom: map.getZoom(),
              paddingTopLeft: [left, top], paddingBottomRight: [right, bottom]
            });
          } else if (!frame.reducedMotion) {
            follow(map, frame.position, getInsets());
          }
          render(frame, s.timeline);
        } catch (error) {
          if (s === session) leave();
          throw error;
        }
      }
      if (s !== session) return;
      if (frame.ended) return leave();
      if (s.playing && s.request == null) {
        s.request = clock.requestAnimationFrame(() => {
          if (s !== session) return;
          s.request = null;
          advance(s);
          draw(s, false, true);
        });
      }
    }

    function start(journey, slot = journey?.actual ? 'actual' : 'plan') {
      leave();
      const path = slot === 'actual' || slot === 'plan' ? journey?.[slot] : null;
      // C omits the revision and matches in shared projections. Never look
      // up another path or cached indices to fill in missing information.
      const bound = path?.sourceRevision && slot === (journey.actual ? 'actual' : 'plan');
      const timeline = buildTimeline(path, bound ? journey.stops : []);
      if (!timeline) return false;
      session = {
        timeline, elapsedMs: 0, speed: 1, playing: true, last: clock.performance.now(),
        center: map.getCenter(), zoom: map.getZoom(), selection: getSelection(),
        motion: clock.matchMedia('(prefers-reduced-motion: reduce)')
      };
      clock.addEventListener('pagehide', leave);
      draw(session, true);
      return true;
    }

    function pause() {
      const s = session;
      if (!s?.playing) return;
      advance(s);
      s.playing = false;
      if (s.request != null) clock.cancelAnimationFrame(s.request);
      s.request = null;
      draw(s);
    }

    function play() {
      if (!session || session.playing) return;
      audio?.close();
      session.last = clock.performance.now();
      session.playing = true;
      draw(session);
    }

    function seek(ms) {
      if (!session || !Number.isFinite(ms)) return;
      audio?.close();
      session.elapsedMs = ms;
      session.last = clock.performance.now();
      draw(session, true);
    }

    function setSpeed(speed) {
      if (!session || !Number.isFinite(speed) || speed <= 0) return;
      advance(session);
      session.speed = speed;
      draw(session);
    }

    // Only call from an explicit action. The existing player owns access,
    // cancellation of pending requests, retries and the audio element.
    function playAudio(cue) {
      if (!audio || !cue || cue !== session?.frame.currentStop) return;
      pause();
      if (cue === session?.frame.currentStop) return audio.playOnRequest(cue.pinId);
    }

    return {
      start, play, pause, setSpeed, seek, leave, playAudio,
      previous: () => seek(session?.frame.previousStop?.atMs),
      next: () => seek(session?.frame.nextStop?.atMs)
    };
  }

  // Only the short tail and the marker change on ordinary animation frames.
  // Completed segments stay separate, even when seeking across several gaps.
  function createTrail(map, { L = window.L, line = {}, marker = {} } = {}) {
    let completed, tail, walker, previous;
    const style = { ...line, interactive: false };
    function render(frame, timeline) {
      const { segmentIndex, pointIndex, position, moving } = frame;
      const { segments } = timeline;
      if (!walker) {
        completed = L.polyline([], style).addTo(map);
        tail = L.polyline([], style).addTo(map);
        walker = L[marker.icon ? 'marker' : 'circleMarker'](position, { ...marker, interactive: false }).addTo(map);
      }
      const start = Math.floor(pointIndex / 256) * 256;
      if (previous?.timeline !== timeline || previous.segmentIndex !== segmentIndex || previous.start !== start) {
        const prefix = segments.slice(0, segmentIndex).filter(segment => segment.length > 1);
        if (start) prefix.push(segments[segmentIndex].slice(0, start + 1));
        completed.setLatLngs(prefix);
        previous = { timeline, segmentIndex, start };
      }
      const points = segments[segmentIndex].slice(start, pointIndex + 1);
      if (moving) points.push(position);
      tail.setLatLngs(points.length > 1 ? [points] : []);
      walker.setLatLng(position);
    }

    function clear() {
      walker?.remove();
      tail?.remove();
      completed?.remove();
      walker = tail = completed = previous = null;
    }

    return { render, clear };
  }

  return { buildTimeline, sampleTimeline, createController, createTrail };
})();
