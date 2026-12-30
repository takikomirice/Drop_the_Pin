    // Bind only on a fresh, private journey read. Keep this snapshot while editing,
    // even if the selected path changes. Only row.stop goes to saveJourney.
    function bindJourneyStops(journey, pins = []) {
      if (!journey?.id || !Number.isSafeInteger(journey.revision)) return [];
      const target = journey.actualChanged ? null : journey.actual || journey.plan;
      const source = target && {
        sourceType: target.sourceType, sourceId: target.sourceId, sourceRevision: target.sourceRevision
      };
      const byId = new Map(pins.map(pin => [String(pin.id), pin]));
      return journey.stops.map(stop => ({ ...stop, source, pin: byId.get(stop.pinId) }));
    }

    function journeyCoordinate(point) {
      return Number.isFinite(point?.lat) && Math.abs(point.lat) <= 90
        && Number.isFinite(point.lng) && Math.abs(point.lng) <= 180;
    }

    function journeyTimeMs(time) {
      if (!time) return null;
      try {
        return Date.parse(TrackGeometryCore.normalizeTime(time));
      } catch {
        return null;
      }
    }

    function journeyPinTimeMs(pin) {
      const wall = pin.eventAt;
      if (typeof wall !== 'string' || !wall) return null;
      if (/Z$|[+-]\d\d:\d\d$/.test(wall)) return journeyTimeMs(wall);
      const parse = utcOffsetMinutes => Date.parse(PhotoTrackMatchCore.parsePhotoWallTime(wall, { utcOffsetMinutes }));
      try {
        if (!pin.timeZone) return parse(pin.utcOffsetMinutes);
        // Try the zone offsets on both sides of a clock change. Require a
        // unique round trip: neither a skipped nor a repeated hour is safe.
        const formatter = new Intl.DateTimeFormat('en', { timeZone: pin.timeZone, timeZoneName: 'longOffset' });
        const offset = ms => {
          const name = formatter.formatToParts(ms).find(part => part.type === 'timeZoneName').value;
          return name === 'GMT' ? 0 : PhotoTrackMatchPreviewCore.parseUtcOffsetText(name.slice(3));
        };
        const base = parse(0);
        const offsets = new Set([offset(base - 86400000), offset(base), offset(base + 86400000)]);
        const valid = [...offsets].filter(minutes => offset(parse(minutes)) === minutes);
        return valid.length === 1 ? parse(valid[0]) : null;
      } catch {
        return null;
      }
    }

    // An in-between time can suggest either endpoint of a short, increasing
    // edge in this segment. A tie keeps both. Never extrapolate into a gap.
    function journeyTimeCandidate(clock, index, event, maxGapMs) {
      const t = clock[index];
      if (t === null) return false;
      if (t === event) return true;
      const other = clock[t < event ? index + 1 : index - 1];
      if (other == null || (t < event ? other <= event : other >= event)) return false;
      return Math.abs(other - t) <= maxGapMs && Math.abs(event - t) <= Math.abs(event - other);
    }

    // Only real vertices are selectable. Keep equal-time and equal-distance
    // visits separate, including when different segments meet at one pin.
    function journeyCandidates(pin, segments, times, timed) {
      if (!pin) return [];
      const placed = pin.lat != null || pin.lng != null;
      if (placed && !journeyCoordinate(pin)) return [];
      const event = timed ? journeyPinTimeMs(pin) : null;
      if (!placed && event === null) return [];
      const radiusMeters = 50;
      const maxGapMs = PhotoTrackMatchCore.normalizeOptions({ utcOffsetMinutes: 0 }).maxInterpolationGapSeconds * 1000;
      const candidates = [];
      segments.forEach((segment, segmentIndex) => {
        const clock = times[segmentIndex];
        segment.forEach((point, pointIndex) => {
          if (event !== null && !journeyTimeCandidate(clock, pointIndex, event, maxGapMs)) return;
          const distanceMeters = placed ? TrackGeometryCore.haversineMeters(pin, point) : null;
          if (placed && distanceMeters > radiusMeters) return;
          candidates.push({
            segmentIndex, pointIndex, match: event === null ? 'position' : 'time', distanceMeters,
            timeDeltaSeconds: event === null ? null : (clock[pointIndex] - event) / 1000
          });
        });
      });
      return candidates;
    }

    // A user-supplied offset is local to the selected stop. Keep its original
    // position suggestions separate, even if no clock point matches.
    function journeyOffsetCandidates(pin, segments, text) {
      const utcOffsetMinutes = PhotoTrackMatchPreviewCore.parseUtcOffsetText(text);
      if (utcOffsetMinutes === null || text === '-00:00') return [];
      const times = segments.map(line => line.map(p => journeyTimeMs(p.time)));
      return journeyCandidates({ ...pin, utcOffsetMinutes }, segments, times, true)
        .filter(candidate => candidate.match === 'time');
    }

    function journeyUsablePath(path) {
      const segments = path?.segments;
      return Array.isArray(segments) && segments.length > 0 && !path.fallback
        && segments.every(line => Array.isArray(line) && line.length && line.every(journeyCoordinate));
    }

    function journeyHasSource(path) {
      return typeof path.sourceId === 'string' && path.sourceId !== ''
        && typeof path.sourceRevision === 'string' && path.sourceRevision !== ''
        && (['gpx-route', 'geojson-route', 'manual-route'].includes(path.sourceType)
          || (path.sourceType === 'pin-route' && path.kind === 'plan'));
    }

    function matchStops(stops, path) {
      const usable = journeyUsablePath(path) && journeyHasSource(path);
      const segments = path?.segments;
      const times = usable && stops.some(s => s.pin) ? segments.map(line => line.map(p => journeyTimeMs(p.time))) : [];
      const timed = times.some(line => line.some(t => t !== null));
      const visits = new Map();
      return stops.map(input => {
        const { pinId, match, segmentIndex, pointIndex, source } = input;
        const occurrence = (visits.get(pinId) || 0) + 1;
        visits.set(pinId, occurrence);
        const stop = { pinId, occurrence, match: 'pending' };
        const canSelect = usable && input.occurrence === occurrence
          && path.sourceType === source?.sourceType && path.sourceId === source.sourceId
          && path.sourceRevision === source.sourceRevision;
        if (canSelect && ['manual', 'time', 'position'].includes(match)
            && Number.isSafeInteger(segmentIndex) && segmentIndex >= 0
            && Number.isSafeInteger(pointIndex) && pointIndex >= 0
            && segments[segmentIndex]?.[pointIndex]) {
          Object.assign(stop, { match, segmentIndex, pointIndex });
        }
        const candidates = canSelect ? journeyCandidates(input.pin, segments, times, timed) : [];
        return { stop, canSelect, candidates };
      });
    }

    function journeyDistance(path) {
      if (!path) return null;
      let meters = 0;
      for (const line of path.segments) {
        for (let i = 1; i < line.length; i++) {
          meters += TrackGeometryCore.haversineMeters(line[i - 1], line[i]);
        }
      }
      return meters;
    }

    function journeyElapsed(actual) {
      if (!actual) return null;
      let totalMs = null;
      for (const line of actual.segments) {
        let previous = null;
        for (const point of line) {
          const time = journeyTimeMs(point.time);
          if (time === null || (previous !== null && time < previous)) return null;
          if (previous !== null) totalMs = (totalMs ?? 0) + (time - previous);
          previous = time;
        }
      }
      return totalMs === null ? null : totalMs / 1000;
    }

    // Private read only. Differences are actual minus plan, before display rounding.
    function compareJourney(journey) {
      if (!journey?.id || !Number.isSafeInteger(journey.revision)) return null;
      const plan = journey.plan?.kind === 'plan' && journeyUsablePath(journey.plan) ? journey.plan : null;
      const actual = !journey.actualChanged && journey.actual?.kind === 'recorded'
        && journey.actual.sourceType !== 'pin-route' && journey.actual.profile !== 'straight'
        && journeyUsablePath(journey.actual) ? journey.actual : null;
      const planDistanceMeters = journeyDistance(plan);
      const actualDistanceMeters = journeyDistance(actual);
      const estimatedSeconds = Number.isFinite(plan?.estimatedSeconds) && plan.estimatedSeconds >= 0
        ? plan.estimatedSeconds : null;
      const elapsedSeconds = journeyElapsed(actual);
      const target = journey.actual ? actual : plan;
      let confirmedStops = null;
      if (!journey.stopsChanged && !journey.actualChanged && Array.isArray(journey.stops)) {
        if (target) {
          const rows = matchStops(bindJourneyStops(journey), target);
          if (rows.every(row => row.canSelect)) {
            confirmedStops = rows.filter(row => row.stop.match !== 'pending').length;
          }
        } else if (!journey.actual && !journey.plan && !journey.planChanged) {
          confirmedStops = 0;
        }
      }
      return {
        planDistanceMeters, actualDistanceMeters, estimatedSeconds, elapsedSeconds, confirmedStops,
        distanceDifferenceMeters: actual && plan ? actualDistanceMeters - planDistanceMeters : null,
        timeDifferenceSeconds: elapsedSeconds !== null && estimatedSeconds !== null
          ? elapsedSeconds - estimatedSeconds : null
      };
    }
