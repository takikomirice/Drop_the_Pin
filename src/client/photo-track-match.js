    const PhotoTrackMatchCore = (function(trackGeometry, maxItems) {
      const MATCHED_STATUSES = ['matched-exact', 'matched-interpolated', 'matched-endpoint'];
      const DANGEROUS_IDS = ['__proto__', 'constructor', 'prototype'];

      function hasOwn(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function fail(code, message) {
        const error = new Error(message);
        error.code = code;
        throw error;
      }

      function integerOption(source, key, fallback, minimum, maximum) {
        const value = hasOwn(source, key) ? source[key] : fallback;
        if (typeof value !== 'number' || !Number.isFinite(value) || !Number.isInteger(value)
            || value < minimum || value > maximum) {
          fail('TRACK_MATCH_OPTIONS_INVALID', 'Photo track match options are invalid.');
        }
        return value;
      }

      function normalizeOptions(options) {
        if (!options || typeof options !== 'object' || Array.isArray(options)
            || !hasOwn(options, 'utcOffsetMinutes')) {
          fail('TRACK_MATCH_OPTIONS_INVALID', 'Photo track match options are invalid.');
        }
        return {
          utcOffsetMinutes: integerOption(options, 'utcOffsetMinutes', null, -840, 840),
          clockCorrectionSeconds: integerOption(options, 'clockCorrectionSeconds', 0, -86400, 86400),
          maxInterpolationGapSeconds: integerOption(options, 'maxInterpolationGapSeconds', 300, 1, 86400),
          endpointToleranceSeconds: integerOption(options, 'endpointToleranceSeconds', 0, 0, 3600)
        };
      }

      function parsePhotoWallTime(value, options) {
        const normalizedOptions = normalizeOptions(options);
        if (typeof value !== 'string') {
          fail('TRACK_MATCH_PHOTO_TIME_INVALID', 'Photo capture time is invalid.');
        }
        const match = value.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?$/);
        if (!match) fail('TRACK_MATCH_PHOTO_TIME_INVALID', 'Photo capture time is invalid.');
        const year = Number(match[1]);
        const month = Number(match[2]);
        const day = Number(match[3]);
        const hour = Number(match[4]);
        const minute = Number(match[5]);
        const second = match[6] === undefined ? 0 : Number(match[6]);
        const millisecond = Number(((match[7] || '') + '000').slice(0, 3));
        const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
        const monthDays = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        if (year < 1 || month < 1 || month > 12 || day < 1 || day > monthDays[month - 1]
            || hour > 23 || minute > 59 || second > 59) {
          fail('TRACK_MATCH_PHOTO_TIME_INVALID', 'Photo capture time is invalid.');
        }
        const wallTime = new Date(0);
        wallTime.setUTCFullYear(year, month - 1, day);
        wallTime.setUTCHours(hour, minute, second, millisecond);
        const timeMs = wallTime.getTime()
          - normalizedOptions.utcOffsetMinutes * 60000
          + normalizedOptions.clockCorrectionSeconds * 1000;
        if (!Number.isFinite(timeMs)) fail('TRACK_MATCH_PHOTO_TIME_INVALID', 'Photo capture time is invalid.');
        const normalized = new Date(timeMs).toISOString();
        if (!/^\d{4}-/.test(normalized) || normalized.slice(0, 4) === '0000') {
          fail('TRACK_MATCH_PHOTO_TIME_INVALID', 'Photo capture time is invalid.');
        }
        return normalized;
      }

      function pointRecord(point, segmentIndex, pointIndex) {
        const timeMs = new Date(point.time).getTime();
        return {
          lat: point.lat,
          lng: point.lng,
          elevation: point.elevation,
          time: point.time,
          timeMs: timeMs,
          segmentIndex: segmentIndex,
          pointIndex: pointIndex
        };
      }

      function warning(code, count, warnings) {
        if (count > 0) warnings.push({ code: code, count: count });
      }

      function buildTrackTimeline(track, options) {
        const normalizedOptions = normalizeOptions(options);
        const normalizedTrack = trackGeometry.normalizeTrack(track);
        const exactByTime = new Map();
        const interpolationEdges = [];
        const blockedLargeGapEdges = [];
        const segmentRanges = [];
        let timedPointCount = 0;
        let duplicateTimestampEdgeCount = 0;
        let nonMonotonicEdgeCount = 0;
        let firstTimeMs = null;
        let lastTimeMs = null;

        normalizedTrack.segments.forEach(function(segment, segmentIndex) {
          let segmentFirst = null;
          let segmentLast = null;
          segment.points.forEach(function(point, pointIndex) {
            if (!point.time) return;
            timedPointCount += 1;
            const record = pointRecord(point, segmentIndex, pointIndex);
            const exact = exactByTime.get(record.timeMs) || [];
            exact.push(record);
            exactByTime.set(record.timeMs, exact);
            firstTimeMs = firstTimeMs === null ? record.timeMs : Math.min(firstTimeMs, record.timeMs);
            lastTimeMs = lastTimeMs === null ? record.timeMs : Math.max(lastTimeMs, record.timeMs);
            segmentFirst = segmentFirst === null ? record.timeMs : Math.min(segmentFirst, record.timeMs);
            segmentLast = segmentLast === null ? record.timeMs : Math.max(segmentLast, record.timeMs);
          });
          for (let pointIndex = 1; pointIndex < segment.points.length; pointIndex += 1) {
            const from = segment.points[pointIndex - 1];
            const to = segment.points[pointIndex];
            if (!from.time || !to.time) continue;
            const fromRecord = pointRecord(from, segmentIndex, pointIndex - 1);
            const toRecord = pointRecord(to, segmentIndex, pointIndex);
            if (toRecord.timeMs === fromRecord.timeMs) {
              duplicateTimestampEdgeCount += 1;
              continue;
            }
            if (toRecord.timeMs < fromRecord.timeMs) {
              nonMonotonicEdgeCount += 1;
              continue;
            }
            const gapSeconds = (toRecord.timeMs - fromRecord.timeMs) / 1000;
            const edge = {
              from: fromRecord,
              to: toRecord,
              gapSeconds: gapSeconds,
              segmentIndex: segmentIndex,
              fromPointIndex: pointIndex - 1,
              toPointIndex: pointIndex
            };
            if (gapSeconds <= normalizedOptions.maxInterpolationGapSeconds) interpolationEdges.push(edge);
            else blockedLargeGapEdges.push(edge);
          }
          if (segmentFirst !== null) segmentRanges.push({ firstTimeMs: segmentFirst, lastTimeMs: segmentLast });
        });

        let overlappingSegmentCount = 0;
        for (let left = 0; left < segmentRanges.length; left += 1) {
          for (let right = left + 1; right < segmentRanges.length; right += 1) {
            if (segmentRanges[left].firstTimeMs <= segmentRanges[right].lastTimeMs
                && segmentRanges[right].firstTimeMs <= segmentRanges[left].lastTimeMs) {
              overlappingSegmentCount += 1;
            }
          }
        }
        const exactPoints = Array.from(exactByTime.entries()).map(function(entry) {
          return { timeMs: entry[0], points: entry[1] };
        }).sort(function(a, b) { return a.timeMs - b.timeMs; });
        const untimedPointCount = normalizedTrack.pointCount - timedPointCount;
        const stats = {
          segmentCount: normalizedTrack.segmentCount,
          pointCount: normalizedTrack.pointCount,
          timedPointCount: timedPointCount,
          untimedPointCount: untimedPointCount,
          exactTimestampCount: exactPoints.length,
          interpolationEdgeCount: interpolationEdges.length,
          largeGapEdgeCount: blockedLargeGapEdges.length,
          duplicateTimestampEdgeCount: duplicateTimestampEdgeCount,
          nonMonotonicEdgeCount: nonMonotonicEdgeCount,
          firstTime: firstTimeMs === null ? '' : new Date(firstTimeMs).toISOString(),
          lastTime: lastTimeMs === null ? '' : new Date(lastTimeMs).toISOString()
        };
        const warnings = [];
        warning('TRACK_MATCH_POINTS_WITHOUT_TIME', untimedPointCount, warnings);
        warning('TRACK_MATCH_LARGE_GAPS', blockedLargeGapEdges.length, warnings);
        warning('TRACK_MATCH_DUPLICATE_TIMESTAMPS', duplicateTimestampEdgeCount, warnings);
        warning('TRACK_MATCH_NON_MONOTONIC_EDGES', nonMonotonicEdgeCount, warnings);
        warning('TRACK_MATCH_OVERLAPPING_SEGMENTS', overlappingSegmentCount, warnings);
        return {
          trackId: normalizedTrack.trackId,
          revisionId: normalizedTrack.revisionId,
          exactPoints: exactPoints,
          interpolationEdges: interpolationEdges,
          blockedLargeGapEdges: blockedLargeGapEdges,
          firstTimeMs: firstTimeMs,
          lastTimeMs: lastTimeMs,
          options: normalizedOptions,
          stats: stats,
          warnings: warnings
        };
      }

      function validItemId(value) {
        if (typeof value !== 'string') return '';
        const normalized = value.trim();
        if (!normalized || normalized.length > 128 || /[\u0000-\u001f\u007f]/.test(value)
            || DANGEROUS_IDS.indexOf(normalized) !== -1) return '';
        return normalized;
      }

      function baseResult(timeline, itemId, status) {
        return {
          itemId: itemId,
          status: status,
          trackId: timeline.trackId,
          revisionId: timeline.revisionId
        };
      }

      function invalidPhotoResult(timeline, photo) {
        let itemId = '';
        try {
          itemId = hasOwn(photo, 'id') ? validItemId(photo.id) : '';
        } catch (_error) {
          itemId = '';
        }
        return baseResult(timeline, itemId, 'photo-input-invalid');
      }

      function normalizePhoto(photo) {
        if (!photo || typeof photo !== 'object' || Array.isArray(photo) || !hasOwn(photo, 'id')) return null;
        const itemId = validItemId(photo.id);
        if (!itemId || !hasOwn(photo, 'lat') || !hasOwn(photo, 'lng')) return null;
        const lat = photo.lat;
        const lng = photo.lng;
        if (lat === null && lng === null) {
          return {
            itemId: itemId,
            hasGps: false,
            capturedAtOwned: hasOwn(photo, 'capturedAt'),
            capturedAt: hasOwn(photo, 'capturedAt') ? photo.capturedAt : undefined
          };
        }
        if (typeof lat !== 'number' || !Number.isFinite(lat) || lat < -90 || lat > 90
            || typeof lng !== 'number' || !Number.isFinite(lng) || lng < -180 || lng > 180) return null;
        return { itemId: itemId, hasGps: true, capturedAtOwned: false, capturedAt: undefined };
      }

      function samePoint(left, right) {
        return left.lat === right.lat && left.lng === right.lng && left.elevation === right.elevation;
      }

      function uniquePoints(points) {
        const unique = [];
        points.forEach(function(point) {
          if (!unique.some(function(existing) { return samePoint(existing, point); })) unique.push(point);
        });
        return unique;
      }

      function exactResult(timeline, itemId, photoTimeUtc, point) {
        return Object.assign(baseResult(timeline, itemId, 'matched-exact'), {
          photoTimeUtc: photoTimeUtc,
          lat: point.lat,
          lng: point.lng,
          elevation: point.elevation,
          segmentIndex: point.segmentIndex,
          pointIndex: point.pointIndex,
          timeDeltaSeconds: 0
        });
      }

      function normalizeLongitude(value) {
        let normalized = value;
        while (normalized > 180) normalized -= 360;
        while (normalized < -180) normalized += 360;
        return normalized;
      }

      function interpolatedLongitude(from, to, ratio) {
        const rawDifference = to - from;
        let difference = rawDifference;
        if (rawDifference > 180) difference = rawDifference - 360;
        else if (rawDifference < -180) difference = rawDifference + 360;
        return normalizeLongitude(from + difference * ratio);
      }

      function interpolationResult(timeline, itemId, photoTimeUtc, photoTimeMs, edge) {
        const ratio = (photoTimeMs - edge.from.timeMs) / (edge.to.timeMs - edge.from.timeMs);
        const elevation = edge.from.elevation === null || edge.to.elevation === null
          ? null : edge.from.elevation + (edge.to.elevation - edge.from.elevation) * ratio;
        return Object.assign(baseResult(timeline, itemId, 'matched-interpolated'), {
          photoTimeUtc: photoTimeUtc,
          lat: edge.from.lat + (edge.to.lat - edge.from.lat) * ratio,
          lng: interpolatedLongitude(edge.from.lng, edge.to.lng, ratio),
          elevation: elevation,
          segmentIndex: edge.segmentIndex,
          fromPointIndex: edge.fromPointIndex,
          toPointIndex: edge.toPointIndex,
          ratio: ratio,
          gapSeconds: edge.gapSeconds,
          timeDeltaSeconds: 0
        });
      }

      function ambiguousResult(timeline, itemId, photoTimeUtc) {
        return Object.assign(baseResult(timeline, itemId, 'ambiguous'), { photoTimeUtc: photoTimeUtc });
      }

      function endpointCandidates(timeline, photoTimeMs, toleranceSeconds) {
        if (toleranceSeconds <= 0 || timeline.firstTimeMs === null) return [];
        const boundaries = [];
        const firstDelta = Math.abs(photoTimeMs - timeline.firstTimeMs) / 1000;
        const lastDelta = Math.abs(photoTimeMs - timeline.lastTimeMs) / 1000;
        const nearestDelta = Math.min(firstDelta, lastDelta);
        if (nearestDelta > toleranceSeconds) return [];
        if (firstDelta === nearestDelta) boundaries.push(timeline.firstTimeMs);
        if (timeline.lastTimeMs !== timeline.firstTimeMs && lastDelta === nearestDelta) boundaries.push(timeline.lastTimeMs);
        const points = [];
        timeline.exactPoints.forEach(function(exact) {
          if (boundaries.indexOf(exact.timeMs) !== -1) {
            exact.points.forEach(function(point) { points.push({ point: point, delta: nearestDelta }); });
          }
        });
        return points;
      }

      function matchPhoto(timeline, photo, options) {
        const normalizedOptions = normalizeOptions(options);
        if (!timeline || typeof timeline !== 'object' || !Array.isArray(timeline.exactPoints)
            || !Array.isArray(timeline.interpolationEdges) || !Array.isArray(timeline.blockedLargeGapEdges)
            || !timeline.options || timeline.options.maxInterpolationGapSeconds !== normalizedOptions.maxInterpolationGapSeconds) {
          fail('TRACK_MATCH_TIMELINE_INVALID', 'Photo track timeline is invalid.');
        }
        let normalizedPhoto;
        try {
          normalizedPhoto = normalizePhoto(photo);
        } catch (_error) {
          return invalidPhotoResult(timeline, photo);
        }
        if (!normalizedPhoto) return invalidPhotoResult(timeline, photo);
        if (normalizedPhoto.hasGps) return baseResult(timeline, normalizedPhoto.itemId, 'skipped-existing-gps');
        if (!normalizedPhoto.capturedAtOwned || normalizedPhoto.capturedAt === '') {
          return baseResult(timeline, normalizedPhoto.itemId, 'photo-time-missing');
        }
        let photoTimeUtc;
        try {
          photoTimeUtc = parsePhotoWallTime(normalizedPhoto.capturedAt, normalizedOptions);
        } catch (_error) {
          return baseResult(timeline, normalizedPhoto.itemId, 'photo-time-invalid');
        }
        if (timeline.firstTimeMs === null) {
          return Object.assign(baseResult(timeline, normalizedPhoto.itemId, 'track-time-unavailable'), {
            photoTimeUtc: photoTimeUtc
          });
        }
        const photoTimeMs = new Date(photoTimeUtc).getTime();
        const exact = timeline.exactPoints.find(function(entry) { return entry.timeMs === photoTimeMs; });
        const interpolationCandidates = timeline.interpolationEdges.filter(function(edge) {
          return edge.from.timeMs < photoTimeMs && photoTimeMs < edge.to.timeMs;
        });
        if (exact) {
          const exactCandidates = uniquePoints(exact.points);
          if (exactCandidates.length !== 1 || interpolationCandidates.length > 0) {
            return ambiguousResult(timeline, normalizedPhoto.itemId, photoTimeUtc);
          }
          return exactResult(timeline, normalizedPhoto.itemId, photoTimeUtc, exactCandidates[0]);
        }
        if (interpolationCandidates.length > 1) return ambiguousResult(timeline, normalizedPhoto.itemId, photoTimeUtc);
        if (interpolationCandidates.length === 1) {
          return interpolationResult(timeline, normalizedPhoto.itemId, photoTimeUtc, photoTimeMs, interpolationCandidates[0]);
        }
        const largeGapCandidates = timeline.blockedLargeGapEdges.filter(function(edge) {
          return edge.from.timeMs < photoTimeMs && photoTimeMs < edge.to.timeMs;
        });
        if (largeGapCandidates.length > 1) return ambiguousResult(timeline, normalizedPhoto.itemId, photoTimeUtc);
        if (largeGapCandidates.length === 1) {
          const edge = largeGapCandidates[0];
          return Object.assign(baseResult(timeline, normalizedPhoto.itemId, 'gap-too-large'), {
            photoTimeUtc: photoTimeUtc,
            gapSeconds: edge.gapSeconds,
            segmentIndex: edge.segmentIndex,
            fromPointIndex: edge.fromPointIndex,
            toPointIndex: edge.toPointIndex
          });
        }
        const endpoints = endpointCandidates(timeline, photoTimeMs, normalizedOptions.endpointToleranceSeconds);
        if (endpoints.length) {
          const unique = [];
          endpoints.forEach(function(candidate) {
            if (!unique.some(function(existing) { return samePoint(existing.point, candidate.point); })) unique.push(candidate);
          });
          if (unique.length !== 1) return ambiguousResult(timeline, normalizedPhoto.itemId, photoTimeUtc);
          const candidate = unique[0];
          return Object.assign(baseResult(timeline, normalizedPhoto.itemId, 'matched-endpoint'), {
            photoTimeUtc: photoTimeUtc,
            lat: candidate.point.lat,
            lng: candidate.point.lng,
            elevation: candidate.point.elevation,
            segmentIndex: candidate.point.segmentIndex,
            pointIndex: candidate.point.pointIndex,
            timeDeltaSeconds: candidate.delta
          });
        }
        if (photoTimeMs < timeline.firstTimeMs || photoTimeMs > timeline.lastTimeMs) {
          const before = photoTimeMs < timeline.firstTimeMs;
          const nearest = before ? timeline.firstTimeMs : timeline.lastTimeMs;
          return Object.assign(baseResult(timeline, normalizedPhoto.itemId, 'outside-track-range'), {
            photoTimeUtc: photoTimeUtc,
            nearestTimeDeltaSeconds: Math.abs(photoTimeMs - nearest) / 1000,
            side: before ? 'before' : 'after'
          });
        }
        return ambiguousResult(timeline, normalizedPhoto.itemId, photoTimeUtc);
      }

      function emptyCounts() {
        return {
          total: 0,
          matched: 0,
          exact: 0,
          interpolated: 0,
          endpoint: 0,
          skippedExistingGps: 0,
          missingTime: 0,
          invalidTime: 0,
          outsideRange: 0,
          gapTooLarge: 0,
          ambiguous: 0,
          invalidInput: 0
        };
      }

      function countResults(results) {
        const counts = emptyCounts();
        counts.total = results.length;
        results.forEach(function(result) {
          if (MATCHED_STATUSES.indexOf(result.status) !== -1) counts.matched += 1;
          if (result.status === 'matched-exact') counts.exact += 1;
          else if (result.status === 'matched-interpolated') counts.interpolated += 1;
          else if (result.status === 'matched-endpoint') counts.endpoint += 1;
          else if (result.status === 'skipped-existing-gps') counts.skippedExistingGps += 1;
          else if (result.status === 'photo-time-missing') counts.missingTime += 1;
          else if (result.status === 'photo-time-invalid') counts.invalidTime += 1;
          else if (result.status === 'outside-track-range') counts.outsideRange += 1;
          else if (result.status === 'gap-too-large') counts.gapTooLarge += 1;
          else if (result.status === 'ambiguous') counts.ambiguous += 1;
          else if (result.status === 'photo-input-invalid') counts.invalidInput += 1;
        });
        return counts;
      }

      function cloneStats(stats) {
        return {
          segmentCount: stats.segmentCount,
          pointCount: stats.pointCount,
          timedPointCount: stats.timedPointCount,
          untimedPointCount: stats.untimedPointCount,
          exactTimestampCount: stats.exactTimestampCount,
          interpolationEdgeCount: stats.interpolationEdgeCount,
          largeGapEdgeCount: stats.largeGapEdgeCount,
          duplicateTimestampEdgeCount: stats.duplicateTimestampEdgeCount,
          nonMonotonicEdgeCount: stats.nonMonotonicEdgeCount,
          firstTime: stats.firstTime,
          lastTime: stats.lastTime
        };
      }

      function matchPhotos(track, photos, options) {
        const normalizedOptions = normalizeOptions(options);
        if (!Array.isArray(photos) || photos.length > maxItems) {
          fail('TRACK_MATCH_PHOTOS_INVALID', 'Photo track match input is invalid.');
        }
        const timeline = buildTrackTimeline(track, normalizedOptions);
        const results = photos.map(function(photo) { return matchPhoto(timeline, photo, normalizedOptions); });
        return {
          trackId: timeline.trackId,
          revisionId: timeline.revisionId,
          options: {
            utcOffsetMinutes: normalizedOptions.utcOffsetMinutes,
            clockCorrectionSeconds: normalizedOptions.clockCorrectionSeconds,
            maxInterpolationGapSeconds: normalizedOptions.maxInterpolationGapSeconds,
            endpointToleranceSeconds: normalizedOptions.endpointToleranceSeconds
          },
          results: results,
          counts: countResults(results),
          timelineStats: cloneStats(timeline.stats),
          warnings: timeline.warnings.map(function(entry) { return { code: entry.code, count: entry.count }; })
        };
      }

      return {
        normalizeOptions: normalizeOptions,
        parsePhotoWallTime: parsePhotoWallTime,
        buildTrackTimeline: buildTrackTimeline,
        matchPhoto: matchPhoto,
        matchPhotos: matchPhotos
      };
    })(TrackGeometryCore,
      typeof ImportJobCore !== 'undefined' && Number.isInteger(ImportJobCore.MAX_ITEMS)
        ? ImportJobCore.MAX_ITEMS : 20);

    const PhotoTrackMatchPreviewCore = (function() {
      const MATCHED_STATUSES = ['matched-exact', 'matched-interpolated', 'matched-endpoint'];
      const RESULT_STATUSES = MATCHED_STATUSES.concat([
        'skipped-existing-gps', 'photo-time-missing', 'photo-time-invalid',
        'track-time-unavailable', 'outside-track-range', 'gap-too-large',
        'ambiguous', 'photo-input-invalid'
      ]);
      const RESULT_WARNING_CODES = [
        'TRACK_MATCH_POINTS_WITHOUT_TIME', 'TRACK_MATCH_LARGE_GAPS',
        'TRACK_MATCH_DUPLICATE_TIMESTAMPS', 'TRACK_MATCH_NON_MONOTONIC_EDGES',
        'TRACK_MATCH_OVERLAPPING_SEGMENTS'
      ];
      const DANGEROUS_ITEM_IDS = ['__proto__', 'constructor', 'prototype'];
      const SAFE_ERROR_MESSAGES = {
        TRACK_MATCH_OPTIONS_INVALID: 'import.match.options',
        TRACK_MATCH_PHOTOS_INVALID: 'import.match.photos',
        TRACK_MATCH_TIMELINE_INVALID: 'import.match.reload',
        TRACK_MATCH_PHOTO_TIME_INVALID: 'import.match.time',
        TRACK_MATCH_TRACK_REQUIRED: 'import.match.required',
        TRACK_MATCH_RESULT_STALE: 'import.match.stale',
        TRACK_MATCH_APPLY_BLOCKED: 'import.match.coordinates',
        TRACK_MATCH_JOB_LOCKED: 'import.match.locked',
        TRACK_MATCH_SELECTION_EMPTY: 'import.match.selection',
        TRACK_MATCH_RESULT_INVALID: 'import.match.result'
      };

      function hasOwn(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function codedError(code) {
        const error = new Error(SAFE_ERROR_MESSAGES[code] ? DtpI18n.t(SAFE_ERROR_MESSAGES[code]) : DtpI18n.t('import.match.failure'));
        error.code = code;
        return error;
      }

      function parseUtcOffsetText(value) {
        if (typeof value !== 'string') return null;
        const match = value.match(/^([+-])(\d{2}):(\d{2})$/);
        if (!match) return null;
        const hours = Number(match[2]);
        const minutes = Number(match[3]);
        if (minutes > 59 || hours > 14 || (hours === 14 && minutes !== 0)) return null;
        const total = hours * 60 + minutes;
        if (total === 0) return 0;
        return match[1] === '-' ? -total : total;
      }

      function formatUtcOffsetMinutes(value) {
        if (typeof value !== 'number' || !Number.isFinite(value) || !Number.isInteger(value)
            || value < -840 || value > 840) return '';
        const sign = value < 0 ? '-' : '+';
        const absolute = Math.abs(value);
        return sign + String(Math.floor(absolute / 60)).padStart(2, '0')
          + ':' + String(absolute % 60).padStart(2, '0');
      }

      function defaultUtcOffsetText(getTimezoneOffset) {
        try {
          const offset = typeof getTimezoneOffset === 'function'
            ? getTimezoneOffset() : new Date().getTimezoneOffset();
          const formatted = formatUtcOffsetMinutes(-offset);
          return formatted || '+09:00';
        } catch (_error) {
          return '+09:00';
        }
      }

      function nullMap() {
        return Object.create(null);
      }

      function resetState(state, timezoneOffset) {
        const utcOffsetText = defaultUtcOffsetText(timezoneOffset);
        state.enabled = false;
        state.open = false;
        state.trackId = '';
        state.trackRevisionId = '';
        state.utcOffsetText = utcOffsetText;
        state.utcOffsetMinutes = parseUtcOffsetText(utcOffsetText);
        state.clockCorrectionSeconds = 0;
        state.maxInterpolationGapSeconds = 300;
        state.endpointToleranceSeconds = 0;
        state.result = null;
        state.selectedItemIds = [];
        state.appliedByItemId = nullMap();
        state.originalCoordinatesByItemId = nullMap();
        state.resultInputByItemId = nullMap();
        state.resultItemIds = [];
        state.resultJobId = '';
        state.stale = false;
        state.running = false;
        state.errorCode = '';
        state.noticeCode = '';
      }

      function safeInteger(value, minimum, maximum) {
        let normalized = value;
        if (typeof normalized === 'string') {
          if (!/^-?\d+$/.test(normalized)) return null;
          normalized = Number(normalized);
        }
        return typeof normalized === 'number' && Number.isFinite(normalized)
          && Number.isInteger(normalized) && normalized >= minimum && normalized <= maximum
          ? normalized : null;
      }

      function sameCoordinate(left, right) {
        return left === right || (left === 0 && right === 0);
      }

      function validPair(lat, lng) {
        return typeof lat === 'number' && Number.isFinite(lat) && lat >= -90 && lat <= 90
          && typeof lng === 'number' && Number.isFinite(lng) && lng >= -180 && lng <= 180;
      }

      function create(options) {
        const config = options || {};
        const state = config.state;
        const matchCore = config.matchCore;
        const trackGeometry = config.trackGeometry;
        const importJobCore = config.importJobCore;
        if (!state || !matchCore || !trackGeometry || !importJobCore
            || typeof config.getTracks !== 'function') {
          throw codedError('TRACK_MATCH_OPTIONS_INVALID');
        }
        let candidateCache = null;
        resetState(state, config.timezoneOffset);

        function candidateSignature(tracks) {
          return tracks.map(function(track, index) {
            try {
              return [track && track.trackId, track && track.revisionId, track && track.updatedAt,
                track && track.orderIndex].map(function(value) {
                  return value == null ? '' : String(value);
                }).join('\u001f');
            } catch (_error) {
              return 'invalid-' + index;
            }
          }).join('\u001e');
        }

        function sameCandidateSources(tracks, signature) {
          return !!candidateCache && candidateCache.signature === signature
            && candidateCache.sources.length === tracks.length
            && tracks.every(function(track, index) { return candidateCache.sources[index] === track; });
        }

        function candidateSnapshot() {
          let currentTracks;
          try {
            currentTracks = config.getTracks();
          } catch (_error) {
            currentTracks = [];
          }
          const tracks = Array.isArray(currentTracks) ? currentTracks : [];
          const signature = candidateSignature(tracks);
          if (sameCandidateSources(tracks, signature)) return candidateCache;
          const byId = nullMap();
          let revisionConflict = false;
          tracks.forEach(function(track) {
            try {
              const normalized = trackGeometry.normalizeTrack(track);
              let timedPointCount = 0;
              normalized.segments.forEach(function(segment) {
                segment.points.forEach(function(point) { if (point.time) timedPointCount += 1; });
              });
              if (!normalized.trackId || !normalized.revisionId || timedPointCount < 1) return;
              const existing = byId[normalized.trackId];
              if (!existing) {
                byId[normalized.trackId] = {
                  track: normalized, timedPointCount: timedPointCount, conflicted: false
                };
              } else if (existing.track.revisionId !== normalized.revisionId) {
                existing.conflicted = true;
                revisionConflict = true;
              }
            } catch (_error) {
              // Invalid tracks are not offered to the user.
            }
          });
          const entries = Object.keys(byId).map(function(trackId) { return byId[trackId]; })
            .filter(function(entry) { return !entry.conflicted; }).sort(function(left, right) {
            const order = Number(left.track.orderIndex) - Number(right.track.orderIndex);
            return order || left.track.trackId.localeCompare(right.track.trackId);
          });
          candidateCache = {
            sources: tracks.slice(),
            signature: signature,
            entries: entries,
            warningCode: revisionConflict ? 'TRACK_MATCH_REVISION_CONFLICT' : ''
          };
          return candidateCache;
        }

        function trackCandidates(snapshot) {
          return snapshot.entries.map(function(entry) {
            return {
              trackId: entry.track.trackId,
              revisionId: entry.track.revisionId,
              name: entry.track.name,
              startTime: entry.track.startTime,
              endTime: entry.track.endTime,
              pointCount: entry.track.pointCount,
              timedPointCount: entry.timedPointCount
            };
          });
        }

        function selectedTrackEntry(snapshot) {
          return snapshot.entries.find(function(entry) {
            return entry.track.trackId === state.trackId;
          }) || null;
        }

        function validPreviewItemId(value) {
          return typeof value === 'string' && value.length > 0 && value.length <= 128
            && value.trim() === value && !/[\u0000-\u001f\u007f]/.test(value)
            && DANGEROUS_ITEM_IDS.indexOf(value) === -1;
        }

        function validatePreviewJobItems(job) {
          const seen = nullMap();
          job.items.forEach(function(item) {
            if (!item || typeof item !== 'object' || Array.isArray(item)
                || !hasOwn(item, 'id') || !validPreviewItemId(item.id)
                || hasOwn(seen, item.id)) {
              throw codedError('TRACK_MATCH_PHOTOS_INVALID');
            }
            seen[item.id] = true;
          });
        }

        function initialize(job) {
          resetState(state, config.timezoneOffset);
          if (!job || job.sourceType !== 'multi-photo' || !Array.isArray(job.items)) return state;
          validatePreviewJobItems(job);
          state.enabled = true;
          state.open = true;
          job.items.forEach(function(item) {
            state.originalCoordinatesByItemId[item.id] = { lat: item.lat, lng: item.lng };
          });
          const candidates = trackCandidates(candidateSnapshot());
          if (candidates.length) {
            state.trackId = candidates[0].trackId;
            state.trackRevisionId = candidates[0].revisionId;
          }
          return state;
        }

        function ownsCurrentCoordinates(item) {
          const owned = item && state.appliedByItemId[item.id];
          return !!owned && sameCoordinate(item.lat, owned.appliedLat)
            && sameCoordinate(item.lng, owned.appliedLng);
        }

        function refreshOwnership(job) {
          if (!job || !Array.isArray(job.items)) return;
          const currentIds = nullMap();
          job.items.forEach(function(item) {
            currentIds[item.id] = true;
            if (hasOwn(state.appliedByItemId, item.id) && !ownsCurrentCoordinates(item)) {
              delete state.appliedByItemId[item.id];
            }
            if (!hasOwn(state.originalCoordinatesByItemId, item.id)) {
              state.originalCoordinatesByItemId[item.id] = { lat: item.lat, lng: item.lng };
            }
          });
          [state.appliedByItemId, state.originalCoordinatesByItemId, state.resultInputByItemId]
            .forEach(function(map) {
              Object.keys(map).forEach(function(itemId) {
                if (!hasOwn(currentIds, itemId)) delete map[itemId];
              });
            });
        }

        function projectedPhoto(item) {
          const owned = ownsCurrentCoordinates(item);
          return {
            id: item.id,
            capturedAt: item.capturedAt,
            lat: owned ? null : item.lat,
            lng: owned ? null : item.lng
          };
        }

        function projectPhotos(job) {
          refreshOwnership(job);
          return job.items.map(projectedPhoto);
        }

        function resultInput(job) {
          const input = nullMap();
          projectPhotos(job).forEach(function(photo) {
            input[photo.id] = {
              capturedAt: photo.capturedAt,
              lat: photo.lat,
              lng: photo.lng
            };
          });
          return input;
        }

        function sameInput(job) {
          if (!state.result || !job || !Array.isArray(job.items)) return false;
          if (String(job.id || '') !== state.resultJobId) return false;
          const ids = job.items.map(function(item) { return item.id; });
          if (ids.length !== state.resultItemIds.length
              || ids.some(function(id, index) { return id !== state.resultItemIds[index]; })) return false;
          const current = resultInput(job);
          return ids.every(function(id) {
            const left = current[id];
            const right = state.resultInputByItemId[id];
            return !!right && left.capturedAt === right.capturedAt
              && sameCoordinate(left.lat, right.lat) && sameCoordinate(left.lng, right.lng);
          });
        }

        function refreshStale(job, snapshot) {
          const selected = selectedTrackEntry(snapshot || candidateSnapshot());
          if (!selected && state.trackId) {
            state.trackId = '';
            state.trackRevisionId = '';
          } else if (selected && state.trackRevisionId !== selected.track.revisionId) {
            state.trackRevisionId = selected.track.revisionId;
          }
          if (!state.result) return false;
          if (!selected || selected.track.revisionId !== state.result.revisionId
              || selected.track.trackId !== state.result.trackId || !sameInput(job)) {
            state.stale = true;
          }
          return state.stale;
        }

        function optionsValue() {
          if (state.utcOffsetMinutes === null || state.clockCorrectionSeconds === null
              || state.maxInterpolationGapSeconds === null || state.endpointToleranceSeconds === null) {
            throw codedError('TRACK_MATCH_OPTIONS_INVALID');
          }
          return {
            utcOffsetMinutes: state.utcOffsetMinutes,
            clockCorrectionSeconds: state.clockCorrectionSeconds,
            maxInterpolationGapSeconds: state.maxInterpolationGapSeconds,
            endpointToleranceSeconds: state.endpointToleranceSeconds
          };
        }

        function resultCounts(results) {
          const counts = {
            total: results.length, matched: 0, exact: 0, interpolated: 0, endpoint: 0,
            skippedExistingGps: 0, missingTime: 0, invalidTime: 0, outsideRange: 0,
            gapTooLarge: 0, ambiguous: 0, invalidInput: 0
          };
          results.forEach(function(entry) {
            if (MATCHED_STATUSES.indexOf(entry.status) !== -1) counts.matched += 1;
            if (entry.status === 'matched-exact') counts.exact += 1;
            else if (entry.status === 'matched-interpolated') counts.interpolated += 1;
            else if (entry.status === 'matched-endpoint') counts.endpoint += 1;
            else if (entry.status === 'skipped-existing-gps') counts.skippedExistingGps += 1;
            else if (entry.status === 'photo-time-missing') counts.missingTime += 1;
            else if (entry.status === 'photo-time-invalid') counts.invalidTime += 1;
            else if (entry.status === 'outside-track-range') counts.outsideRange += 1;
            else if (entry.status === 'gap-too-large') counts.gapTooLarge += 1;
            else if (entry.status === 'ambiguous') counts.ambiguous += 1;
            else if (entry.status === 'photo-input-invalid') counts.invalidInput += 1;
          });
          return counts;
        }

        function copyResultNumber(source, target, key, minimum, maximum, integer) {
          if (!hasOwn(source, key)) return;
          const value = source[key];
          if (typeof value !== 'number' || !Number.isFinite(value)
              || (integer && !Number.isInteger(value))
              || value < minimum || value > maximum) {
            throw codedError('TRACK_MATCH_RESULT_INVALID');
          }
          target[key] = value;
        }

        function copyValidatedResultEntry(entry, selected, validItemIds) {
          if (!entry || typeof entry !== 'object' || Array.isArray(entry)
              || !hasOwn(entry, 'itemId') || !hasOwn(entry, 'status')
              || !hasOwn(entry, 'trackId') || !hasOwn(entry, 'revisionId')
              || typeof entry.itemId !== 'string' || !hasOwn(validItemIds, entry.itemId)
              || RESULT_STATUSES.indexOf(entry.status) === -1
              || entry.trackId !== selected.track.trackId
              || entry.revisionId !== selected.track.revisionId) {
            throw codedError('TRACK_MATCH_RESULT_INVALID');
          }
          const copied = {
            itemId: entry.itemId,
            status: entry.status,
            trackId: entry.trackId,
            revisionId: entry.revisionId
          };
          if (hasOwn(entry, 'photoTimeUtc')) {
            if (typeof entry.photoTimeUtc !== 'string') {
              throw codedError('TRACK_MATCH_RESULT_INVALID');
            }
            const parsed = new Date(entry.photoTimeUtc);
            if (!Number.isFinite(parsed.getTime()) || parsed.toISOString() !== entry.photoTimeUtc) {
              throw codedError('TRACK_MATCH_RESULT_INVALID');
            }
            copied.photoTimeUtc = entry.photoTimeUtc;
          } else if (MATCHED_STATUSES.indexOf(entry.status) !== -1) {
            throw codedError('TRACK_MATCH_RESULT_INVALID');
          }
          if (MATCHED_STATUSES.indexOf(entry.status) !== -1) {
            if (!hasOwn(entry, 'lat') || !hasOwn(entry, 'lng') || !validPair(entry.lat, entry.lng)) {
              throw codedError('TRACK_MATCH_RESULT_INVALID');
            }
            copied.lat = entry.lat;
            copied.lng = entry.lng;
          }
          copyResultNumber(entry, copied, 'segmentIndex', 0, Number.MAX_SAFE_INTEGER, true);
          copyResultNumber(entry, copied, 'pointIndex', 0, Number.MAX_SAFE_INTEGER, true);
          copyResultNumber(entry, copied, 'fromPointIndex', 0, Number.MAX_SAFE_INTEGER, true);
          copyResultNumber(entry, copied, 'toPointIndex', 0, Number.MAX_SAFE_INTEGER, true);
          copyResultNumber(entry, copied, 'ratio', 0, 1, false);
          copyResultNumber(entry, copied, 'gapSeconds', 0, Number.MAX_SAFE_INTEGER, false);
          copyResultNumber(entry, copied, 'timeDeltaSeconds', 0, Number.MAX_SAFE_INTEGER, false);
          return copied;
        }

        function validateAndCopyResult(result, selected, job) {
          if (!result || typeof result !== 'object' || Array.isArray(result)
              || !hasOwn(result, 'trackId') || !hasOwn(result, 'revisionId')
              || !hasOwn(result, 'results') || !hasOwn(result, 'counts')
              || result.trackId !== selected.track.trackId
              || result.revisionId !== selected.track.revisionId
              || !Array.isArray(result.results)
              || !result.counts || typeof result.counts !== 'object' || Array.isArray(result.counts)
              || result.results.length !== job.items.length) {
            throw codedError('TRACK_MATCH_RESULT_INVALID');
          }
          const validItemIds = nullMap();
          job.items.forEach(function(item) { validItemIds[item.id] = true; });
          const copiedByItemId = nullMap();
          result.results.forEach(function(entry) {
            const copied = copyValidatedResultEntry(entry, selected, validItemIds);
            if (hasOwn(copiedByItemId, copied.itemId)) {
              throw codedError('TRACK_MATCH_RESULT_INVALID');
            }
            copiedByItemId[copied.itemId] = copied;
          });
          const results = job.items.map(function(item) {
            if (!hasOwn(copiedByItemId, item.id)) throw codedError('TRACK_MATCH_RESULT_INVALID');
            return copiedByItemId[item.id];
          });
          const warnings = [];
          if (Array.isArray(result.warnings)) {
            result.warnings.forEach(function(entry) {
              if (!entry || typeof entry !== 'object' || Array.isArray(entry)
                  || !hasOwn(entry, 'code') || !hasOwn(entry, 'count')
                  || RESULT_WARNING_CODES.indexOf(entry.code) === -1
                  || !Number.isInteger(entry.count) || entry.count < 1) return;
              warnings.push({ code: entry.code, count: entry.count });
            });
          }
          return {
            trackId: result.trackId,
            revisionId: result.revisionId,
            results: results,
            counts: resultCounts(results),
            warnings: warnings
          };
        }

        function setTrack(trackId, job) {
          const id = typeof trackId === 'string' ? trackId : '';
          const snapshot = candidateSnapshot();
          const candidate = trackCandidates(snapshot).find(function(entry) { return entry.trackId === id; });
          const revisionId = candidate ? candidate.revisionId : '';
          if (state.trackId !== id || state.trackRevisionId !== revisionId) {
            if (state.result) state.stale = true;
            state.trackId = candidate ? id : '';
            state.trackRevisionId = revisionId;
            state.errorCode = '';
          }
          refreshStale(job, snapshot);
        }

        function setOption(key, value, job) {
          let normalized;
          let invalid = false;
          if (key === 'utcOffsetText') {
            const minutes = parseUtcOffsetText(value);
            normalized = minutes === null ? (typeof value === 'string' ? value : '')
              : formatUtcOffsetMinutes(minutes);
            if (state.utcOffsetText !== normalized && state.result) state.stale = true;
            state.utcOffsetText = normalized;
            state.utcOffsetMinutes = minutes;
            invalid = state.utcOffsetMinutes === null;
          } else if (key === 'clockCorrectionSeconds') {
            normalized = safeInteger(value, -86400, 86400);
            if (state.clockCorrectionSeconds !== normalized && state.result) state.stale = true;
            state.clockCorrectionSeconds = normalized;
            invalid = normalized === null;
          } else if (key === 'maxInterpolationGapSeconds') {
            normalized = safeInteger(value, 1, 86400);
            if (state.maxInterpolationGapSeconds !== normalized && state.result) state.stale = true;
            state.maxInterpolationGapSeconds = normalized;
            invalid = normalized === null;
          } else if (key === 'endpointToleranceSeconds') {
            normalized = safeInteger(value, 0, 3600);
            if (state.endpointToleranceSeconds !== normalized && state.result) state.stale = true;
            state.endpointToleranceSeconds = normalized;
            invalid = normalized === null;
          } else {
            throw codedError('TRACK_MATCH_OPTIONS_INVALID');
          }
          state.errorCode = invalid ? 'TRACK_MATCH_OPTIONS_INVALID' : '';
          refreshStale(job, candidateSnapshot());
        }

        function run(job) {
          if (!state.enabled || !state.open || !job || job.status !== 'idle') {
            state.errorCode = 'TRACK_MATCH_JOB_LOCKED';
            throw codedError(state.errorCode);
          }
          if (state.running) return state.result;
          const snapshot = candidateSnapshot();
          const selected = selectedTrackEntry(snapshot);
          if (!selected) {
            state.errorCode = 'TRACK_MATCH_TRACK_REQUIRED';
            throw codedError(state.errorCode);
          }
          state.trackRevisionId = selected.track.revisionId;
          state.running = true;
          state.errorCode = '';
          try {
            const rawResult = matchCore.matchPhotos(selected.track, projectPhotos(job), optionsValue());
            const result = validateAndCopyResult(rawResult, selected, job);
            state.result = result;
            state.trackRevisionId = result.revisionId;
            state.selectedItemIds = result.results.filter(function(entry) {
              return MATCHED_STATUSES.indexOf(entry.status) !== -1;
            }).map(function(entry) { return entry.itemId; });
            state.resultItemIds = job.items.map(function(item) { return item.id; });
            state.resultJobId = String(job.id || '');
            state.resultInputByItemId = resultInput(job);
            state.stale = false;
            state.noticeCode = 'matched';
            return result;
          } catch (error) {
            state.result = null;
            state.selectedItemIds = [];
            state.resultItemIds = [];
            state.resultJobId = '';
            state.resultInputByItemId = nullMap();
            state.errorCode = error && SAFE_ERROR_MESSAGES[error.code]
              ? error.code : 'TRACK_MATCH_OPTIONS_INVALID';
            throw codedError(state.errorCode);
          } finally {
            state.running = false;
          }
        }

        function setSelected(itemId, selected) {
          if (!state.result || state.stale) return;
          const entry = state.result.results.find(function(result) { return result.itemId === itemId; });
          if (!entry || MATCHED_STATUSES.indexOf(entry.status) === -1) return;
          const ids = state.selectedItemIds.filter(function(id) { return id !== itemId; });
          if (selected) ids.push(itemId);
          state.selectedItemIds = state.result.results.filter(function(result) {
            return ids.indexOf(result.itemId) !== -1;
          }).map(function(result) { return result.itemId; });
        }

        function copyAppliedMatch(entry) {
          const match = {
            trackId: entry.trackId,
            revisionId: entry.revisionId,
            status: entry.status,
            photoTimeUtc: entry.photoTimeUtc,
            appliedLat: entry.lat,
            appliedLng: entry.lng
          };
          ['segmentIndex', 'pointIndex', 'fromPointIndex', 'toPointIndex', 'ratio', 'gapSeconds', 'timeDeltaSeconds'].forEach(function(key) {
            if (hasOwn(entry, key)) match[key] = entry[key];
          });
          return match;
        }

        function apply(job) {
          if (!state.enabled || !state.open || !job || job.status !== 'idle') {
            state.errorCode = 'TRACK_MATCH_JOB_LOCKED';
            throw codedError(state.errorCode);
          }
          refreshStale(job);
          if (!state.result || state.stale || !sameInput(job)) {
            state.stale = true;
            state.errorCode = 'TRACK_MATCH_RESULT_STALE';
            throw codedError(state.errorCode);
          }
          const selected = state.result.results.filter(function(entry) {
            return MATCHED_STATUSES.indexOf(entry.status) !== -1
              && state.selectedItemIds.indexOf(entry.itemId) !== -1;
          });
          if (!selected.length) {
            state.errorCode = 'TRACK_MATCH_SELECTION_EMPTY';
            throw codedError(state.errorCode);
          }
          let patches;
          try {
            patches = selected.map(function(entry) {
              const item = job.items.find(function(candidate) { return candidate.id === entry.itemId; });
              const original = state.originalCoordinatesByItemId[entry.itemId];
              const owns = ownsCurrentCoordinates(item);
              if (!item || (original && validPair(original.lat, original.lng))
                  || (!owns && !(item.lat === null && item.lng === null))) {
                throw codedError('TRACK_MATCH_APPLY_BLOCKED');
              }
              return { itemId: entry.itemId, patch: { lat: entry.lat, lng: entry.lng } };
            });
          } catch (_error) {
            state.errorCode = 'TRACK_MATCH_APPLY_BLOCKED';
            throw codedError(state.errorCode);
          }
          let nextJob;
          try {
            nextJob = importJobCore.applyLocationPatches(job, patches);
          } catch (_error) {
            state.errorCode = 'TRACK_MATCH_APPLY_BLOCKED';
            throw codedError(state.errorCode);
          }
          selected.forEach(function(entry) {
            state.appliedByItemId[entry.itemId] = copyAppliedMatch(entry);
          });
          state.noticeCode = 'applied';
          state.errorCode = '';
          return nextJob;
        }

        function clearResult() {
          state.result = null;
          state.selectedItemIds = [];
          state.resultInputByItemId = nullMap();
          state.resultItemIds = [];
          state.resultJobId = '';
          state.stale = false;
          state.errorCode = '';
          state.noticeCode = '';
        }

        function onDraftChange(previousJob, nextJob, change) {
          if (previousJob && nextJob && previousJob.id !== nextJob.id) {
            state.appliedByItemId = nullMap();
            state.originalCoordinatesByItemId = nullMap();
          }
          if (change && (change.field === 'lat' || change.field === 'lng')
              && typeof change.itemId === 'string') {
            delete state.appliedByItemId[change.itemId];
          }
          refreshOwnership(nextJob);
          if (state.result && (!sameInput(nextJob)
              || !previousJob || !Array.isArray(previousJob.items))) state.stale = true;
          return state.stale;
        }

        function getViewModel(job) {
          const snapshot = candidateSnapshot();
          refreshStale(job, snapshot);
          const selected = selectedTrackEntry(snapshot);
          return {
            enabled: state.enabled,
            open: state.open,
            tracks: trackCandidates(snapshot),
            trackId: state.trackId,
            trackRevisionId: state.trackRevisionId,
            utcOffsetText: state.utcOffsetText,
            clockCorrectionSeconds: state.clockCorrectionSeconds,
            maxInterpolationGapSeconds: state.maxInterpolationGapSeconds,
            endpointToleranceSeconds: state.endpointToleranceSeconds,
            result: state.result,
            selectedItemIds: state.selectedItemIds.slice(),
            appliedItemIds: Object.keys(state.appliedByItemId),
            stale: state.stale,
            running: state.running,
            errorCode: state.errorCode,
            errorMessage: state.errorCode ? DtpI18n.t(SAFE_ERROR_MESSAGES[state.errorCode]) : '',
            noticeCode: state.noticeCode,
            candidateWarningCode: snapshot.warningCode,
            canRun: state.enabled && state.open && !!selected && job && job.status === 'idle'
              && !state.running && state.utcOffsetMinutes !== null
              && state.clockCorrectionSeconds !== null
              && state.maxInterpolationGapSeconds !== null
              && state.endpointToleranceSeconds !== null,
            canApply: !!state.result && !state.stale && state.selectedItemIds.length > 0
              && job && job.status === 'idle' && !state.running
          };
        }

        function cleanup() {
          candidateCache = null;
          resetState(state, config.timezoneOffset);
        }

        return {
          initialize: initialize,
          getViewModel: getViewModel,
          setTrack: setTrack,
          setOption: setOption,
          run: run,
          setSelected: setSelected,
          apply: apply,
          clearResult: clearResult,
          onDraftChange: onDraftChange,
          cleanup: cleanup
        };
      }

      return {
        parseUtcOffsetText: parseUtcOffsetText,
        formatUtcOffsetMinutes: formatUtcOffsetMinutes,
        defaultUtcOffsetText: defaultUtcOffsetText,
        resetState: function(state, getTimezoneOffset) {
          resetState(state, getTimezoneOffset);
          return state;
        },
        create: create
      };
    })();
