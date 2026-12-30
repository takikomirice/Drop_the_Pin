    const TrackGeometryCore = (function(allowedColors) {
      const SOURCE_TYPES = ['gpx', 'geojson', 'manual'];
      const LINE_STYLES = ['solid', 'dashed', 'dotted'];
      const MAX_SEGMENTS = 200;
      const MAX_POINTS = 20000;

      function fail(message) {
        throw new Error(message);
      }

      function normalizeIdentifier(value, maxLength) {
        if (typeof value !== 'string') fail('Track identifier is invalid.');
        const normalized = value.trim();
        if (!normalized || normalized.length > maxLength
            || /[\u0000-\u001f\u007f]/.test(normalized)
            || /^[=+\-@\t\r]/.test(value)
            || /^[=+\-@]/.test(normalized)) fail('Track identifier is invalid.');
        return normalized;
      }

      function normalizeTime(value) {
        if (value === '') return '';
        if (typeof value !== 'string') fail('Track point time is invalid.');
        const source = value;
        const match = source.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d{1,9}))?(Z|[+\-]\d{2}:\d{2})$/);
        if (!match) fail('Track point time is invalid.');
        const year = Number(match[1]);
        const month = Number(match[2]);
        const day = Number(match[3]);
        const hour = Number(match[4]);
        const minute = Number(match[5]);
        const second = Number(match[6]);
        const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
        const monthDays = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        const offset = match[8];
        const offsetHour = offset === 'Z' ? 0 : Number(offset.slice(1, 3));
        const offsetMinute = offset === 'Z' ? 0 : Number(offset.slice(4, 6));
        if (year < 1 || month < 1 || month > 12 || day < 1 || day > monthDays[month - 1]
            || hour > 23 || minute > 59 || second > 59
            || offsetHour > 14 || offsetMinute > 59 || (offsetHour === 14 && offsetMinute !== 0)) {
          fail('Track point time is invalid.');
        }
        const milliseconds = ((match[7] || '') + '000').slice(0, 3);
        const canonical = match[1] + '-' + match[2] + '-' + match[3]
          + 'T' + match[4] + ':' + match[5] + ':' + match[6] + '.' + milliseconds + offset;
        const parsed = new Date(canonical);
        if (!Number.isFinite(parsed.getTime())) fail('Track point time is invalid.');
        const normalized = parsed.toISOString();
        if (!/^\d{4}-/.test(normalized) || normalized.slice(0, 4) === '0000') {
          fail('Track point time is invalid.');
        }
        return normalized;
      }

      function normalizePoint(point, nullElevation) {
        if (!point || typeof point !== 'object' || Array.isArray(point)) fail('Track point is invalid.');
        if (typeof point.lat !== 'number' || !Number.isFinite(point.lat) || point.lat < -90 || point.lat > 90
            || typeof point.lng !== 'number' || !Number.isFinite(point.lng) || point.lng < -180 || point.lng > 180) {
          fail('Track point coordinate is invalid.');
        }
        let elevation = point.elevation;
        // Restore only an omitted field explicitly identified as null by the server.
        if (nullElevation && !Object.prototype.hasOwnProperty.call(point, 'elevation')) elevation = null;
        if ((nullElevation !== undefined && nullElevation !== (elevation === null))
            || (elevation !== null && (typeof elevation !== 'number' || !Number.isFinite(elevation)))) {
          fail('Track point elevation is invalid.');
        }
        return { lat: point.lat, lng: point.lng, elevation: elevation, time: normalizeTime(point.time) };
      }

      function normalizeSegments(segments) {
        if (!Array.isArray(segments) || segments.length > MAX_SEGMENTS) fail('Track segments are invalid.');
        let pointCount = 0;
        return segments.map(function(segment, index) {
          if (!segment || typeof segment !== 'object' || Array.isArray(segment)
              || !Array.isArray(segment.points) || segment.points.length === 0) {
            fail('Track segment is invalid.');
          }
          const hasMask = Object.prototype.hasOwnProperty.call(segment, 'nullElevationMask');
          const mask = segment.nullElevationMask;
          if (hasMask && (typeof mask !== 'string' || mask.length !== segment.points.length || /[^01]/.test(mask))) {
            fail('Track elevation mask is invalid.');
          }
          const points = segment.points.map(function(point, i) {
            return normalizePoint(point, hasMask ? mask[i] === '1' : undefined);
          });
          pointCount += points.length;
          if (pointCount > MAX_POINTS) fail('Track point limit exceeded.');
          return { index: index, points: points };
        });
      }

      function haversineMeters(a, b) {
        const radius = 6371008.8;
        const radians = Math.PI / 180;
        const lat1 = a.lat * radians;
        const lat2 = b.lat * radians;
        const dLat = (b.lat - a.lat) * radians;
        const dLng = (b.lng - a.lng) * radians;
        const sinLat = Math.sin(dLat / 2);
        const sinLng = Math.sin(dLng / 2);
        const h = sinLat * sinLat + Math.cos(lat1) * Math.cos(lat2) * sinLng * sinLng;
        return radius * 2 * Math.atan2(Math.sqrt(h), Math.sqrt(Math.max(0, 1 - h)));
      }

      function summarizeNormalized(segments) {
        let pointCount = 0;
        let distanceMeters = 0;
        let minElevation = null;
        let maxElevation = null;
        let startTime = '';
        let endTime = '';
        let south = null;
        let west = null;
        let north = null;
        let east = null;
        segments.forEach(function(segment) {
          segment.points.forEach(function(point, index) {
            pointCount += 1;
            if (index > 0) distanceMeters += haversineMeters(segment.points[index - 1], point);
            if (point.elevation != null) {
              minElevation = minElevation == null ? point.elevation : Math.min(minElevation, point.elevation);
              maxElevation = maxElevation == null ? point.elevation : Math.max(maxElevation, point.elevation);
            }
            if (point.time) {
              if (!startTime) startTime = point.time;
              endTime = point.time;
            }
            south = south == null ? point.lat : Math.min(south, point.lat);
            north = north == null ? point.lat : Math.max(north, point.lat);
            west = west == null ? point.lng : Math.min(west, point.lng);
            east = east == null ? point.lng : Math.max(east, point.lng);
          });
        });
        return {
          segmentCount: segments.length,
          pointCount: pointCount,
          distanceMeters: distanceMeters,
          minElevation: minElevation,
          maxElevation: maxElevation,
          startTime: startTime,
          endTime: endTime,
          bounds: south == null ? null : { south: south, west: west, north: north, east: east }
        };
      }

      function normalizeTrack(input) {
        if (!input || typeof input !== 'object' || Array.isArray(input)) fail('Track is invalid.');
        const trackId = normalizeIdentifier(input.trackId, 128);
        if (input.id !== undefined && normalizeIdentifier(input.id, 128) !== trackId) fail('Track identifiers differ.');
        const revisionId = normalizeIdentifier(input.revisionId, 128);
        const name = typeof input.name === 'string' ? input.name.trim() : '';
        if (input.description != null && typeof input.description !== 'string') fail('Track description is invalid.');
        const description = input.description == null ? '' : input.description;
        if (typeof input.color !== 'string' || typeof input.sourceType !== 'string') fail('Track metadata is invalid.');
        const color = input.color.trim().toLowerCase();
        const sourceType = input.sourceType.trim().toLowerCase();
        if (input.sourceName != null && typeof input.sourceName !== 'string') fail('Track sourceName is invalid.');
        const sourceName = input.sourceName == null ? '' : input.sourceName.trim();
        if (!name || name.length > 100 || description.length > 400
            || allowedColors.indexOf(color) === -1 || SOURCE_TYPES.indexOf(sourceType) === -1
            || sourceName.length > 200 || /[\u0000-\u001f\u007f]/.test(sourceName)
            || /[\\/]/.test(sourceName)
            || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(sourceName)) fail('Track metadata is invalid.');
        const visible = input.visible === undefined ? true : input.visible;
        if (input.lineStyle !== undefined && typeof input.lineStyle !== 'string') fail('Track lineStyle is invalid.');
        const lineStyle = input.lineStyle === undefined ? 'solid' : input.lineStyle.trim().toLowerCase();
        const orderIndex = input.orderIndex === undefined ? 0 : input.orderIndex;
        if (typeof visible !== 'boolean' || LINE_STYLES.indexOf(lineStyle) === -1
            || !Number.isInteger(orderIndex) || orderIndex < 0) fail('Track display metadata is invalid.');
        const segments = normalizeSegments(input.segments);
        const summary = summarizeNormalized(segments);
        return {
          id: trackId,
          trackId: trackId,
          name: name,
          description: description,
          color: color,
          sourceType: sourceType,
          sourceName: sourceName,
          revisionId: revisionId,
          segments: segments,
          segmentCount: summary.segmentCount,
          pointCount: summary.pointCount,
          distanceMeters: summary.distanceMeters,
          minElevation: summary.minElevation,
          maxElevation: summary.maxElevation,
          startTime: summary.startTime,
          endTime: summary.endTime,
          bounds: summary.bounds,
          createdAt: String(input.createdAt || ''),
          updatedAt: String(input.updatedAt || ''),
          orderIndex: orderIndex,
          visible: visible,
          lineStyle: lineStyle,
          lineWidth: 4
        };
      }

      function cloneTrack(track) {
        return normalizeTrack(track);
      }

      function toPersistableTrack(track) {
        const normalized = normalizeTrack(track);
        return {
          trackId: normalized.trackId,
          revisionId: normalized.revisionId,
          name: normalized.name,
          description: normalized.description,
          color: normalized.color,
          sourceType: normalized.sourceType,
          sourceName: normalized.sourceName,
          segments: normalized.segments.map(function(segment) {
            return { index: segment.index, points: segment.points.map(function(point) {
              return { lat: point.lat, lng: point.lng, elevation: point.elevation, time: point.time };
            }) };
          }),
          orderIndex: normalized.orderIndex,
          visible: normalized.visible,
          lineStyle: normalized.lineStyle,
          lineWidth: normalized.lineWidth
        };
      }

      return {
        MAX_SEGMENTS: MAX_SEGMENTS,
        MAX_POINTS: MAX_POINTS,
        normalizeTime: normalizeTime,
        normalizeTrack: normalizeTrack,
        normalizeSegments: normalizeSegments,
        haversineMeters: haversineMeters,
        cloneTrack: cloneTrack,
        toPersistableTrack: toPersistableTrack
      };
    })(typeof PIN_COLORS !== 'undefined'
      ? PIN_COLORS.map(function(option) { return option.hex.toLowerCase(); })
      : [
        '#e53935', '#e91e63', '#9c27b0', '#3f51b5', '#2196f3',
        '#00bcd4', '#009688', '#4caf50', '#8bc34a', '#ffeb3b',
        '#ff9800', '#ff5722', '#795548', '#607d8b', '#212121'
      ]);
