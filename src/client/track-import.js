    const TrackBatchTransformCore = (function() {
      function cloneSegments(segments) {
        return segments.map(function(segment, index) {
          return { index: index, points: segment.points.slice() };
        });
      }

      function countPoints(segments) {
        return segments.reduce(function(total, segment) {
          return total + segment.points.length;
        }, 0);
      }

      function validSegments(segments) {
        return Array.isArray(segments) && segments.every(function(segment) {
          return segment && typeof segment === 'object' && !Array.isArray(segment)
            && Array.isArray(segment.points) && segment.points.length > 0;
        });
      }

      function splitAtInterruptions(segments, interruptionMs, stats) {
        const stages = [];
        let stage = [];

        function flushStage() {
          if (stage.length) stages.push(stage);
          stage = [];
        }

        segments.forEach(function(segment) {
          let points = [];
          let previousTimedMs = null;
          segment.points.forEach(function(point) {
            const currentMs = point.time ? Date.parse(point.time) : NaN;
            if (points.length && previousTimedMs !== null && Number.isFinite(currentMs)
                && currentMs - previousTimedMs >= interruptionMs) {
              stage.push({ index: stage.length, points: points });
              flushStage();
              points = [];
              stats.interruptionCount += 1;
            }
            points.push(point);
            previousTimedMs = Number.isFinite(currentMs) ? currentMs : null;
          });
          if (points.length) stage.push({ index: stage.length, points: points });
        });
        flushStage();
        return stages;
      }

      function sampleSegmentBySeconds(segment, intervalSeconds) {
        if (segment.points.length <= 2) {
          return { index: segment.index, points: segment.points.slice() };
        }
        const points = [segment.points[0]];
        let lastTimedMs = segment.points[0].time ? Date.parse(segment.points[0].time) : null;
        segment.points.slice(1, -1).forEach(function(point) {
          const currentMs = point.time ? Date.parse(point.time) : NaN;
          if (!Number.isFinite(currentMs) || lastTimedMs === null
              || currentMs - lastTimedMs >= intervalSeconds * 1000) {
            points.push(point);
            lastTimedMs = Number.isFinite(currentMs) ? currentMs : null;
          }
        });
        const last = segment.points[segment.points.length - 1];
        if (points[points.length - 1] !== last) points.push(last);
        return { index: segment.index, points: points };
      }

      function partitionStage(stageSegments, maxPoints) {
        const parts = [];
        let current = [];
        let currentCount = 0;

        function flush() {
          if (current.length) parts.push(current);
          current = [];
          currentCount = 0;
        }

        stageSegments.forEach(function(segment) {
          if (segment.points.length <= maxPoints) {
            if (currentCount && currentCount + segment.points.length > maxPoints) flush();
            current.push({ index: current.length, points: segment.points.slice() });
            currentCount += segment.points.length;
            return;
          }
          let offset = 0;
          while (offset < segment.points.length) {
            if (currentCount === maxPoints) flush();
            const take = Math.min(maxPoints - currentCount, segment.points.length - offset);
            current.push({
              index: current.length,
              points: segment.points.slice(offset, offset + take)
            });
            currentCount += take;
            offset += take;
          }
        });
        flush();
        return parts;
      }

      function transform(segments, options) {
        const config = options || {};
        const maxPoints = config.maxPoints;
        const interruptionMs = config.interruptionMs;
        const intervals = config.compressionIntervals;
        if (!validSegments(segments) || !Number.isInteger(maxPoints) || maxPoints <= 0
            || typeof interruptionMs !== 'number' || !Number.isFinite(interruptionMs)
            || interruptionMs < 0 || !Array.isArray(intervals)
            || intervals.some(function(value, index) {
              return !Number.isInteger(value) || value <= 0
                || (index > 0 && value <= intervals[index - 1]);
            })) {
          throw new TypeError('Track batch transform options are invalid.');
        }

        const stats = {
          interruptionCount: 0,
          timeCompressedPointCount: 0,
          overflowCompressedPointCount: 0,
          compressedPointCount: 0,
          compressionIntervals: []
        };
        const parts = [];
        splitAtInterruptions(cloneSegments(segments), interruptionMs, stats)
          .forEach(function(stage) {
            const original = cloneSegments(stage);
            const originalCount = countPoints(original);
            let candidate = original;
            let selectedInterval = 0;

            if (originalCount > maxPoints) {
              intervals.some(function(intervalSeconds) {
                candidate = original.map(function(segment) {
                  return sampleSegmentBySeconds(segment, intervalSeconds);
                });
                if (countPoints(candidate) <= maxPoints) {
                  selectedInterval = intervalSeconds;
                  return true;
                }
                return false;
              });
              if (!selectedInterval && intervals.length
                  && countPoints(candidate) < originalCount
                  && original.some(function(segment) {
                    return segment.points.some(function(point) { return !!point.time; });
                  })) {
                selectedInterval = intervals[intervals.length - 1];
              }

              let afterTimeCount = countPoints(candidate);
              let overflowCandidate = candidate;
              if (afterTimeCount > maxPoints && typeof config.reduceOverflow === 'function') {
                const reduced = config.reduceOverflow(cloneSegments(candidate), maxPoints);
                if (validSegments(reduced)) {
                  overflowCandidate = cloneSegments(reduced);
                } else {
                  candidate = original;
                  afterTimeCount = originalCount;
                  overflowCandidate = original;
                  selectedInterval = 0;
                }
              }
              const finalCount = countPoints(overflowCandidate);
              stats.timeCompressedPointCount += Math.max(0, originalCount - afterTimeCount);
              stats.overflowCompressedPointCount += Math.max(0, afterTimeCount - finalCount);
              if (selectedInterval) stats.compressionIntervals.push(selectedInterval);
              candidate = overflowCandidate;
            }

            partitionStage(candidate, maxPoints).forEach(function(part) {
              parts.push(part);
            });
          });
        stats.compressedPointCount = stats.timeCompressedPointCount
          + stats.overflowCompressedPointCount;
        return {
          parts: parts,
          interruptionCount: stats.interruptionCount,
          timeCompressedPointCount: stats.timeCompressedPointCount,
          overflowCompressedPointCount: stats.overflowCompressedPointCount,
          compressedPointCount: stats.compressedPointCount,
          compressionIntervals: stats.compressionIntervals
        };
      }

      function partName(baseName, index, total) {
        if (total === 1) return baseName;
        const suffix = '(' + (index + 1) + '/' + total + ')';
        return baseName.slice(0, Math.max(0, 100 - suffix.length)) + suffix;
      }

      function aggregateSummaries(drafts) {
        const result = {
          segmentCount: 0,
          pointCount: 0,
          distanceMeters: 0,
          minElevation: null,
          maxElevation: null,
          startTime: '',
          endTime: '',
          bounds: null
        };
        drafts.forEach(function(draft) {
          const summary = draft.summary;
          result.segmentCount += summary.segmentCount;
          result.pointCount += summary.pointCount;
          result.distanceMeters += summary.distanceMeters;
          if (summary.minElevation !== null
              && (result.minElevation === null || summary.minElevation < result.minElevation)) {
            result.minElevation = summary.minElevation;
          }
          if (summary.maxElevation !== null
              && (result.maxElevation === null || summary.maxElevation > result.maxElevation)) {
            result.maxElevation = summary.maxElevation;
          }
          if (!result.startTime && summary.startTime) result.startTime = summary.startTime;
          if (summary.endTime) result.endTime = summary.endTime;
          if (summary.bounds) {
            if (!result.bounds) {
              result.bounds = {
                south: summary.bounds.south,
                west: summary.bounds.west,
                north: summary.bounds.north,
                east: summary.bounds.east
              };
            } else {
              result.bounds.south = Math.min(result.bounds.south, summary.bounds.south);
              result.bounds.west = Math.min(result.bounds.west, summary.bounds.west);
              result.bounds.north = Math.max(result.bounds.north, summary.bounds.north);
              result.bounds.east = Math.max(result.bounds.east, summary.bounds.east);
            }
          }
        });
        return result;
      }

      return Object.freeze({
        transform: transform,
        partName: partName,
        aggregateSummaries: aggregateSummaries,
        cloneSegments: cloneSegments,
        countPoints: countPoints
      });
    })();

    const TrackShapeSimplificationCore = (function() {
      function cloneSegments(segments) {
        if (!Array.isArray(segments)) return [];
        return segments.map(function(segment, index) {
          return {
            index: index,
            points: segment && Array.isArray(segment.points) ? segment.points.slice() : []
          };
        });
      }

      function normalizedLongitudeDelta(value) {
        return ((value + 540) % 360) - 180;
      }

      function triangleArea(node) {
        if (!node.previous || !node.next) return Infinity;
        const radians = Math.PI / 180;
        const latitude = node.point.lat * radians;
        const previousX = normalizedLongitudeDelta(
          node.previous.point.lng - node.point.lng
        ) * radians * Math.cos(latitude);
        const previousY = (node.previous.point.lat - node.point.lat) * radians;
        const nextX = normalizedLongitudeDelta(
          node.next.point.lng - node.point.lng
        ) * radians * Math.cos(latitude);
        const nextY = (node.next.point.lat - node.point.lat) * radians;
        return Math.abs(previousX * nextY - previousY * nextX) / 2;
      }

      function compareCandidates(a, b) {
        if (a.area !== b.area) return a.area - b.area;
        if (a.segmentIndex !== b.segmentIndex) return a.segmentIndex - b.segmentIndex;
        return a.pointIndex - b.pointIndex;
      }

      function heapPush(heap, value) {
        heap.push(value);
        let index = heap.length - 1;
        while (index > 0) {
          const parent = Math.floor((index - 1) / 2);
          if (compareCandidates(heap[parent], value) <= 0) break;
          heap[index] = heap[parent];
          index = parent;
        }
        heap[index] = value;
      }

      function heapPop(heap) {
        if (!heap.length) return null;
        const first = heap[0];
        const last = heap.pop();
        if (heap.length) {
          let index = 0;
          while (true) {
            const left = index * 2 + 1;
            const right = left + 1;
            if (left >= heap.length) break;
            let child = left;
            if (right < heap.length && compareCandidates(heap[right], heap[left]) < 0) {
              child = right;
            }
            if (compareCandidates(last, heap[child]) <= 0) break;
            heap[index] = heap[child];
            index = child;
          }
          heap[index] = last;
        }
        return first;
      }

      function reduce(segments, maxPoints) {
        const cloned = cloneSegments(segments);
        if (!Number.isInteger(maxPoints) || maxPoints <= 0) return cloned;

        const segmentNodes = [];
        const allNodes = [];
        let minElevationNode = null;
        let maxElevationNode = null;
        cloned.forEach(function(segment, segmentIndex) {
          const nodes = segment.points.map(function(point, pointIndex) {
            const node = {
              segmentIndex: segmentIndex,
              pointIndex: pointIndex,
              point: point,
              previous: null,
              next: null,
              protected: pointIndex === 0 || pointIndex === segment.points.length - 1
                || point.time !== '',
              removed: false,
              version: 0
            };
            if (point.elevation !== null && typeof point.elevation === 'number'
                && Number.isFinite(point.elevation)) {
              if (!minElevationNode || point.elevation < minElevationNode.point.elevation) {
                minElevationNode = node;
              }
              if (!maxElevationNode || point.elevation > maxElevationNode.point.elevation) {
                maxElevationNode = node;
              }
            }
            allNodes.push(node);
            return node;
          });
          nodes.forEach(function(node, index) {
            node.previous = index > 0 ? nodes[index - 1] : null;
            node.next = index + 1 < nodes.length ? nodes[index + 1] : null;
          });
          segmentNodes.push(nodes);
        });

        if (minElevationNode) minElevationNode.protected = true;
        if (maxElevationNode) maxElevationNode.protected = true;
        if (allNodes.length <= maxPoints) return cloned;

        const heap = [];
        function enqueue(node) {
          if (!node || node.removed || node.protected || !node.previous || !node.next) return;
          heapPush(heap, {
            area: triangleArea(node),
            segmentIndex: node.segmentIndex,
            pointIndex: node.pointIndex,
            version: node.version,
            node: node
          });
        }
        allNodes.forEach(enqueue);

        let retainedCount = allNodes.length;
        while (retainedCount > maxPoints && heap.length) {
          const candidate = heapPop(heap);
          const node = candidate.node;
          if (node.removed || node.protected || candidate.version !== node.version
              || !node.previous || !node.next) {
            continue;
          }
          node.removed = true;
          retainedCount -= 1;
          const previous = node.previous;
          const next = node.next;
          previous.next = next;
          next.previous = previous;
          node.previous = null;
          node.next = null;
          previous.version += 1;
          next.version += 1;
          enqueue(previous);
          enqueue(next);
        }

        return segmentNodes.map(function(nodes, index) {
          return {
            index: index,
            points: nodes.filter(function(node) { return !node.removed; })
              .map(function(node) { return node.point; })
          };
        }).filter(function(segment) {
          return segment.points.length > 0;
        });
      }

      return Object.freeze({ reduce: reduce });
    })();

    const GeoJsonTrackInterchangeCore = (function(
      geoJsonPinCore,
      trackGeometry,
      batchTransform,
      shapeSimplifier,
      colors
    ) {
      const MAX_SOURCE_POINTS = 100000;
      const MAX_GENERATED_TRACKS = 20;
      const INTERRUPTION_MS = 4 * 60 * 60 * 1000;
      const COMPRESSION_INTERVAL_SECONDS = [1, 2, 3, 4, 5];

      function text(value) {
        return value == null ? '' : String(value);
      }

      function hasOwn(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function isObject(value) {
        return !!value && typeof value === 'object' && !Array.isArray(value);
      }

      function fail(code, message) {
        const error = new Error(message);
        error.code = code;
        throw error;
      }

      function sourceNameFromOptions(options) {
        const raw = options && options.sourceName != null ? options.sourceName : '';
        if (typeof raw !== 'string' || /[\u0000-\u001f\u007f]/.test(raw)) {
          fail('GEOJSON_TRACK_SOURCE_NAME_INVALID', DtpI18n.t('import.track.filename'));
        }
        const normalized = raw.split(/[\\/]/).pop().trim();
        if (normalized.length > 200 || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(normalized)) {
          fail('GEOJSON_TRACK_SOURCE_NAME_INVALID', DtpI18n.t('import.track.filename'));
        }
        return normalized;
      }

      function filenameStem(sourceName) {
        return sourceName.replace(/\.(?:geojson|json)$/i, '').trim();
      }

      function ownString(source, key, allowEmpty) {
        if (!hasOwn(source, key)) return null;
        if (typeof source[key] !== 'string') {
          fail('GEOJSON_TRACK_METADATA_INVALID', DtpI18n.t('import.track.metadata'));
        }
        const value = allowEmpty ? source[key] : source[key].trim();
        return allowEmpty || value ? value : null;
      }

      function metadataValue(collection, properties, key, fallback) {
        if (hasOwn(collection, key)) return collection[key];
        if (hasOwn(properties, key)) return properties[key];
        return fallback;
      }

      function readMetadata(collection, firstFeature, sourceName) {
        const properties = firstFeature.properties;
        const collectionName = ownString(collection, 'name', false);
        const featureTitle = collectionName ? null : ownString(properties, 'title', false);
        const featureName = collectionName || featureTitle ? null : ownString(properties, 'name', false);
        const collectionDescription = ownString(collection, 'description', true);
        const featureDescription = collectionDescription !== null
          ? null : ownString(properties, 'description', true);
        return {
          name: collectionName || featureTitle || featureName || filenameStem(sourceName) || 'GeoJSON track',
          description: collectionDescription !== null
            ? collectionDescription : (featureDescription !== null ? featureDescription : ''),
          color: metadataValue(collection, properties, 'color', colors[0] && colors[0].hex),
          visible: metadataValue(collection, properties, 'visible', true),
          lineStyle: metadataValue(collection, properties, 'lineStyle', 'solid'),
          lineWidth: 4
        };
      }

      function normalizeCoordinate(coordinate) {
        if (!Array.isArray(coordinate) || coordinate.length < 2
            || typeof coordinate[0] !== 'number' || !Number.isFinite(coordinate[0])
            || typeof coordinate[1] !== 'number' || !Number.isFinite(coordinate[1])
            || coordinate[0] < -180 || coordinate[0] > 180
            || coordinate[1] < -90 || coordinate[1] > 90) {
          fail('GEOJSON_TRACK_COORDINATES_INVALID', DtpI18n.t('import.track.coordinates'));
        }
        const elevation = coordinate.length < 3 || coordinate[2] == null ? null : coordinate[2];
        if (elevation !== null && (typeof elevation !== 'number' || !Number.isFinite(elevation))) {
          fail('GEOJSON_TRACK_COORDINATES_INVALID', DtpI18n.t('import.track.elevation'));
        }
        return { lat: coordinate[1], lng: coordinate[0], elevation: elevation, time: '' };
      }

      function equalJsonValue(left, right) {
        return JSON.stringify(left) === JSON.stringify(right);
      }

      function timeExtensions(properties) {
        return {
          coordTimes: { specified: hasOwn(properties, 'coordTimes'), value: properties.coordTimes },
          times: { specified: hasOwn(properties, 'times'), value: properties.times }
        };
      }

      function validateLineTimeShape(value, coordinates) {
        if (!Array.isArray(value) || value.length !== coordinates.length
            || value.some(function(item) { return item !== null && typeof item !== 'string'; })) {
          fail('GEOJSON_TRACK_TIME_SHAPE_INVALID', DtpI18n.t('import.track.times'));
        }
      }

      function validateTimeExtension(extension, geometry) {
        if (!extension.specified) return;
        if (geometry.type === 'LineString') {
          validateLineTimeShape(extension.value, geometry.coordinates);
          return;
        }
        if (!Array.isArray(extension.value)
            || extension.value.length !== geometry.coordinates.length) {
          fail('GEOJSON_TRACK_TIME_SHAPE_INVALID', DtpI18n.t('import.track.times'));
        }
        extension.value.forEach(function(times, index) {
          validateLineTimeShape(times, geometry.coordinates[index]);
        });
      }

      function timeExtension(properties, geometry) {
        const extensions = timeExtensions(properties);
        validateTimeExtension(extensions.coordTimes, geometry);
        validateTimeExtension(extensions.times, geometry);
        if (extensions.coordTimes.specified && extensions.times.specified
            && !equalJsonValue(extensions.coordTimes.value, extensions.times.value)) {
          fail('GEOJSON_TRACK_TIME_CONFLICT', DtpI18n.t('import.track.timeConflict'));
        }
        if (extensions.coordTimes.specified) return extensions.coordTimes.value;
        if (extensions.times.specified) return extensions.times.value;
        return null;
      }

      function normalizeTime(value) {
        if (value === null || value === '') return '';
        if (typeof value !== 'string') {
          fail('GEOJSON_TRACK_TIME_INVALID', DtpI18n.t('import.track.timestamp'));
        }
        try {
          return trackGeometry.normalizeTime(value);
        } catch (_error) {
          fail('GEOJSON_TRACK_TIME_INVALID', DtpI18n.t('import.track.timestamp'));
        }
      }

      function duplicatePointKey(point) {
        if (!point.time) return '';
        return JSON.stringify([
          point.time,
          point.lat,
          point.lng,
          point.elevation
        ]);
      }

      function addSegment(result, coordinates, times, collectionState) {
        if (!Array.isArray(coordinates)) {
          fail('GEOJSON_TRACK_COORDINATES_INVALID', DtpI18n.t('import.track.coordinates'));
        }
        if (coordinates.length === 0) {
          fail('GEOJSON_TRACK_SEGMENT_EMPTY', DtpI18n.t('import.track.empty'));
        }
        if (times !== null && (!Array.isArray(times) || times.length !== coordinates.length)) {
          fail('GEOJSON_TRACK_TIME_SHAPE_INVALID', DtpI18n.t('import.track.times'));
        }
        if (result.length >= trackGeometry.MAX_SEGMENTS) {
          fail('TRACK_SEGMENT_LIMIT_EXCEEDED', DtpI18n.t('import.track.segments'));
        }
        if (collectionState.sourcePointCount + coordinates.length > collectionState.maxPoints) {
          fail(collectionState.limitCode, DtpI18n.t('import.track.points'));
        }
        collectionState.sourcePointCount += coordinates.length;
        const duplicateKeys = new Set();
        const points = [];
        coordinates.forEach(function(coordinate, index) {
          const point = normalizeCoordinate(coordinate);
          point.time = times === null ? '' : normalizeTime(times[index]);
          const key = collectionState.deduplicate ? duplicatePointKey(point) : '';
          if (key && duplicateKeys.has(key)) {
            collectionState.duplicatePointCount += 1;
            return;
          }
          if (key) duplicateKeys.add(key);
          points.push(point);
        });
        result.push({ index: result.length, points: points });
        collectionState.pointCount += points.length;
      }

      function appendFeatureSegments(result, feature, collectionState) {
        if (!isObject(feature) || !hasOwn(feature, 'type') || feature.type !== 'Feature'
            || !hasOwn(feature, 'geometry') || !hasOwn(feature, 'properties')
            || (feature.properties !== null && !isObject(feature.properties))) {
          fail('GEOJSON_TRACK_FEATURE_INVALID', DtpI18n.t('import.track.feature'));
        }
        const geometry = feature.geometry;
        const properties = feature.properties === null ? {} : feature.properties;
        if (geometry === null || (isObject(geometry) && hasOwn(geometry, 'type') && geometry.type === 'Point')) {
          fail('GEOJSON_TRACK_USE_PIN_IMPORT', DtpI18n.t('import.track.pins'));
        }
        if (!isObject(geometry) || !hasOwn(geometry, 'type')
            || (geometry.type !== 'LineString' && geometry.type !== 'MultiLineString')) {
          fail('GEOJSON_TRACK_GEOMETRY_UNSUPPORTED', DtpI18n.t('import.track.geometry'));
        }
        if (!hasOwn(geometry, 'coordinates')) {
          fail('GEOJSON_TRACK_COORDINATES_INVALID', DtpI18n.t('import.track.coordinates'));
        }
        if (!Array.isArray(geometry.coordinates)) {
          fail('GEOJSON_TRACK_COORDINATES_INVALID', DtpI18n.t('import.track.coordinates'));
        }
        if (geometry.coordinates.length === 0) {
          fail('GEOJSON_TRACK_SEGMENT_EMPTY', geometry.type === 'MultiLineString'
            ? DtpI18n.t('import.track.multi') : DtpI18n.t('import.track.empty'));
        }
        if (geometry.type === 'MultiLineString') {
          geometry.coordinates.forEach(function(coordinates) {
            if (!Array.isArray(coordinates)) {
              fail('GEOJSON_TRACK_COORDINATES_INVALID', DtpI18n.t('import.track.coordinates'));
            }
            if (coordinates.length === 0) {
              fail('GEOJSON_TRACK_SEGMENT_EMPTY', DtpI18n.t('import.track.empty'));
            }
          });
        }
        const times = timeExtension(properties, geometry);
        if (geometry.type === 'LineString') {
          addSegment(result, geometry.coordinates, times, collectionState);
        } else {
          geometry.coordinates.forEach(function(coordinates, index) {
            addSegment(
              result,
              coordinates,
              times === null ? null : times[index],
              collectionState
            );
          });
        }
      }

      function summaryFromTrack(track) {
        return {
          segmentCount: track.segmentCount,
          pointCount: track.pointCount,
          distanceMeters: track.distanceMeters,
          minElevation: track.minElevation,
          maxElevation: track.maxElevation,
          startTime: track.startTime,
          endTime: track.endTime,
          bounds: track.bounds
        };
      }

      function draftFromNormalized(track) {
        const draft = trackGeometry.cloneTrack(track);
        draft.summary = summaryFromTrack(draft);
        return draft;
      }

      function normalizeDraft(input) {
        try {
          return draftFromNormalized(trackGeometry.normalizeTrack(input));
        } catch (error) {
          if (error && error.code) throw error;
          fail('GEOJSON_TRACK_METADATA_INVALID', DtpI18n.t('import.track.metadata'));
        }
      }

      function readSource(input, options, collectionOptions) {
        const collection = geoJsonPinCore.parse(input);
        const segments = [];
        const collectionState = {
          maxPoints: collectionOptions.maxPoints,
          limitCode: collectionOptions.limitCode,
          deduplicate: collectionOptions.deduplicate === true,
          sourcePointCount: 0,
          pointCount: 0,
          duplicatePointCount: 0
        };
        collection.features.forEach(function(feature) {
          appendFeatureSegments(segments, feature, collectionState);
        });
        const sourceName = sourceNameFromOptions(options || {});
        const metadata = readMetadata(collection, collection.features[0], sourceName);
        return {
          sourceName: sourceName,
          metadata: metadata,
          segments: segments,
          sourcePointCount: collectionState.sourcePointCount,
          pointCount: collectionState.pointCount,
          duplicatePointCount: collectionState.duplicatePointCount
        };
      }

      function parse(input, options) {
        const source = readSource(input, options, {
          maxPoints: trackGeometry.MAX_POINTS,
          limitCode: 'TRACK_POINT_LIMIT_EXCEEDED',
          deduplicate: false
        });
        const normalized = normalizeDraft({
          id: 'geojson-track-parse',
          trackId: 'geojson-track-parse',
          revisionId: 'geojson-track-parse-revision',
          name: source.metadata.name,
          description: source.metadata.description,
          color: source.metadata.color,
          sourceType: 'geojson',
          sourceName: source.sourceName,
          segments: source.segments,
          visible: source.metadata.visible,
          lineStyle: source.metadata.lineStyle,
          lineWidth: source.metadata.lineWidth,
          orderIndex: 0
        });
        return {
          name: normalized.name,
          description: normalized.description,
          color: normalized.color,
          sourceType: 'geojson',
          sourceName: normalized.sourceName,
          segments: normalized.segments,
          visible: normalized.visible,
          lineStyle: normalized.lineStyle,
          lineWidth: normalized.lineWidth,
          summary: normalized.summary
        };
      }

      function fallbackId(prefix) {
        return prefix + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 12);
      }

      function createId(generator, prefix) {
        let value = '';
        try {
          value = text(generator()).trim();
        } catch (_error) {}
        return value || fallbackId(prefix);
      }

      function idGenerator(config) {
        return typeof config.generateId === 'function'
          ? config.generateId
          : function() {
            return typeof crypto !== 'undefined' && crypto
              && typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : '';
          };
      }

      function draftFromParsed(parsed, generator) {
        const trackId = createId(generator, 'track');
        let revisionId = createId(generator, 'revision');
        if (revisionId === trackId) revisionId = fallbackId('revision');
        return normalizeDraft({
          id: trackId,
          trackId: trackId,
          revisionId: revisionId,
          name: parsed.name,
          description: parsed.description,
          color: parsed.color,
          sourceType: 'geojson',
          sourceName: parsed.sourceName,
          segments: parsed.segments,
          visible: parsed.visible,
          lineStyle: parsed.lineStyle,
          lineWidth: parsed.lineWidth,
          orderIndex: 0
        });
      }

      function buildDraft(input, options) {
        const config = options || {};
        return draftFromParsed(parse(input, config), idGenerator(config));
      }

      function buildDraftBatch(input, options) {
        const config = options || {};
        const source = readSource(input, config, {
          maxPoints: MAX_SOURCE_POINTS,
          limitCode: 'GEOJSON_SOURCE_POINT_LIMIT_EXCEEDED',
          deduplicate: true
        });
        const transformed = batchTransform.transform(source.segments, {
          maxPoints: trackGeometry.MAX_POINTS,
          interruptionMs: INTERRUPTION_MS,
          compressionIntervals: COMPRESSION_INTERVAL_SECONDS,
          reduceOverflow: function(segments, maxPoints) {
            return shapeSimplifier.reduce(segments, maxPoints);
          }
        });
        if (transformed.parts.length > MAX_GENERATED_TRACKS) {
          fail(
            'GEOJSON_GENERATED_TRACK_LIMIT_EXCEEDED',
            DtpI18n.t('import.track.max')
          );
        }

        const templates = transformed.parts.map(function(segments, index) {
          return normalizeDraft({
            id: 'geojson-track-template-' + index,
            trackId: 'geojson-track-template-' + index,
            revisionId: 'geojson-track-template-revision-' + index,
            name: batchTransform.partName(
              source.metadata.name,
              index,
              transformed.parts.length
            ),
            description: source.metadata.description,
            color: source.metadata.color,
            sourceType: 'geojson',
            sourceName: source.sourceName,
            segments: segments,
            visible: source.metadata.visible,
            lineStyle: source.metadata.lineStyle,
            lineWidth: source.metadata.lineWidth,
            orderIndex: 0
          });
        });
        const generator = idGenerator(config);
        const drafts = templates.map(function(template) {
          return draftFromParsed(template, generator);
        });
        const stats = {
          sourcePointCount: source.sourcePointCount,
          pointCount: drafts.reduce(function(total, draft) {
            return total + draft.summary.pointCount;
          }, 0),
          duplicatePointCount: source.duplicatePointCount,
          interruptionCount: transformed.interruptionCount,
          timeCompressedPointCount: transformed.timeCompressedPointCount,
          shapeCompressedPointCount: transformed.overflowCompressedPointCount,
          compressedPointCount: transformed.compressedPointCount,
          generatedTrackCount: drafts.length,
          compressionIntervals: transformed.compressionIntervals.slice()
        };
        return {
          drafts: drafts,
          baseName: source.metadata.name,
          summary: batchTransform.aggregateSummaries(drafts),
          stats: stats,
          warnings: []
        };
      }

      function updateDraft(draft, patch) {
        const source = trackGeometry.toPersistableTrack(draft);
        const changes = isObject(patch) ? patch : {};
        ['name', 'description', 'color', 'visible', 'lineStyle'].forEach(function(key) {
          if (hasOwn(changes, key)) source[key] = changes[key];
        });
        return normalizeDraft(source);
      }

      function updateDraftBatch(batch, patch) {
        if (!isObject(batch) || !Array.isArray(batch.drafts) || !batch.drafts.length) {
          fail('GEOJSON_TRACK_METADATA_INVALID', DtpI18n.t('import.track.metadata'));
        }
        const changes = isObject(patch) ? patch : {};
        const rawBaseName = hasOwn(changes, 'name') ? changes.name : batch.baseName;
        if (typeof rawBaseName !== 'string' || !rawBaseName.trim()) {
          fail('GEOJSON_TRACK_METADATA_INVALID', DtpI18n.t('import.track.metadata'));
        }
        const baseName = rawBaseName.trim();
        const drafts = batch.drafts.map(function(draft, index) {
          const draftPatch = {
            name: batchTransform.partName(baseName, index, batch.drafts.length)
          };
          ['description', 'color', 'visible', 'lineStyle'].forEach(function(key) {
            if (hasOwn(changes, key)) draftPatch[key] = changes[key];
          });
          return updateDraft(draft, draftPatch);
        });
        return {
          drafts: drafts,
          baseName: baseName,
          summary: batchTransform.aggregateSummaries(drafts),
          stats: {
            sourcePointCount: batch.stats.sourcePointCount,
            pointCount: batch.stats.pointCount,
            duplicatePointCount: batch.stats.duplicatePointCount,
            interruptionCount: batch.stats.interruptionCount,
            timeCompressedPointCount: batch.stats.timeCompressedPointCount,
            shapeCompressedPointCount: batch.stats.shapeCompressedPointCount,
            compressedPointCount: batch.stats.compressedPointCount,
            generatedTrackCount: batch.stats.generatedTrackCount,
            compressionIntervals: batch.stats.compressionIntervals.slice()
          },
          warnings: []
        };
      }

      function toSavePayload(draft) {
        const normalized = trackGeometry.toPersistableTrack(draft);
        return {
          trackId: normalized.trackId,
          revisionId: normalized.revisionId,
          name: normalized.name,
          description: normalized.description,
          color: normalized.color,
          sourceType: normalized.sourceType,
          sourceName: normalized.sourceName,
          segments: normalized.segments,
          visible: normalized.visible,
          lineStyle: normalized.lineStyle,
          lineWidth: normalized.lineWidth
        };
      }

      function toSavePayloads(batch) {
        if (!isObject(batch) || !Array.isArray(batch.drafts) || !batch.drafts.length) {
          fail('GEOJSON_TRACK_METADATA_INVALID', DtpI18n.t('import.track.metadata'));
        }
        return batch.drafts.map(toSavePayload);
      }

      return {
        parse: parse,
        buildDraft: buildDraft,
        buildDraftBatch: buildDraftBatch,
        updateDraft: updateDraft,
        updateDraftBatch: updateDraftBatch,
        toSavePayload: toSavePayload,
        toSavePayloads: toSavePayloads
      };
    })(
      typeof GeoJsonPinInterchangeCore !== 'undefined' ? GeoJsonPinInterchangeCore : null,
      TrackGeometryCore,
      TrackBatchTransformCore,
      TrackShapeSimplificationCore,
      typeof PIN_COLORS !== 'undefined' ? PIN_COLORS : [{ hex: '#e53935' }]
    );

    const GpxTrackInterchangeCore = (function(trackGeometry, batchTransform, colors) {
      const MAX_GPX_TEXT_LENGTH = 5 * 1024 * 1024;
      const MAX_SOURCE_POINTS = 100000;
      const MAX_GENERATED_TRACKS = 20;
      const INTERRUPTION_MS = 4 * 60 * 60 * 1000;
      const COMPRESSION_INTERVAL_SECONDS = [1, 2, 3, 4, 5];
      const GPX_ERROR_BRAND = Symbol('GpxTrackInterchangeCoreError');
      const GPX_NAMESPACES = [
        '',
        'http://www.topografix.com/GPX/1/0',
        'http://www.topografix.com/GPX/1/1'
      ];
      const GPX_VERSIONS = ['1.0', '1.1'];
      const DECIMAL_RE = /^[+\-]?(?:\d+(?:\.\d*)?|\.\d+)$/;

      function fail(code, message) {
        const error = new Error(message);
        error.code = code;
        error[GPX_ERROR_BRAND] = true;
        throw error;
      }

      function isObject(value) {
        return !!value && typeof value === 'object' && !Array.isArray(value);
      }

      function hasOwn(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function elementChildren(node) {
        if (!node) return [];
        const source = node.children != null ? node.children : node.childNodes;
        if (!source || typeof source.length !== 'number') return [];
        return Array.prototype.filter.call(source, function(child) {
          return !!child && child.nodeType === 1;
        });
      }

      function directChildrenByLocalName(node, name) {
        return elementChildren(node).filter(function(child) {
          return child.localName === name
            && String(child.namespaceURI || '') === String(node.namespaceURI || '');
        });
      }

      function firstDirectChild(node, name) {
        const children = directChildrenByLocalName(node, name);
        return children.length ? children[0] : null;
      }

      function directText(node, name) {
        const child = firstDirectChild(node, name);
        return child ? String(child.textContent == null ? '' : child.textContent) : null;
      }

      function hasParserError(documentNode) {
        const root = documentNode && documentNode.documentElement;
        if (root && root.localName === 'parsererror') return true;
        if (!documentNode) return false;
        if (typeof documentNode.getElementsByTagName === 'function') {
          const errors = documentNode.getElementsByTagName('parsererror');
          if (errors && errors.length > 0) return true;
        }
        if (typeof documentNode.getElementsByTagNameNS === 'function') {
          const namespacedErrors = documentNode.getElementsByTagNameNS('*', 'parsererror');
          if (namespacedErrors && namespacedErrors.length > 0) return true;
        }
        return false;
      }

      function parseDocument(text, options) {
        let parser;
        if (hasOwn(options, 'parseXml')) {
          if (typeof options.parseXml !== 'function') {
            fail('GPX_INVALID_XML', DtpI18n.t('import.gpx.parse'));
          }
          parser = options.parseXml;
        } else {
          if (typeof DOMParser === 'undefined') {
            fail('GPX_INVALID_XML', DtpI18n.t('import.gpx.parse'));
          }
          parser = function(source) {
            return new DOMParser().parseFromString(source, 'application/xml');
          };
        }
        let documentNode;
        try {
          documentNode = parser(text);
        } catch (_error) {
          fail('GPX_INVALID_XML', DtpI18n.t('import.gpx.parse'));
        }
        try {
          if (!documentNode || hasParserError(documentNode) || !documentNode.documentElement) {
            fail('GPX_INVALID_XML', DtpI18n.t('import.gpx.parse'));
          }
          const root = documentNode.documentElement;
          if (root.localName !== 'gpx') {
            fail('GPX_INVALID_XML', DtpI18n.t('import.gpx.root'));
          }
          const namespace = String(root.namespaceURI || '');
          if (GPX_NAMESPACES.indexOf(namespace) === -1) {
            fail('GPX_NAMESPACE_UNSUPPORTED', DtpI18n.t('import.gpx.namespace'));
          }
          const version = typeof root.getAttribute === 'function' ? root.getAttribute('version') : null;
          if (GPX_VERSIONS.indexOf(version) === -1) {
            fail('GPX_VERSION_UNSUPPORTED', DtpI18n.t('import.gpx.version'));
          }
          const versionNamespace = version === '1.0'
            ? 'http://www.topografix.com/GPX/1/0' : 'http://www.topografix.com/GPX/1/1';
          if (namespace && namespace !== versionNamespace) {
            fail('GPX_NAMESPACE_UNSUPPORTED', DtpI18n.t('import.gpx.mismatch'));
          }
          return root;
        } catch (error) {
          if (error && error[GPX_ERROR_BRAND] === true) throw error;
          fail('GPX_INVALID_XML', DtpI18n.t('import.gpx.parse'));
        }
      }

      function preflight(text) {
        if (typeof text !== 'string') fail('GPX_INVALID_XML', DtpI18n.t('import.gpx.parse'));
        if (text.length > MAX_GPX_TEXT_LENGTH) {
          fail('GPX_TOO_LARGE', DtpI18n.t('import.gpx.large'));
        }
        if (text.indexOf('\u0000') !== -1) {
          fail('GPX_NUL_CHARACTER', DtpI18n.t('import.gpx.characters'));
        }
        if (/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(text)) {
          fail('GPX_DANGEROUS_XML', DtpI18n.t('import.gpx.xml'));
        }
        if (!text.replace(/^\uFEFF/, '').trim()) {
          fail('GPX_EMPTY', DtpI18n.t('import.gpx.empty'));
        }
      }

      function sourceNameFromOptions(options) {
        const raw = options && options.sourceName != null ? options.sourceName : '';
        if (typeof raw !== 'string' || /[\u0000-\u001f\u007f]/.test(raw)) {
          fail('GPX_SOURCE_NAME_INVALID', DtpI18n.t('import.track.filename'));
        }
        const normalized = raw.split(/[\\/]/).pop().trim();
        if (normalized.length > 200 || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(normalized)) {
          fail('GPX_SOURCE_NAME_INVALID', DtpI18n.t('import.track.filename'));
        }
        return normalized;
      }

      function filenameStem(sourceName) {
        return sourceName.replace(/\.gpx$/i, '').trim();
      }

      function decimal(value, code, message) {
        if (typeof value !== 'string') fail(code, message);
        const source = value.trim();
        if (!source || !DECIMAL_RE.test(source)) fail(code, message);
        const number = Number(source);
        if (!Number.isFinite(number)) fail(code, message);
        return number;
      }

      function pointFromElement(element) {
        const lat = decimal(
          typeof element.getAttribute === 'function' ? element.getAttribute('lat') : null,
          'GPX_POINT_COORDINATES_INVALID',
          DtpI18n.t('import.gpx.point')
        );
        const lng = decimal(
          typeof element.getAttribute === 'function' ? element.getAttribute('lon') : null,
          'GPX_POINT_COORDINATES_INVALID',
          DtpI18n.t('import.gpx.point')
        );
        if (lat < -90 || lat > 90 || lng < -180 || lng > 180) {
          fail('GPX_POINT_COORDINATES_INVALID', DtpI18n.t('import.gpx.point'));
        }
        const elevationElements = directChildrenByLocalName(element, 'ele');
        if (elevationElements.length > 1) {
          fail('GPX_POINT_ELEVATION_INVALID', DtpI18n.t('import.gpx.height'));
        }
        const elevation = elevationElements.length
          ? decimal(String(elevationElements[0].textContent == null ? '' : elevationElements[0].textContent),
            'GPX_POINT_ELEVATION_INVALID', DtpI18n.t('import.gpx.height'))
          : null;
        const timeElements = directChildrenByLocalName(element, 'time');
        if (timeElements.length > 1) {
          fail('GPX_POINT_TIME_INVALID', DtpI18n.t('import.gpx.timestamp'));
        }
        let time = '';
        if (timeElements.length) {
          const source = String(timeElements[0].textContent == null ? '' : timeElements[0].textContent).trim();
          if (!source) fail('GPX_POINT_TIME_INVALID', DtpI18n.t('import.gpx.timestamp'));
          try {
            time = trackGeometry.normalizeTime(source);
          } catch (_error) {
            fail('GPX_POINT_TIME_INVALID', DtpI18n.t('import.gpx.timestamp'));
          }
        }
        return { lat: lat, lng: lng, elevation: elevation, time: time };
      }

      function duplicatePointKey(point) {
        if (!point.time) return '';
        return [
          point.time,
          point.lat,
          point.lng,
          point.elevation === null ? 'null' : point.elevation
        ].join('|');
      }

      function appendSegment(segments, pointElements, stats, options) {
        const config = options || {};
        const maxPoints = Number.isInteger(config.maxPoints)
          ? config.maxPoints : trackGeometry.MAX_POINTS;
        if (segments.length >= trackGeometry.MAX_SEGMENTS) {
          fail('TRACK_SEGMENT_LIMIT_EXCEEDED', DtpI18n.t('import.track.segments'));
        }
        if (stats.sourcePointCount + pointElements.length > maxPoints) {
          fail(
            config.limitCode || 'TRACK_POINT_LIMIT_EXCEEDED',
            DtpI18n.t('import.gpx.points')
          );
        }
        stats.sourcePointCount += pointElements.length;
        const seen = new Set();
        const points = pointElements.map(pointFromElement).filter(function(point) {
          const key = config.deduplicate === true ? duplicatePointKey(point) : '';
          if (!key || !seen.has(key)) {
            if (key) seen.add(key);
            return true;
          }
          stats.duplicatePointCount += 1;
          return false;
        });
        points.forEach(function(point) {
          if (point.time) stats.timedPointCount += 1;
          if (point.elevation !== null) stats.elevatedPointCount += 1;
        });
        stats.pointCount += points.length;
        segments.push({ index: segments.length, points: points });
      }

      function collectSegments(root, options) {
        const segments = [];
        const stats = {
          trackElementCount: 0,
          routeElementCount: 0,
          segmentCount: 0,
          pointCount: 0,
          sourcePointCount: 0,
          duplicatePointCount: 0,
          timedPointCount: 0,
          elevatedPointCount: 0,
          ignoredWaypointCount: 0,
          ignoredEmptySegmentCount: 0
        };
        let firstAdoptedSource = null;
        elementChildren(root).forEach(function(child) {
          if (String(child.namespaceURI || '') !== String(root.namespaceURI || '')) return;
          if (child.localName === 'wpt') {
            stats.ignoredWaypointCount += 1;
            return;
          }
          if (child.localName === 'trk') {
            stats.trackElementCount += 1;
            const segmentElements = directChildrenByLocalName(child, 'trkseg');
            if (!segmentElements.length) {
              stats.ignoredEmptySegmentCount += 1;
              return;
            }
            let adopted = false;
            segmentElements.forEach(function(segmentElement) {
              const points = directChildrenByLocalName(segmentElement, 'trkpt');
              if (!points.length) {
                stats.ignoredEmptySegmentCount += 1;
                return;
              }
              appendSegment(segments, points, stats, options);
              adopted = true;
            });
            if (adopted && !firstAdoptedSource) firstAdoptedSource = child;
            return;
          }
          if (child.localName === 'rte') {
            stats.routeElementCount += 1;
            const points = directChildrenByLocalName(child, 'rtept');
            if (!points.length) {
              stats.ignoredEmptySegmentCount += 1;
              return;
            }
            appendSegment(segments, points, stats, options);
            if (!firstAdoptedSource) firstAdoptedSource = child;
          }
        });
        if (!segments.length) fail('GPX_TRACK_REQUIRED', DtpI18n.t('import.gpx.required'));
        stats.segmentCount = segments.length;
        return { segments: segments, stats: stats, firstAdoptedSource: firstAdoptedSource };
      }

      function trimmedName(value) {
        if (value === null) return '';
        return value.trim();
      }

      function descriptionValue(primary, secondary, tertiary) {
        if (primary !== null) return primary;
        if (secondary !== null) return secondary;
        return tertiary === null ? '' : tertiary;
      }

      function readMetadata(root, firstAdoptedSource, sourceName) {
        const metadata = firstDirectChild(root, 'metadata');
        const name = trimmedName(metadata ? directText(metadata, 'name') : null)
          || trimmedName(directText(root, 'name'))
          || trimmedName(firstAdoptedSource ? directText(firstAdoptedSource, 'name') : null)
          || filenameStem(sourceName)
          || 'GPX track';
        const description = descriptionValue(
          metadata ? directText(metadata, 'desc') : null,
          directText(root, 'desc'),
          firstAdoptedSource ? directText(firstAdoptedSource, 'desc') : null
        );
        if (name.length > 100 || description.length > 400) {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.metadata'));
        }
        return { name: name, description: description };
      }

      function buildWarnings(stats) {
        const warnings = [];
        if (stats.ignoredWaypointCount) {
          warnings.push({ code: 'GPX_WAYPOINTS_IGNORED', count: stats.ignoredWaypointCount });
        }
        if (stats.ignoredEmptySegmentCount) {
          warnings.push({ code: 'GPX_EMPTY_SEGMENTS_IGNORED', count: stats.ignoredEmptySegmentCount });
        }
        const withoutTime = stats.pointCount - stats.timedPointCount;
        if (withoutTime) warnings.push({ code: 'GPX_POINTS_WITHOUT_TIME', count: withoutTime });
        const withoutElevation = stats.pointCount - stats.elevatedPointCount;
        if (withoutElevation) warnings.push({ code: 'GPX_POINTS_WITHOUT_ELEVATION', count: withoutElevation });
        return warnings;
      }

      function summaryFromTrack(track) {
        return {
          segmentCount: track.segmentCount,
          pointCount: track.pointCount,
          distanceMeters: track.distanceMeters,
          minElevation: track.minElevation,
          maxElevation: track.maxElevation,
          startTime: track.startTime,
          endTime: track.endTime,
          bounds: track.bounds
        };
      }

      function cloneStats(stats) {
        const keys = [
          'trackElementCount', 'routeElementCount', 'segmentCount', 'pointCount',
          'timedPointCount', 'elevatedPointCount', 'ignoredWaypointCount', 'ignoredEmptySegmentCount'
        ];
        if (!isObject(stats)) fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.result'));
        const result = {};
        keys.forEach(function(key) {
          if (!Number.isInteger(stats[key]) || stats[key] < 0) {
            fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.result'));
          }
          result[key] = stats[key];
        });
        return result;
      }

      function cloneWarnings(warnings) {
        const allowed = [
          'GPX_WAYPOINTS_IGNORED', 'GPX_EMPTY_SEGMENTS_IGNORED',
          'GPX_POINTS_WITHOUT_TIME', 'GPX_POINTS_WITHOUT_ELEVATION'
        ];
        if (!Array.isArray(warnings)) fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.result'));
        return warnings.map(function(warning) {
          if (!isObject(warning) || allowed.indexOf(warning.code) === -1
              || !Number.isInteger(warning.count) || warning.count < 1) {
            fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.result'));
          }
          return { code: warning.code, count: warning.count };
        });
      }

      function normalizeDraft(input, stats, warnings) {
        let track;
        try {
          track = trackGeometry.normalizeTrack(input);
        } catch (error) {
          if (error && error.code) throw error;
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.metadata'));
        }
        if (track.sourceType !== 'gpx') {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.metadata'));
        }
        track.summary = summaryFromTrack(track);
        track.stats = cloneStats(stats);
        track.warnings = cloneWarnings(warnings);
        return track;
      }

      function readSource(text, options, collectionOptions) {
        const config = options || {};
        preflight(text);
        const root = parseDocument(text, config);
        let sourceName;
        let collected;
        let metadata;
        try {
          sourceName = sourceNameFromOptions(config);
          collected = collectSegments(root, collectionOptions);
          metadata = readMetadata(root, collected.firstAdoptedSource, sourceName);
        } catch (error) {
          if (error && error[GPX_ERROR_BRAND] === true) throw error;
          fail('GPX_INVALID_XML', DtpI18n.t('import.gpx.parse'));
        }
        return {
          sourceName: sourceName,
          collected: collected,
          metadata: metadata
        };
      }

      function parsedFromSource(source) {
        let normalized;
        try {
          normalized = trackGeometry.normalizeTrack({
            id: 'gpx-track-parse',
            trackId: 'gpx-track-parse',
            revisionId: 'gpx-track-parse-revision',
            name: source.metadata.name,
            description: source.metadata.description,
            color: colors[0] && colors[0].hex,
            sourceType: 'gpx',
            sourceName: source.sourceName,
            segments: source.collected.segments,
            visible: true,
            lineStyle: 'solid',
            lineWidth: 4,
            orderIndex: 0
          });
        } catch (_error) {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.metadata'));
        }
        return {
          name: normalized.name,
          description: normalized.description,
          color: normalized.color,
          sourceType: 'gpx',
          sourceName: normalized.sourceName,
          segments: normalized.segments,
          visible: normalized.visible,
          lineStyle: normalized.lineStyle,
          lineWidth: normalized.lineWidth,
          stats: cloneStats(source.collected.stats),
          warnings: cloneWarnings(buildWarnings(source.collected.stats))
        };
      }

      function statsForSegments(sourceStats, segments) {
        let timedPointCount = 0;
        let elevatedPointCount = 0;
        segments.forEach(function(segment) {
          segment.points.forEach(function(point) {
            if (point.time) timedPointCount += 1;
            if (point.elevation !== null) elevatedPointCount += 1;
          });
        });
        return {
          trackElementCount: sourceStats.trackElementCount,
          routeElementCount: sourceStats.routeElementCount,
          segmentCount: segments.length,
          pointCount: batchTransform.countPoints(segments),
          timedPointCount: timedPointCount,
          elevatedPointCount: elevatedPointCount,
          ignoredWaypointCount: sourceStats.ignoredWaypointCount,
          ignoredEmptySegmentCount: sourceStats.ignoredEmptySegmentCount
        };
      }

      function selectEvenly(values, count) {
        if (count >= values.length) return values.slice();
        if (count <= 0) return [];
        return Array.from({ length: count }, function(_unused, slot) {
          return values[Math.floor(slot * values.length / count)];
        });
      }

      function reduceUntimedPoints(segments) {
        const mandatory = new Set();
        const optional = [];
        segments.forEach(function(segment) {
          segment.points.forEach(function(point, index) {
            if (point.time || index === 0 || index === segment.points.length - 1) {
              mandatory.add(point);
            } else {
              optional.push(point);
            }
          });
        });
        if (mandatory.size > trackGeometry.MAX_POINTS) {
          return batchTransform.cloneSegments(segments);
        }
        const optionalCount = Math.min(
          optional.length,
          trackGeometry.MAX_POINTS - mandatory.size
        );
        const retained = new Set(selectEvenly(optional, optionalCount));
        mandatory.forEach(function(point) { retained.add(point); });
        return segments.map(function(segment, index) {
          return {
            index: index,
            points: segment.points.filter(function(point) { return retained.has(point); })
          };
        }).filter(function(segment) { return segment.points.length > 0; });
      }

      function parse(text, options) {
        return parsedFromSource(readSource(text, options, {
          maxPoints: trackGeometry.MAX_POINTS,
          deduplicate: false
        }));
      }

      function fallbackId(prefix) {
        return prefix + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 12);
      }

      function createId(generator, prefix) {
        let value = '';
        try {
          value = String(generator() || '').trim();
        } catch (_error) {}
        return value || fallbackId(prefix);
      }

      function idGenerator(config) {
        return typeof config.generateId === 'function'
          ? config.generateId
          : function() {
            return typeof crypto !== 'undefined' && crypto
              && typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : '';
          };
      }

      function draftFromParsed(parsed, generator) {
        const trackId = createId(generator, 'track');
        let revisionId = createId(generator, 'revision');
        if (revisionId === trackId) revisionId = fallbackId('revision');
        return normalizeDraft({
          id: trackId,
          trackId: trackId,
          revisionId: revisionId,
          name: parsed.name,
          description: parsed.description,
          color: parsed.color,
          sourceType: 'gpx',
          sourceName: parsed.sourceName,
          segments: parsed.segments,
          visible: parsed.visible,
          lineStyle: parsed.lineStyle,
          lineWidth: parsed.lineWidth,
          orderIndex: 0
        }, parsed.stats, parsed.warnings);
      }

      function buildDraft(text, options) {
        const config = options || {};
        const parsed = parse(text, config);
        return draftFromParsed(parsed, idGenerator(config));
      }

      function buildDraftBatch(text, options) {
        const config = options || {};
        const source = readSource(text, config, {
          maxPoints: MAX_SOURCE_POINTS,
          deduplicate: true,
          limitCode: 'GPX_SOURCE_POINT_LIMIT_EXCEEDED'
        });
        const transformStats = {
          sourcePointCount: source.collected.stats.sourcePointCount,
          pointCount: 0,
          duplicatePointCount: source.collected.stats.duplicatePointCount,
          interruptionCount: 0,
          compressedPointCount: 0,
          generatedTrackCount: 0,
          compressionIntervals: []
        };
        const transformed = batchTransform.transform(source.collected.segments, {
          maxPoints: trackGeometry.MAX_POINTS,
          interruptionMs: INTERRUPTION_MS,
          compressionIntervals: COMPRESSION_INTERVAL_SECONDS,
          reduceOverflow: function(segments) {
            return reduceUntimedPoints(segments);
          }
        });
        const parts = transformed.parts;
        transformStats.interruptionCount = transformed.interruptionCount;
        transformStats.compressedPointCount = transformed.compressedPointCount;
        transformStats.compressionIntervals = transformed.compressionIntervals.slice();
        if (!parts.length) fail('GPX_TRACK_REQUIRED', DtpI18n.t('import.gpx.required'));
        if (parts.length > MAX_GENERATED_TRACKS) {
          fail('GPX_GENERATED_TRACK_LIMIT_EXCEEDED', DtpI18n.t('import.gpx.max'));
        }
        const generator = idGenerator(config);
        const drafts = parts.map(function(segments, index) {
          const partStats = statsForSegments(source.collected.stats, segments);
          return draftFromParsed({
            name: batchTransform.partName(source.metadata.name, index, parts.length),
            description: source.metadata.description,
            color: colors[0] && colors[0].hex,
            sourceType: 'gpx',
            sourceName: source.sourceName,
            segments: segments,
            visible: true,
            lineStyle: 'solid',
            lineWidth: 4,
            stats: partStats,
            warnings: buildWarnings(partStats)
          }, generator);
        });
        transformStats.pointCount = drafts.reduce(function(total, draft) {
          return total + draft.summary.pointCount;
        }, 0);
        transformStats.generatedTrackCount = drafts.length;
        const aggregateStats = statsForSegments(
          source.collected.stats,
          parts.reduce(function(all, segments) { return all.concat(segments); }, [])
        );
        return {
          drafts: drafts,
          baseName: source.metadata.name,
          summary: batchTransform.aggregateSummaries(drafts),
          stats: transformStats,
          warnings: cloneWarnings(buildWarnings(aggregateStats))
        };
      }

      function updateDraftBatch(batch, patch) {
        if (!isObject(batch) || !Array.isArray(batch.drafts) || !batch.drafts.length) {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.result'));
        }
        const changes = isObject(patch) ? patch : {};
        const rawBaseName = hasOwn(changes, 'name') ? changes.name : batch.baseName;
        if (typeof rawBaseName !== 'string' || !rawBaseName.trim()) {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.metadata'));
        }
        const baseName = rawBaseName.trim();
        const drafts = batch.drafts.map(function(draft, index) {
          const partPatch = {};
          ['description', 'color', 'visible', 'lineStyle'].forEach(function(key) {
            if (hasOwn(changes, key)) partPatch[key] = changes[key];
          });
          partPatch.name = batchTransform.partName(baseName, index, batch.drafts.length);
          return updateDraft(draft, partPatch);
        });
        return {
          drafts: drafts,
          baseName: baseName,
          summary: batchTransform.aggregateSummaries(drafts),
          stats: {
            sourcePointCount: batch.stats.sourcePointCount,
            pointCount: batch.stats.pointCount,
            duplicatePointCount: batch.stats.duplicatePointCount,
            interruptionCount: batch.stats.interruptionCount,
            compressedPointCount: batch.stats.compressedPointCount,
            generatedTrackCount: batch.stats.generatedTrackCount,
            compressionIntervals: batch.stats.compressionIntervals.slice()
          },
          warnings: cloneWarnings(batch.warnings)
        };
      }

      function toSavePayloads(batch) {
        if (!isObject(batch) || !Array.isArray(batch.drafts) || !batch.drafts.length) {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.result'));
        }
        return batch.drafts.map(toSavePayload);
      }

      function updateDraft(draft, patch) {
        let source;
        try {
          source = trackGeometry.toPersistableTrack(draft);
        } catch (_error) {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.metadata'));
        }
        source.orderIndex = 0;
        const changes = isObject(patch) ? patch : {};
        ['name', 'description', 'color', 'visible', 'lineStyle'].forEach(function(key) {
          if (hasOwn(changes, key)) source[key] = changes[key];
        });
        return normalizeDraft(source, draft.stats, draft.warnings);
      }

      function toSavePayload(draft) {
        let normalized;
        try {
          normalized = trackGeometry.toPersistableTrack(draft);
        } catch (_error) {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.metadata'));
        }
        if (normalized.sourceType !== 'gpx') {
          fail('GPX_METADATA_INVALID', DtpI18n.t('import.gpx.metadata'));
        }
        return {
          trackId: normalized.trackId,
          revisionId: normalized.revisionId,
          name: normalized.name,
          description: normalized.description,
          color: normalized.color,
          sourceType: normalized.sourceType,
          sourceName: normalized.sourceName,
          segments: normalized.segments,
          visible: normalized.visible,
          lineStyle: normalized.lineStyle,
          lineWidth: normalized.lineWidth
        };
      }

      return {
        MAX_GPX_TEXT_LENGTH: MAX_GPX_TEXT_LENGTH,
        parse: parse,
        buildDraft: buildDraft,
        buildDraftBatch: buildDraftBatch,
        updateDraft: updateDraft,
        updateDraftBatch: updateDraftBatch,
        toSavePayload: toSavePayload,
        toSavePayloads: toSavePayloads
      };
    })(
      TrackGeometryCore,
      TrackBatchTransformCore,
      typeof PIN_COLORS !== 'undefined' ? PIN_COLORS : [{ hex: '#e53935' }]
    );

    function createTrackFileImportAdapter(config) {
      const adapterConfig = config || {};
      const acceptedMimeTypes = Array.isArray(adapterConfig.acceptedMimeTypes)
        ? adapterConfig.acceptedMimeTypes.slice() : [];

      function adapterText(value) {
        return value == null ? '' : String(value);
      }

      function adapterError(code) {
        const error = new Error(code);
        error.code = code;
        return error;
      }

      function validateFile(file) {
        let name = '';
        let type = '';
        let size = NaN;
        try {
          name = adapterText(file && file.name).trim();
          type = adapterText(file && file.type).trim().toLowerCase();
          size = file && file.size;
        } catch (_error) {
          throw adapterError(adapterConfig.fileTypeErrorCode);
        }
        const extensionAccepted = !!name && adapterConfig.extensionPattern.test(name);
        const mimeAccepted = acceptedMimeTypes.indexOf(type) !== -1;
        if (!file || (!extensionAccepted && !mimeAccepted)) {
          throw adapterError(adapterConfig.fileTypeErrorCode);
        }
        if (typeof size !== 'number' || !Number.isFinite(size)
            || size < 0 || size > adapterConfig.maxFileBytes) {
          throw adapterError(adapterConfig.fileSizeErrorCode);
        }
        if (typeof file.text !== 'function') throw adapterError(adapterConfig.fileReadErrorCode);
        return name.split(/[\\/]/).pop() || '';
      }

      return Object.freeze({
        kind: adapterConfig.kind,
        label: adapterConfig.label,
        validateFile: validateFile,
        buildBatch: function(contents, options) {
          if (typeof adapterConfig.core.buildDraftBatch === 'function') {
            return adapterConfig.core.buildDraftBatch(contents, options);
          }
          const draft = adapterConfig.core.buildDraft(contents, options);
          return {
            drafts: [draft],
            baseName: draft.name,
            summary: draft.summary,
            stats: draft.stats || null,
            warnings: Array.isArray(draft.warnings) ? draft.warnings.slice() : []
          };
        },
        updateBatch: function(batch, patch) {
          if (typeof adapterConfig.core.updateDraftBatch === 'function') {
            return adapterConfig.core.updateDraftBatch(batch, patch);
          }
          const draft = adapterConfig.core.updateDraft(batch.drafts[0], patch);
          return {
            drafts: [draft],
            baseName: draft.name,
            summary: draft.summary,
            stats: draft.stats || null,
            warnings: Array.isArray(draft.warnings) ? draft.warnings.slice() : []
          };
        },
        toSavePayloads: function(batch) {
          if (typeof adapterConfig.core.toSavePayloads === 'function') {
            return adapterConfig.core.toSavePayloads(batch);
          }
          return [adapterConfig.core.toSavePayload(batch.drafts[0])];
        },
        safeImportMessage: adapterConfig.safeImportMessage,
        get previewTitle() { return DtpI18n.t(adapterConfig.previewTitle); },
        operationStatusId: adapterConfig.operationStatusId,
        operationErrorId: adapterConfig.operationErrorId,
        get loadingLabel() { return DtpI18n.t(adapterConfig.loadingLabel); },
        get savingLabel() { return DtpI18n.t(adapterConfig.savingLabel); },
        get idleLabel() { return DtpI18n.t(adapterConfig.idleLabel); },
        get loadedMessage() { return DtpI18n.t(adapterConfig.loadedMessage); },
        get unavailableMessage() { return DtpI18n.t(adapterConfig.unavailableMessage); },
        get activeMessage() { return DtpI18n.t(adapterConfig.activeMessage); },
        renderStats: adapterConfig.renderStats,
        renderWarnings: adapterConfig.renderWarnings,
        fileReadErrorCode: adapterConfig.fileReadErrorCode,
        fileErrorPrefix: adapterConfig.fileErrorPrefix
      });
    }

    function safeGeoJsonTrackImportMessage(error) {
      const code = String(error && error.code || '');
      if (code === 'GEOJSON_FILE_TYPE_INVALID') return DtpI18n.t('import.geo.file');
      if (code === 'GEOJSON_FILE_TOO_LARGE') return DtpI18n.t('import.track.size');
      if (code === 'GEOJSON_FILE_READ_FAILED') return DtpI18n.t('import.geo.read');
      if (code === 'IMPORT_ITEM_LIMIT_EXCEEDED') return DtpI18n.t('import.geo.limit');
      if (code === 'GEOJSON_FEATURES_REQUIRED') return DtpI18n.t('import.geo.required');
      if (code === 'GEOJSON_SCHEMA_VERSION_UNSUPPORTED') return DtpI18n.t('import.geo.version');
      if (code === 'GEOJSON_UNSUPPORTED_CRS') return DtpI18n.t('import.geo.crs');
      if (code === 'GEOJSON_INVALID_JSON') return DtpI18n.t('import.geo.syntax');
      if (code === 'GEOJSON_FEATURE_COLLECTION_REQUIRED') return DtpI18n.t('import.geo.collection');
      if (code === 'GEOJSON_TRACK_USE_PIN_IMPORT') return DtpI18n.t('import.track.point');
      if (code === 'GEOJSON_TRACK_GEOMETRY_UNSUPPORTED') return DtpI18n.t('import.track.route');
      if (code === 'TRACK_SEGMENT_LIMIT_EXCEEDED') return DtpI18n.t('import.track.segmentLimit');
      if (code === 'TRACK_POINT_LIMIT_EXCEEDED') return DtpI18n.t('import.track.pointLimit');
      if (code === 'GEOJSON_SOURCE_POINT_LIMIT_EXCEEDED') {
        return DtpI18n.t('import.track.sourceLimit');
      }
      if (code === 'GEOJSON_GENERATED_TRACK_LIMIT_EXCEEDED') {
        return DtpI18n.t('import.track.routeLimit');
      }
      if (code === 'GEOJSON_TRACK_TIME_CONFLICT') return DtpI18n.t('import.track.timeConflict');
      if (code === 'GEOJSON_TRACK_TIME_SHAPE_INVALID') return DtpI18n.t('import.track.times');
      if (code === 'GEOJSON_TRACK_TIME_INVALID') return DtpI18n.t('import.track.zone');
      return DtpI18n.t('import.track.invalid');
    }

    function safeGpxTrackImportMessage(error) {
      const code = String(error && error.code || '');
      const messages = {
        GPX_FILE_TYPE_INVALID: DtpI18n.t('import.gpx.file'),
        GPX_FILE_TOO_LARGE: DtpI18n.t('import.gpx.size'),
        GPX_FILE_READ_FAILED: DtpI18n.t('import.gpx.read'),
        GPX_EMPTY: DtpI18n.t('import.gpx.empty'),
        GPX_NUL_CHARACTER: DtpI18n.t('import.gpx.characters'),
        GPX_DANGEROUS_XML: DtpI18n.t('import.gpx.unsafe'),
        GPX_TOO_LARGE: DtpI18n.t('import.gpx.content'),
        GPX_INVALID_XML: DtpI18n.t('import.gpx.syntax'),
        GPX_NAMESPACE_UNSUPPORTED: DtpI18n.t('import.gpx.format'),
        GPX_VERSION_UNSUPPORTED: DtpI18n.t('import.gpx.unsupported'),
        GPX_SOURCE_NAME_INVALID: DtpI18n.t('import.gpx.filename'),
        GPX_POINT_COORDINATES_INVALID: DtpI18n.t('import.gpx.coordinates'),
        GPX_POINT_ELEVATION_INVALID: DtpI18n.t('import.gpx.elevation'),
        GPX_POINT_TIME_INVALID: DtpI18n.t('import.gpx.zone'),
        GPX_TRACK_REQUIRED: DtpI18n.t('import.gpx.routes'),
        GPX_METADATA_INVALID: DtpI18n.t('import.gpx.route'),
        GPX_SOURCE_POINT_LIMIT_EXCEEDED: DtpI18n.t('import.gpx.sourceLimit'),
        GPX_GENERATED_TRACK_LIMIT_EXCEEDED: DtpI18n.t('import.gpx.routeLimit'),
        TRACK_SEGMENT_LIMIT_EXCEEDED: DtpI18n.t('import.track.segmentLimit'),
        TRACK_POINT_LIMIT_EXCEEDED: DtpI18n.t('import.track.pointLimit')
      };
      return messages[code] || DtpI18n.t('import.gpx.invalid');
    }

    const GeoJsonTrackImportAdapter = createTrackFileImportAdapter({
      kind: 'geojson', label: 'GeoJSON', core: GeoJsonTrackInterchangeCore,
      maxFileBytes: 5 * 1024 * 1024,
      extensionPattern: /\.(?:geojson|json)$/i,
      acceptedMimeTypes: ['application/geo+json', 'application/json'],
      fileTypeErrorCode: 'GEOJSON_FILE_TYPE_INVALID',
      fileSizeErrorCode: 'GEOJSON_FILE_TOO_LARGE',
      fileReadErrorCode: 'GEOJSON_FILE_READ_FAILED', fileErrorPrefix: 'GEOJSON_FILE_',
      safeImportMessage: safeGeoJsonTrackImportMessage,
      previewTitle: 'import.track.preview',
      operationStatusId: 'geojson-track-operation-status',
      operationErrorId: 'geojson-track-operation-error',
      loadingLabel: 'import.track.loading',
      savingLabel: 'import.track.saving', idleLabel: 'import.track.idle',
      loadedMessage: 'import.track.loaded',
      unavailableMessage: 'import.track.edit',
      activeMessage: 'import.track.close',
      renderStats: function(subject) {
        const stats = subject && subject.stats || {};
        let rendered = DtpI18n.t('import.track.geoStats', {
          sourcePointCount: Number(stats.sourcePointCount || 0),
          pointCount: Number(stats.pointCount || 0),
          duplicatePointCount: Number(stats.duplicatePointCount || 0),
          interruptionCount: Number(stats.interruptionCount || 0),
          timeCompressedPointCount: Number(stats.timeCompressedPointCount || 0),
          shapeCompressedPointCount: Number(stats.shapeCompressedPointCount || 0),
          generatedTrackCount: Number(stats.generatedTrackCount || 0)
        });
        const intervals = Array.isArray(stats.compressionIntervals)
          ? stats.compressionIntervals.filter(function(value, index, values) {
            return values.indexOf(value) === index;
          }) : [];
        if (intervals.length) rendered += ' / ' + DtpI18n.t('import.track.interval', { intervals: intervals.join(DtpI18n.t('import.track.separator')) });
        return rendered;
      },
      renderWarnings: function() { return []; }
    });

    const GpxTrackImportAdapter = createTrackFileImportAdapter({
      kind: 'gpx', label: 'GPX', core: GpxTrackInterchangeCore,
      maxFileBytes: 5 * 1024 * 1024,
      extensionPattern: /\.gpx$/i,
      acceptedMimeTypes: ['application/gpx+xml', 'application/xml', 'text/xml'],
      fileTypeErrorCode: 'GPX_FILE_TYPE_INVALID', fileSizeErrorCode: 'GPX_FILE_TOO_LARGE',
      fileReadErrorCode: 'GPX_FILE_READ_FAILED', fileErrorPrefix: 'GPX_FILE_',
      safeImportMessage: safeGpxTrackImportMessage,
      previewTitle: 'import.track.preview',
      operationStatusId: 'gpx-track-operation-status', operationErrorId: 'gpx-track-operation-error',
      loadingLabel: 'import.gpx.loading', savingLabel: 'import.gpx.saving',
      idleLabel: 'import.gpx.idle', loadedMessage: 'import.gpx.loaded',
      unavailableMessage: 'import.gpx.edit',
      activeMessage: 'import.gpx.close',
      renderStats: function(subject) {
        const batch = subject && Array.isArray(subject.drafts) ? subject : null;
        const sourceStats = batch && batch.drafts.length ? batch.drafts[0].stats : subject && subject.stats;
        const stats = Object.assign({}, sourceStats || {});
        if (batch) {
          stats.timedPointCount = batch.drafts.reduce(function(total, draft) {
            return total + Number(draft && draft.stats && draft.stats.timedPointCount || 0);
          }, 0);
          stats.elevatedPointCount = batch.drafts.reduce(function(total, draft) {
            return total + Number(draft && draft.stats && draft.stats.elevatedPointCount || 0);
          }, 0);
        }
        let rendered = DtpI18n.t('import.track.stats', {
          trackElementCount: Number(stats.trackElementCount || 0),
          routeElementCount: Number(stats.routeElementCount || 0),
          timedPointCount: Number(stats.timedPointCount || 0),
          elevatedPointCount: Number(stats.elevatedPointCount || 0),
          ignoredWaypointCount: Number(stats.ignoredWaypointCount || 0),
          ignoredEmptySegmentCount: Number(stats.ignoredEmptySegmentCount || 0)
        });
        if (batch) {
          const transformed = batch.stats || {};
          rendered += '\n' + DtpI18n.t('import.track.compression', {
            sourcePointCount: Number(transformed.sourcePointCount || 0),
            pointCount: Number(transformed.pointCount || 0),
            duplicatePointCount: Number(transformed.duplicatePointCount || 0),
            interruptionCount: Number(transformed.interruptionCount || 0),
            compressedPointCount: Number(transformed.compressedPointCount || 0),
            generatedTrackCount: Number(transformed.generatedTrackCount || 0)
          });
          const intervals = Array.isArray(transformed.compressionIntervals)
            ? transformed.compressionIntervals.filter(function(value, index, values) {
              return values.indexOf(value) === index;
            }) : [];
          if (intervals.length) rendered += ' / ' + DtpI18n.t('import.track.interval', { intervals: intervals.join(DtpI18n.t('import.track.separator')) });
        }
        return rendered;
      },
      renderWarnings: function(subject) {
        const messages = {
          GPX_WAYPOINTS_IGNORED: function(count) { return DtpI18n.t('import.gpx.ignored', { count: count }); },
          GPX_EMPTY_SEGMENTS_IGNORED: function(count) { return DtpI18n.t('import.gpx.emptySegment', { count: count }); },
          GPX_POINTS_WITHOUT_TIME: function(count) { return DtpI18n.t('import.gpx.untimed', { count: count }); },
          GPX_POINTS_WITHOUT_ELEVATION: function(count) { return DtpI18n.t('import.gpx.flat', { count: count }); }
        };
        return (Array.isArray(subject && subject.warnings) ? subject.warnings : []).map(function(warning) {
          const render = warning && messages[warning.code];
          const count = Number(warning && warning.count);
          return render && Number.isFinite(count) && count > 0 ? render(count) : '';
        }).filter(Boolean);
      }
    });

    const TrackFileImportUI = (function(colors) {
      const MAX_SAVED_TRACKS = 100;
      const EDIT_IDS = [
        'track-import-preview-name', 'track-import-preview-description',
        'track-import-preview-color', 'track-import-preview-line-style',
        'track-import-preview-visible'
      ];

      function text(value) {
        return value == null ? '' : String(value);
      }

      function hasOwn(value, key) {
        return !!value && Object.prototype.hasOwnProperty.call(value, key);
      }

      function codedError(code) {
        const error = new Error(code);
        error.code = code;
        return error;
      }

      function safeSaveMessage(errorCode) {
        const messages = {
          TRACK_SHEETS_MISSING: DtpI18n.t('import.track.setup'),
          TRACK_STORAGE_BUSY: DtpI18n.t('import.track.busy'),
          TRACK_REVISION_PAYLOAD_CONFLICT: DtpI18n.t('import.track.conflict'),
          TRACK_LIMIT_EXCEEDED: DtpI18n.t('import.track.limit'),
          INVALID_TRACK_PAYLOAD: DtpI18n.t('import.track.discard'),
          TRACK_STORAGE_CORRUPTED: DtpI18n.t('import.track.storage'),
          TRACK_SEGMENT_LIMIT_EXCEEDED: DtpI18n.t('import.track.segmentLimit'),
          TRACK_POINT_LIMIT_EXCEEDED: DtpI18n.t('import.track.pointLimit'),
          TRACK_PAYLOAD_INVALID: DtpI18n.t('import.track.check'),
          TRACK_STORAGE_FAILED: DtpI18n.t('import.track.failed')
        };
        return messages[text(errorCode)] || DtpI18n.t('import.track.failed');
      }

      function clonePayload(payload) {
        return JSON.parse(JSON.stringify(payload));
      }

      function create(options) {
        const config = options || {};
        const importState = config.state;
        const adapterList = Array.isArray(config.adapters) ? config.adapters.slice() : [];
        const adapters = Object.create(null);
        adapterList.forEach(function(adapter) {
          if (adapter && (adapter.kind === 'geojson' || adapter.kind === 'gpx')) adapters[adapter.kind] = adapter;
        });
        const documentApi = config.documentApi;
        const canUse = typeof config.canUse === 'function' ? config.canUse : function() { return false; };
        const canStartImport = typeof config.canStartImport === 'function'
          ? config.canStartImport : function() { return true; };
        const isSettingsOpen = typeof config.isSettingsOpen === 'function'
          ? config.isSettingsOpen : function() { return false; };
        const closeSettings = typeof config.closeSettings === 'function'
          ? config.closeSettings : function() {};
        const callGAS = config.callGAS;
        const withEditToken = typeof config.withEditToken === 'function'
          ? config.withEditToken : function(payload) { return payload; };
        const onSaved = typeof config.onSaved === 'function' ? config.onSaved : function() {};
        const getTrackCount = typeof config.getTrackCount === 'function'
          ? config.getTrackCount : function() { return 0; };
        const normalizeSavedTrack = typeof config.normalizeSavedTrack === 'function'
          ? config.normalizeSavedTrack : function(track) { return track; };
        const onBusy = typeof config.onBusy === 'function' ? config.onBusy : function() {};

        function element(id) {
          return documentApi.getElementById(id);
        }

        function setPreviewActionLabel(id, label) {
          if (typeof setActionButtonLabel === 'function') {
            setActionButtonLabel(id, label);
            return;
          }
          const button = element(id);
          const labelNode = button && typeof button.querySelector === 'function'
            ? button.querySelector('.action-label') : null;
          if (labelNode) labelNode.textContent = label;
          else if (button) button.textContent = label;
        }

        function setText(id, value) {
          element(id).textContent = text(value);
        }

        function setOptionalText(id, value) {
          const target = element(id);
          if (target) target.textContent = text(value);
        }

        function adapterFor(kind) {
          return adapters[kind] || null;
        }

        function activeAdapter() {
          return adapterFor(importState.owner);
        }

        function owns(kind) {
          return !!kind && importState.owner === kind && !!adapterFor(kind);
        }

        const operationErrors = new Map();

        function setOperationError(adapter, message) {
          if (message) operationErrors.set(adapter, message);
          else operationErrors.delete(adapter);
          const target = element(adapter.operationErrorId);
          target.textContent = message ? message() : '';
          target.style.display = message ? 'block' : 'none';
        }

        function setPreviewError(message) {
          const target = element('track-import-preview-error');
          target.textContent = text(message);
          target.style.display = message ? 'block' : 'none';
        }

        function clearOperationFeedback() {
          adapterList.forEach(function(adapter) {
            if (!adapter || !adapter.operationStatusId || !adapter.operationErrorId) return;
            setText(adapter.operationStatusId, '');
            setOperationError(adapter, '');
          });
          setPreviewError('');
        }

        function renderTrackImportColorPalette(selectedColor, disabled) {
          const palette = element('track-import-preview-color');
          renderColorPaletteButtons(palette, selectedColor, function(color) {
            renderTrackImportColorPalette(color, false);
          }, { disabled: disabled === true });
        }

        function isBusy() {
          return !!(importState.loading || importState.batch || importState.draft || importState.submittedPayload
            || importState.saving || importState.saved);
        }

        function renderControls() {
          const locked = !!(importState.submittedPayload || importState.saving || importState.saved);
          EDIT_IDS.forEach(function(id) { element(id).disabled = locked; });
          renderTrackImportColorPalette(element('track-import-preview-color').value, locked);
          element('track-import-preview-save').disabled = locked;
          element('track-import-preview-discard').disabled = !!importState.saving;
          element('track-import-preview-close').disabled = !!importState.saving;
          element('track-import-preview-retry').disabled = !!importState.saving || importState.retryable !== true;
          element('track-import-preview-save').style.display = importState.submittedPayload ? 'none' : '';
          element('track-import-preview-retry').style.display = importState.submittedPayload && !importState.saved ? '' : 'none';
          element('track-import-preview-discard').style.display = importState.saved ? 'none' : '';
          element('track-import-preview-close').style.display = importState.saved ? '' : 'none';
          renderProgress();
          try { onBusy(isBusy()); } catch (_observerError) {}
        }

        function renderProgress() {
          const adapter = activeAdapter();
          const payloadCount = Array.isArray(importState.submittedPayloads)
            ? importState.submittedPayloads.length : 0;
          const label = importState.saving ? (adapter ? adapter.savingLabel : DtpI18n.t('import.track.savingNow'))
            : importState.saved ? DtpI18n.t('import.preview.complete')
            : importState.submittedPayload && importState.errorCode ? DtpI18n.t('import.preview.failed')
            : '';
          const number = Math.min(importState.saveIndex + (importState.saved ? 0 : 1), payloadCount);
          setOptionalText('track-import-preview-state', label && payloadCount > 1
            ? DtpI18n.t('import.track.state', { label: label, number: number, total: payloadCount }) : label);
        }

        function formatDistance(value) {
          const distance = Number(value);
          if (!Number.isFinite(distance)) return '—';
          return distance < 1000 ? Math.round(distance) + ' m'
            : (distance / 1000).toFixed(distance < 10000 ? 1 : 0) + ' km';
        }

        function formatTime(value) {
          if (!value) return '—';
          const date = new Date(value);
          return Number.isFinite(date.getTime()) ? date.toLocaleString(DtpI18n.language) : '—';
        }

        function renderParts(batch) {
          const drafts = batch && Array.isArray(batch.drafts) ? batch.drafts : [];
          const partsElement = element('track-import-preview-parts');
          if (drafts.length <= 1) {
            partsElement.textContent = '';
            partsElement.style.display = 'none';
            return;
          }
          partsElement.textContent = drafts.map(function(draft, index) {
            const summary = draft.summary || {};
            return DtpI18n.t('import.track.part', {
              number: index + 1, name: draft.name, start: formatTime(summary.startTime), end: formatTime(summary.endTime),
              segments: Number(summary.segmentCount || 0), points: Number(summary.pointCount || 0)
            });
          }).join('\n');
          partsElement.style.display = '';
        }

        function renderPreview(batch) {
          const adapter = activeAdapter();
          if (!adapter) throw codedError('TRACK_PAYLOAD_INVALID');
          const drafts = batch && Array.isArray(batch.drafts) ? batch.drafts : [];
          const draft = drafts[0];
          if (!draft) throw codedError('TRACK_PAYLOAD_INVALID');
          if (typeof clearDialogValidation === 'function') clearDialogValidation('track-import-preview-overlay');
          renderTrackImportColorPalette(draft.color, false);
          element('track-import-preview-name').value = batch.baseName || draft.name;
          element('track-import-preview-description').value = draft.description;
          element('track-import-preview-line-style').value = draft.lineStyle;
          element('track-import-preview-visible').checked = draft.visible;
          setText('track-import-preview-source', draft.sourceName);
          renderSummary(batch, adapter);
          setPreviewError('');
          if (typeof openOverlay === 'function') openOverlay('track-import-preview-overlay');
          else element('track-import-preview-overlay').classList.add('open');
          renderControls();
        }

        function renderSummary(batch, adapter) {
          const draft = batch.drafts[0];
          setPreviewActionLabel('track-import-preview-save', DtpI18n.t('import.track.import'));
          setPreviewActionLabel('track-import-preview-discard', DtpI18n.t('import.preview.discard'));
          setText('track-import-preview-title', adapter.previewTitle);
          setText('track-import-preview-format', adapter.label);
          const summary = batch.summary || draft.summary || {};
          const elevation = summary.minElevation == null || summary.maxElevation == null
            ? '—' : DtpI18n.t('import.track.elevationRange', { min: Math.round(summary.minElevation), max: Math.round(summary.maxElevation) });
          setOptionalText('track-import-preview-segments', summary.segmentCount == null ? '—' : summary.segmentCount);
          setOptionalText('track-import-preview-points', summary.pointCount == null ? '—' : summary.pointCount);
          setOptionalText('track-import-preview-distance', formatDistance(summary.distanceMeters));
          setOptionalText('track-import-preview-time', DtpI18n.t('import.track.range', {
            start: formatTime(summary.startTime), end: formatTime(summary.endTime)
          }));
          setOptionalText('track-import-preview-elevation', elevation);
          setText('track-import-preview-summary',
            DtpI18n.t('import.track.summary', {
              segments: summary.segmentCount, points: summary.pointCount, distance: formatDistance(summary.distanceMeters),
              start: formatTime(summary.startTime), end: formatTime(summary.endTime), elevation: elevation
            })
          );
          renderParts(batch);
          const statsText = text(adapter.renderStats(batch));
          const statsElement = element('track-import-preview-stats');
          statsElement.textContent = statsText;
          statsElement.style.display = statsText ? '' : 'none';
          const warningText = adapter.renderWarnings(batch).join('\n');
          const warningsElement = element('track-import-preview-warnings');
          warningsElement.textContent = warningText;
          warningsElement.style.display = warningText ? '' : 'none';
        }

        function clearState(closePreview, expectedOwner) {
          if (expectedOwner && importState.owner !== expectedOwner) return false;
          importState.requestToken = Number(importState.requestToken || 0) + 1;
          importState.owner = '';
          importState.loading = false;
          importState.batch = null;
          importState.draft = null;
          importState.submittedPayload = null;
          importState.submittedPayloads = null;
          importState.saveIndex = 0;
          importState.saving = false;
          importState.saved = false;
          importState.errorCode = '';
          importState.retryable = null;
          importState.sourceKind = '';
          importState.sourceName = '';
          if (closePreview) {
            if (typeof closeOverlay === 'function') closeOverlay('track-import-preview-overlay');
            else element('track-import-preview-overlay').classList.remove('open');
          }
          setPreviewError('');
          renderControls();
          return true;
        }

        function inactive(token, kind) {
          return token !== importState.requestToken || !owns(kind) || !canUse() || !isSettingsOpen();
        }

        function importFile(kind, file) {
          const adapter = adapterFor(kind);
          if (!adapter) return Promise.resolve(null);
          setOperationError(adapter, '');
          setText(adapter.operationStatusId, '');
          if (!canUse()) {
            setOperationError(adapter, () => adapter.unavailableMessage);
            return Promise.resolve(null);
          }
          if (!canStartImport()) {
            setOperationError(adapter, () => DtpI18n.t('import.csv.otherBusy'));
            return Promise.resolve(null);
          }
          if (isBusy()) {
            setOperationError(adapter, () => adapter.activeMessage);
            return Promise.resolve(null);
          }
          clearOperationFeedback();
          const token = Number(importState.requestToken || 0) + 1;
          importState.requestToken = token;
          importState.owner = kind;
          importState.sourceKind = kind;
          importState.sourceName = '';
          importState.loading = true;
          importState.batch = null;
          importState.draft = null;
          importState.submittedPayload = null;
          importState.submittedPayloads = null;
          importState.saveIndex = 0;
          importState.saving = false;
          importState.saved = false;
          importState.errorCode = '';
          importState.retryable = null;
          renderControls();
          let sourceName = '';
          return Promise.resolve().then(function() {
            sourceName = adapter.validateFile(file);
            if (!owns(kind)) return null;
            importState.sourceName = sourceName;
            return file.text();
          }).catch(function(error) {
            if (error && text(error.code).indexOf(adapter.fileErrorPrefix) === 0) throw error;
            throw codedError(adapter.fileReadErrorCode);
          }).then(function(contents) {
            if (contents == null || inactive(token, kind)) return null;
            const batch = adapter.buildBatch(contents, { sourceName: sourceName });
            if (inactive(token, kind)) return null;
            importState.loading = false;
            importState.batch = batch;
            importState.draft = batch.drafts[0];
            importState.submittedPayload = null;
            importState.submittedPayloads = null;
            importState.saveIndex = 0;
            importState.saving = false;
            importState.saved = false;
            importState.errorCode = '';
            importState.retryable = null;
            renderPreview(batch);
            closeSettings({ preserveTrackImport: true, restoreFocus: false });
            setText(adapter.operationStatusId, adapter.loadedMessage);
            return batch.drafts.length === 1 ? batch.drafts[0] : batch;
          }).catch(function(error) {
            if (token !== importState.requestToken) return null;
            clearState(true, kind);
            importState.errorCode = text(error && error.code);
            importState.retryable = false;
            const code = importState.errorCode;
            setOperationError(adapter, () => adapter.safeImportMessage({ code: code }));
            return null;
          });
        }

        function handleFileSelected(kind, event) {
          const input = event && event.target;
          let selected = null;
          try {
            selected = input && input.files && input.files.length ? input.files[0] : null;
          } catch (_error) {}
          if (input) input.value = '';
          return selected ? importFile(kind, selected) : Promise.resolve(null);
        }

        function syncDraftFromForm(kind) {
          if (!owns(kind) || !importState.batch || !importState.draft || importState.submittedPayload) {
            return;
          }
          const adapter = adapterFor(kind);
          const nextBatch = adapter.updateBatch(importState.batch, {
            name: element('track-import-preview-name').value,
            description: element('track-import-preview-description').value,
            color: element('track-import-preview-color').value,
            lineStyle: element('track-import-preview-line-style').value,
            lineWidth: 4,
            visible: !!element('track-import-preview-visible').checked
          });
          importState.batch = nextBatch;
          importState.draft = nextBatch.drafts[0];
          renderParts(nextBatch);
        }

        function payloadsForSave() {
          return Array.isArray(importState.submittedPayloads)
            ? importState.submittedPayloads : (importState.submittedPayload ? [importState.submittedPayload] : []);
        }

        function saveFailureMessage(errorCode) {
          const payloads = payloadsForSave();
          const base = safeSaveMessage(errorCode);
          if (payloads.length <= 1) return base;
          return DtpI18n.t('import.track.stopped', {
            number: importState.saveIndex + 1, total: payloads.length, saved: importState.saveIndex, reason: base
          });
        }

        function setSaveFailure(errorCode, retryable) {
          importState.errorCode = errorCode;
          importState.retryable = retryable;
          setPreviewError(saveFailureMessage(errorCode));
          return false;
        }

        function normalizeSaveResponse(result, payload) {
          if (!result || typeof result !== 'object' || Array.isArray(result)
              || !hasOwn(result, 'track') || !result.track
              || typeof result.track !== 'object' || Array.isArray(result.track)
              || ['trackId', 'revisionId', 'name', 'description', 'color', 'sourceType',
                'sourceName', 'segments', 'orderIndex', 'visible', 'lineStyle', 'lineWidth'
                ].some(function(key) { return !hasOwn(result.track, key); })
              || typeof result.track.trackId !== 'string' || !result.track.trackId.trim()
              || result.track.lineWidth !== 4
              || !Number.isInteger(result.track.orderIndex) || result.track.orderIndex < 0) {
            throw new Error('Track response is invalid.');
          }
          const savedTrack = normalizeSavedTrack(result.track);
          const expectedTrack = normalizeSavedTrack(Object.assign(
            {}, clonePayload(payload), { orderIndex: savedTrack.orderIndex }
          ));
          if (!savedTrack || typeof savedTrack !== 'object' || Array.isArray(savedTrack)
              || savedTrack.trackId !== payload.trackId || savedTrack.revisionId !== payload.revisionId
              || savedTrack.sourceType !== payload.sourceType
              || ['name', 'description', 'color', 'sourceName', 'visible', 'lineStyle', 'lineWidth', 'segments']
                .some(function(key) {
                  return JSON.stringify(savedTrack[key]) !== JSON.stringify(expectedTrack[key]);
                })) {
            throw new Error('Track response does not match the submitted payload.');
          }
          return savedTrack;
        }

        let deduplicated = false;

        function renderOperationStatus(adapter) {
          const count = payloadsForSave().length;
          let message = adapter.loadedMessage;
          if (importState.saved) {
            message = count === 1
              ? DtpI18n.t(deduplicated ? 'import.track.duplicate' : 'import.track.saved')
              : DtpI18n.t('import.track.savedRoutes', { count: count });
          } else if (count > 1 && importState.saving) {
            message = DtpI18n.t('import.track.progress', { number: importState.saveIndex + 1, total: count });
          }
          setText(adapter.operationStatusId, message);
        }

        function submit(kind) {
          const payloads = payloadsForSave();
          if (!owns(kind) || !payloads.length || importState.saveIndex >= payloads.length
              || importState.saving || importState.saved) {
            return Promise.resolve(false);
          }
          const adapter = adapterFor(kind);
          importState.saving = true;
          importState.errorCode = '';
          importState.retryable = null;
          setPreviewError('');
          renderControls();

          function submitCurrent() {
            const payload = clonePayload(payloads[importState.saveIndex]);
            importState.submittedPayload = payloads[importState.saveIndex];
            if (payloads.length > 1) renderOperationStatus(adapter);
            return Promise.resolve().then(function() {
              return callGAS('saveTrackBundle', withEditToken(payload));
            }).then(function(result) {
              if (!result || result.ok !== true) {
                const errorCode = text(result && result.errorCode) || 'TRACK_STORAGE_FAILED';
                const nonRetryable = [
                  'INVALID_TRACK_PAYLOAD', 'TRACK_STORAGE_CORRUPTED', 'TRACK_SHEETS_MISSING',
                  'TRACK_REVISION_PAYLOAD_CONFLICT', 'TRACK_LIMIT_EXCEEDED',
                  'TRACK_PAYLOAD_INVALID', 'TRACK_SEGMENT_LIMIT_EXCEEDED', 'TRACK_POINT_LIMIT_EXCEEDED'
                ];
                const retryable = nonRetryable.indexOf(errorCode) !== -1 ? false
                  : (result && typeof result.retryable === 'boolean'
                    ? result.retryable : errorCode === 'TRACK_STORAGE_BUSY' || errorCode === 'TRACK_STORAGE_FAILED');
                return setSaveFailure(errorCode, retryable);
              }
              let savedTrack;
              try {
                savedTrack = normalizeSaveResponse(result, payload);
              } catch (_responseError) {
                return setSaveFailure('TRACK_STORAGE_FAILED', true);
              }
              try {
                const callbackResult = onSaved(savedTrack);
                if (callbackResult && typeof callbackResult.then === 'function') {
                  Promise.resolve(callbackResult).catch(function() {});
                }
              } catch (_callbackError) {}
              importState.saveIndex += 1;
              importState.errorCode = '';
              importState.retryable = null;
              if (importState.saveIndex < payloads.length) return submitCurrent();
              importState.saved = true;
              deduplicated = result.deduplicated === true;
              renderOperationStatus(adapter);
              return true;
            }).catch(function() {
              return setSaveFailure('TRACK_STORAGE_FAILED', true);
            });
          }

          return submitCurrent().then(function(success) {
            importState.saving = false;
            renderControls();
            return success;
          });
        }

        function save() {
          const kind = importState.owner;
          if (!owns(kind) || !importState.draft || importState.submittedPayload || importState.saving || importState.saved) {
            return Promise.resolve(false);
          }
          if (typeof validateTrackImportPreviewForm === 'function' && !validateTrackImportPreviewForm()) {
            importState.errorCode = 'TRACK_PAYLOAD_INVALID';
            importState.retryable = false;
            renderControls();
            return Promise.resolve(false);
          }
          let trackCount = 0;
          try {
            trackCount = Number(getTrackCount());
          } catch (_countError) {
            trackCount = 0;
          }
          if (Number.isInteger(trackCount) && trackCount >= 0
              && trackCount + importState.batch.drafts.length > MAX_SAVED_TRACKS) {
            importState.errorCode = 'TRACK_LIMIT_EXCEEDED';
            importState.retryable = false;
            setPreviewError(safeSaveMessage('TRACK_LIMIT_EXCEEDED'));
            renderControls();
            return Promise.resolve(false);
          }
          try {
            const adapter = adapterFor(kind);
            syncDraftFromForm(kind);
            importState.submittedPayloads = clonePayload(adapter.toSavePayloads(importState.batch));
            importState.saveIndex = 0;
            importState.submittedPayload = importState.submittedPayloads[0];
          } catch (_error) {
            importState.errorCode = 'TRACK_PAYLOAD_INVALID';
            importState.retryable = false;
            setPreviewError(safeSaveMessage('TRACK_PAYLOAD_INVALID'));
            renderControls();
            return Promise.resolve(false);
          }
          return submit(kind);
        }

        function retry() {
          const kind = importState.owner;
          if (!owns(kind) || importState.retryable !== true) return Promise.resolve(false);
          return submit(kind);
        }

        function discard() {
          const kind = importState.owner;
          if (!owns(kind) || importState.saving) return false;
          const adapter = adapterFor(kind);
          clearState(true, kind);
          setText(adapter.operationStatusId, '');
          return true;
        }

        function close() {
          const kind = importState.owner;
          if (!owns(kind) || importState.saving || !importState.saved) return false;
          clearState(true, kind);
          return true;
        }

        function invalidate() {
          if (importState.saving) return false;
          return clearState(true);
        }

        function forKind(kind) {
          if (!adapterFor(kind)) return null;
          return {
            handleFileSelected: function(event) { return handleFileSelected(kind, event); }
          };
        }

        if (documentApi.addEventListener) documentApi.addEventListener('dtp:languagechange', function() {
          operationErrors.forEach(function(message, source) {
            const target = element(source.operationErrorId);
            if (target.textContent) target.textContent = message();
          });
          const adapter = activeAdapter();
          if (!adapter || !importState.batch) return;
          renderSummary(importState.batch, adapter);
          renderProgress();
          if (importState.errorCode) setPreviewError(saveFailureMessage(importState.errorCode));
          renderOperationStatus(adapter);
        });

        renderControls();
        return {
          forKind: forKind,
          save: save,
          retry: retry,
          discard: discard,
          close: close,
          invalidate: invalidate,
          isBusy: isBusy
        };
      }

      return { create: create };
    })(typeof PIN_COLORS !== 'undefined' ? PIN_COLORS : [{ hex: '#e53935', label: 'Red' }]);
