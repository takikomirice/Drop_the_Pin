    // Only the editor's selected, confirmed snapshot. Never look up a route during export.
    function serializePath(path, format, name) {
      if (!path || path.confirmed !== true || path.fallback || (path.status && path.status !== 'ok')
          || !['plan', 'recorded', 'imported'].includes(path.kind)
          || !Array.isArray(path.segments) || !path.segments.length) {
        throw new Error('route_not_confirmed');
      }
      if (format !== 'gpx' && format !== 'geojson') throw new Error('invalid_route_format');
      const title = typeof name === 'string' ? name : '';
      const segments = Array.from(path.segments, function(line) {
        if (!Array.isArray(line) || !line.length || (format === 'geojson' && line.length < 2)) {
          throw new Error('invalid_route_segment');
        }
        return Array.from(line, function(point) {
          if (!point || !Number.isFinite(point.lat) || Math.abs(point.lat) > 90
              || !Number.isFinite(point.lng) || Math.abs(point.lng) > 180
              || (point.elevation != null && !Number.isFinite(point.elevation))) {
            throw new Error('invalid_route_point');
          }
          const time = point.time == null ? '' : TrackGeometryCore.normalizeTime(point.time);
          return { lat: point.lat, lng: point.lng, elevation: point.elevation, time: time };
        });
      });

      if (format === 'geojson') {
        const multi = segments.length > 1;
        const properties = { name: title };
        const coordinates = segments.map(line => line.map(point => point.elevation == null
          ? [point.lng, point.lat] : [point.lng, point.lat, point.elevation]));
        if (segments.some(line => line.some(point => point.time))) {
          const times = segments.map(line => line.map(point => point.time || null));
          properties.coordTimes = multi ? times : times[0];
        }
        const geometry = {
          type: multi ? 'MultiLineString' : 'LineString',
          coordinates: multi ? coordinates : coordinates[0]
        };
        return JSON.stringify({ type: 'FeatureCollection', features: [
          { type: 'Feature', properties: properties, geometry: geometry }
        ] });
      }

      // GPX uses xsd:decimal. Number.toString() may switch to scientific notation.
      function decimal(number) {
        const text = String(number);
        if (!text.includes('e')) return text;
        const [mantissa, exponent] = Math.abs(number).toString().split('e');
        const digits = mantissa.replace('.', '');
        const position = Number(exponent) + 1;
        return (number < 0 ? '-' : '') + (position <= 0
          ? '0.' + '0'.repeat(-position) + digits : digits.padEnd(position, '0'));
      }

      const escaped = title.replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, '')
        .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
      const xml = ['<' + '?xml version="1.0" encoding="UTF-8"?' + '>',
        '<gpx version="1.1" creator="Drop the Pin!" xmlns="http://www.topografix.com/GPX/1/1">',
        '<trk><name>' + escaped + '</name>'];
      for (const line of segments) {
        xml.push('<trkseg>');
        for (const point of line) {
          xml.push('<trkpt lat="' + decimal(point.lat) + '" lon="' + decimal(point.lng) + '">');
          if (point.elevation != null) xml.push('<ele>' + decimal(point.elevation) + '</ele>');
          if (point.time) xml.push('<time>' + point.time + '</time>');
          xml.push('</trkpt>');
        }
        xml.push('</trkseg>');
      }
      xml.push('</trk></gpx>');
      return xml.join('');
    }

    function downloadRoutePath(event, path, format, name) {
      if (!event || !event.isTrusted || !canEdit() || state.shareManager.previewing) return false;
      const text = serializePath(path, format, name);
      const type = format === 'gpx' ? 'application/gpx+xml' : 'application/geo+json';
      const url = URL.createObjectURL(new Blob([text], { type: type + ';charset=utf-8' }));
      try {
        const anchor = document.createElement('a');
        anchor.href = url;
        anchor.download = 'route.' + format;
        anchor.click();
        return true;
      } finally {
        URL.revokeObjectURL(url);
      }
    }
