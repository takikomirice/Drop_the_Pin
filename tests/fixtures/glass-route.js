// Synthetic display data only. Call glassRoute() for a fresh copy per test.
// Point.time is ISO 8601 UTC (Z), elevation metres. Omit unknown values.
// Legacy eventAt below is local wall time in Asia/Tokyo. An unknown source
// zone or invalid wall time cannot establish a time match.
// Path.segments are independent: never draw, interpolate or sum across a gap.
// Stop.occurrence counts visits to a pin within one journey from 1. Indices
// are zero-based in actual (plan if absent), tied to that source revision.
// A pending stop has neither index. An imported path stays out of comparison
// until explicitly classified, even with timestamps. No write authority here.
function glassRoute() {
  const updatedAt = '2026-10-01T00:00:00.000Z';
  const pins = [
    ['tower', '東京タワー', 35.6586, 139.7454],
    ['minato', '港区役所', 35.6581, 139.7516],
    ['tsukiji', '築地本願寺', 35.6665, 139.7722],
    ['kabukiza', '歌舞伎座', 35.6695, 139.7678],
    ['hibiya', '日比谷公会堂', 35.6706, 139.7555],
    ['diet', '国会議事堂', 35.6759, 139.7449],
    ['excluded', '共有対象外', 35.663, 139.759]
  ].map(([id, title, lat, lng]) => ({
    id, title, lat, lng, updatedAt, color: '#22643d', icon: 'default',
    status: 'pending', tags: [], links: [], hasAudio: id === 'tower'
  }));
  pins[0].eventAt = '2026-10-01T09:00:00';
  const sharedPinIds = pins.slice(0, 6).map(pin => pin.id);
  const points = pins.slice(0, 6).map(({ lat, lng }) => ({ lat, lng }));
  const [tower, minato, tsukiji, kabukiza, hibiya, diet] = points;
  // Extra vertices distinguish a simulated road-cache hit from a straight fallback.
  const plan = {
    kind: 'plan', sourceId: 'tokyo-road', sourceRevision: updatedAt,
    profile: 'driving', estimatedSeconds: 1800,
    segments: [[tower, { lat: 35.657, lng: 139.749 }, minato,
      { lat: 35.661, lng: 139.755 }, { lat: 35.663, lng: 139.77 }, tsukiji,
      kabukiza, { lat: 35.673, lng: 139.76 }, hibiya, { lat: 35.674, lng: 139.752 }, diet]]
  };
  const timed = points.map((point, i) => ({
    ...point, time: new Date(Date.parse(updatedAt) + i * 420000).toISOString(), elevation: i * 3
  }));
  const actual = {
    kind: 'recorded', sourceId: 'split', sourceRevision: updatedAt,
    segments: [timed.slice(0, 3), timed.slice(3)]
  };
  const pending = pinId => ({ pinId, occurrence: 1, match: 'pending' });
  const journeys = {
    tokyo: {
      id: 'tokyo', name: '東京名所巡り', revision: 1, plan, actual,
      stops: sharedPinIds.map((pinId, i) => ({
        pinId, occurrence: 1, segmentIndex: Math.floor(i / 3), pointIndex: i % 3,
        match: i === 0 ? 'time' : 'position'
      }))
    },
    roundTrip: {
      id: 'return', name: '往復', revision: 1,
      actual: { kind: 'recorded', sourceId: 'loop',
        segments: [[timed[0], timed[1], { ...tower, time: timed[2].time }]] },
      stops: [
        { pinId: 'tower', occurrence: 1, segmentIndex: 0, pointIndex: 0, match: 'time' },
        { pinId: 'tower', occurrence: 2, segmentIndex: 0, pointIndex: 2, match: 'manual' }
      ]
    },
    untimed: {
      id: 'untimed', name: '時刻なしの往復', revision: 1,
      actual: { kind: 'recorded', sourceId: 'no-time', segments: [[tower, minato, tower]] },
      stops: [pending('tower')]
    },
    imported: {
      id: 'import', name: '由来未確認', revision: 1,
      actual: { kind: 'imported', sourceId: 'imported-track', segments: [timed] }, stops: []
    },
    pinsOnly: { id: 'pins', name: 'ピンのみ', revision: 1, stops: sharedPinIds.map(pending) },
    planOnly: { id: 'plan', name: '計画のみ', revision: 1, plan, stops: sharedPinIds.map(pending) },
    recordedOnly: { id: 'record', name: '記録のみ', revision: 1, actual, stops: [] }
  };
  return { pins, sharedPinIds, journeys };
}

module.exports = { glassRoute };
