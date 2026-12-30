// Independent v2.2.0 rows. Each invocation returns fresh arrays and a real Date cell.
module.exports = function createWorkbook() {
  const stamp = '2026-01-02T01:00:00.000Z';
  const start = '2026-01-01T15:05:00.000Z';
  const end = '2026-01-01T15:10:00.000Z';
  const image = 'https://example.invalid/photo-a.jpg';
  const bounds = '{"south":35,"west":139,"north":35.01,"east":139}';
  const targets = JSON.stringify({ v: 1, targets: [
    { type: 'pin-route', id: 'road' }, { type: 'gpx-route', id: 'walk' }
  ] });
  const sheets = {
    config: [
      ['設定項目', '値', '説明'],
      ['IMAGE_DRIVE_URL', '', '未設定'],
      ['RENAME_FILE_WITH_TITLE', 'false', '改名しない']
    ],
    map_info: [
      ['タイムスタンプ', 'タイトル', '説明', '緯度', '経度', 'ピンの色', 'ファイルID', '画像URL',
        'ID', '参考URL一覧', '状態', 'タグ', 'イベント時刻', '更新時刻', 'アイコン', '音声ID'],
      [stamp, '入口', '定点', 35, 139, '#4caf50', 'sample_photo_0001', image, 'a', '', '対応中',
        '観察|春|花', new Date(start), stamp, 'nature', 'sample_audio_0001'],
      [stamp, '出口', '', 35.01, 139, '#4caf50', '', '', 'b', '', '完了', '観察|春', '2026-01-02T00:10', stamp, 'default', ''],
      [stamp, '別の班', '', 35, 139.01, '#e53935', '', '', 'c', '', '保留', '観察|春|池', '', stamp, 'photo', ''],
      [stamp, '旧未配置', '', '', '', '', '', '', 'old', '', '', '', '', '', '', '']
    ],
    share_links: [
      ['createdAt', 'label', 'token', 'tags', 'tagMode', 'enabled', 'revokedAt', 'colors', 'routeIds', 'routeTargetsJson'],
      [stamp, '観察', 'sample-mixed', '観察|春', 'and', true, '', '#4caf50', 'road', targets],
      [stamp, '旧形式', 'sample-old', '花|池', 'or', true, '', '', 'loop', ''],
      [stamp, '旧指定なし', 'sample-all', '', 'or', true, '', '', '', ''],
      [stamp, '経路なし', 'sample-none', '', 'or', true, '', '', '__share_no_routes__', '{"v":1,"targets":[]}'],
      [stamp, '無効', 'sample-off', '', 'or', false, '', '', '', ''],
      [stamp, '失効', 'sample-revoked', '', 'or', true, stamp, '', '', '']
    ],
    routes: [
      ['routeId', 'name', 'color', 'routeMode', 'closed', 'startPinId', 'endPinId', 'createdAt',
        'updatedAt', 'orderIndex', 'visible', 'showNumbers', 'showLine', 'lineStyle'],
      ['loop', '循環', '#e53935', 'straight', true, 'a', '', stamp, stamp, 1, '', '', '', 'solid'],
      ['road', '道路', '#4caf50', 'road', false, 'a', 'b', stamp, stamp, 0, true, true, true, 'solid']
    ],
    route_pins: [
      ['routeId', 'pinId', 'pinOrder', 'createdAt', 'updatedAt', '独自メモ', '計算'],
      ['road', 'b', 1, stamp, stamp, '残す', 3],
      ['loop', 'a', 0, stamp, stamp, '', ''],
      ['road', 'a', 0, stamp, stamp, '', ''],
      ['loop', 'c', 1, stamp, stamp, '', '']
    ],
    route_cache: [
      ['cacheKey', 'routeId', 'coordsJson', 'provider', 'createdAt', 'expiresAt'],
      ['osrm|road|false|a:35.00000,139.00000>b:35.01000,139.00000', 'road', '[[35,139],[35.01,139]]', 'osrm', stamp, '']
    ],
    tracks: [
      ['trackId', 'name', 'description', 'color', 'sourceType', 'sourceName', 'activeRevision', 'payloadHash',
        'segmentCount', 'pointCount', 'distanceMeters', 'minElevation', 'maxElevation', 'startTime', 'endTime',
        'boundsJson', 'createdAt', 'updatedAt', 'orderIndex', 'visible', 'lineStyle', 'lineWidth'],
      ['walk', 'walk', '', '#2196f3', 'gpx', 'walk.gpx', 'rev-1',
        '39064d3f9a94cddfdfd4e0f7e3c52babc07ccab78b02428732363c273d0e1d2a',
        1, 2, 1111.950802335108, 10, 20, start, end, bounds, stamp, stamp, 0, true, 'solid', 4],
      ['path', 'path', '', '#2196f3', 'geojson', 'path.geojson', 'rev-2',
        'dd660c7eb9af6c7f423e2e009d4a26970c22f2dcf96abac55f30b2db671add3a',
        1, 2, 1111.950802335108, '', '', '', '', bounds, stamp, stamp, 1, true, 'solid', 4]
    ],
    track_segments: [
      ['trackId', 'revisionId', 'segmentIndex', 'chunkIndex', 'pointsJson', 'pointCount', 'createdAt', 'updatedAt'],
      ['walk', 'rev-1', 0, 0, JSON.stringify([[35, 139, 10, start], [35.01, 139, 20, end]]), 2, stamp, stamp],
      ['path', 'rev-2', 0, 0, '[[35,139,null,""],[35.01,139,null,""]]', 2, stamp, stamp]
    ],
    input_presets: [
      ['presetId', 'name', 'enabled', 'orderIndex', 'tagsMode', 'tags', 'colorMode', 'color',
        'iconMode', 'icon', 'statusMode', 'status', 'createdAt', 'updatedAt'],
      ['preset-a', '春の観察', true, 0, 'set', '観察|春', 'set', '#4caf50', 'set', 'nature', 'set', '対応中', stamp, stamp]
    ],
    import_receipts: [
      ['idempotencyKey', 'jobId', 'itemId', 'payloadHash', 'state', 'leaseOwner', 'leaseUntil', 'pinId',
        'targetFolderId', 'tempFileName', 'fileId', 'imageUrl', 'folderUrl', 'createdAt', 'updatedAt',
        'lastErrorCode', 'sourceDriveFileId', 'mediaKind', 'operationMode', 'targetPinId', 'cleanupFileId'],
      // Opaque synthetic digests for read tests. No original import payload or file bytes.
      ['1'.repeat(64), 'job-photo', 'item-photo', '2'.repeat(64), 'completed', '', '', 'a', 'managed_photos_12345',
        '', 'sample_photo_0001', image, '', stamp, stamp, '', 'sample_source_0001', '', '', '', ''],
      ['3'.repeat(64), 'job-audio', 'item-audio', '4'.repeat(64), 'completed', '', '', 'a', 'managed_audio_folder1',
        '', 'sample_audio_0001', '', '', stamp, stamp, '', '', 'audio', 'attach-existing-pin', 'a', '']
    ]
  };
  // One-based row and column, as in Sheet.getRange(). Values above are already calculated.
  return { sheets, formulas: { route_pins: { 2: { 7: '=1+2' } } } };
};
