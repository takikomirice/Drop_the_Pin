// ============================================================
// Drive helpers
// ============================================================

function buildFileNameForSave_(title, originalName, shouldSync) {
  return PinData.buildFileNameForSave(title, originalName, shouldSync);
}

function renameDriveFileForTitle_(fileId, title) {
  const file = DriveApp.getFileById(fileId);
  file.setName(buildFileNameForSave_(title, file.getName(), true));
}

function getParentFolderUrlByFileId_(fileId) {
  const parents = DriveApp.getFileById(fileId).getParents();
  if (!parents.hasNext()) return '';
  return getDriveFolderUrl_(parents.next().getId());
}

function enrichPinWithDriveMeta_(pin) {
  const enriched = {};
  Object.keys(pin).forEach(function(key) {
    enriched[key] = pin[key];
  });
  enriched.folderUrl = '';
  return enriched;
}

if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    PinData: PinData,
    listDrivePhotoImportFolder: listDrivePhotoImportFolder,
    readDrivePhotoImportFile: readDrivePhotoImportFile,
    saveMapData: saveMapData,
    saveImportPhotoItem: saveImportPhotoItem,
    updatePinDetails: updatePinDetails,
    movePin: movePin,
    unplacePin: unplacePin,
    bulkUpdatePinMetadata: bulkUpdatePinMetadata,
    bulkUpdatePinStatus: bulkUpdatePinStatus,
    deletePin: deletePin,
    bulkDeletePins: bulkDeletePins,
    createShareLink: createShareLink,
    listShareLinks: listShareLinks,
    setShareLinkEnabled: setShareLinkEnabled,
    deleteShareLink: deleteShareLink,
    getSharedViewData: getSharedViewData,
    getSharedRoadRouteCache: getSharedRoadRouteCache,
    getRouteGroups: getRouteGroups,
    saveRouteGroup: saveRouteGroup,
    deleteRouteGroup: deleteRouteGroup,
    setRoutePins: setRoutePins,
    updateRoutesOrder: updateRoutesOrder,
    getRouteCache: getRouteCache,
    putRouteCache: putRouteCache,
    invalidateRouteCacheForPin: invalidateRouteCacheForPin,
    invalidateRouteCacheForRoute: invalidateRouteCacheForRoute,
    setupSheet: setupSheet
  };
}
