// DEPRECATED: Graph client removed in local upload version.
// This file retained only to avoid module-not-found errors if any stale require paths exist.
// All functions now throw to indicate misuse.

function removed() {
  throw new Error('graphClient.js is deprecated. Use local upload endpoints (/api/upload)');
}

module.exports = {
  fetchWorksheetValues: removed,
  normalizeRowsToTasks: () => []
};