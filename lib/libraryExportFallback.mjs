/**
 * Document-library export fallback when a recursive RPC view cannot be created.
 * Injected exportCSV.js cannot import this module; keep the same decision there.
 */

export function shouldFallbackLibraryExportToRest(rpcViewResult) {
  return !rpcViewResult || rpcViewResult.ok !== true || !rpcViewResult.viewId;
}
