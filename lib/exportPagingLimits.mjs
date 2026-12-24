/**
 * Page caps for list/library export pagers.
 * ID-range (OWSSVR) and REST ID-gt loops must not shrink the cap from ItemCount:
 * deletions leave sparse IDs, and a failed max-ID lookup used to stop early while
 * the download still reported success.
 */

export const UNKNOWN_MAX_PAGE_CAP = 500000;

function normalizedPageLimit(pageLimit) {
  const n = parseInt(pageLimit, 10);
  return n > 0 ? n : 1000;
}

/**
 * @param {{ maxId?: number|null, baseStartId?: number, pageLimit?: number }} opts
 */
export function resolveOwssvrMaxPages(opts) {
  const pageLimit = normalizedPageLimit(opts && opts.pageLimit);
  const maxId = opts && opts.maxId;
  const baseStartId = opts && opts.baseStartId != null ? opts.baseStartId : 0;
  if (maxId != null && maxId >= baseStartId) {
    const spanIds = maxId - baseStartId;
    return Math.min(UNKNOWN_MAX_PAGE_CAP, Math.ceil(spanIds / pageLimit) + 10);
  }
  return UNKNOWN_MAX_PAGE_CAP;
}

/**
 * @param {{ maxId?: number|null, pageLimit?: number }} opts
 */
export function resolveRestMaxPages(opts) {
  const pageLimit = normalizedPageLimit(opts && opts.pageLimit);
  const maxId = opts && opts.maxId;
  if (maxId != null && maxId >= 1) {
    return Math.min(UNKNOWN_MAX_PAGE_CAP, Math.ceil(maxId / pageLimit) + 10);
  }
  return UNKNOWN_MAX_PAGE_CAP;
}

/**
 * True when the pager exhausted its page budget and the last page was full,
 * so more items may still exist.
 * @param {{ pageNum: number, maxPages: number, lastPageCount: number, pageLimit: number }} opts
 */
export function pagingHitCapWithFullPage(opts) {
  const pageNum = opts && opts.pageNum != null ? opts.pageNum : 0;
  const maxPages = opts && opts.maxPages != null ? opts.maxPages : 0;
  const lastPageCount = opts && opts.lastPageCount != null ? opts.lastPageCount : 0;
  const pageLimit = normalizedPageLimit(opts && opts.pageLimit);
  return pageNum >= maxPages && lastPageCount >= pageLimit;
}
