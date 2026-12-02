/**
 * Current SharePoint web for web-scoped links (site settings, recycle bin, site contents).
 * `_spPageContextInfo.webAbsoluteUrl` is the web the user is on. The URL parser stops at
 * `/sites/{name}` or `/teams/{name}` and would send a subsite to the site collection.
 */

export function stripTrailingSlash(url) {
  if (!url || typeof url !== "string") return "";
  return url.trim().replace(/\/$/, "");
}

/**
 * @param {string} pageWebUrl webAbsoluteUrl from page context
 * @param {string} fallbackUrl URL derived from the address bar (often the site collection)
 * @returns {string}
 */
export function currentWebAbsoluteUrl(pageWebUrl, fallbackUrl) {
  const fallback = stripTrailingSlash(fallbackUrl);
  const fromPage = stripTrailingSlash(pageWebUrl);
  if (!fromPage) return fallback;
  if (!fallback) return fromPage;
  try {
    const page = new URL(fromPage);
    const base = new URL(fallback);
    if (page.protocol !== "https:" && page.protocol !== "http:") return fallback;
    if (page.protocol !== base.protocol || page.host !== base.host) return fallback;
    return fromPage;
  } catch (_) {
    return fallback;
  }
}
