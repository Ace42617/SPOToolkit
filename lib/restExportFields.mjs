/**
 * SharePoint REST list-export field helpers.
 * Person/lookup columns must be expanded; dropping them silently omits Author/Editor
 * and any user-selected lookup columns from non-library list exports.
 */

export function isRestExpandField(name, lookupSet) {
  return !!(lookupSet && name && lookupSet[name]);
}

export function restInternalNameFromMissing(missing) {
  const raw = String(missing || "").trim();
  if (!raw) return "";
  const slash = raw.indexOf("/");
  return slash >= 0 ? raw.slice(0, slash) : raw;
}

export function buildRestSelectExpand(fieldNames, lookupSet) {
  const select = [];
  const expand = [];
  const seenSelect = new Set();
  const seenExpand = new Set();
  for (const raw of fieldNames || []) {
    const name = String(raw || "").trim();
    if (!name) continue;
    if (isRestExpandField(name, lookupSet)) {
      const projected = name + "/Title";
      if (!seenSelect.has(projected)) {
        seenSelect.add(projected);
        select.push(projected);
      }
      if (!seenExpand.has(name)) {
        seenExpand.add(name);
        expand.push(name);
      }
    } else if (!seenSelect.has(name)) {
      seenSelect.add(name);
      select.push(name);
    }
  }
  return { select, expand };
}

export function buildRestItemsUrl(listBase, fieldNames, lookupSet, pageLimit, lastId) {
  const { select, expand } = buildRestSelectExpand(fieldNames, lookupSet);
  let url =
    String(listBase || "") +
    "/items?$select=" +
    encodeURIComponent(select.join(",")) +
    "&$orderby=ID&$top=" +
    String(pageLimit);
  if (expand.length) url += "&$expand=" + encodeURIComponent(expand.join(","));
  if (lastId > 0) url += "&$filter=ID gt " + lastId;
  return url;
}

export function buildRestItemUrl(listBase, itemId, fieldNames, lookupSet) {
  const { select, expand } = buildRestSelectExpand(fieldNames, lookupSet);
  let url =
    String(listBase || "") +
    "/items(" +
    itemId +
    ")?$select=" +
    encodeURIComponent(select.join(","));
  if (expand.length) url += "&$expand=" + encodeURIComponent(expand.join(","));
  return url;
}

export function flattenRestValue(val) {
  if (val == null) return "";
  if (typeof val === "object") {
    if (val.LookupValue != null) return String(val.LookupValue);
    if (val.Title != null) return String(val.Title);
    if (val.Name != null) return String(val.Name);
    if (Array.isArray(val)) {
      return val
        .map(function (v) {
          if (v == null) return "";
          if (typeof v === "object") {
            if (v.LookupValue != null) return String(v.LookupValue);
            if (v.Title != null) return String(v.Title);
            if (v.Name != null) return String(v.Name);
          }
          return String(v);
        })
        .filter(Boolean)
        .join(", ");
    }
    return JSON.stringify(val);
  }
  return String(val);
}
