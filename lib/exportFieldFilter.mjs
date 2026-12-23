/**
 * Keep export columns when the SharePoint field catalog is unavailable.
 * A missing catalog must not collapse the download to ID-only.
 */

export function catalogIsUsable(validNames) {
  return !!(validNames && typeof validNames === "object" && Object.keys(validNames).length > 0);
}

export function filterFieldsToList(fieldNames, validNames) {
  if (!Array.isArray(fieldNames)) return ["ID"];
  const catalogAvailable = catalogIsUsable(validNames);
  const out = [];
  const seen = Object.create(null);
  for (let i = 0; i < fieldNames.length; i++) {
    const n = String(fieldNames[i] || "").trim();
    if (!n || seen[n]) continue;
    if (!catalogAvailable || n === "ID" || validNames[n]) {
      seen[n] = true;
      out.push(n);
    }
  }
  if (out.indexOf("ID") < 0) out.unshift("ID");
  return out;
}
