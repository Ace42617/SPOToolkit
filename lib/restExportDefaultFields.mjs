/**
 * Default REST export columns when the user does not open the column picker.
 * Keep in sync with mergeRequiredFields / exportViaRest in exportCSV.js
 * (injected classic page script — cannot import from lib/).
 */

export const REST_EXPORT_REQUIRED_FIELDS = [
  "ID",
  "Title",
  "FileLeafRef",
  "FSObjType",
  "Created",
  "Modified",
  "Author",
  "Editor",
  "_UIVersionString"
];

function normKey(n) {
  if (n === "Id") return "ID";
  if (n === "LinkFilename" || n === "LinkFilenameNoMenu" || n === "FileLeafRef" || n === "Name") return "FileLeafRef";
  if (n === "LinkTitle" || n === "LinkTitleNoMenu" || n === "Title") return "Title";
  return n;
}

function canonicalName(n) {
  if (n === "Id") return "ID";
  if (n === "LinkFilename" || n === "LinkFilenameNoMenu" || n === "Name") return "FileLeafRef";
  if (n === "LinkTitle" || n === "LinkTitleNoMenu") return "Title";
  return n;
}

/**
 * Same merge as exportCSV.js mergeRequiredFields: required metadata first,
 * then any extra eligible/custom columns.
 * @param {string[]|null|undefined} fieldNames
 * @returns {string[]}
 */
export function mergeRequiredRestExportFields(fieldNames) {
  const seen = {};
  const out = [];
  for (let i = 0; i < REST_EXPORT_REQUIRED_FIELDS.length; i++) {
    const name = REST_EXPORT_REQUIRED_FIELDS[i];
    const k = normKey(name);
    if (!seen[k]) {
      seen[k] = true;
      out.push(name);
    }
  }
  const extras = Array.isArray(fieldNames) ? fieldNames : [];
  for (let j = 0; j < extras.length; j++) {
    const n = String(extras[j] || "").trim();
    if (!n) continue;
    const k = normKey(n);
    if (!seen[k]) {
      seen[k] = true;
      out.push(canonicalName(n));
    }
  }
  return out;
}

/**
 * Created/Modified are ReadOnlyField in SharePoint, so getEligibleFieldNames
 * omits them. The no-picker REST path must still request them.
 * @param {string[]|null|undefined} eligibleFields
 * @returns {string[]}
 */
export function restPreferredFieldsWithoutPicker(eligibleFields) {
  return mergeRequiredRestExportFields(eligibleFields);
}
