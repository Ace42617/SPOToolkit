import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { catalogIsUsable, filterFieldsToList } from "../lib/exportFieldFilter.mjs";

const preferred = ["ID", "Title", "FileLeafRef", "Created", "Modified", "Author", "Editor"];
const catalog = {
  ID: true,
  Title: true,
  FileLeafRef: true,
  Created: true,
  Modified: true,
  Author: true,
  Editor: true,
  FileRef: true,
};

test("a missing field catalog keeps the requested export columns", () => {
  assert.deepEqual(filterFieldsToList(preferred, null), preferred);
  assert.deepEqual(filterFieldsToList(preferred, undefined), preferred);
  assert.equal(catalogIsUsable(null), false);
  assert.equal(catalogIsUsable({}), false);
});

test("an empty catalog object does not collapse the export to ID", () => {
  assert.deepEqual(filterFieldsToList(preferred, {}), preferred);
});

test("a loaded catalog still drops names that are not on the list", () => {
  assert.deepEqual(
    filterFieldsToList(["ID", "Title", "NotARealField", "Author"], catalog),
    ["ID", "Title", "Author"]
  );
});

test("ID is always present", () => {
  assert.deepEqual(filterFieldsToList(["Title"], catalog), ["ID", "Title"]);
  assert.deepEqual(filterFieldsToList(["Title"], null), ["ID", "Title"]);
});

test("exportCSV keeps selected columns when the field catalog request fails", () => {
  const src = readFileSync(new URL("../exportCSV.js", import.meta.url), "utf8");
  assert.match(src, /function catalogIsUsable\(/);
  assert.match(src, /if \(!catalogAvailable \|\| n === "ID" \|\| validNames\[n\]\)/);
  assert.doesNotMatch(src, /vrPath\.names\) \? vrPath\.names : \{\}/);
  assert.match(src, /if \(vrPath\.ok && vrPath\.names\)/);
  assert.match(src, /if \(fields\.length <= 1 && validView\.ok\)/);
});
