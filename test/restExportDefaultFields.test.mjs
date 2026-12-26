import { describe, it } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";
import {
  mergeRequiredRestExportFields,
  restPreferredFieldsWithoutPicker
} from "../lib/restExportDefaultFields.mjs";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const exportSource = readFileSync(join(root, "exportCSV.js"), "utf8");

describe("restPreferredFieldsWithoutPicker", () => {
  it("keeps Created and Modified even when eligible fields omitted read-only columns", () => {
    const preferred = restPreferredFieldsWithoutPicker(["Title", "Status", "Department"]);
    assert.ok(preferred.includes("Created"));
    assert.ok(preferred.includes("Modified"));
    assert.ok(preferred.includes("ID"));
    assert.ok(preferred.includes("Title"));
    assert.ok(preferred.includes("Status"));
    assert.ok(preferred.includes("Department"));
  });

  it("does not duplicate Title when eligible fields already include it", () => {
    const preferred = restPreferredFieldsWithoutPicker(["Title", "Created"]);
    assert.equal(preferred.filter((n) => n === "Title").length, 1);
    assert.equal(preferred.filter((n) => n === "Created").length, 1);
  });

  it("still returns required metadata when eligible fields are empty", () => {
    const preferred = restPreferredFieldsWithoutPicker([]);
    assert.deepEqual(preferred, mergeRequiredRestExportFields([]));
    assert.ok(preferred.includes("Created"));
    assert.ok(preferred.includes("Modified"));
  });
});

describe("exportCSV.js no-picker REST path", () => {
  it("merges required fields instead of exporting only ID plus eligible writable columns", () => {
    assert.match(exportSource, /preferred = mergeRequiredFields\(fr\.fields \|\| \[\]\);/);
    assert.doesNotMatch(exportSource, /preferred = \["ID"\]\.concat\(fr\.fields \|\| \[\]\);/);
  });

  it("uses the same required merge when the field list collapses to ID", () => {
    assert.match(
      exportSource,
      /names = filterFieldsToList\(mergeRequiredFields\(fr\.fields\.slice\(0, 80\)\), validSet\);/
    );
  });

  it("still treats Created and Modified as required export columns", () => {
    assert.match(
      exportSource,
      /var required = \["ID", "Title", "FileLeafRef", "FSObjType", "Created", "Modified", "Author", "Editor", "_UIVersionString"\];/
    );
  });
});
