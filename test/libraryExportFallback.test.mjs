import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import assert from "node:assert/strict";
import { shouldFallbackLibraryExportToRest } from "../lib/libraryExportFallback.mjs";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const exportCsv = readFileSync(join(root, "exportCSV.js"), "utf8");

test("REST fallback is used when a recursive RPC view cannot be created", () => {
  assert.equal(shouldFallbackLibraryExportToRest(null), true);
  assert.equal(shouldFallbackLibraryExportToRest({ ok: false, error: "403" }), true);
  assert.equal(shouldFallbackLibraryExportToRest({ ok: true }), true);
  assert.equal(shouldFallbackLibraryExportToRest({ ok: true, viewId: "abc" }), false);
});

test("exportCSV.js does not borrow a folder-scoped library view for OWSSVR", () => {
  assert.equal(exportCsv.includes("exportViaOwssvrReadOnly"), false);
  assert.equal(exportCsv.includes("resolveBorrowedOwssvrViewId"), false);
  assert.equal(exportCsv.includes("readOnlyView"), false);
  assert.match(exportCsv, /function shouldFallbackLibraryExportToRest\(rpcViewResult\)/);
  assert.match(
    exportCsv,
    /if \(shouldFallbackLibraryExportToRest\(vr\)\) \{[\s\S]*await exportViaRest\(itemCount\);/
  );
  assert.match(
    exportCsv,
    /RPC view unavailable:[\s\S]*Falling back to REST so nested files are included/
  );
});

test("REST library fallback keeps FSObjType so folders stay identifiable", () => {
  assert.match(
    exportCsv,
    /if \(names\.indexOf\("FSObjType"\) < 0 && validSet\["FSObjType"\]\) names\.push\("FSObjType"\);/
  );
});
