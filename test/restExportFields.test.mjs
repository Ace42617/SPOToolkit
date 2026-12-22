import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import {
  buildRestItemUrl,
  buildRestItemsUrl,
  buildRestSelectExpand,
  flattenRestValue,
  restInternalNameFromMissing,
} from "../lib/restExportFields.mjs";

const lookupSet = { Author: true, Editor: true, AssignedTo: true, Project: true };

test("person and lookup columns are expanded instead of dropped", () => {
  const built = buildRestSelectExpand(
    ["ID", "Title", "Author", "Editor", "AssignedTo", "Project"],
    lookupSet
  );
  assert.deepEqual(built.select, [
    "ID",
    "Title",
    "Author/Title",
    "Editor/Title",
    "AssignedTo/Title",
    "Project/Title",
  ]);
  assert.deepEqual(built.expand, ["Author", "Editor", "AssignedTo", "Project"]);
});

test("plain columns stay unexpanded", () => {
  const built = buildRestSelectExpand(["ID", "Title", "Created"], lookupSet);
  assert.deepEqual(built.select, ["ID", "Title", "Created"]);
  assert.deepEqual(built.expand, []);
});

test("items page URL expands Author and Editor", () => {
  const url = buildRestItemsUrl(
    "https://contoso.sharepoint.com/sites/app/_api/web/lists(guid'abc')",
    ["ID", "Title", "Author", "Editor"],
    lookupSet,
    1000,
    0
  );
  assert.match(url, /\$select=ID%2CTitle%2CAuthor%2FTitle%2CEditor%2FTitle/);
  assert.match(url, /\$expand=Author%2CEditor/);
  assert.match(url, /\$top=1000/);
  assert.doesNotMatch(url, /\$filter=/);
});

test("items page URL keeps ID paging filter", () => {
  const url = buildRestItemsUrl(
    "https://contoso.sharepoint.com/sites/app/_api/web/lists(guid'abc')",
    ["ID", "Author"],
    lookupSet,
    500,
    42
  );
  assert.match(url, /\$filter=ID gt 42/);
});

test("single-item fallback URL expands person fields", () => {
  const url = buildRestItemUrl(
    "https://contoso.sharepoint.com/sites/app/_api/web/lists(guid'abc')",
    7,
    ["ID", "Author"],
    lookupSet
  );
  assert.match(url, /\/items\(7\)\?/);
  assert.match(url, /Author%2FTitle/);
  assert.match(url, /\$expand=Author/);
});

test("missing-field errors map Author/Title back to Author", () => {
  assert.equal(restInternalNameFromMissing("Author/Title"), "Author");
  assert.equal(restInternalNameFromMissing("Title"), "Title");
});

test("exportCSV REST path expands person fields instead of dropping them", () => {
  const src = readFileSync(new URL("../exportCSV.js", import.meta.url), "utf8");
  assert.equal(src.includes("filterLookupFieldsForRest"), false);
  assert.match(src, /function buildRestSelectExpand/);
  assert.match(src, /\$expand=/);
  assert.match(src, /preferred = mergeRequiredFields\(\["ID"\]\.concat\(fr\.fields \|\| \[\]\)\)/);
});

test("flattenRestValue reads expanded person and lookup objects", () => {
  assert.equal(flattenRestValue({ Title: "Jane Doe", EMail: "jane@contoso.com" }), "Jane Doe");
  assert.equal(flattenRestValue({ LookupValue: "Northwind" }), "Northwind");
  assert.equal(
    flattenRestValue([{ Title: "Jane Doe" }, { Title: "John Doe" }]),
    "Jane Doe, John Doe"
  );
  assert.equal(flattenRestValue("plain"), "plain");
  assert.equal(flattenRestValue(null), "");
});
