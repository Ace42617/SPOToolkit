import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import {
  UNKNOWN_MAX_PAGE_CAP,
  resolveOwssvrMaxPages,
  resolveRestMaxPages,
  pagingHitCapWithFullPage,
} from "../lib/exportPagingLimits.mjs";

test("OWSSVR page cap follows max ID span when the upper bound is known", () => {
  assert.equal(
    resolveOwssvrMaxPages({ maxId: 25000, baseStartId: 0, pageLimit: 1000 }),
    35
  );
});

test("OWSSVR page cap stays high when max ID is unknown, even if ItemCount is small", () => {
  // A library with 100 remaining items can still have IDs past 16,000 after deletions.
  // Capping pages from ItemCount used to stop after ~16 pages and omit those items.
  assert.equal(
    resolveOwssvrMaxPages({ maxId: null, baseStartId: 0, pageLimit: 1000 }),
    UNKNOWN_MAX_PAGE_CAP
  );
});

test("REST page cap follows max ID when known", () => {
  assert.equal(resolveRestMaxPages({ maxId: 250000, pageLimit: 1000 }), 260);
});

test("REST page cap stays high when max ID lookup failed", () => {
  // The old fallback of 200 pages truncated lists larger than 200 * PAGE_LIMIT.
  assert.equal(resolveRestMaxPages({ maxId: null, pageLimit: 1000 }), UNKNOWN_MAX_PAGE_CAP);
  assert.ok(resolveRestMaxPages({ maxId: null, pageLimit: 1000 }) > 200);
});

test("exportCSV.js uses the uncapped unknown-max paging helpers", () => {
  const src = readFileSync(new URL("../exportCSV.js", import.meta.url), "utf8");
  assert.match(src, /function resolveRestMaxPages\(/);
  assert.match(src, /function resolveOwssvrMaxPages\(/);
  assert.match(src, /var MAX_PAGES = resolveRestMaxPages\(maxItemIdResolved\);/);
  assert.match(src, /var MAX_PAGES = resolveOwssvrMaxPages\(maxIdResolved, baseStartId\);/);
  assert.doesNotMatch(src, /var MAX_PAGES = 200;/);
  assert.doesNotMatch(src, /Math\.ceil\(itemCount \/ PAGE_LIMIT\) \+ 15/);
});

test("full last page at the page cap is treated as possible truncation", () => {
  assert.equal(
    pagingHitCapWithFullPage({
      pageNum: 200,
      maxPages: 200,
      lastPageCount: 1000,
      pageLimit: 1000,
    }),
    true
  );
  assert.equal(
    pagingHitCapWithFullPage({
      pageNum: 200,
      maxPages: 200,
      lastPageCount: 12,
      pageLimit: 1000,
    }),
    false
  );
  assert.equal(
    pagingHitCapWithFullPage({
      pageNum: 50,
      maxPages: 200,
      lastPageCount: 1000,
      pageLimit: 1000,
    }),
    false
  );
});
