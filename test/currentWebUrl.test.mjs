import assert from "node:assert/strict";
import test from "node:test";
import { currentWebAbsoluteUrl } from "../lib/currentWebUrl.mjs";

const collection = "https://contoso.sharepoint.com/sites/HR";
const subsite = "https://contoso.sharepoint.com/sites/HR/Benefits";

test("page context web wins over the site-collection URL parsed from the address bar", () => {
  assert.equal(currentWebAbsoluteUrl(subsite + "/", collection), subsite);
});

test("missing page context keeps the parsed fallback", () => {
  assert.equal(currentWebAbsoluteUrl("", collection), collection);
  assert.equal(currentWebAbsoluteUrl(null, collection + "/"), collection);
});

test("a different host is ignored", () => {
  assert.equal(
    currentWebAbsoluteUrl("https://evil.example/sites/HR/Benefits", collection),
    collection
  );
});

test("site collection page context matches the parsed site collection", () => {
  assert.equal(currentWebAbsoluteUrl(collection, collection), collection);
});
