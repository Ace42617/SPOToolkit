/**
 * View Manager REST helpers. HTTP failures must fail closed so a later save
 * cannot rewrite ViewQuery from an empty field catalog.
 */
import { describe, it } from "node:test";
import assert from "node:assert/strict";
import {
  fetchODataAllPages,
  fetchJson,
  runGetViewsDataPipeline,
  ACCEPT_NOMETADATA,
} from "../lib/viewsDataCore.mjs";

function jsonResponse(body, ok = true, status = 200) {
  return {
    ok,
    status,
    json: async () => body,
  };
}

describe("fetchODataAllPages", () => {
  it("follows nextLink", async () => {
    const urls = [];
    const fetchImpl = async (url) => {
      urls.push(url);
      if (url.includes("page=1")) {
        return jsonResponse({
          value: [{ Id: "a", Title: "A" }],
          "@odata.nextLink": "https://x/next",
        });
      }
      return jsonResponse({
        value: [{ Id: "b", Title: "B" }],
      });
    };
    const rows = await fetchODataAllPages(fetchImpl, "https://x/page=1", ACCEPT_NOMETADATA);
    assert.equal(rows.length, 2);
    assert.equal(rows[0].Title, "A");
    assert.equal(rows[1].Title, "B");
    assert.equal(urls.length, 2);
  });

  it("throws when a page returns HTTP error JSON", async () => {
    const fetchImpl = async () =>
      jsonResponse({ error: { message: { value: "throttled" } } }, false, 429);
    await assert.rejects(
      () => fetchODataAllPages(fetchImpl, "https://x/fields", ACCEPT_NOMETADATA),
      /HTTP 429/
    );
  });
});

describe("fetchJson", () => {
  it("throws when the view metadata request fails", async () => {
    const fetchImpl = async () =>
      jsonResponse({ error: { message: { value: "not found" } } }, false, 404);
    await assert.rejects(
      () => fetchJson(fetchImpl, "https://x/views(guid'v1')", ACCEPT_NOMETADATA),
      /HTTP 404/
    );
  });
});

describe("runGetViewsDataPipeline", () => {
  it("sends error when no site/list context", async () => {
    const sent = [];
    await runGetViewsDataPipeline({
      send: (x) => sent.push(x),
      params: {},
      pageContext: {},
      fetchImpl: async () => jsonResponse({}),
    });
    assert.equal(sent.length, 1);
    assert.match(sent[0].error, /Open a list/);
  });

  it("sends views and fields without viewId", async () => {
    const sent = [];
    const fetchImpl = async (url) => {
      if (url.includes("GetList(@u)")) return jsonResponse({ value: "{abc}" });
      if (url.includes("/lists(guid'abc')?$select=Title")) return jsonResponse({ Title: "L1" });
      if (url.includes("/views?$select")) {
        return jsonResponse({ value: [{ Id: "{v1}", Title: "All", DefaultView: true }] });
      }
      if (url.includes("/fields?$select")) {
        return jsonResponse({ value: [{ InternalName: "Title", Title: "T", TypeAsString: "Text" }] });
      }
      return jsonResponse({ value: [] });
    };
    await runGetViewsDataPipeline({
      send: (x) => sent.push(x),
      params: {},
      pageContext: { webAbsoluteUrl: "https://t/sites/x", listUrl: "/sites/x/Lists/MyList" },
      fetchImpl,
    });
    assert.equal(sent.length, 1);
    assert.equal(sent[0].error, undefined);
    assert.equal(sent[0].listId, "abc");
    assert.equal(sent[0].views.length, 1);
    assert.equal(sent[0].views[0].id, "v1");
    assert.equal(sent[0].fields.length, 1);
  });

  it("fails closed when the field catalog request returns HTTP 503", async () => {
    const sent = [];
    const fetchImpl = async (url) => {
      if (url.includes("GetList(@u)")) return jsonResponse({ value: "{abc}" });
      if (url.includes("/lists(guid'abc')?$select=Title")) return jsonResponse({ Title: "L1" });
      if (url.includes("/views?$select")) {
        return jsonResponse({ value: [{ Id: "{v1}", Title: "All", DefaultView: true }] });
      }
      if (url.includes("/fields?$select")) {
        return jsonResponse({ error: { message: { value: "unavailable" } } }, false, 503);
      }
      return jsonResponse({ value: [] });
    };
    await runGetViewsDataPipeline({
      send: (x) => sent.push(x),
      params: { viewId: "v1" },
      pageContext: { webAbsoluteUrl: "https://t/sites/x", listUrl: "/sites/x/Lists/MyList" },
      fetchImpl,
    });
    assert.equal(sent.length, 1);
    assert.match(String(sent[0].error || ""), /HTTP 503/);
    assert.equal(sent[0].viewDetails, undefined);
    assert.deepEqual(sent[0].fields, []);
  });

  it("fails closed when view metadata returns HTTP 500", async () => {
    const sent = [];
    const fetchImpl = async (url) => {
      if (url.includes("GetList(@u)")) return jsonResponse({ value: "{abc}" });
      if (url.includes("/lists(guid'abc')?$select=Title")) return jsonResponse({ Title: "L1" });
      if (url.includes("/views?$select")) {
        return jsonResponse({ value: [{ Id: "{v1}", Title: "All", DefaultView: true }] });
      }
      if (url.includes("/fields?$select")) {
        return jsonResponse({
          value: [{ InternalName: "DueDate", Title: "Due Date", TypeAsString: "DateTime", Hidden: false }],
        });
      }
      if (url.includes("/ViewFields")) return jsonResponse({ Items: ["DueDate"] });
      if (url.includes("?$select=ViewQuery,Title")) {
        return jsonResponse({ error: { message: { value: "failed" } } }, false, 500);
      }
      return jsonResponse({ value: [] });
    };
    await runGetViewsDataPipeline({
      send: (x) => sent.push(x),
      params: { viewId: "v1" },
      pageContext: { webAbsoluteUrl: "https://t/sites/x", listUrl: "/sites/x/Lists/MyList" },
      fetchImpl,
    });
    assert.equal(sent.length, 1);
    assert.match(String(sent[0].error || ""), /HTTP 500/);
    assert.equal(sent[0].viewDetails, undefined);
  });
});
