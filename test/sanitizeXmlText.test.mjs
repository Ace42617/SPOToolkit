import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

const src = readFileSync(new URL("../permissionsMatrixExport.js", import.meta.url), "utf8");
const match = src.match(/function sanitizeXmlText\(s\) \{[\s\S]*?\n  \}/);
if (!match) throw new Error("sanitizeXmlText was not found in permissionsMatrixExport.js");
const sanitizeXmlText = new Function(match[0] + "\nreturn sanitizeXmlText;")();

test("keeps emoji and other non-BMP characters in workbook text", () => {
  const path = "/sites/HR/Shared Documents/Budget\uD83D\uDCCA.xlsx";
  assert.equal(sanitizeXmlText(path), path);
  assert.equal(sanitizeXmlText("Owner \uD83D\uDC64"), "Owner \uD83D\uDC64");
});

test("still drops controls, lone surrogates, and non-characters", () => {
  assert.equal(sanitizeXmlText("A\u0000B\u0007C"), "ABC");
  assert.equal(sanitizeXmlText("line\n\tend"), "line\n\tend");
  assert.equal(sanitizeXmlText("bad\uD83Dtail"), "badtail");
  assert.equal(sanitizeXmlText("bad\uDCCAtail"), "badtail");
  assert.equal(sanitizeXmlText("no\uFFFE\uFFFFchars"), "nochars");
});
