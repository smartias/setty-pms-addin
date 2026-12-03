// A logged email with attachments must keep the "Save to SharePoint" button
// even when Outlook's live attachment list is not ready: the pane has to read
// has_attachments from the saved row. (2026-12-03: it never did.)
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const src = readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");

test("the email list query asks for has_attachments", () => {
  assert.match(src, /saved_by,saved_to_sharepoint,has_attachments"/);
});

test("the row mapper carries hasAttachments through", () => {
  const i = src.indexOf("function _mapEmailMetaRow");
  assert.ok(i > 0);
  assert.match(src.slice(i, i + 900), /hasAttachments: !!r\.has_attachments/);
});

test("the button logic still reads existing.hasAttachments", () => {
  assert.match(src, /!!existing\.hasAttachments \|\| \(attCount && attCount > 0\)/);
});
